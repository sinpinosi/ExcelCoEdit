/**
 * テーブル（Excel の「テーブルとして書式設定」、xl/tables/tableN.xml）を元の XML のまま書き戻す。
 * ExcelJS はテーブルを読むときに headerRowCount（省略時は 1）やフィルターボタンを取りこぼし、
 * 書き戻すと「見出し行なし」の壊れたテーブルになって Excel が開けなくなる（ExcelJS 4.4.0 で確認）。
 * ツールはテーブルの範囲や設定を変えないので、ExcelJS が書いたテーブルの XML を元のものに差し替える。
 * 見出しのセルを書き換えたときだけ、列名（tableColumn の name）を今のセルの文字に合わせる（食い違うと Excel が修復を求める）。
 */
import JSZip from 'jszip';

const TABLE_PART = /^xl\/tables\/[^/]+\.xml$/i;
const attr = (xml: string, tag: string, name: string) => xml.match(new RegExp(`<${tag}\\b[^>]*\\s${name}="([^"]*)"`))?.[1];
const escAttr = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unescAttr = (s: string) => s.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** 元のファイルのテーブル：名前 → XML */
export async function readTables(bytes: Uint8Array): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  const zip = await JSZip.loadAsync(bytes);
  for (const f of Object.values(zip.files)) {
    if (f.dir || !TABLE_PART.test(f.name)) continue;
    const xml = await f.async('string');
    const name = attr(xml, 'table', 'name');
    if (name) out.set(unescAttr(name), xml);
  }
  return out;
}

/** "D1:E3" → 見出しの行と列の範囲 */
function headerCells(ref: string): { row: number; c1: number; c2: number } | null {
  const m = ref.match(/^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?\d+$/i);
  if (!m) return null;
  const col = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  return { row: Number(m[2]), c1: col(m[1]), c2: col(m[3]) };
}

/**
 * セルの文字を列名の書き方にする。Excel は列名の改行を _x000a_ と書き、
 * 文字どおりの「_xHHHH_」は前に _x005F_ を付けて区別する
 */
const colName = (s: string) => s.replace(/_(x[0-9a-fA-F]{4}_)/g, '_x005F_$1').replace(/\r\n|\r|\n/g, '_x000a_');

/**
 * 元の XML の列名を、今の見出しのセルの文字に合わせる。
 * cellText(row, col) は見出しのセルの今の文字（空なら null）。空・重複になる列名は元のまま残す
 */
export function syncHeaderNames(xml: string, cellText: (row: number, col: number) => string | null): string {
  if (attr(xml, 'table', 'headerRowCount') === '0') return xml;
  const h = headerCells(attr(xml, 'table', 'ref') ?? '');
  if (!h) return xml;
  const cols = [...xml.matchAll(/<tableColumn\b[^>]*>/g)];
  if (cols.length !== h.c2 - h.c1 + 1) return xml;
  // 書く列名（属性の中身。エスケープ前）。セルの文字は Excel の書き方にする
  const names = cols.map((m, i) => {
    const t = cellText(h.row, h.c1 + i);
    return t != null ? colName(t) : unescAttr(attr(m[0], 'tableColumn', 'name') ?? '');
  });
  if (names.some((n) => !n) || new Set(names.map((n) => n.toLowerCase())).size !== names.length) return xml;
  let i = 0;
  return xml.replace(/<tableColumn\b[^>]*>/g, (tag) => tag.replace(/(\sname=")[^"]*(")/, `$1${escAttr(names[i++])}$2`));
}

/**
 * ExcelJS が書いたファイルのテーブルを元の XML に差し替える。テーブルが無ければそのまま返す。
 * cellText(table, row, col) はテーブルのあるシートの、見出しのセルの今の文字
 */
export async function restoreTables(
  bytes: Uint8Array,
  originals: Map<string, string> | undefined,
  cellText: (table: string, row: number, col: number) => string | null,
): Promise<Uint8Array> {
  if (!originals?.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  let changed = false;
  for (const f of Object.values(zip.files)) {
    if (f.dir || !TABLE_PART.test(f.name)) continue;
    const name = attr(await f.async('string'), 'table', 'name');
    const orig = name ? originals.get(unescAttr(name)) : undefined;
    if (!orig) continue;
    const table = unescAttr(name!);
    zip.file(f.name, syncHeaderNames(orig, (r, c) => cellText(table, r, c)));
    changed = true;
  }
  if (!changed) return bytes;
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
