/**
 * テーブル（Excel の「テーブルとして書式設定」、xl/tables/tableN.xml）を元の XML のまま書き戻す。
 * ExcelJS はテーブルを読むときに headerRowCount（省略時は 1）やフィルターボタンを取りこぼし、
 * 書き戻すと「見出し行なし」の壊れたテーブルになって Excel が開けなくなる（ExcelJS 4.4.0 で確認）。
 * ツールはテーブルの範囲や設定を変えないので、ExcelJS が書いたテーブルの XML を元のものに差し替える。
 * 見出しのセルを書き換えたときだけ、列名（tableColumn の name）を今のセルの文字に合わせる（食い違うと Excel が修復を求める）。
 * 表や列の書式（dataDxfId など）が指す styles.xml の dxf と独自の表スタイル（<tableStyle>）は ExcelJS が捨てるので、
 * 取っておいて書き戻す styles.xml の末尾に足し、番号を付け替える（指す先が無いと Excel が開けない）。
 */
import JSZip from 'jszip';
import { parseXml } from './drawing';
import { appendDxfs, appendTableStyles, cleanTableStyle } from './pivots';

const TABLE_PART = /^xl\/tables\/[^/]+\.xml$/i;
const attr = (xml: string, tag: string, name: string) => xml.match(new RegExp(`<${tag}\\b[^>]*\\s${name}="([^"]*)"`))?.[1];
const escAttr = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unescAttr = (s: string) => s.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
/** 表と列の書式の属性（headerRowDxfId・dataDxfId・totalsRowDxfId・tableBorderDxfId など） */
const DXF_ATTR = /(\s\w+DxfId\s*=\s*")(\d+)(")/g;
const BUILTIN_STYLE = /^TableStyle(Light|Medium|Dark)\d+$/;

export interface KeptTables {
  /** 名前 → 元の XML */
  xml: Map<string, string>;
  /** 元の styles.xml の dxf（番号 → XML）。表と独自の表スタイルが指すものだけ */
  dxfs: Map<number, string>;
  /** 独自の表スタイルの名前 → 元の styles.xml の <tableStyle>（接頭辞付きの属性は除く） */
  tableStyles: Map<string, string>;
}

/** 元のファイルのテーブルと、その書式が指す dxf・独自の表スタイル */
export async function readTables(bytes: Uint8Array): Promise<KeptTables> {
  const kept: KeptTables = { xml: new Map(), dxfs: new Map(), tableStyles: new Map() };
  const zip = await JSZip.loadAsync(bytes);
  const stylesXml = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  const stRoot = parseXml(stylesXml).children.find((c) => c.local === 'styleSheet');
  const kids = (local: string, item: string) => stRoot?.children.find((c) => c.local === local)?.children.filter((c) => c.local === item) ?? [];
  const origDxfs = kids('dxfs', 'dxf');
  const origStyles = kids('tableStyles', 'tableStyle');
  const keepDxfs = (xml: string) => {
    for (const m of xml.matchAll(DXF_ATTR)) {
      const d = origDxfs[Number(m[2])];
      if (d) kept.dxfs.set(Number(m[2]), stylesXml.slice(d.start, d.end));
    }
  };
  for (const f of Object.values(zip.files)) {
    if (f.dir || !TABLE_PART.test(f.name)) continue;
    const xml = await f.async('string');
    const name = attr(xml, 'table', 'name');
    if (!name) continue;
    kept.xml.set(unescAttr(name), xml);
    keepDxfs(xml);
    const style = attr(xml, 'tableStyleInfo', 'name');
    if (style && !BUILTIN_STYLE.test(style) && !kept.tableStyles.has(unescAttr(style))) {
      const def = origStyles.find((t) => t.attrs.name === unescAttr(style));
      if (def) {
        const styleXml = cleanTableStyle(stylesXml.slice(def.start, def.end));
        kept.tableStyles.set(unescAttr(style), styleXml);
        keepDxfs(styleXml.replace(/(\s)dxfId(\s*=)/g, '$1styleDxfId$2'));
      }
    }
  }
  return kept;
}

/** 表の書式の番号を付け替える。取っておけなかった（元に無い）番号の属性は外す */
const remapTableDxf = (xml: string, map: Map<number, number>) =>
  xml.replace(DXF_ATTR, (_m, a: string, n: string, b: string) => (map.has(Number(n)) ? `${a}${map.get(Number(n))}${b}` : ''));
/** 表スタイルの要素（<tableStyleElement dxfId>）の番号を付け替える。取っておけなかった番号の属性は外す */
const remapStyleDxf = (xml: string, map: Map<number, number>) =>
  xml.replace(/\sdxfId\s*=\s*"(\d+)"/g, (_m, n: string) => (map.has(Number(n)) ? ` dxfId="${map.get(Number(n))}"` : ''));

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
  kept: KeptTables | undefined,
  cellText: (table: string, row: number, col: number) => string | null,
): Promise<Uint8Array> {
  if (!kept?.xml.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const restored: [string, string, string][] = [];
  for (const f of Object.values(zip.files)) {
    if (f.dir || !TABLE_PART.test(f.name)) continue;
    const name = attr(await f.async('string'), 'table', 'name');
    const orig = name ? kept.xml.get(unescAttr(name)) : undefined;
    if (orig) restored.push([f.name, unescAttr(name!), orig]);
  }
  if (!restored.length) return bytes;
  // 表と独自の表スタイルが指す dxf を styles.xml の末尾に足す
  let map = new Map<number, number>();
  if (kept.dxfs.size || kept.tableStyles.size) {
    const r = appendDxfs((await zip.file('xl/styles.xml')?.async('string')) ?? '', kept.dxfs);
    map = r.map;
    zip.file('xl/styles.xml', appendTableStyles(r.xml, [...kept.tableStyles.values()].map((x) => remapStyleDxf(x, map))));
  }
  for (const [path, table, orig] of restored) zip.file(path, syncHeaderNames(remapTableDxf(orig, map), (r, c) => cellText(table, r, c)));
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
