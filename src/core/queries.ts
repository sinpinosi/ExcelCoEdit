/**
 * 外部データの取り込み（クエリ・接続）を保存で崩さない。
 * ExcelJS は次のものを捨てるので、読み込んだときの部品を取っておいて書き戻す。
 * - xl/connections.xml（ブックの rels から指される）
 * - queryTable（テーブルの rels か、テーブルなしの外部データの範囲ならシートの rels から指される）
 * - Power Query の式（customXml の DataMashup。ブックの rels から指される）。ほかの customXml も一緒に戻す
 * - 取り込みの範囲の名前（queryTable の name と同じ名前・ExternalData_N）。ExcelJS は localSheetId と hidden を落とし、
 *   同じ名前がシートごとにあると1つしか残さないので、元の名前の要素を戻す
 * どれも XML の中から rId で指されない（rels にあるだけの）関係なので、部品を置いて rels に足せばよい。
 * 範囲は読み込んでから書き戻すまで変わらない（列・行の操作は書き戻した後のファイルに当てて読み直し、
 * 取り込みの範囲に交わる列の操作は断る。シートの追加・削除・名前の変更は無い）。
 * 書き戻せない形（データモデル・部品の欠け・接続に無い connectionId）は unsupported に入れ、ブックを読み取り専用にする
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf, sheetPaths, type XNode } from './drawing';
import { type Captured, type Part, CtEditor, capture, escAttr, freeRelId, isType, place, rawRels, readCt, relTag, relative, relsXml, resolve } from './parts';
import { AFTER_NAMES } from './slicers';

/** 読み取り専用の理由（readonlyParts の query と同じ文。箇所付きの文に置き換わる） */
export const QUERY_MESSAGE = '外部データの取り込み（クエリ・接続）があり、書き戻すと消えるおそれがあります';

const TABLE_PART = /^xl\/tables\/[^/]+\.xml$/i;

interface KeptRel {
  type: string;
  part: Part;
}

/** 取り込みの範囲の名前（元の definedName） */
interface KeptName {
  /** 属性（localSheetId を除く。値はエスケープ前） */
  attrs: [string, string][];
  /** 中身（元の XML のまま。エスケープ済み） */
  body: string;
  /** localSheetId が指していたシートの名前（ブック全体の名前なら無し） */
  sheet?: string;
}

export interface KeptQueries {
  /** ブックの rels から指される部品（connections.xml・customXml） */
  book: KeptRel[];
  /** テーブル名 → そのテーブルの queryTable */
  tables: Map<string, KeptRel[]>;
  /** シート名 → テーブルなしの queryTable */
  sheets: Map<string, KeptRel[]>;
  /** 取り込みの範囲の名前 */
  names: KeptName[];
  /** 書き戻せないもの（箇所の文）。1つでもあれば読み取り専用にする */
  unsupported: string[];
}

const q = (s: string) => `「${s}」`;
const rootOf = (data: Uint8Array, local: string): XNode | undefined =>
  parseXml(new TextDecoder().decode(data)).children.find((c) => c.local === local);

/** 元のファイルのクエリ・接続。何も無ければ undefined */
export async function readQueries(bytes: Uint8Array): Promise<KeptQueries | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const files = Object.keys(zip.files);
  const kept: KeptQueries = { book: [], tables: new Map(), sheets: new Map(), names: [], unsupported: [] };
  if (files.some((n) => /^xl\/model\//i.test(n))) kept.unsupported.push('データモデル（Power Pivot）');
  const ct = await readCt(zip);
  const seen: Captured = new Map();

  // ブック：接続と customXml
  const connIds = new Set<string>();
  let hasConn = false;
  // customXml は Power Query 以外（文書の情報など）でも使うので、接続かクエリがあるときだけ書き戻す
  const custom: KeptQueries['book'] = [];
  for (const r of await rawRels(zip, 'xl/workbook.xml')) {
    if (r.external) continue;
    const conn = isType(r.type, 'connections');
    if (!conn && !isType(r.type, 'customXml')) continue;
    const part = await capture(zip, resolve('xl/workbook.xml', r.target), ct, seen);
    if (conn) {
      hasConn = true;
      if (!part) {
        kept.unsupported.push('接続（部品が欠けている）');
        continue;
      }
      for (const c of rootOf(part.data, 'connections')?.children ?? []) if (c.local === 'connection' && c.attrs.id) connIds.add(c.attrs.id);
    }
    if (part) (conn ? kept.book : custom).push({ type: r.type, part });
  }
  const badConn = (id: string | undefined) => id !== undefined && !connIds.has(id);

  // シート：テーブルなしの queryTable と、テーブルの queryTable
  const queryNames = new Set<string>();
  let hasQuery = false;
  for (const [sheet, path] of await sheetPaths(zip)) {
    for (const r of await rawRels(zip, path)) {
      if (r.external) continue;
      if (isType(r.type, 'queryTable')) {
        hasQuery = true;
        const part = await capture(zip, resolve(path, r.target), ct, seen);
        const qt = part && rootOf(part.data, 'queryTable');
        if (!part || !qt) {
          kept.unsupported.push(`シート${q(sheet)}の外部データの範囲（部品が欠けている）`);
          continue;
        }
        if (badConn(qt.attrs.connectionId)) kept.unsupported.push(`シート${q(sheet)}の外部データの範囲${q(qt.attrs.name ?? '')}（接続が無い）`);
        if (qt.attrs.name) queryNames.add(qt.attrs.name.toLowerCase());
        kept.sheets.set(sheet, [...(kept.sheets.get(sheet) ?? []), { type: r.type, part }]);
      } else if (isType(r.type, 'table')) {
        const tpath = resolve(path, r.target);
        const tx = await zip.file(tpath)?.async('uint8array');
        const t = tx && rootOf(tx, 'table');
        if (!t) continue;
        const name = t.attrs.name ?? '';
        if (badConn(t.attrs.connectionId)) kept.unsupported.push(`シート${q(sheet)}のテーブル${q(t.attrs.displayName ?? name)}（接続が無い）`);
        for (const tr of await rawRels(zip, tpath)) {
          if (tr.external || !isType(tr.type, 'queryTable')) continue;
          hasQuery = true;
          const part = await capture(zip, resolve(tpath, tr.target), ct, seen);
          const qt = part && rootOf(part.data, 'queryTable');
          if (!part || !qt) {
            kept.unsupported.push(`シート${q(sheet)}のテーブル${q(t.attrs.displayName ?? name)}（クエリの部品が欠けている）`);
            continue;
          }
          if (badConn(qt.attrs.connectionId)) kept.unsupported.push(`シート${q(sheet)}のテーブル${q(t.attrs.displayName ?? name)}（接続が無い）`);
          if (qt.attrs.name) queryNames.add(qt.attrs.name.toLowerCase());
          kept.tables.set(name, [...(kept.tables.get(name) ?? []), { type: tr.type, part }]);
        }
      }
    }
  }
  if (hasConn || hasQuery) kept.book.push(...custom);
  // どこからも指されていない queryTable の部品（Excel は書かない形）
  if (!hasQuery && files.some((n) => /^xl\/queryTables\/[^/]+\.xml$/i.test(n))) kept.unsupported.push('ブック全体（どこからも指されていない外部データの範囲）');
  if (!hasConn && files.some((n) => /^xl\/connections\.xml$/i.test(n))) kept.unsupported.push('ブック全体（どこからも指されていない接続）');

  // 取り込みの範囲の名前
  const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const wbRoot = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  const order = (wbRoot?.children.find((c) => c.local === 'sheets')?.children ?? []).filter((c) => c.local === 'sheet').map((c) => c.attrs.name ?? '');
  const isQueryName = (n: string) => /^externaldata_\d+$/i.test(n) || queryNames.has(n.toLowerCase());
  for (const n of wbRoot?.children.find((c) => c.local === 'definedNames')?.children ?? []) {
    if (n.local !== 'definedName' || !isQueryName(n.attrs.name ?? '')) continue;
    const raw = wbXml.slice(n.start, n.end);
    const open = raw.indexOf('>');
    const body = raw.endsWith('/>') && open === raw.length - 1 ? '' : raw.slice(open + 1, raw.lastIndexOf('</'));
    const local = n.attrs.localSheetId;
    const sheet = local !== undefined ? order[Number(local)] : undefined;
    if (local !== undefined && sheet === undefined) continue; // 指すシートが無い名前は Excel でも無効
    kept.names.push({ attrs: Object.entries(n.attrs).filter(([k]) => k !== 'localSheetId'), body, sheet });
  }

  if (!kept.book.length && !kept.tables.size && !kept.sheets.size && !kept.unsupported.length) return undefined;
  return kept;
}

/* ---------- 書き戻し ---------- */

/** 部品を置いて、owner の rels に足す */
async function addRels(zip: JSZip, ct: CtEditor, owner: string, list: KeptRel[]) {
  const rels = await rawRels(zip, owner);
  const used = new Set(rels.map((r) => r.id));
  const items = rels.map((r) => relTag(r.id, r.type, r.target, r.external));
  for (const r of list) {
    const path = place(zip, r.part, ct);
    items.push(relTag(freeRelId(used), r.type, relative(owner, path)));
  }
  zip.file(relsPathOf(owner), relsXml(items));
}

/** workbook.xml の取り込みの範囲の名前を元のものに差し替える（localSheetId は今のシートの並びで付け直す） */
export function restoreNames(xml: string, names: KeptName[]): string {
  if (!names.length) return xml;
  const root = parseXml(xml).children.find((c) => c.local === 'workbook');
  if (!root) throw new Error('workbook.xml が読めません');
  const order = (root.children.find((c) => c.local === 'sheets')?.children ?? []).filter((c) => c.local === 'sheet').map((c) => c.attrs.name ?? '');
  const el = root.name.includes(':') ? `${root.name.split(':')[0]}:` : '';
  const lower = new Set(names.map((n) => (n.attrs.find(([k]) => k === 'name')?.[1] ?? '').toLowerCase()));
  const add = names
    .map((n) => {
      const idx = n.sheet !== undefined ? order.indexOf(n.sheet) : -1;
      if (n.sheet !== undefined && idx < 0) return '';
      const attrs = n.attrs.map(([k, v]) => ` ${k}="${escAttr(v)}"`);
      // localSheetId は name の後に置く（Excel が書く並び）
      if (idx >= 0) attrs.splice(Math.max(0, n.attrs.findIndex(([k]) => k === 'name')) + 1, 0, ` localSheetId="${idx}"`);
      return `<${el}definedName${attrs.join('')}>${n.body}</${el}definedName>`;
    })
    .join('');
  const node = root.children.find((c) => c.local === 'definedNames');
  if (node) {
    // ExcelJS が書いた同じ名前（シートの区別を落としたもの）を外し、元の名前を足す
    let raw = xml.slice(node.start, node.end);
    for (const d of [...node.children].reverse()) {
      if (d.local !== 'definedName' || !lower.has((d.attrs.name ?? '').toLowerCase())) continue;
      raw = raw.slice(0, d.start - node.start) + raw.slice(d.end - node.start);
    }
    if (!raw.includes('</')) raw = raw.replace(/\s*\/>$/, '>') + `</${node.name}>`;
    const at = raw.lastIndexOf('</');
    return xml.slice(0, node.start) + raw.slice(0, at) + add + raw.slice(at) + xml.slice(node.end);
  }
  if (!add) return xml;
  const next = root.children.find((c) => AFTER_NAMES.includes(c.local));
  const at = next ? next.start : root.start + xml.slice(root.start, root.end).lastIndexOf('</');
  return xml.slice(0, at) + `<${el}definedNames>${add}</${el}definedNames>` + xml.slice(at);
}

/** ExcelJS が書いたファイル（ほかの部品を書き戻した後）に、取っておいたクエリ・接続を書き戻す。kept が無ければそのまま返す */
export async function restoreQueries(bytes: Uint8Array, kept: KeptQueries | undefined): Promise<Uint8Array> {
  if (!kept || (!kept.book.length && !kept.tables.size && !kept.sheets.size && !kept.names.length)) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');

  if (kept.book.length) await addRels(zip, ct, 'xl/workbook.xml', kept.book);
  // テーブル：名前で書き戻した先の部品を探す（restoreTables が元の XML に差し替え済み）
  if (kept.tables.size) {
    const byName = new Map<string, string>();
    for (const f of Object.values(zip.files)) {
      if (f.dir || !TABLE_PART.test(f.name)) continue;
      const name = parseXml(await f.async('string')).children.find((c) => c.local === 'table')?.attrs.name;
      if (name) byName.set(name, f.name);
    }
    for (const [name, list] of kept.tables) {
      const path = byName.get(name);
      if (!path) throw new Error(`テーブル${q(name)}が見つかりません`);
      await addRels(zip, ct, path, list);
    }
  }
  if (kept.sheets.size) {
    const paths = await sheetPaths(zip);
    for (const [sheet, list] of kept.sheets) {
      const path = paths.get(sheet);
      if (!path) throw new Error(`シート${q(sheet)}が見つかりません`);
      await addRels(zip, ct, path, list);
    }
  }
  if (kept.names.length) {
    const wb = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
    zip.file('xl/workbook.xml', restoreNames(wb, kept.names));
  }
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
