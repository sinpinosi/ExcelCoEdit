/**
 * ピボットテーブルを保存で崩さない。
 * ExcelJS は読み込んだピボットテーブル（xl/pivotTables）とそのキャッシュ（xl/pivotCache）、
 * workbook.xml の <pivotCaches> を捨てるので、読み込んだときの部品を取っておいて書き戻す。
 * ピボットの書式（<format dxfId>）が指す styles.xml の dxf は ExcelJS が作り直すので、書き戻す styles.xml の末尾に足して番号を付け替える。
 * 独自のピボットスタイル（styles.xml の <tableStyle>）も ExcelJS が捨てるので、指す dxf ごと取っておいて <tableStyles> に足す。
 * ツールはピボットを編集・更新しない（範囲のセルは編集させず、範囲に交わる行・列の操作は断る：session・structure.ts）。
 * 書き戻せない形（部品が欠けている・元のデータが他のブックや外部データ・条件付き書式・
 * 定義の読めない独自のスタイル・データモデルやスライサーとのつながり）は unsupported に入れ、ブックを読み取り専用にする
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf, sheetPaths, type XNode } from './drawing';
import { CtEditor, type Captured, type Part, capture, escAttr, freeRelId, isType, place, rawRels, readCt, relTag, relative, relsXml, resolve } from './parts';
import { parseRange } from './cellMerge';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TABLE_KIND = 'pivotTable';
const CACHE_KIND = 'pivotCacheDefinition';

/** 読み取り専用の理由（readonlyParts の pivot と同じ文。箇所付きの文に置き換わる） */
export const PIVOT_MESSAGE = 'ピボットテーブルがあり、書き戻すと壊れるおそれがあります';

/** ピボットテーブルが占めるセルの範囲（ページフィールドを含む） */
export interface PivotRange {
  name: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export interface KeptPivots {
  /** workbook.xml の <pivotCaches> の並びのキャッシュ（cacheDefinition とその records） */
  caches: { cacheId: string; type: string; part: Part }[];
  /** シート名 → ピボットテーブルの部品と、指すキャッシュ（caches の何番目か・rel の Id と種類） */
  sheets: Map<string, { type: string; part: Part; cache: number; cacheRel: { id: string; type: string } }[]>;
  /** 元の styles.xml の dxf（番号 → XML）。ピボットの書式と独自のスタイルが指すものだけ */
  dxfs: Map<number, string>;
  /** 独自のピボットスタイルの名前 → 元の styles.xml の <tableStyle>（接頭辞付きの属性は除く） */
  tableStyles: Map<string, string>;
  /** シート名 → ピボットの範囲 */
  ranges: Map<string, PivotRange[]>;
  /** 書き戻せないピボット（箇所の文）。1つでもあれば書き戻さない */
  unsupported: string[];
}

const q = (s: string) => `「${s}」`;
const child = (n: XNode | undefined, local: string) => n?.children.find((c) => c.local === local);
const attrLocal = (n: XNode, local: string) => Object.entries(n.attrs).find(([k]) => k === local || k.endsWith(`:${local}`))?.[1];
const BUILTIN_STYLE = /^PivotStyle(Light|Medium|Dark)\d+$/;

/** 1つのセル・範囲の番地を範囲にする */
function rect(ref: string) {
  const s = ref.replace(/\$/g, '').trim();
  return parseRange(s.includes(':') ? s : `${s}:${s}`);
}

/** pivotTableDefinition の location から、ピボットが占める範囲（ページフィールドは上に、1行空けて並ぶ） */
export function pivotRange(xml: string): PivotRange | undefined {
  const root = parseXml(xml).children.find((c) => c.local === 'pivotTableDefinition');
  const loc = child(root, 'location');
  const r = loc?.attrs.ref ? rect(loc.attrs.ref) : null;
  if (!root || !loc || !r) return undefined;
  const rowPages = Number(loc.attrs.rowPageCount ?? 0) || 0;
  const colPages = Number(loc.attrs.colPageCount ?? 0) || 0;
  if (rowPages > 0) r.r1 = Math.max(1, r.r1 - rowPages - 1);
  // ページフィールドは「名前・値」の2列で、横に並ぶときは1列空ける
  if (colPages > 0) r.c2 = Math.max(r.c2, r.c1 + colPages * 3 - 2);
  return { name: root.attrs.name ?? '', ...r };
}

/** ピボットの書式が指す dxf の番号 */
const dxfIds = (xml: string) => [...xml.matchAll(/\sdxfId\s*=\s*"(\d+)"/g)].map((m) => Number(m[1]));

/** 元のファイルのピボットの部品を読む。ピボットが無ければ undefined */
export async function readPivots(bytes: Uint8Array): Promise<KeptPivots | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files);
  const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const wbRoot = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  const cacheNodes = child(wbRoot, 'pivotCaches')?.children.filter((c) => c.local === 'pivotCache') ?? [];
  const hasParts = names.some((n) => /^xl\/pivot(?:Tables|Cache)\//i.test(n));
  if (!cacheNodes.length && !hasParts) return undefined;

  const kept: KeptPivots = { caches: [], sheets: new Map(), dxfs: new Map(), tableStyles: new Map(), ranges: new Map(), unsupported: [] };
  const ct = await readCt(zip);
  const wbRels = new Map((await rawRels(zip, 'xl/workbook.xml')).map((r) => [r.id, r]));
  // データモデル・スライサー・タイムラインとのつながり（workbook の extLst）。書き戻せない
  const ext = child(wbRoot, 'extLst');
  const extXml = ext ? wbXml.slice(ext.start, ext.end) : '';
  if (/<(?:[\w.-]+:)?(?:pivotCaches|pivotTableReferences|timelineCachePivotCaches)\b/.test(extXml)) kept.unsupported.push('ブック全体（データモデルやスライサーとのつながり）');

  // キャッシュ（パス → caches の番号）
  const cacheByPath = new Map<string, number>();
  const cacheSources = new Map<number, string | undefined>();
  for (const n of cacheNodes) {
    const id = attrLocal(n, 'id');
    const rel = id ? wbRels.get(id) : undefined;
    if (!rel || rel.external || !isType(rel.type, CACHE_KIND)) continue;
    const path = resolve('xl/workbook.xml', rel.target);
    const part = await capture(zip, path, ct, new Map());
    if (!part) continue;
    const i = kept.caches.push({ cacheId: n.attrs.cacheId ?? '', type: rel.type, part }) - 1;
    cacheByPath.set(path.toLowerCase(), i);
    // 書き戻せる元のデータ：このブックのシートの範囲（ref と sheet）か名前（テーブル・名前の定義）
    const root = parseXml(new TextDecoder().decode(part.data)).children.find((c) => c.local === 'pivotCacheDefinition');
    const src = child(root, 'cacheSource');
    const ws = child(src, 'worksheetSource');
    let bad: string | undefined;
    if (!src || src.attrs.type !== 'worksheet' || !ws) bad = '元のデータが外部データ・複数の範囲';
    else if (attrLocal(ws, 'id')) bad = '元のデータが他のブック';
    else if (!ws.attrs.name && !(ws.attrs.ref && ws.attrs.sheet && rect(ws.attrs.ref))) bad = '元のデータの範囲が読めない';
    cacheSources.set(i, bad);
  }
  const cachesListed = cacheNodes.length === kept.caches.length;

  // 元の styles.xml の dxf
  const stylesXml = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  const stRoot = parseXml(stylesXml).children.find((c) => c.local === 'styleSheet');
  const origDxfs = stRoot && !stRoot.name.includes(':') ? (child(stRoot, 'dxfs')?.children.filter((c) => c.local === 'dxf') ?? []) : undefined;
  const origStyles = stRoot && !stRoot.name.includes(':') ? (child(stRoot, 'tableStyles')?.children.filter((c) => c.local === 'tableStyle') ?? []) : [];

  const reached = new Set<string>();
  for (const [sheet, path] of await sheetPaths(zip)) {
    for (const r of await rawRels(zip, path)) {
      if (r.external || !isType(r.type, TABLE_KIND)) continue;
      const tablePath = resolve(path, r.target);
      reached.add(tablePath.toLowerCase());
      const xml = (await zip.file(tablePath)?.async('string')) ?? '';
      const root = parseXml(xml).children.find((c) => c.local === 'pivotTableDefinition');
      const name = root?.attrs.name ?? '';
      const where = (why: string) => kept.unsupported.push(`シート${q(sheet)}のピボットテーブル${q(name)}（${why}）`);
      const range = xml ? pivotRange(xml) : undefined;
      if (range) kept.ranges.set(sheet, [...(kept.ranges.get(sheet) ?? []), range]);
      const tableRels = await rawRels(zip, tablePath);
      const cr = tableRels.find((x) => !x.external && isType(x.type, CACHE_KIND));
      const cache = cr ? cacheByPath.get(resolve(tablePath, cr.target).toLowerCase()) : undefined;
      if (!root || !range || cr === undefined || cache === undefined || !cachesListed || kept.caches[cache].cacheId !== root.attrs.cacheId) {
        where('部品が欠けている');
        continue;
      }
      const bad = cacheSources.get(cache);
      if (bad) {
        where(bad);
        continue;
      }
      if (child(root, 'conditionalFormats')) {
        where('条件付き書式付き');
        continue;
      }
      // 独自のスタイルは定義（<tableStyle>）ごと書き戻す
      const style = child(root, 'pivotTableStyleInfo')?.attrs.name;
      let styleXml: string | undefined;
      if (style && !BUILTIN_STYLE.test(style)) {
        const def = origStyles.find((t) => t.attrs.name === style);
        if (!def) {
          where('独自のスタイルの定義が読めない');
          continue;
        }
        styleXml = cleanTableStyle(stylesXml.slice(def.start, def.end));
      }
      const ids = [...dxfIds(xml), ...(styleXml ? dxfIds(styleXml) : [])];
      if (ids.length && (!origDxfs || ids.some((i) => !origDxfs[i]))) {
        where('書式が読めない');
        continue;
      }
      for (const i of ids) kept.dxfs.set(i, stylesXml.slice(origDxfs![i].start, origDxfs![i].end));
      if (style && styleXml) kept.tableStyles.set(style, styleXml);
      // キャッシュは workbook から取っておくので、ピボットテーブルの部品からはたどらない
      const seen: Captured = new Map([[resolve(tablePath, cr.target), undefined]]);
      const part = await capture(zip, tablePath, ct, seen);
      if (!part) {
        where('部品が欠けている');
        continue;
      }
      part.rels = part.rels.filter((x) => x.id !== cr.id);
      kept.sheets.set(sheet, [...(kept.sheets.get(sheet) ?? []), { type: r.type, part, cache, cacheRel: { id: cr.id, type: cr.type } }]);
    }
  }
  // どのシートからも指されていないピボットテーブルの部品
  if (names.some((n) => /^xl\/pivotTables\/[^/]+\.xml$/i.test(n) && !reached.has(n.toLowerCase()))) kept.unsupported.push('ブック全体（どのシートにも無いピボットテーブル）');
  // workbook の <pivotCaches> に無いキャッシュ、<pivotCaches> にあるのに読めないキャッシュ
  if (!cachesListed || names.some((n) => /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(n) && !cacheByPath.has(n.toLowerCase())))
    kept.unsupported.push('ブック全体（ピボットのキャッシュの部品が欠けている）');
  return kept;
}

/* ---------- 書き戻し ---------- */

/** workbook.xml で <pivotCaches> より後に来る要素 */
const AFTER_CACHES = ['smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];

/** <tableStyle> から接頭辞付きの属性（xr9:uid など。書き戻す styles.xml では名前空間が宣言されない）を除く */
export function cleanTableStyle(xml: string): string {
  // 引用符の中の > や「x:y=」に当たらないよう、タグも属性も値ごと読み進める
  return xml.replace(/<(?:[^>"']|"[^"]*"|'[^']*')+>/g, (tag) =>
    tag.replace(/\s([\w.:-]+)\s*=\s*("[^"]*"|'[^']*')/g, (m, name: string) => (name.includes(':') && !name.startsWith('xmlns:') ? '' : m)),
  );
}

/** dxfId の番号を付け替える */
const remapDxf = (xml: string, map: Map<number, number>) =>
  map.size ? xml.replace(/(\sdxfId\s*=\s*")(\d+)(")/g, (m, a: string, n: string, b: string) => (map.has(Number(n)) ? `${a}${map.get(Number(n))}${b}` : m)) : xml;

/** styles.xml の <tableStyles> に独自のスタイルを足す（同じ名前があれば足さない） */
export function appendTableStyles(stylesXml: string, styles: string[]): string {
  if (!styles.length) return stylesXml;
  const root = parseXml(stylesXml).children.find((c) => c.local === 'styleSheet');
  if (!root) throw new Error('styles.xml が読めません');
  const node = child(root, 'tableStyles');
  const have = node?.children.filter((c) => c.local === 'tableStyle') ?? [];
  const names = new Set(have.map((t) => t.attrs.name));
  const add = styles.filter((x) => !names.has(parseXml(x).children[0]?.attrs.name ?? ''));
  if (!add.length) return stylesXml;
  const total = have.length + add.length;
  if (node) {
    const raw = stylesXml.slice(node.start, node.end);
    const open = /^<[^>]*?(\/?)>/.exec(raw)!;
    const head = open[0].replace(/\/>$/, '>').replace(/\scount\s*=\s*"[^"]*"/, '').replace(/^<([^\s/>]+)/, `<$1 count="${total}"`);
    const inner = open[1] ? '' : raw.slice(open[0].length, raw.lastIndexOf('</'));
    return stylesXml.slice(0, node.start) + `${head}${inner}${add.join('')}</${node.name}>` + stylesXml.slice(node.end);
  }
  // スキーマの並び：dxfs → tableStyles → colors → extLst
  const after = child(root, 'colors') ?? child(root, 'extLst');
  const at = after ? after.start : stylesXml.lastIndexOf('</');
  return stylesXml.slice(0, at) + `<tableStyles count="${total}">${add.join('')}</tableStyles>` + stylesXml.slice(at);
}

/** styles.xml の <dxfs> の末尾に足し、元の番号 → 新しい番号を返す */
export function appendDxfs(stylesXml: string, dxfs: Map<number, string>): { xml: string; map: Map<number, number> } {
  const map = new Map<number, number>();
  if (!dxfs.size) return { xml: stylesXml, map };
  const root = parseXml(stylesXml).children.find((c) => c.local === 'styleSheet');
  if (!root) throw new Error('styles.xml が読めません');
  const node = child(root, 'dxfs');
  const have = node?.children.filter((c) => c.local === 'dxf').length ?? 0;
  const items = [...dxfs].sort((a, b) => a[0] - b[0]);
  items.forEach(([old], i) => map.set(old, have + i));
  const body = items.map(([, x]) => x).join('');
  const total = have + items.length;
  if (node) {
    const raw = stylesXml.slice(node.start, node.end);
    const open = /^<[^>]*?(\/?)>/.exec(raw)!;
    const head = open[0].replace(/\/>$/, '>').replace(/\scount\s*=\s*"[^"]*"/, '').replace(/^<([^\s/>]+)/, `<$1 count="${total}"`);
    const inner = open[1] ? '' : raw.slice(open[0].length, raw.lastIndexOf('</'));
    return { xml: stylesXml.slice(0, node.start) + `${head}${inner}${body}</${node.name}>` + stylesXml.slice(node.end), map };
  }
  // スキーマの並び：cellStyles → dxfs → tableStyles
  const after = child(root, 'tableStyles') ?? child(root, 'colors') ?? child(root, 'extLst');
  const at = after ? after.start : stylesXml.lastIndexOf('</');
  return { xml: stylesXml.slice(0, at) + `<dxfs count="${total}">${body}</dxfs>` + stylesXml.slice(at), map };
}

/** ExcelJS が書いたファイルに、取っておいたピボットの部品を書き戻す。kept が無ければそのまま返す */
export async function restorePivots(bytes: Uint8Array, kept: KeptPivots | undefined): Promise<Uint8Array> {
  if (!kept?.caches.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  let wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  if (!wbXml.includes('</sheets>')) throw new Error('workbook.xml が読めません');

  // ピボットの書式・独自のスタイルの dxf と、独自のスタイルの定義
  let dxfMap = new Map<number, number>();
  if (kept.dxfs.size || kept.tableStyles.size) {
    const r = appendDxfs((await zip.file('xl/styles.xml')?.async('string')) ?? '', kept.dxfs);
    dxfMap = r.map;
    zip.file('xl/styles.xml', appendTableStyles(r.xml, [...kept.tableStyles.values()].map((x) => remapDxf(x, dxfMap))));
  }

  // キャッシュ（workbook の rels と <pivotCaches>）
  const wbRels = (await rawRels(zip, 'xl/workbook.xml')).filter((r) => r.external || !isType(r.type, CACHE_KIND));
  const used = new Set(wbRels.map((r) => r.id));
  const items = wbRels.map((r) => relTag(r.id, r.type, r.target, r.external));
  const cachePaths: string[] = [];
  const tags: string[] = [];
  for (const c of kept.caches) {
    const path = place(zip, c.part, ct);
    cachePaths.push(path);
    const id = freeRelId(used);
    items.push(relTag(id, c.type, relative('xl/workbook.xml', path)));
    tags.push(`<pivotCache cacheId="${escAttr(c.cacheId)}" r:id="${escAttr(id)}"/>`);
  }
  zip.file(relsPathOf('xl/workbook.xml'), relsXml(items));

  // ピボットテーブル（シートの rels。シートの XML には書かない）
  const paths = await sheetPaths(zip);
  for (const [name, list] of kept.sheets) {
    const sheetPath = paths.get(name);
    if (!sheetPath || !zip.file(sheetPath)) continue;
    const rels = (await rawRels(zip, sheetPath)).filter((r) => r.external || !isType(r.type, TABLE_KIND));
    const sUsed = new Set(rels.map((r) => r.id));
    const sItems = rels.map((r) => relTag(r.id, r.type, r.target, r.external));
    for (const k of list) {
      let data = k.part.data;
      if (dxfMap.size) data = new TextEncoder().encode(remapDxf(new TextDecoder().decode(data), dxfMap));
      const path = place(zip, { ...k.part, data, rels: [] }, ct);
      const pItems = k.part.rels.map((r) => (r.part ? relTag(r.id, r.type, relative(path, place(zip, r.part, ct))) : relTag(r.id, r.type, r.external ?? '', true)));
      pItems.push(relTag(k.cacheRel.id, k.cacheRel.type, relative(path, cachePaths[k.cache])));
      zip.file(relsPathOf(path), relsXml(pItems));
      sItems.push(relTag(freeRelId(sUsed), k.type, relative(sheetPath, path)));
    }
    zip.file(relsPathOf(sheetPath), relsXml(sItems));
  }

  // workbook.xml の <pivotCaches>（r の名前空間の接頭辞が無ければ足す）
  wbXml = wbXml.replace(/<(?:[\w.-]+:)?pivotCaches\b[^>]*\/>|<((?:[\w.-]+:)?pivotCaches)\b[^>]*>[\s\S]*?<\/\1>/g, '');
  const root = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  if (!root) throw new Error('workbook.xml が読めません');
  let prefix = Object.entries(root.attrs).find(([k, v]) => k.startsWith('xmlns:') && v === NS_R)?.[0].slice(6);
  let shift = 0;
  if (!prefix) {
    prefix = 'r';
    const at = root.start + root.name.length + 1;
    const ins = ` xmlns:r="${NS_R}"`;
    wbXml = wbXml.slice(0, at) + ins + wbXml.slice(at);
    shift = ins.length;
  }
  const el = root.name.includes(':') ? `${root.name.split(':')[0]}:` : '';
  const tag = `<${el}pivotCaches>${tags.map((t) => t.replace('<pivotCache ', `<${el}pivotCache `).replace(' r:id=', ` ${prefix}:id=`)).join('')}</${el}pivotCaches>`;
  const next = root.children.find((c) => AFTER_CACHES.includes(c.local));
  const at = next ? next.start + shift : wbXml.lastIndexOf('</');
  wbXml = wbXml.slice(0, at) + tag + wbXml.slice(at);
  zip.file('xl/workbook.xml', wbXml);
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

/** ピボットテーブルの中を編集しようとしたときの断りの文 */
export const pivotEditMessage = (name: string) => `ピボットテーブル「${name}」の中は編集できません（Excel で行ってください）`;

/** 範囲の中のピボット（無ければ undefined） */
export function pivotAt(ranges: PivotRange[] | undefined, row: number, col: number): PivotRange | undefined {
  return ranges?.find((p) => row >= p.r1 && row <= p.r2 && col >= p.c1 && col <= p.c2);
}

/** 範囲に重なるピボット（無ければ undefined） */
export function pivotOverlap(ranges: PivotRange[] | undefined, r: { r1: number; c1: number; r2: number; c2: number }): PivotRange | undefined {
  return ranges?.find((p) => r.r1 <= p.r2 && r.r2 >= p.r1 && r.c1 <= p.c2 && r.c2 >= p.c1);
}
