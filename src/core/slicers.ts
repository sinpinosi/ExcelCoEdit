/**
 * スライサー・タイムラインを保存で崩さない。
 * ExcelJS は次のものを捨てるので、読み込んだときの部品と XML を取っておいて書き戻す。
 * - 部品：xl/slicers・slicerCaches・timelines・timelineCaches
 * - workbook.xml の extLst（x14:slicerCaches・x15:slicerCaches・x15:timelineCacheRefs）と、キャッシュの名前（値が #N/A の definedName）
 * - シートの extLst（x14:slicerList・x15 の slicerList（テーブル用）・x15:timelineRefs）
 * 図形のアンカー（sle:slicer など）は drawing.ts が元の XML のまま残す。
 * スライサーが指すピボットテーブル（シートの sheetId と名前）とテーブル（id と列の id）は、ツールでは変わらない
 * （シートの追加・削除・名前の変更は無く、ピボットとテーブルに交わる列の操作は断る）。
 * 書き戻せない形（部品が欠けている・データモデル（OLAP）・指すピボットやテーブルが無い・ピボットを書き戻せない・独自のスタイル）は
 * unsupported に入れ、ブックを読み取り専用にする
 */
import JSZip from 'jszip';
import { parseXml, sheetPaths, relsPathOf, type XNode } from './drawing';
import { type Part, CtEditor, capture, escAttr, freeRelId, isType, place, rawRels, readCt, relTag, relative, relsXml, resolve } from './parts';
import type { KeptPivots } from './pivots';

/** 読み取り専用の理由（readonlyParts の slicer と同じ文。箇所付きの文に置き換わる） */
export const SLICER_MESSAGE = 'スライサーがあり、書き戻すと消えます';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REF_NS = [NS_R, 'http://purl.oclc.org/ooxml/officeDocument/relationships'];
/** workbook.xml の extLst のうち、スライサー・タイムラインのキャッシュを並べる ext */
const BOOK_URIS = ['{BBE1A952-AA13-448e-AADC-164F8A28A991}', '{46BE6895-7355-4a93-B00E-2C351335B9C9}', '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}'];
/** シートの extLst のうち、スライサー・タイムラインを並べる ext */
const SHEET_URIS = ['{A8765BA9-456A-4dab-B4F3-ACF838C121DE}', '{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}', '{7E03D99C-DC04-49d9-9315-930204A7B6E9}'];
const BOOK_KINDS = ['slicerCache', 'timelineCache'];
const SHEET_KINDS = ['slicer', 'timeline'];
const BUILTIN_STYLE = /^(?:SlicerStyle(?:Light|Dark|Other)\d+|TimeSlicerStyle(?:Light|Dark)\d+)$/;

/** extLst の ext 1つ。中の関係を指す属性（r:id）の先の部品ごと */
interface KeptExt {
  xml: string;
  /** 元の rId → 部品 */
  refs: Map<string, { type: string; part: Part }>;
}

export interface KeptSlicers {
  /** workbook.xml の extLst の ext（元の並び） */
  book: KeptExt[];
  /** キャッシュの名前（definedName） */
  names: { name: string; value: string }[];
  /** シート名 → extLst の ext（元の並び） */
  sheets: Map<string, KeptExt[]>;
  /** 書き戻せないスライサー・タイムライン（箇所の文）。1つでもあれば書き戻さない */
  unsupported: string[];
  /** 元のテーブルの列名（テーブルの id → 列の id → 列名）。見出しを書き換えたら、テーブル用スライサーの sourceName を合わせる */
  tableCols: Map<string, Map<string, string>>;
}

const q = (s: string) => `「${s}」`;
const child = (n: XNode | undefined, local: string) => n?.children.find((c) => c.local === local);
const kids = (n: XNode | undefined, local: string) => n?.children.filter((c) => c.local === local) ?? [];
const kindOf = (type: string, kinds: string[]) => kinds.find((k) => isType(type, k));

/** 要素の中で関係の名前空間に結んだ接頭辞（外側の宣言 outer と、要素の中の宣言） */
function refPrefixes(raw: string, outer: Record<string, string>): Set<string> {
  const out = new Set<string>();
  for (const [k, v] of Object.entries(outer)) if (k.startsWith('xmlns:') && REF_NS.includes(v)) out.add(k.slice(6));
  for (const m of raw.matchAll(/\sxmlns:([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if (REF_NS.includes(m[2] ?? m[3])) out.add(m[1]);
  return out;
}

/** 関係を指す属性（接頭辞:id）を1つずつ置き換える */
function mapRefs(raw: string, prefixes: Set<string>, f: (id: string) => string): string {
  return raw.replace(/(\s([\w.-]+):id\s*=\s*)(?:"([^"]*)"|'([^']*)')/g, (m, head: string, p: string, a?: string, b?: string) =>
    prefixes.has(p) ? `${head}"${escAttr(f(a ?? b ?? ''))}"` : m,
  );
}

/**
 * ext の開きタグの名前を接頭辞なしにし、関係の名前空間を r で宣言する（書き戻す先の宣言に頼らない）。
 * 中で使う接頭辞（x14・x15 など）を外側の要素だけで宣言していれば、ext の開きタグに書き写す
 * （ExcelJS が書くルートには無い）。外側にも無い接頭辞があれば undefined
 */
function normalizeExt(raw: string, prefixes: Set<string>, outer: Record<string, string>): string | undefined {
  const name = /^<([^\s/>]+)/.exec(raw)![1];
  let x = raw;
  if (name !== 'ext') {
    x = x.replace(/^<[^\s/>]+/, '<ext');
    x = x.replace(new RegExp(`</${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*>$`), '</ext>');
  }
  // 接頭辞を r にそろえる（ext の中で別の意味の r を宣言していれば、そのまま残す）
  const other = [...prefixes].filter((p) => p !== 'r');
  if (other.length && !/\sxmlns:r\s*=/.test(x)) {
    const re = new RegExp(`(\\s)(?:${other.map((p) => p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')}):id(\\s*=)`, 'g');
    x = x.replace(re, '$1r:id$2');
  }
  if (!/^<ext\b[^>]*\sxmlns:r\s*=/.test(x)) x = x.replace(/^<ext\b/, `<ext xmlns:r="${NS_R}"`);
  // 使っているのに ext の中で宣言していない接頭辞を、外側の宣言から書き写す
  const declared = new Set([...x.matchAll(/\sxmlns:([\w.-]+)\s*=/g)].map((m) => m[1]));
  const used = new Set<string>();
  for (const tag of x.matchAll(/<\/?([\w.-]+:)?[\w.-]+((?:\s+[^\s=>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*\/?>/g)) {
    if (tag[1]) used.add(tag[1].slice(0, -1));
    for (const a of (tag[2] ?? '').matchAll(/\s([\w.-]+):[\w.-]+\s*=/g)) used.add(a[1]);
  }
  const add: string[] = [];
  for (const p of used) {
    if (p === 'xml' || p === 'xmlns' || declared.has(p)) continue;
    const v = outer[`xmlns:${p}`];
    if (v === undefined) return undefined;
    add.push(` xmlns:${p}="${escAttr(v)}"`);
  }
  return add.length ? x.replace(/^<ext\b/, `<ext${add.join('')}`) : x;
}

/** ルート要素の名前空間の宣言 */
const nsOf = (root: XNode) => Object.fromEntries(Object.entries(root.attrs).filter(([k]) => k.startsWith('xmlns:')));

/** extLst の中の、uris のどれかの ext */
const extsOf = (root: XNode | undefined, uris: string[]) => kids(child(root, 'extLst'), 'ext').filter((e) => uris.some((u) => u.toLowerCase() === (e.attrs.uri ?? '').toLowerCase()));

/** 元のファイルのスライサー・タイムラインを読む。無ければ undefined。pivots は読み込んだピボット（スライサーが指す先の確かめに使う） */
export async function readSlicers(bytes: Uint8Array, pivots: KeptPivots | undefined): Promise<KeptSlicers | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files);
  const PARTS = /^xl\/(?:slicers|slicerCaches|timelines|timelineCaches)\/[^/]+\.xml$/i;
  const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const wbRoot = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  const bookExts = extsOf(wbRoot, BOOK_URIS);
  if (!names.some((n) => PARTS.test(n)) && !bookExts.length) return undefined;

  const kept: KeptSlicers = { book: [], names: [], sheets: new Map(), unsupported: [], tableCols: new Map() };
  const bad = (w: string) => {
    if (!kept.unsupported.includes(w)) kept.unsupported.push(w);
  };
  if (!wbRoot) {
    bad('ブック全体（workbook.xml が読めない）');
    return kept;
  }
  const ct = await readCt(zip);
  const reached = new Set<string>();
  const wbRels = new Map((await rawRels(zip, 'xl/workbook.xml')).map((r) => [r.id, r]));
  const sheetIdName = new Map<string, string>();
  for (const s of kids(child(wbRoot, 'sheets'), 'sheet')) if (s.attrs.sheetId && s.attrs.name) sheetIdName.set(s.attrs.sheetId, s.attrs.name);
  const tableIds = kept.tableCols;
  for (const n of names.filter((x) => /^xl\/tables\/[^/]+\.xml$/i.test(x))) {
    const t = parseXml((await zip.file(n)?.async('string')) ?? '').children.find((c) => c.local === 'table');
    if (t?.attrs.id) tableIds.set(t.attrs.id, new Map(kids(child(t, 'tableColumns'), 'tableColumn').map((c) => [c.attrs.id ?? '', c.attrs.name ?? ''])));
  }
  const pivotOk = !pivots?.unsupported.length;

  /** キャッシュ1つの確かめ。名前を返す */
  const checkCache = (xml: string, kind: string): string | undefined => {
    const root = parseXml(xml).children.find((c) => c.local === (kind === 'slicerCache' ? 'slicerCacheDefinition' : 'timelineCacheDefinition'));
    const name = root?.attrs.name;
    const label = kind === 'slicerCache' ? 'スライサー' : 'タイムライン';
    if (!root || !name) {
      bad(`ブック全体（${label}の部品が読めない）`);
      return undefined;
    }
    const where = (why: string) => bad(`${label}${q(name)}（${why}）`);
    const pts = kids(child(root, 'pivotTables'), 'pivotTable');
    const tableCache = [...xml.matchAll(/<(?:[\w.-]+:)?tableSlicerCache\b[^>]*>/g)].map((m) => parseXml(m[0]).children[0]);
    if (child(child(root, 'data'), 'olap')) where('データモデルのデータ');
    else if (pts.length) {
      if (!pivotOk) where('つながるピボットテーブルを書き戻せない');
      for (const p of pts) {
        const sheet = sheetIdName.get(p.attrs.tabId ?? '');
        if (!sheet || !pivots?.ranges.get(sheet)?.some((r) => r.name === p.attrs.name)) where('つながるピボットテーブルが無い');
      }
    } else if (tableCache.length) {
      for (const t of tableCache) if (!tableIds.get(t?.attrs.tableId ?? '')?.has(t?.attrs.column ?? '')) where('つながるテーブルの列が無い');
    } else where('つながるピボットテーブル・テーブルが無い');
    return name;
  };

  // ブックの extLst（キャッシュ）
  const cacheNames = new Set<string>();
  const wbNs = nsOf(wbRoot);
  for (const e of bookExts) {
    const raw = wbXml.slice(e.start, e.end);
    const prefixes = refPrefixes(raw, wbNs);
    const refs: KeptExt['refs'] = new Map();
    let ok = true;
    mapRefs(raw, prefixes, (id) => {
      const r = wbRels.get(id);
      const kind = r && !r.external ? kindOf(r.type, BOOK_KINDS) : undefined;
      if (!r || !kind) ok = false;
      else refs.set(id, { type: r.type, part: undefined as unknown as Part });
      return id;
    });
    for (const [id, ref] of refs) {
      const r = wbRels.get(id)!;
      const path = resolve('xl/workbook.xml', r.target);
      const part = await capture(zip, path, ct, new Set());
      if (!part) {
        ok = false;
        refs.delete(id);
        continue;
      }
      reached.add(path.toLowerCase());
      ref.part = part;
      const name = checkCache(new TextDecoder().decode(part.data), kindOf(r.type, BOOK_KINDS)!);
      if (name) cacheNames.add(name);
    }
    if (!ok) bad('ブック全体（スライサーの部品が欠けている）');
    const xml = normalizeExt(raw, prefixes, wbNs);
    if (xml === undefined) bad('ブック全体（スライサーの XML の名前空間が読めない）');
    else kept.book.push({ xml, refs });
  }

  // キャッシュの名前（ExcelJS は値が #N/A の名前を捨てる）
  for (const n of kids(child(wbRoot, 'definedNames'), 'definedName')) {
    if (n.attrs.name && cacheNames.has(n.attrs.name) && n.attrs.localSheetId === undefined) kept.names.push({ name: n.attrs.name, value: n.text });
  }

  // シートの extLst（スライサー・タイムライン）
  for (const [sheet, path] of await sheetPaths(zip)) {
    const xml = (await zip.file(path)?.async('string')) ?? '';
    const root = parseXml(xml).children.find((c) => c.local === 'worksheet');
    const exts = extsOf(root, SHEET_URIS);
    if (!root || !exts.length) continue;
    const rels = new Map((await rawRels(zip, path)).map((r) => [r.id, r]));
    const ns = nsOf(root);
    const list: KeptExt[] = [];
    for (const e of exts) {
      const raw = xml.slice(e.start, e.end);
      const prefixes = refPrefixes(raw, ns);
      const refs: KeptExt['refs'] = new Map();
      const ids: string[] = [];
      mapRefs(raw, prefixes, (id) => (ids.push(id), id));
      for (const id of ids) {
        const r = rels.get(id);
        const kind = r && !r.external ? kindOf(r.type, SHEET_KINDS) : undefined;
        const p = r && kind ? resolve(path, r.target) : undefined;
        const part = p ? await capture(zip, p, ct, new Set()) : undefined;
        if (!r || !part || !p) {
          bad(`シート${q(sheet)}（スライサーの部品が欠けている）`);
          continue;
        }
        reached.add(p.toLowerCase());
        refs.set(id, { type: r.type, part });
        const label = kind === 'slicer' ? 'スライサー' : 'タイムライン';
        const body = parseXml(new TextDecoder().decode(part.data)).children[0];
        for (const s of kids(body, kind!)) {
          const where = (why: string) => bad(`シート${q(sheet)}の${label}${q(s.attrs.name ?? '')}（${why}）`);
          if (!s.attrs.cache || !cacheNames.has(s.attrs.cache)) where('部品が欠けている');
          if (s.attrs.style && !BUILTIN_STYLE.test(s.attrs.style)) where('独自のスタイル');
        }
      }
      const extXml = normalizeExt(raw, prefixes, ns);
      if (extXml === undefined) bad(`シート${q(sheet)}（スライサーの XML の名前空間が読めない）`);
      else list.push({ xml: extXml, refs });
    }
    kept.sheets.set(sheet, list);
  }

  // 独自のスライサー・タイムラインのスタイル（styles.xml の extLst）
  const stylesXml = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  const stRoot = parseXml(stylesXml).children.find((c) => c.local === 'styleSheet');
  for (const e of kids(child(stRoot, 'extLst'), 'ext')) {
    for (const s of e.children.filter((c) => c.local === 'slicerStyles' || c.local === 'timelineStyles')) {
      const def = s.attrs.defaultSlicerStyle ?? s.attrs.defaultTimelineStyle;
      if (s.children.length || (def && !BUILTIN_STYLE.test(def))) bad('ブック全体（独自のスライサー・タイムラインのスタイル）');
    }
  }
  // どこからも指されていない部品
  if (names.some((n) => PARTS.test(n) && !reached.has(n.toLowerCase()))) bad('ブック全体（どこからも指されていないスライサーの部品）');
  return kept;
}

/* ---------- 書き戻し ---------- */

/** 書き戻す先（restoreTables の後）のテーブルの列名（テーブルの id → 列の id → 列名） */
async function tableColumns(zip: JSZip): Promise<Map<string, Map<string, string>>> {
  const out = new Map<string, Map<string, string>>();
  for (const f of Object.values(zip.files)) {
    if (f.dir || !/^xl\/tables\/[^/]+\.xml$/i.test(f.name)) continue;
    const t = parseXml(await f.async('string')).children.find((c) => c.local === 'table');
    if (t?.attrs.id) out.set(t.attrs.id, new Map(kids(child(t, 'tableColumns'), 'tableColumn').map((c) => [c.attrs.id ?? '', c.attrs.name ?? ''])));
  }
  return out;
}

/**
 * テーブル用スライサーのキャッシュの sourceName を、見出しを書き換えた後の列名に合わせる。
 * 元の列名と同じだったときだけ置き換える（それ以外は元のまま）
 */
function syncSourceName(part: Part, orig: Map<string, Map<string, string>>, now: Map<string, Map<string, string>>): Part {
  const xml = new TextDecoder().decode(part.data);
  const tag = /<(?:[\w.-]+:)?tableSlicerCache\b[^>]*>/.exec(xml);
  const head = /<(?:[\w.-]+:)?slicerCacheDefinition\b[^>]*>/.exec(xml);
  if (!tag || !head) return part;
  const t = parseXml(tag[0]).children[0];
  const source = parseXml(head[0]).children[0]?.attrs.sourceName;
  const before = orig.get(t?.attrs.tableId ?? '')?.get(t?.attrs.column ?? '');
  const after = now.get(t?.attrs.tableId ?? '')?.get(t?.attrs.column ?? '');
  if (source === undefined || !after || source !== before || before === after) return part;
  const newHead = head[0].replace(/(\ssourceName\s*=\s*)(?:"[^"]*"|'[^']*')/, `$1"${escAttr(after)}"`);
  const out = xml.slice(0, head.index) + newHead + xml.slice(head.index + head[0].length);
  return { ...part, data: new TextEncoder().encode(out) };
}

/** 取っておいた ext の部品を置き、rels に足して、rId を付け替えた ext の XML を返す */
function placeExt(zip: JSZip, ct: CtEditor, owner: string, ext: KeptExt, used: Set<string>, items: string[]): string {
  const map = new Map<string, string>();
  for (const [id, ref] of ext.refs) {
    const path = place(zip, ref.part, ct);
    const nid = freeRelId(used);
    items.push(relTag(nid, ref.type, relative(owner, path)));
    map.set(id, nid);
  }
  return mapRefs(ext.xml, new Set(['r']), (id) => map.get(id) ?? id);
}

/** ルート要素の直下の extLst に ext を足す（無ければ before の要素の前か、閉じタグの前に作る） */
export function appendExts(xml: string, rootLocal: string, exts: string[], before: string[] = []): string {
  if (!exts.length) return xml;
  const root = parseXml(xml).children.find((c) => c.local === rootLocal);
  if (!root) throw new Error(`${rootLocal} が読めません`);
  const lst = child(root, 'extLst');
  if (lst) {
    const raw = xml.slice(lst.start, lst.end);
    if (/\/>$/.test(raw) && !raw.includes('</')) return xml.slice(0, lst.start) + raw.replace(/\s*\/>$/, '>') + exts.join('') + `</${lst.name}>` + xml.slice(lst.end);
    const at = lst.start + raw.lastIndexOf('</');
    return xml.slice(0, at) + exts.join('') + xml.slice(at);
  }
  const el = root.name.includes(':') ? `${root.name.split(':')[0]}:` : '';
  const next = root.children.find((c) => before.includes(c.local));
  const at = next ? next.start : root.start + xml.slice(root.start, root.end).lastIndexOf('</');
  return xml.slice(0, at) + `<${el}extLst>${exts.join('')}</${el}extLst>` + xml.slice(at);
}

/** workbook.xml で <definedNames> より後に来る要素 */
export const AFTER_NAMES = ['calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];

/** workbook.xml にキャッシュの名前を足す（同じ名前があれば足さない） */
function addNames(xml: string, names: KeptSlicers['names']): string {
  if (!names.length) return xml;
  const root = parseXml(xml).children.find((c) => c.local === 'workbook')!;
  const node = child(root, 'definedNames');
  const have = new Set(kids(node, 'definedName').filter((n) => n.attrs.localSheetId === undefined).map((n) => n.attrs.name));
  const el = root.name.includes(':') ? `${root.name.split(':')[0]}:` : '';
  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const add = names.filter((n) => !have.has(n.name)).map((n) => `<${el}definedName name="${escAttr(n.name)}">${esc(n.value)}</${el}definedName>`);
  if (!add.length) return xml;
  if (node) {
    const raw = xml.slice(node.start, node.end);
    if (!raw.includes('</')) return xml.slice(0, node.start) + raw.replace(/\s*\/>$/, '>') + add.join('') + `</${node.name}>` + xml.slice(node.end);
    const at = node.start + raw.lastIndexOf('</');
    return xml.slice(0, at) + add.join('') + xml.slice(at);
  }
  const next = root.children.find((c) => AFTER_NAMES.includes(c.local));
  const at = next ? next.start : xml.lastIndexOf('</');
  return xml.slice(0, at) + `<${el}definedNames>${add.join('')}</${el}definedNames>` + xml.slice(at);
}

/** ExcelJS が書いたファイル（ピボットを書き戻した後）に、取っておいたスライサー・タイムラインを書き戻す。kept が無ければそのまま返す */
export async function restoreSlicers(bytes: Uint8Array, kept: KeptSlicers | undefined): Promise<Uint8Array> {
  if (!kept || (!kept.book.length && !kept.sheets.size)) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');

  // ブック：キャッシュの部品・rels・extLst・名前
  let wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  if (!wbXml.includes('</sheets>')) throw new Error('workbook.xml が読めません');
  const wbRels = await rawRels(zip, 'xl/workbook.xml');
  const used = new Set(wbRels.map((r) => r.id));
  const items = wbRels.map((r) => relTag(r.id, r.type, r.target, r.external));
  const now = await tableColumns(zip);
  const book = kept.book.map((e) => ({ ...e, refs: new Map([...e.refs].map(([id, r]) => [id, { ...r, part: syncSourceName(r.part, kept.tableCols, now) }])) }));
  const bookExts = book.map((e) => placeExt(zip, ct, 'xl/workbook.xml', e, used, items));
  zip.file(relsPathOf('xl/workbook.xml'), relsXml(items));
  wbXml = appendExts(addNames(wbXml, kept.names), 'workbook', bookExts);
  zip.file('xl/workbook.xml', wbXml);

  // シート：スライサー・タイムラインの部品・rels・extLst
  const paths = await sheetPaths(zip);
  for (const [name, list] of kept.sheets) {
    const sheetPath = paths.get(name);
    const xml = sheetPath ? await zip.file(sheetPath)?.async('string') : undefined;
    if (!sheetPath || !xml) continue;
    const rels = await rawRels(zip, sheetPath);
    const sUsed = new Set(rels.map((r) => r.id));
    const sItems = rels.map((r) => relTag(r.id, r.type, r.target, r.external));
    const exts = list.map((e) => placeExt(zip, ct, sheetPath, e, sUsed, sItems));
    zip.file(relsPathOf(sheetPath), relsXml(sItems));
    zip.file(sheetPath, appendExts(xml, 'worksheet', exts));
  }
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
