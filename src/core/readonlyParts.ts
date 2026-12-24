/**
 * 読み取り専用にする部品（グラフ・ピボット・マクロなど）を、どのシートのどれかまで調べる（findIssues）。
 * また、それらを取り除いた .xlsx を作る（removeIssues）。元のファイルは変えず、呼び出し側が別名で書く。
 *
 * 取り除き方：部品を指す rels と、XML の中の参照（図形のアンカー・extLst・名前など）を外し、
 * 外す前はルートからたどれて、外した後はたどれなくなった部品だけを zip から消す（他のツールが置いた部品は消さない）。
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf, type XNode } from './drawing';
import { readExternalLinks } from './externalLinks';
import { readPivots } from './pivots';
import { readSlicers } from './slicers';
import { readQueries } from './queries';
import { MACRO_MESSAGE, readMacros } from './macros';
import { CONTROL_MESSAGE, readControls } from './controls';
import { CHART_URIS, CtEditor, LINKED_SHAPE_MESSAGE, graphicUris, rawRels, relRefs, relTag, relsXml, resolve, type Rel } from './parts';

export type IssueKind = 'macro' | 'control' | 'chart' | 'pivot' | 'slicer' | 'query' | 'picture' | 'linkedShape' | 'externalLink';

export interface Issue {
  kind: IssueKind;
  /** 何が起きるか（今までの読み取り専用の理由と同じ文） */
  message: string;
  /** どこにあるか（「シート「売上」のグラフ「グラフ 1」」など） */
  where: string[];
  /** 取り除いた別名のファイルを作れるか */
  removable: boolean;
  /** 取り除けないときの理由 */
  why?: string;
  /** 取り除くと何が変わるか */
  effect: string;
}

const MESSAGES: Record<IssueKind, { message: string; effect: string }> = {
  macro: { message: MACRO_MESSAGE, effect: 'マクロ（VBA）を除き、.xlsx にします' },
  control: { message: CONTROL_MESSAGE, effect: 'ボタンなどを除きます' },
  chart: { message: 'グラフがあり、書き戻すとグラフが消えます', effect: 'グラフを除きます（元のデータのセルは残ります）' },
  pivot: { message: 'ピボットテーブルがあり、書き戻すと壊れるおそれがあります', effect: 'ピボットテーブルを除きます（表示されていた値はただのセルとして残ります）' },
  slicer: { message: 'スライサーがあり、書き戻すと消えます', effect: 'スライサー・タイムラインを除きます' },
  query: { message: '外部データの取り込み（クエリ・接続）があり、書き戻すと消えるおそれがあります', effect: '取り込みの設定（クエリ・接続）を除きます（取り込んであった値はテーブルに残ります）' },
  picture: { message: '位置を固定した画像があり、保存すると消えるおそれがあります', effect: '位置を固定した画像を除きます' },
  linkedShape: { message: LINKED_SHAPE_MESSAGE, effect: '画像やリンクを含む図形を除きます' },
  externalLink: { message: '他のブックへのリンクの部品が欠けていて、書き戻すと壊れるおそれがあります', effect: '他のブックへのリンクを除き、リンクを使う数式は今の値にします' },
};

/** 理由の一覧に出す文（箇所つき） */
export const issueText = (i: Issue) => `${i.message}（${i.where.join('、')}）`;

/** 全部を取り除けるか（1つでも取り除けなければ作らない） */
export const canRemoveAll = (issues: Issue[]) => issues.length > 0 && issues.every((i) => i.removable);

/* ---------- 共通 ---------- */

const relKind = (type: string) => type.replace(/^.*\//, '');
const MACRO_CT = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const BOOK_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';

interface SheetRef {
  name: string;
  /** zip の中のパス（無ければ空） */
  path: string;
  rid: string;
  kind: string;
  /** workbook.xml の <sheet> の何番目か */
  index: number;
  hidden: boolean;
}

interface Book {
  zip: JSZip;
  wbPath: string;
  wbXml: string;
  wbRels: Rel[];
  sheets: SheetRef[];
  /** 小文字のパス → zip の中の名前 */
  files: Map<string, string>;
}

const decodeTarget = (t: string) => {
  try {
    return decodeURIComponent(t);
  } catch {
    return t;
  }
};

const attrOf = (n: XNode, local: string) => {
  for (const [k, v] of Object.entries(n.attrs)) if (k === local || k.endsWith(`:${local}`)) return v;
  return undefined;
};

function* walk(n: XNode): Generator<XNode> {
  yield n;
  for (const c of n.children) yield* walk(c);
}

async function text(book: Book, path: string): Promise<string | undefined> {
  const real = book.files.get(path.toLowerCase());
  return real ? await book.zip.file(real)!.async('string') : undefined;
}

async function relsOf(book: Book, path: string): Promise<(Rel & { path: string })[]> {
  const real = book.files.get(path.toLowerCase()) ?? path;
  return (await rawRels(book.zip, real)).map((r) => ({ ...r, path: r.external ? '' : resolve(real, decodeTarget(r.target)) }));
}

async function loadBook(bytes: Uint8Array): Promise<Book | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const files = new Map(
    Object.values(zip.files)
      .filter((f) => !f.dir)
      .map((f) => [f.name.toLowerCase(), f.name]),
  );
  const rootRels = await rootRelsOf(zip);
  const main = rootRels.find((r) => relKind(r.type) === 'officeDocument' && !r.external);
  const wbPath = main ? resolve('', decodeTarget(main.target)) : 'xl/workbook.xml';
  const book: Book = { zip, wbPath, wbXml: '', wbRels: [], sheets: [], files };
  const wbXml = await text(book, wbPath);
  if (wbXml === undefined) return undefined;
  book.wbXml = wbXml;
  book.wbRels = await relsOf(book, wbPath);
  const rels = new Map(book.wbRels.map((r) => [r.id, r]));
  let index = 0;
  for (const n of walk(parseXml(wbXml))) {
    if (n.local !== 'sheet') continue;
    const rel = rels.get(attrOf(n, 'id') ?? '');
    book.sheets.push({
      name: n.attrs.name ?? '',
      path: rel ? (rel as Rel & { path: string }).path : '',
      rid: attrOf(n, 'id') ?? '',
      kind: rel ? relKind(rel.type) : '',
      index: index++,
      hidden: !!n.attrs.state && n.attrs.state !== 'visible',
    });
  }
  return book;
}

async function rootRelsOf(zip: JSZip): Promise<Rel[]> {
  const xml = await zip.file('_rels/.rels')?.async('string');
  if (!xml) return [];
  return parseXml(xml)
    .children.flatMap((r) => r.children)
    .filter((r) => r.local === 'Relationship')
    .map((r) => ({ id: r.attrs.Id ?? '', type: r.attrs.Type ?? '', target: r.attrs.Target ?? '', external: r.attrs.TargetMode === 'External' }));
}

/**
 * 図形のアンカー1つの種類（取り除く対象でなければ undefined）。
 * グラフ・画像・リンク付きの図形は、読み込み（drawing.ts）で指す部品ごと残して書き戻すので対象にしない。
 * 対象になるのは、書き戻せないスライサー（slicers.ts で書き戻せないものがあるときは全部）、ピボットグラフ（ピボットを除くと指す先が無くなる）、
 * 部品ごと残せない図形（SmartArt などグラフ以外の graphicData、指す部品が見つからない rId）
 */
async function classifyAnchor(book: Book, raw: string, ns: Record<string, string>, rels: Map<string, Rel & { path: string }>, pivotBad: boolean, slicerBad: boolean): Promise<IssueKind | undefined> {
  const uris = graphicUris(raw);
  if (slicerBad && uris.some((u) => /slicer/i.test(u))) return 'slicer';
  if (uris.some((u) => !CHART_URIS.includes(u) && !/slicer/i.test(u))) return 'linkedShape';
  let pivotChart = false;
  for (const id of relRefs(raw, ns)) {
    const r = rels.get(id);
    if (!r) return 'linkedShape';
    if (r.external) continue;
    const xml = await text(book, r.path);
    if (xml === undefined) return 'linkedShape';
    if (pivotBad && relKind(r.type) === 'chart' && /<(?:[\w.-]+:)?pivotSource\b/.test(xml)) pivotChart = true;
  }
  return pivotChart ? 'chart' : undefined;
}

const ANCHOR_LABEL: Partial<Record<IssueKind, string>> = { chart: 'グラフ', slicer: 'スライサー', picture: '画像', linkedShape: '図形' };

/** シートの図形の部品のパスと、その中の取り除くアンカー */
async function drawingAnchors(book: Book, sheet: SheetRef, pivotBad: boolean, slicerBad: boolean) {
  const out: { drawing: string; xml: string; anchors: { node: XNode; kind: IssueKind; name: string; group: boolean }[] }[] = [];
  for (const rel of await relsOf(book, sheet.path)) {
    if (relKind(rel.type) !== 'drawing' || rel.external) continue;
    const xml = await text(book, rel.path);
    if (!xml) continue;
    const root = parseXml(xml).children.find((c) => c.local === 'wsDr');
    if (!root) continue;
    const anchors = [];
    const ns = Object.fromEntries(Object.entries(root.attrs).filter(([k]) => k.startsWith('xmlns:')));
    const rels = new Map((await relsOf(book, rel.path)).map((r) => [r.id, r]));
    for (const a of root.children) {
      const raw = xml.slice(a.start, a.end);
      const kind = await classifyAnchor(book, raw, ns, rels, pivotBad, slicerBad);
      const group = a.children.some((c) => c.local === 'grpSp');
      if (kind) anchors.push({ node: a, kind, name: /cNvPr\b[^>]*?\sname="([^"]*)"/.exec(raw)?.[1] ?? '', group });
    }
    out.push({ drawing: rel.path, xml, anchors });
  }
  return out;
}

const q = (s: string) => `「${s}」`;

/**
 * 取り除く対象のグラフシート。グラフシートは読み込み（chartsheets.ts）で部品ごと残して書き戻すので、
 * 対象は部品が欠けているもの（書き戻せない）と、ピボットグラフ（ピボットを除くと指す先が無くなる）だけ
 */
async function isIssueChartsheet(book: Book, s: SheetRef, pivotBad: boolean): Promise<boolean> {
  if (s.kind !== 'chartsheet') return false;
  if (!s.path || (await text(book, s.path)) === undefined) return true;
  const seen = new Set<string>();
  const stack = [s.path];
  while (stack.length) {
    const p = stack.pop()!;
    if (seen.has(p.toLowerCase())) continue;
    seen.add(p.toLowerCase());
    for (const r of await relsOf(book, p)) {
      if (r.external) continue;
      const body = await text(book, r.path);
      if (body === undefined) return true; // 子の部品が欠けている
      if (pivotBad && relKind(r.type) === 'chart' && /<(?:[\w.-]+:)?pivotSource\b/.test(body)) return true;
      stack.push(r.path);
    }
  }
  return false;
}

/* ---------- 調べる ---------- */

/** 書き戻せないピボットとスライサー・タイムライン（箇所の文）。読めなければブック全体 */
async function pivotProblems(bytes: Uint8Array): Promise<{ pivot: string[]; slicer: string[] }> {
  let pivots;
  try {
    pivots = await readPivots(bytes);
  } catch {
    // スライサーが指す先も確かめられないので、スライサーもまとめて除く
    const slicer = Object.keys((await JSZip.loadAsync(bytes)).files).some((n) => /^xl\/(?:slicers|timelines)\//i.test(n)) ? ['ブック全体（ピボットの部品が読めない）'] : [];
    return { pivot: ['ブック全体（ピボットの部品が読めない）'], slicer };
  }
  try {
    return { pivot: pivots?.unsupported ?? [], slicer: (await readSlicers(bytes, pivots))?.unsupported ?? [] };
  } catch {
    return { pivot: pivots?.unsupported ?? [], slicer: ['ブック全体（スライサーの部品が読めない）'] };
  }
}

export async function findIssues(fileName: string, bytes: Uint8Array): Promise<Issue[]> {
  const book = await loadBook(bytes);
  if (!book) return [];
  const where = new Map<IssueKind, string[]>();
  const add = (k: IssueKind, w: string) => {
    const list = where.get(k) ?? [];
    if (!list.includes(w)) list.push(w);
    where.set(k, list);
  };
  const blocked = new Map<IssueKind, string>();
  const has = (re: RegExp) => [...book.files.values()].some((n) => re.test(n));

  // マクロとボタンは読み込み（macros.ts・controls.ts）で取っておいて書き戻すので、書き戻せないものがあるときだけ対象にする
  const unread = () => ['ブック全体（部品が読めない）'];
  for (const w of await readMacros(bytes).then((k) => k?.unsupported ?? [], unread)) add('macro', w);
  if (book.sheets.some((s) => /macrosheet|dialogsheet/i.test(s.kind))) blocked.set('macro', 'Excel 4.0 のマクロシート・ダイアログシートは .xlsx に置けないため');
  for (const w of await readControls(bytes).then((k) => k?.unsupported ?? [], unread)) add('control', w);
  if (where.has('control')) blocked.set('control', '部品の欠けたボタンなどは、ツールでは取り除けないため（Excel で開いて保存し直してください）');

  // ピボットテーブルは読み込み（pivots.ts）で部品ごと残して書き戻すので、書き戻せないものがあるときだけ対象にする。
  // 取り除くときは全部のピボット（とピボットグラフ）を除くので、書き戻せるものも並べる
  // スライサー・タイムラインも同じ（slicers.ts）。書き戻せないものがあれば全部を除く
  const problems = await pivotProblems(bytes);
  const pivotBad = problems.pivot.length > 0;
  const slicerBad = problems.slicer.length > 0;
  for (const w of problems.pivot) add('pivot', w);
  for (const w of problems.slicer) add('slicer', w);
  // クエリ・接続も読み込み（queries.ts）で部品ごと残して書き戻す。書き戻せないものがあれば全部を並べて除く
  const queryProblems = await readQueries(bytes).then((k) => k?.unsupported ?? [], () => ['ブック全体（部品が読めない）']);
  const queryBad = queryProblems.length > 0;
  for (const w of queryProblems) if (w !== 'データモデル（Power Pivot）') add('query', w);

  for (const s of book.sheets) {
    if (s.kind === 'chartsheet') {
      if (await isIssueChartsheet(book, s, pivotBad)) add('chart', `グラフシート${q(s.name)}`);
      continue;
    }
    if (s.kind !== 'worksheet' || !s.path) continue;
    for (const d of await drawingAnchors(book, s, pivotBad, slicerBad)) for (const a of d.anchors)
        add(a.kind, a.group ? `シート${q(s.name)}のグループ${q(a.name)}（${ANCHOR_LABEL[a.kind]}を含むので、グループごと除きます）` : `シート${q(s.name)}の${ANCHOR_LABEL[a.kind]}${q(a.name)}`);
    for (const rel of await relsOf(book, s.path)) {
      if (rel.external) continue;
      const kind = relKind(rel.type);
      if (kind === 'pivotTable') {
        const name = /<pivotTableDefinition\b[^>]*?\sname="([^"]*)"/.exec((await text(book, rel.path)) ?? '')?.[1] ?? '';
        const w = `シート${q(s.name)}のピボットテーブル${q(name)}`;
        if (pivotBad && !where.get('pivot')?.some((x) => x.startsWith(w))) add('pivot', w);
      } else if (slicerBad && (kind === 'slicer' || kind === 'timeline')) {
        const xml = (await text(book, rel.path)) ?? '';
        const label = kind === 'slicer' ? 'スライサー' : 'タイムライン';
        for (const m of xml.matchAll(new RegExp(`<(?:\\w+:)?${kind}\\b[^>]*?\\sname="([^"]*)"`, 'g'))) add('slicer', `シート${q(s.name)}の${label}${q(m[1])}`);
      } else if (!queryBad) {
        continue;
      } else if (kind === 'queryTable') {
        add('query', `シート${q(s.name)}の外部データの範囲`);
      } else if (kind === 'table') {
        for (const t of await relsOf(book, rel.path)) {
          if (relKind(t.type) !== 'queryTable') continue;
          const name = /<table\b[^>]*?\sdisplayName="([^"]*)"/.exec((await text(book, rel.path)) ?? '')?.[1] ?? '';
          add('query', `シート${q(s.name)}のテーブル${q(name)}（クエリの結果）`);
        }
      }
    }
  }
  const conn = book.wbRels.find((r) => relKind(r.type) === 'connections');
  if (conn && queryBad) {
    const cx = (await text(book, (conn as Rel & { path: string }).path)) ?? '';
    for (const m of cx.matchAll(/<connection\b[^>]*?\sname="([^"]*)"/g)) add('query', `接続${q(m[1])}`);
  }
  if (has(/^xl\/model\//i)) {
    add('query', 'データモデル（Power Pivot）');
    blocked.set('query', 'データモデル（Power Pivot）は取り除けないため');
  }
  // 部品の場所だけで見つかったもの（どのシートからも指されていない）
  if (slicerBad && !where.has('slicer') && (has(/^xl\/slicers\//i) || has(/^xl\/timelines\//i))) add('slicer', 'ブック全体');
  if (queryBad && !where.has('query') && (has(/^xl\/queryTables\//i) || has(/^xl\/connections\.xml$/i))) add('query', 'ブック全体');

  const ext = await readExternalLinks(bytes);
  if (ext?.broken) add('externalLink', 'ブック全体（他のブックへのリンク）');

  // グラフシートを除くと見えるワークシートが残らないなら作らない
  if (where.has('chart') && !book.sheets.some((s) => s.kind === 'worksheet' && !s.hidden)) blocked.set('chart', '除くと見えるワークシートが残らないため');

  const order: IssueKind[] = ['macro', 'control', 'chart', 'pivot', 'slicer', 'query', 'picture', 'linkedShape', 'externalLink'];
  return order
    .filter((k) => where.has(k))
    .map((k) => ({ kind: k, ...MESSAGES[k], where: where.get(k)!, removable: !blocked.has(k), ...(blocked.has(k) ? { why: blocked.get(k) } : {}) }));
}

/* ---------- 取り除く ---------- */

/** ルートからたどれる部品（小文字のパス） */
async function reachable(zip: JSZip): Promise<Set<string>> {
  const files = new Map(
    Object.values(zip.files)
      .filter((f) => !f.dir)
      .map((f) => [f.name.toLowerCase(), f.name]),
  );
  const seen = new Set<string>();
  const stack: string[] = [];
  for (const r of await rootRelsOf(zip)) if (!r.external) stack.push(resolve('', decodeTarget(r.target)));
  while (stack.length) {
    const p = stack.pop()!.toLowerCase();
    const real = files.get(p);
    if (!real || seen.has(p)) continue;
    seen.add(p);
    for (const r of await rawRels(zip, real)) if (!r.external) stack.push(resolve(real, decodeTarget(r.target)));
  }
  return seen;
}

/** rels から条件に合うものを外す */
async function dropRels(zip: JSZip, part: string, drop: (r: Rel) => boolean) {
  const rels = await rawRels(zip, part);
  const keep = rels.filter((r) => !drop(r));
  if (keep.length === rels.length) return;
  const path = relsPathOf(part);
  if (keep.length) zip.file(path, relsXml(keep.map((r) => relTag(r.id, r.type, r.target, r.external))));
  else zip.remove(path);
}

/** XML から範囲を取り除く（後ろから） */
function cut(xml: string, spans: { start: number; end: number }[]): string {
  for (const s of [...spans].sort((a, b) => b.start - a.start)) xml = xml.slice(0, s.start) + xml.slice(s.end);
  return xml;
}

/** extLst の ext のうち、中身が re に当たるものを外す。空になった extLst も外す */
function dropExts(xml: string, re: RegExp): string {
  const root = parseXml(xml).children.find((c) => !c.name.startsWith('?'));
  const ext = root?.children.find((c) => c.local === 'extLst');
  if (!ext) return xml;
  const gone = ext.children.filter((e) => e.local === 'ext' && re.test(xml.slice(e.start, e.end)));
  if (!gone.length) return xml;
  if (gone.length === ext.children.length) return cut(xml, [ext]);
  return cut(xml, gone);
}

/**
 * 他のブックへの参照（`[1]Sheet!A1`・`'[1]My Sheet'!A1`・`[1]!名前`）がある式。文字列（"…"）の中は見ない。
 * テーブルの列名が数字のもの（`売上[2024]`・`表[[#この行],[2024]]`）は、後ろにシート名と ! が続かないので当たらない
 */
const usesExternal = (f: string) => {
  const s = f.replace(/"(?:[^"]|"")*"/g, '""');
  return /'\[\d+\](?:[^']|'')*'!/.test(s) || /(?<![\w\]\u0080-￿])\[\d+\][^\s[\]()",+\-*/&^<>=;{}%'!:]*(?::[^\s[\]()",+\-*/&^<>=;{}%'!:]+)?!/.test(s);
};

/** 式が names のどれかを使うか（文字列の中は見ない。大文字小文字は区別しない） */
const usesName = (f: string, names: Set<string>) => {
  if (!names.size) return false;
  const s = f.replace(/"(?:[^"]|"")*"/g, '""');
  for (const m of s.matchAll(/(?<![\w.\\\][\u0080-￿'])[A-Za-z_\\\u0080-￿][\w.\\\u0080-￿]*(?![\w.\\(\u0080-￿]|!)/g)) if (names.has(m[0].toLowerCase())) return true;
  return false;
};

/** 他のブックを参照する名前（その名前を使う名前も含む）。小文字 */
function externalNames(defs: { name: string; text: string }[]): Set<string> {
  const out = new Set<string>();
  for (let grew = true; grew; ) {
    grew = false;
    for (const d of defs) {
      const n = d.name.toLowerCase();
      if (!out.has(n) && (usesExternal(d.text) || usesName(d.text, out))) {
        out.add(n);
        grew = true;
      }
    }
  }
  return out;
}

const unescape = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

/**
 * 条件付き書式・入力規則のうち、他のブックを参照するものを外す（リンクの部品を消すと、指す先が無くなり Excel が修復するため）。
 * 空になった conditionalFormatting・dataValidations も外し、dataValidations の count を合わせる
 */
function dropExternalRules(xml: string, hit: (f: string) => boolean): string {
  // 接頭辞付き（<x:cfRule>）や extLst の中の x14 の規則（<xm:f>）にも当てる。閉じタグは開きと同じ接頭辞
  const hasExt = (block: string) => [...block.matchAll(/<((?:\w+:)?)(formula\d?|f)\b[^>]*>([\s\S]*?)<\/\1\2>/g)].some((m) => hit(unescape(m[3].replace(/<[^>]*>/g, ''))));
  xml = xml.replace(/<((?:\w+:)?)conditionalFormatting\b[^>]*>[\s\S]*?<\/\1conditionalFormatting>/g, (cf) => {
    const next = cf.replace(/<((?:\w+:)?)cfRule\b[^>]*?(?:\/>|>[\s\S]*?<\/\1cfRule>)/g, (r) => (hasExt(r) ? '' : r));
    return /<(?:\w+:)?cfRule\b/.test(next) ? next : '';
  });
  xml = xml.replace(/<((?:\w+:)?)dataValidations\b([^>]*)>([\s\S]*?)<\/\1dataValidations>/g, (all, p: string, attrs: string, body: string) => {
    const kept = [...body.matchAll(/<((?:\w+:)?)dataValidation\b[^>]*?(?:\/>|>[\s\S]*?<\/\1dataValidation>)/g)].map((m) => m[0]).filter((v) => !hasExt(v));
    if (!kept.length) return '';
    return `<${p}dataValidations${attrs.replace(/\scount="\d+"/, ` count="${kept.length}"`)}>${kept.join('')}</${p}dataValidations>`;
  });
  // 空になった入れ物（x14:conditionalFormattings → ext → extLst）を外す
  xml = xml.replace(/<((?:\w+:)?)conditionalFormattings\b[^>]*>\s*<\/\1conditionalFormattings>/g, '');
  xml = xml.replace(/<((?:\w+:)?)ext\b[^>]*>\s*<\/\1ext>/g, '');
  xml = xml.replace(/<((?:\w+:)?)extLst\b[^>]*>\s*<\/\1extLst>/g, '');
  return xml;
}

/** シートの式のうち、hit に当たる（他のブックを参照する）ものを外して値だけにする */
function valuesForExternal(xml: string, hit: (f: string) => boolean): string {
  // 共有の式は親（ref のあるもの）の式で決まるので、親が当たれば同じ si の子も値にする
  const sharedSi = new Set<string>();
  // 自己終了の <f .../>（共有の式の子）・<c .../>（値の無いセル）を、次の閉じタグまで読まないよう分けて当てる。<x:c> のような接頭辞も許す
  const F = /<((?:\w+:)?)f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1f>)/;
  for (const m of xml.matchAll(new RegExp(F.source, 'g'))) {
    if (m[3] === undefined || !/\sref="/.test(m[2])) continue;
    const si = /\ssi="(\d+)"/.exec(m[2])?.[1];
    if (si !== undefined && /\st="shared"/.test(m[2]) && hit(unescape(m[3]))) sharedSi.add(si);
  }
  xml = dropExternalRules(xml, hit);
  return xml.replace(/<((?:\w+:)?)c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1c>)/g, (all, p: string, attrs: string, body: string | undefined) => {
    if (body === undefined) return all;
    const f = F.exec(body);
    if (!f) return all;
    const si = /\ssi="(\d+)"/.exec(f[2])?.[1];
    const ok = (f[3] !== undefined && hit(unescape(f[3]))) || (si !== undefined && /\st="shared"/.test(f[2]) && sharedSi.has(si));
    if (!ok) return all;
    let rest = body.replace(f[0], '');
    // 式の結果の文字列（t="str"）は、式が無いと読めないので文字列のセルにする
    if (/\st="str"/.test(attrs)) {
      const V = /<((?:\w+:)?)v>([\s\S]*?)<\/\1v>|<(?:\w+:)?v\/>/;
      const v = V.exec(rest)?.[2] ?? '';
      rest = rest.replace(V, '');
      return `<${p}c${attrs.replace(/\st="str"/, ' t="inlineStr"')}><${p}is><${p}t xml:space="preserve">${v}</${p}t></${p}is>${rest}</${p}c>`;
    }
    return `<${p}c${attrs}>${rest}</${p}c>`;
  });
}

/**
 * 読み取り専用にする部品を取り除いた .xlsx と、その拡張子（マクロを除いたら .xlsx）。
 * 取り除けないものがあれば例外にする（呼ぶ前に canRemoveAll で確かめる）
 */
export async function removeIssues(fileName: string, bytes: Uint8Array): Promise<Uint8Array> {
  const issues = await findIssues(fileName, bytes);
  const ng = issues.find((i) => !i.removable);
  if (ng) throw new Error(`${ng.message}。${ng.why ?? ''}取り除けません`);
  const kinds = new Set(issues.map((i) => i.kind));
  // ピボットとスライサーは書き戻せないものがあるときだけ除く（書き戻せるなら残す）
  const dropPivot = kinds.has('pivot');
  const dropSlicer = kinds.has('slicer');
  const book = (await loadBook(bytes))!;
  const zip = book.zip;
  const before = await reachable(zip);
  const realOf = (p: string) => book.files.get(p.toLowerCase()) ?? p;

  // クエリ・接続は、書き戻せないもの（readQueries の unsupported）があって除くときだけ外す
  const dropQuery = kinds.has('query');
  // 名前（definedName）で消すもの：スライサー・タイムラインの名前、クエリの範囲の名前
  const dropNames = new Set<string>();
  for (const r of book.wbRels) {
    const kind = relKind(r.type);
    if (!dropSlicer || (kind !== 'slicerCache' && kind !== 'timelineCache')) continue;
    const name = /<(?:\w+:)?(?:slicerCacheDefinition|timelineCacheDefinition)\b[^>]*?\sname="([^"]*)"/.exec((await text(book, (r as Rel & { path: string }).path)) ?? '')?.[1];
    if (name) dropNames.add(unescape(name).toLowerCase());
  }

  // シートごと：図形のアンカー、ピボット・スライサー・クエリの rels と extLst
  for (const s of book.sheets) {
    if (s.kind !== 'worksheet' || !s.path) continue;
    for (const d of await drawingAnchors(book, s, dropPivot, dropSlicer)) {
      if (!d.anchors.length) continue;
      const xml = cut(d.xml, d.anchors.map((a) => a.node));
      zip.file(realOf(d.drawing), xml);
      // 残ったアンカーから指されていない rels を外す
      await dropRels(zip, realOf(d.drawing), (r) => !xml.includes(`"${r.id}"`));
    }
    const sheetPath = realOf(s.path);
    const sheetRels = await relsOf(book, s.path);
    for (const rel of sheetRels) {
      if (!dropQuery || relKind(rel.type) !== 'table' || rel.external) continue;
      const tRels = await relsOf(book, rel.path);
      if (!tRels.some((t) => relKind(t.type) === 'queryTable')) continue;
      await dropRels(zip, realOf(rel.path), (t) => relKind(t.type) === 'queryTable');
      let t = (await text(book, rel.path)) ?? '';
      t = t.replace(/(<(?:\w+:)?table\b[^>]*?)\s(?:tableType="queryTable"|connectionId="\d+")/g, '$1').replace(/(<(?:\w+:)?table\b[^>]*?)\s(?:tableType="queryTable"|connectionId="\d+")/g, '$1');
      t = t.replace(/(<(?:\w+:)?tableColumn\b[^>]*?)\squeryTableFieldId="\d+"/g, '$1');
      zip.file(realOf(rel.path), t);
    }
    const DROP = new Set([...(dropQuery ? ['queryTable'] : []), ...(dropSlicer ? ['slicer', 'timeline'] : []), ...(dropPivot ? ['pivotTable'] : [])]);
    if (sheetRels.some((r) => DROP.has(relKind(r.type)))) {
      const gone = new Set(sheetRels.filter((r) => DROP.has(relKind(r.type))).map((r) => r.id));
      let xml = (await text(book, s.path)) ?? '';
      if (dropSlicer) xml = dropExts(xml, /slicerList|timelineRefs|<(?:\w+:)?timelines?\b/);
      if (sheetRels.some((r) => gone.has(r.id) && relKind(r.type) === 'pivotTable')) {
        // ピボットを指す選択範囲と、ピボットに付いた条件付き書式の印（指す先が無いと Excel が修復する）
        xml = xml.replace(/<((?:\w+:)?)pivotSelection\b[^>]*?(?:\/>|>[\s\S]*?<\/\1pivotSelection>)/g, '');
        xml = xml.replace(/(<(?:\w+:)?conditionalFormatting\b[^>]*?)\spivot="(?:1|true)"/g, '$1');
      }
      zip.file(sheetPath, xml);
      await dropRels(zip, sheetPath, (r) => gone.has(r.id));
    }
  }

  // ブック
  let wb = book.wbXml;
  const wbRoot = () => parseXml(wb).children.find((c) => c.local === 'workbook')!;
  const WB_DROP = new Set([...(dropQuery ? ['connections'] : []), ...(kinds.has('macro') ? ['vbaProject'] : []), 'calcChain', ...(dropSlicer ? ['slicerCache', 'timelineCache'] : [])]);
  if (dropPivot) WB_DROP.add('pivotCacheDefinition');
  if (kinds.has('externalLink')) WB_DROP.add('externalLink');
  const goneRels = new Set(book.wbRels.filter((r) => WB_DROP.has(relKind(r.type))).map((r) => r.id));
  {
    const root = wbRoot();
    const spans = root.children.filter((c) => (dropPivot && c.local === 'pivotCaches') || (kinds.has('externalLink') && c.local === 'externalReferences'));
    wb = cut(wb, spans);
  }
  wb = dropExts(wb, dropSlicer ? /pivotCaches|slicerCaches|timelineCache/ : /pivotCaches/);

  // グラフシート：<sheet> を外し、シートの番号（localSheetId・activeTab・firstSheet）を詰める
  // 他のブックを参照する名前（それを使う名前も）。名前を消すので、その名前を使う式も値にする
  const extNames = kinds.has('externalLink')
    ? externalNames((wbRoot().children.find((c) => c.local === 'definedNames')?.children ?? []).filter((c) => c.local === 'definedName').map((c) => ({ name: c.attrs.name ?? '', text: c.text })))
    : new Set<string>();
  const hitExternal = (f: string) => usesExternal(f) || usesName(f, extNames);

  const chartSheets: SheetRef[] = [];
  for (const s of book.sheets) if (await isIssueChartsheet(book, s, dropPivot)) chartSheets.push(s);
  for (const s of chartSheets) goneRels.add(s.rid);
  const removedIdx = chartSheets.map((s) => s.index);
  const shift = (i: number) => i - removedIdx.filter((k) => k < i).length;
  {
    const root = wbRoot();
    const sheetsNode = root.children.find((c) => c.local === 'sheets');
    const spans: { start: number; end: number }[] = [];
    if (sheetsNode) spans.push(...sheetsNode.children.filter((c) => c.local === 'sheet' && chartSheets.some((s) => s.rid === attrOf(c, 'id'))));
    // 名前
    const names = root.children.find((c) => c.local === 'definedNames');
    if (names) {
      const all = names.children.filter((c) => c.local === 'definedName');
      const dead = all.filter((n) => {
        const name = (n.attrs.name ?? '').toLowerCase();
        const local = n.attrs.localSheetId !== undefined ? Number(n.attrs.localSheetId) : undefined;
        if (local !== undefined && removedIdx.includes(local)) return true;
        if (dropNames.has(name)) return true;
        if (kinds.has('query') && /^externaldata_\d+$/.test(name)) return true;
        return extNames.has(name);
      });
      if (dead.length && dead.length === all.length) spans.push(names);
      else spans.push(...dead);
    }
    wb = cut(wb, spans);
    if (removedIdx.length) {
      wb = wb.replace(/(<(?:\w+:)?definedName\b[^>]*?\slocalSheetId=")(\d+)"/g, (_, h: string, n: string) => `${h}${shift(Number(n))}"`);
      const kept = book.sheets.filter((s) => !removedIdx.includes(s.index));
      const firstVisible = Math.max(0, kept.findIndex((s) => !s.hidden));
      // 1つの workbookView に activeTab と firstSheet が両方あるので、属性ごとに置き換える
      wb = wb.replace(/<(?:\w+:)?workbookView\b[^>]*>/g, (tag) => {
        const next = tag.replace(/(\s(?:activeTab|firstSheet)=")(\d+)"/g, (_, h: string, n: string) => {
          const i = Number(n);
          return `${h}${Math.min(removedIdx.includes(i) ? firstVisible : shift(i), kept.length - 1)}"`;
        });
        // activeTab が無い（既定の 0）のに 0 番目を外したら、見えるシートを指すように足す
        if (!/\sactiveTab="/.test(next) && removedIdx.includes(0) && firstVisible > 0) return next.replace(/(\/?>)$/, ` activeTab="${firstVisible}"$1`);
        return next;
      });
    }
  }
  zip.file(realOf(book.wbPath), wb);
  await dropRels(zip, realOf(book.wbPath), (r) => goneRels.has(r.id));

  // 他のブックへのリンクの欠け：リンクを使う式を値にする
  if (kinds.has('externalLink')) {
    for (const s of book.sheets) {
      if (s.kind !== 'worksheet' || !s.path) continue;
      const xml = (await zip.file(realOf(s.path))?.async('string')) ?? '';
      const next = valuesForExternal(xml, hitExternal);
      if (next !== xml) zip.file(realOf(s.path), next);
      // テーブルの計算列・集計行の式（セルの値は残っている）
      for (const rel of await relsOf(book, s.path)) {
        if (relKind(rel.type) !== 'table' || rel.external) continue;
        const t = (await zip.file(realOf(rel.path))?.async('string')) ?? '';
        const tNext = t.replace(/<((?:\w+:)?)tableColumn\b([^>]*?)(\/>|>([\s\S]*?)<\/\1tableColumn>)/g, (all, p: string, attrs: string, _end: string, body: string | undefined) => {
          if (body === undefined) return all;
          let a = attrs;
          const b = body.replace(/<((?:\w+:)?)(calculatedColumnFormula|totalsRowFormula)\b[^>]*>([\s\S]*?)<\/\1\2>/g, (f, _p: string, kind: string, inner: string) => {
            if (!hitExternal(unescape(inner))) return f;
            if (kind === 'totalsRowFormula') a = a.replace(/\stotalsRowFunction="custom"/, '');
            return '';
          });
          return b === body ? all : `<${p}tableColumn${a}>${b}</${p}tableColumn>`;
        });
        if (tNext !== t) zip.file(realOf(rel.path), tNext);
      }
    }
  }

  // [Content_Types].xml：マクロを除いたら通常のブックに
  const ctEd = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  if (kinds.has('macro')) ctEd.xml = ctEd.xml.split(MACRO_CT).join(BOOK_CT);

  // たどれなくなった部品を消す
  const after = await reachable(zip);
  for (const p of before) {
    if (after.has(p)) continue;
    const real = realOf(p);
    zip.remove(real);
    zip.remove(relsPathOf(real));
    ctEd.removeOverride(real);
  }
  // どこからも指されていなかった部品（読み取り専用の理由になるもの）も消す。残すと作ったファイルもまた読み取り専用になる
  const ORPHAN: [IssueKind, RegExp][] = [
    ['macro', /^xl\/vbaProject\.bin$/i],
    ['chart', /^xl\/charts\//i],
    ['pivot', /^xl\/pivot(?:Tables|Cache)\//i],
    ['slicer', /^xl\/(?:slicers|slicerCaches|timelines|timelineCaches)\//i],
    ['query', /^xl\/(?:queryTables\/|connections\.xml$)/i],
  ];
  for (const f of Object.values(zip.files)) {
    if (f.dir || after.has(f.name.toLowerCase()) || /\.rels$/i.test(f.name)) continue;
    if (!ORPHAN.some(([k, re]) => kinds.has(k) && re.test(f.name))) continue;
    zip.remove(f.name);
    zip.remove(relsPathOf(f.name));
    ctEd.removeOverride(f.name);
  }
  zip.file('[Content_Types].xml', ctEd.xml);
  // 中身が無くなったフォルダの項目も消す
  const names = Object.values(zip.files).filter((f) => !f.dir).map((f) => f.name);
  for (const d of Object.values(zip.files).filter((f) => f.dir)) if (!names.some((n) => n.startsWith(d.name))) zip.remove(d.name);
  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** 取り除いたファイルの名前（元名（除去版）.xlsx。使われていれば番号を付ける）。マクロを残すブックは .xlsm のままにする */
export function removedName(fileName: string, issues: Issue[], exists: (name: string) => boolean): string {
  const ext = /\.xlsm$/i.test(fileName) && !issues.some((i) => i.kind === 'macro') ? '.xlsm' : '.xlsx';
  const base = fileName.replace(/\.[^.]+$/, '');
  for (let n = 1; ; n++) {
    const name = `${base}（除去版${n > 1 ? n : ''}）${ext}`;
    if (!exists(name)) return name;
  }
}
