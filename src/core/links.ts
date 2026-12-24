/**
 * セルに付いたリンク（<hyperlink>。HYPERLINK 関数ではないもの）。
 * ExcelJS は、同じファイルの中へのリンク・複数のセルにまたがるリンク・空のセルのリンク・説明文を落とし、
 * 数式や数値のセルに付いていると中身を文字に変えてしまう（数式が消える）。
 * そのため ExcelJS には読ませず、元の要素を取っておいて保存のときに書き戻す。
 */
import type ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type { Rect } from './cellMerge';
import { parseXml, relsPathOf, sheetPaths } from './drawing';
import { type CellLink, type Workbook, Sheet } from './model';
import { type Rel, escAttr, freeRelId, rawRels, relTag, relsXml } from './parts';
import { parseSqref } from './validation';

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** これより広い範囲（列全体など）のリンクは、セルごとには持たない（残すだけ。画面では開けない） */
const MAX_CELLS = 10_000;

interface KeptLink {
  ref: string;
  link: CellLink;
  rel?: Rel;
  /** location・tooltip・display */
  attrs: [string, string][];
}

/** 保存用のブック → 元のファイルのリンク（ブックを元の .xlsx から作り直すと、一緒に入れ替わる） */
const linksOf = new WeakMap<ExcelJS.Workbook, Map<string, KeptLink[]>>();

const isHyperlinkFn = (f: string | undefined) => /^=?\s*HYPERLINK\s*\(/i.test(f ?? '');

/**
 * リンクがまだ付いているか。Excel と同じく、書き換えただけなら残り、付いたセルのどれかの中身が無くなったら（結合で消えたときも）丸ごと外れる。
 * HYPERLINK 関数に替えたときも、行き先が2つにならないように外す。
 * 消した操作を覚えるのではなく今の中身で決めるので、元に戻したとき・保存に失敗したときも食い違わない。
 * now はセルの今の中身（空なら undefined）
 */
export function linkAlive(link: CellLink, now: (row: number, col: number) => { f?: string } | undefined): boolean {
  for (const [k, was] of link.cells) {
    const { row, col } = Sheet.at(k);
    const c = now(row, col);
    // 元から空のセルは、空のままでも外れたことにしない
    if (c ? was !== 'fn' && isHyperlinkFn(c.f) : was !== 'empty') return false;
  }
  return true;
}

/** 画面のシートのセルの中身（linkAlive に渡す） */
export const sheetContent = (sh: Sheet) => (row: number, col: number) => {
  const c = sh.get(row, col);
  return c && (c.f || c.v !== null) ? c : undefined;
};

/** 元のファイルのリンクを読み、画面用（Sheet.links）と書き戻し用に分けて持つ */
export async function readLinks(bytes: Uint8Array, wb: Workbook, book: ExcelJS.Workbook): Promise<void> {
  const zip = await JSZip.loadAsync(bytes);
  const kept = new Map<string, KeptLink[]>();
  for (const [name, path] of await sheetPaths(zip)) {
    const xml = await zip.file(path)?.async('string');
    const sh = wb.sheet(name);
    if (!sh || !xml || !/<(?:[\w.-]+:)?hyperlinks[\s>]/.test(xml)) continue;
    const nodes = (parseXml(xml).children.find((c) => c.local === 'worksheet')?.children ?? []).filter((c) => c.local === 'hyperlinks').flatMap((c) => c.children);
    const rels = new Map((await rawRels(zip, path)).map((r) => [r.id, r]));
    const merges = sh.merges.flatMap(parseSqref);
    const list: KeptLink[] = [];
    for (const n of nodes) {
      if (n.local !== 'hyperlink' || !n.attrs.ref) continue;
      const rid = Object.entries(n.attrs).find(([k]) => k.endsWith(':id') && !k.startsWith('xmlns'))?.[1];
      const rel = rid ? rels.get(rid) : undefined;
      const { tooltip } = n.attrs;
      // ExcelJS は「#S!B6」の形の行き先を、rel と location の両方に同じ文字で書く（前の版のツールで保存したファイル）
      const location = n.attrs.location === rel?.target ? undefined : n.attrs.location;
      if (!rel && !location) continue; // 行き先が無い
      const link: CellLink = { url: (rel?.target ?? '') + (location ? `#${location}` : ''), ...(tooltip ? { tip: tooltip } : {}), cells: new Map() };
      const content = sheetContent(sh);
      for (const k of cellsOf(parseSqref(n.attrs.ref), merges)) {
        const { row, col } = Sheet.at(k);
        sh.links.set(k, link);
        const c = content(row, col);
        link.cells.set(k, !c ? 'empty' : isHyperlinkFn(c.f) ? 'fn' : 'value');
      }
      list.push({ ref: n.attrs.ref, link, rel, attrs: Object.entries({ location, tooltip, display: n.attrs.display }).filter((e): e is [string, string] => e[1] !== undefined) });
    }
    if (list.length) kept.set(name, list);
  }
  linksOf.set(book, kept);
}

/** 画面用のリンクを、同じ形のブックから写す */
export function copyLinks(from: Workbook, to: Workbook): void {
  for (const sh of to.sheets) sh.links = from.sheet(sh.name)?.links ?? sh.links;
}

/** 範囲のセル。結合したセルは左上だけ */
function cellsOf(rects: Rect[], merges: Rect[]): number[] {
  if (rects.reduce((n, r) => n + (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1), 0) > MAX_CELLS) return [];
  const out: number[] = [];
  for (const a of rects) {
    const near = merges.filter((m) => m.r1 <= a.r2 && m.r2 >= a.r1 && m.c1 <= a.c2 && m.c2 >= a.c1);
    for (let r = a.r1; r <= a.r2; r++) {
      for (let c = a.c1; c <= a.c2; c++) {
        if (!near.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2 && (r !== m.r1 || c !== m.c1))) out.push(Sheet.key(r, c));
      }
    }
  }
  return out;
}

/** hyperlinks より後に来る、worksheet 直下の要素 */
const AFTER = new Set(['printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);
/** 属性の値。改行・タブはそのまま書くと、読むときに空白になる */
const attr = (s: string) => escAttr(s).replace(/[\t\n\r]/g, (c) => `&#${c.charCodeAt(0)};`);

/** 取っておいたリンクを書き戻す（ExcelJS には書かせていない） */
export async function restoreLinks(bytes: Uint8Array, book: ExcelJS.Workbook): Promise<Uint8Array> {
  const kept = linksOf.get(book);
  if (!kept?.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const paths = await sheetPaths(zip);
  for (const [name, all] of kept) {
    const ws = book.getWorksheet(name);
    const list = all.filter((l) =>
      linkAlive(l.link, (row, col) => {
        const c = ws?.findCell(row, col);
        // 結合の中のセルは、値を読むと左上のセルの値が返る
        return !c || c.value === null || (c.isMerged && c.master !== c) ? undefined : { f: c.formula };
      }),
    );
    const path = paths.get(name);
    const xml = path ? await zip.file(path)?.async('string') : undefined;
    if (!path || !xml || !list.length) continue;
    const rels = await rawRels(zip, path);
    const used = new Set(rels.map((r) => r.id));
    const add: string[] = [];
    const tags = list.map((l) => {
      let id = '';
      if (l.rel) {
        id = freeRelId(used);
        add.push(relTag(id, `${R_NS}/hyperlink`, l.rel.target, l.rel.external));
      }
      return `<hyperlink ref="${attr(l.ref)}"${id ? ` xmlns:r="${R_NS}" r:id="${id}"` : ''}${l.attrs.map(([k, v]) => ` ${k}="${attr(v)}"`).join('')}/>`;
    });
    const next = parseXml(xml).children.find((c) => c.local === 'worksheet')?.children.find((c) => AFTER.has(c.local));
    const at = next ? next.start : xml.lastIndexOf('</');
    zip.file(path, `${xml.slice(0, at)}<hyperlinks>${tags.join('')}</hyperlinks>${xml.slice(at)}`);
    if (add.length) zip.file(relsPathOf(path), relsXml([...rels.map((r) => relTag(r.id, r.type, r.target, r.external)), ...add]));
  }
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
