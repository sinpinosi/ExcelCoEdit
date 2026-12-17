/**
 * 行・列の挿入・削除（.xlsx の中身を直接組み替える）。
 * - 入力は writeXlsx が書き出した bytes（共有数式は展開済み）。出力も bytes で、呼び出し側が書いてから開き直す
 * - 付け替えるもの：セルの番地、列幅、数式（他のシートからの参照・名前の定義も）、結合、dimension、条件付き書式、
 *   入力規則（x14 も）、ハイパーリンク、オートフィルター、選択・ウィンドウ枠、改ページ、図形の位置、テーブルの範囲、
 *   ピボットテーブルの位置と元のデータの範囲
 * - 消えた所を指す参照は #REF! にする（Excel と同じ）。calcChain は消す（Excel が開くときに作り直す）
 * - メモのあるシート・列の操作がテーブルに交わるとき・ピボットテーブル（元のデータの見出し）に交わるときなどは StructError で断る
 */
import JSZip from 'jszip';
import { colToName, nameToCol } from './addr';
import { readRels, sheetPaths } from './drawing';
import { findRefs } from './refs';
import { pivotRange } from './pivots';

export const MAX_ROW = 1048576;
export const MAX_COL = 16384;

/** 行・列の挿入（n > 0：at の前に n 本）と削除（n < 0：at から -n 本） */
export interface StructOp {
  sheet: string;
  axis: 'row' | 'col';
  at: number;
  n: number;
}

export class StructError extends Error {
  constructor(msg: string) {
    super(msg);
    this.name = 'StructError';
  }
}

export const isStructOp = (o: any): o is StructOp =>
  !!o &&
  typeof o.sheet === 'string' &&
  (o.axis === 'row' || o.axis === 'col') &&
  Number.isInteger(o.at) &&
  Number.isInteger(o.n) &&
  o.n !== 0 &&
  o.at >= 1 &&
  o.at <= (o.axis === 'row' ? MAX_ROW : MAX_COL) &&
  (o.n > 0 || o.at - o.n - 1 <= (o.axis === 'row' ? MAX_ROW : MAX_COL));

const axisMax = (op: StructOp) => (op.axis === 'row' ? MAX_ROW : MAX_COL);
const sameSheet = (a: string | undefined, b: string) => a !== undefined && a.toLowerCase() === b.toLowerCase();

/* ---------- 番号の付け替え ---------- */

/** 1本の行・列の番号。消えたら null */
export function shiftIndex(i: number, op: Pick<StructOp, 'at' | 'n' | 'axis'>): number | null {
  const max = op.axis === 'row' ? MAX_ROW : MAX_COL;
  if (i < op.at) return i;
  if (op.n > 0) return i + op.n > max ? null : i + op.n;
  const end = op.at - op.n - 1;
  if (i <= end) return null;
  return i + op.n;
}

/** 範囲 a..b（a ≤ b）。中が全部消えたら null。行・列まるごと（1..最大）は変えない */
export function shiftSpan(a: number, b: number, op: Pick<StructOp, 'at' | 'n' | 'axis'>): [number, number] | null {
  const max = op.axis === 'row' ? MAX_ROW : MAX_COL;
  if (a === 1 && b === max) return [a, b];
  if (op.n > 0) {
    const na = a >= op.at ? a + op.n : a;
    const nb = b >= op.at ? Math.min(max, b + op.n) : b;
    return na > max ? null : [na, nb];
  }
  const d = -op.n;
  const end = op.at + d - 1;
  const na = a < op.at ? a : a > end ? a - d : op.at;
  const nb = b < op.at ? b : b > end ? b - d : op.at - 1;
  return na > nb ? null : [na, nb];
}

export interface Rect {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export function shiftRect(r: Rect, op: StructOp): Rect | null {
  if (op.axis === 'row') {
    const s = shiftSpan(r.r1, r.r2, op);
    return s ? { ...r, r1: s[0], r2: s[1] } : null;
  }
  const s = shiftSpan(r.c1, r.c2, op);
  return s ? { ...r, c1: s[0], c2: s[1] } : null;
}

/* ---------- 番地の文字 ---------- */

const RANGE_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/;

export function parseRange(s: string): Rect | null {
  const m = RANGE_RE.exec(s);
  if (!m) return null;
  const ra = Number(m[2]);
  const rb = m[4] ? Number(m[4]) : ra;
  const ca = nameToCol(m[1]);
  const cb = m[3] ? nameToCol(m[3]) : ca;
  return { r1: Math.min(ra, rb), c1: Math.min(ca, cb), r2: Math.max(ra, rb), c2: Math.max(ca, cb) };
}

const addr = (r: number, c: number) => colToName(c) + r;
export const rangeText = (r: Rect) => (r.r1 === r.r2 && r.c1 === r.c2 ? addr(r.r1, r.c1) : `${addr(r.r1, r.c1)}:${addr(r.r2, r.c2)}`);

/** "A1:B2 D5" の付け替え。全部消えたら '' */
export function shiftSqref(s: string, op: StructOp): string {
  return s
    .trim()
    .split(/\s+/)
    .flatMap((p) => {
      const r = p ? parseRange(p) : null;
      if (!r) return p ? [p] : [];
      const n = shiftRect(r, op);
      return n ? [rangeText(n)] : [];
    })
    .join(' ');
}

/** 1つのセル番地。消えたら、操作した所に一番近いセル */
function shiftCellOrNear(s: string, op: StructOp): string {
  const r = parseRange(s);
  if (!r) return s;
  const n = shiftRect({ r1: r.r1, c1: r.c1, r2: r.r1, c2: r.c1 }, op);
  if (n) return addr(n.r1, n.c1);
  const max = axisMax(op);
  const at = Math.min(op.at, max);
  return op.axis === 'row' ? addr(at, r.c1) : addr(r.r1, at);
}

/* ---------- 数式 ---------- */

/** 範囲の前半・後半（: で分ける。シート名の '…' の中の : は見ない。シート名に : は使えないが念のため） */
function splitColon(t: string): string[] {
  let q = false;
  for (let i = 0; i < t.length; i++) {
    if (t[i] === "'") q = !q;
    else if (t[i] === ':' && !q) return [t.slice(0, i), t.slice(i + 1)];
  }
  return [t];
}

const PART_RE = /^((?:'(?:[^']|'')+'|[^'!]+)!)?(\$?)([A-Za-z]{1,3})?(\$?)(\d{1,7})?$/;

interface Part {
  prefix: string;
  cAbs: string;
  col?: number;
  rAbs: string;
  row?: number;
}

function parsePart(s: string): Part | null {
  const m = PART_RE.exec(s);
  if (!m || (!m[3] && !m[5])) return null;
  return { prefix: m[1] ?? '', cAbs: m[2], col: m[3] ? nameToCol(m[3]) : undefined, rAbs: m[4], row: m[5] ? Number(m[5]) : undefined };
}

// 列だけ（A:C）は $ が m[2]、行だけ（1:3）は $ が m[4] ではなく m[2] に入るので、行だけのときは付け直す
const partText = (p: Part) =>
  p.prefix + (p.col !== undefined ? p.cAbs + colToName(p.col) + (p.row !== undefined ? p.rAbs + p.row : '') : (p.cAbs || p.rAbs) + p.row);

/** 参照1つの文字を付け替える。消えたら null */
function shiftRefText(t: string, op: StructOp): string | null {
  const halves = splitColon(t).map(parsePart);
  if (halves.some((h) => !h)) return t;
  const ps = halves as Part[];
  const key = op.axis === 'row' ? 'row' : 'col';
  // その軸を持たない参照（行の操作での A:C）は変わらない
  if (ps.some((p) => p[key] === undefined)) return t;
  if (ps.length === 1) {
    const v = shiftIndex(ps[0][key]!, op);
    if (v === null) return null;
    ps[0][key] = v;
    return partText(ps[0]);
  }
  const [a, b] = ps;
  const lo = Math.min(a[key]!, b[key]!);
  const hi = Math.max(a[key]!, b[key]!);
  const s = shiftSpan(lo, hi, op);
  if (!s) return null;
  if (a[key]! <= b[key]!) [a[key], b[key]] = s;
  else [b[key], a[key]] = s;
  return `${partText(a)}:${partText(b)}`;
}

/**
 * 数式（先頭の = は無い形）の参照を付け替える。own は数式のあるシート（名前の定義は undefined）。
 * op のシートを指す参照だけを変える
 */
export function shiftFormula(f: string, own: string | undefined, op: StructOp): string {
  const text = '=' + f;
  const refs = findRefs(text);
  let out = text;
  for (let i = refs.length - 1; i >= 0; i--) {
    const r = refs[i];
    if (!sameSheet(r.sheet ?? own, op.sheet)) continue;
    const t = text.slice(r.start, r.end);
    let next = shiftRefText(t, op);
    if (next === null) {
      const m = /^((?:'(?:[^']|'')+'|[^'!:]+)!)/.exec(t);
      next = (m ? m[1] : '') + '#REF!';
    }
    if (next !== t) out = out.slice(0, r.start) + next + out.slice(r.end);
  }
  return out.slice(1);
}

/** 数式の相対参照（$ の無い行・列）を dr 行・dc 列ずらす（数式をコピーしたときと同じ）。はみ出したら #REF! */
export function moveRelative(f: string, dr: number, dc: number): string {
  if (!dr && !dc) return f;
  const text = '=' + f;
  const refs = findRefs(text);
  let out = text;
  for (let i = refs.length - 1; i >= 0; i--) {
    const r = refs[i];
    const t = text.slice(r.start, r.end);
    const halves = splitColon(t).map(parsePart);
    if (halves.some((h) => !h)) continue;
    let bad = false;
    for (const p of halves as Part[]) {
      // 行だけ（1:3）の $ は cAbs に入る
      const rAbs = p.col === undefined ? p.cAbs : p.rAbs;
      if (p.row !== undefined && !rAbs) p.row += dr;
      if (p.col !== undefined && !p.cAbs) p.col += dc;
      if ((p.row !== undefined && (p.row < 1 || p.row > MAX_ROW)) || (p.col !== undefined && (p.col < 1 || p.col > MAX_COL))) bad = true;
    }
    let next: string;
    if (bad) {
      const m = /^((?:'(?:[^']|'')+'|[^'!:]+)!)/.exec(t);
      next = (m ? m[1] : '') + '#REF!';
    } else next = (halves as Part[]).map(partText).join(':');
    if (next !== t) out = out.slice(0, r.start) + next + out.slice(r.end);
  }
  return out.slice(1);
}

/** 操作の後の番号 i が、操作の前に何番だったか（挿入された所は来ない） */
function unshiftIndex(i: number, op: StructOp): number {
  if (op.n > 0) return i >= op.at + op.n ? i - op.n : i;
  return i >= op.at ? i - op.n : i;
}

/**
 * 条件付き書式・入力規則の式は、範囲の左上のセルから見た相対参照で書く。
 * 削除で左上のセルが消えると、新しい左上（前は別のセル）から見た式に直す必要がある（Excel も同じ）。
 * 古い範囲 oldSq・新しい範囲 newSq から、式をずらす量（操作の前の番号で）を返す
 */
function anchorMove(oldSq: string, newSq: string, op: StructOp): [number, number] {
  const o = parseRange(oldSq.trim().split(/\s+/)[0] ?? '');
  const n = parseRange(newSq.trim().split(/\s+/)[0] ?? '');
  if (!o || !n) return [0, 0];
  const r = op.axis === 'row' ? unshiftIndex(n.r1, op) : n.r1;
  const c = op.axis === 'col' ? unshiftIndex(n.c1, op) : n.c1;
  return [r - o.r1, c - o.c1];
}

/* ---------- XML の小道具 ---------- */

const unesc = (s: string) =>
  s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|quot|apos|amp);/g, (_, e: string) =>
    e === 'lt' ? '<' : e === 'gt' ? '>' : e === 'quot' ? '"' : e === 'apos' ? "'" : e === 'amp' ? '&' : String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1))),
  );
const escText = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const escAttr = (s: string) => escText(s).replace(/"/g, '&quot;');

function getAttr(tag: string, name: string): string | undefined {
  const m = new RegExp(`\\s${name}="([^"]*)"`).exec(tag);
  return m ? unesc(m[1]) : undefined;
}
function setAttr(tag: string, name: string, v: string): string {
  const re = new RegExp(`(\\s${name}=")[^"]*(")`);
  return re.test(tag) ? tag.replace(re, `$1${escAttr(v)}$2`) : tag.replace(/(\/?>)$/, ` ${name}="${escAttr(v)}"$1`);
}
const delAttr = (tag: string, name: string) => tag.replace(new RegExp(`\\s${name}="[^"]*"`), '');

/** 要素（<name …/> か <name …>…</name>）を一つずつ置き換える。null を返すと消す */
function eachElem(xml: string, name: string, fn: (open: string, inner: string | null, whole: string) => string | null): string {
  const n = name.replace(':', '\\:');
  const re = new RegExp(`<${n}(?=[\\s/>])[^>]*?(?:/>|>([\\s\\S]*?)</${n}>)`, 'g');
  return xml.replace(re, (whole, inner: string | undefined) => {
    const open = /^<[^>]*>/.exec(whole)![0];
    return fn(open, inner ?? null, whole) ?? '';
  });
}

/** 入れ物（<mergeCells count=…>）の count を中身の数に合わせ、空なら入れ物ごと消す */
function fixCount(xml: string, box: string, item: string): string {
  return eachElem(xml, box, (open, inner, whole) => {
    if (inner === null) return whole;
    const n = (inner.match(new RegExp(`<${item.replace(':', '\\:')}(?=[\\s/>])`, 'g')) ?? []).length;
    if (!n) return null;
    let o = open;
    if (getAttr(o, 'count') !== undefined) o = setAttr(o, 'count', String(n));
    return o + inner + `</${box}>`;
  });
}

/** 数式を持つ要素の中身を付け替える（どのシートにもある） */
function shiftFormulasIn(xml: string, own: string, op: StructOp): string {
  // calculatedColumnFormula・totalsRowFormula はテーブルの計算列・集計行の式
  return xml.replace(/(<(f|formula|formula1|formula2|xm:f|calculatedColumnFormula|totalsRowFormula)(?=[\s>])[^>]*>)([\s\S]*?)(<\/\2>)/g, (_, open: string, _n, body: string, close: string) => {
    const f = unesc(body);
    const next = shiftFormula(f, own, op);
    return open + (next === f ? body : escText(next)) + close;
  });
}

/** 要素の中の式の相対参照をずらす（条件付き書式・入力規則の左上が変わったとき） */
function moveFormulasIn(xml: string, [dr, dc]: [number, number]): string {
  if (!dr && !dc) return xml;
  return xml.replace(/(<(formula|formula1|formula2|xm:f)(?=[\s>])[^>]*>)([\s\S]*?)(<\/\2>)/g, (_, open: string, _n, body: string, close: string) => {
    const f = unesc(body);
    const next = moveRelative(f, dr, dc);
    return open + (next === f ? body : escText(next)) + close;
  });
}

/**
 * 操作するシートの条件付き書式・入力規則で、削除で範囲の左上が消えるものは、
 * 新しい左上から見た式に直しておく（数式の付け替え shiftFormulasIn より前に、操作の前の番号で行う）
 */
export function moveRuleAnchors(xml: string, op: StructOp): string {
  let x = xml;
  for (const name of ['conditionalFormatting', 'dataValidation']) {
    x = eachElem(x, name, (open, inner, whole) => {
      const sq = getAttr(open, 'sqref');
      if (inner === null || sq === undefined) return whole;
      const v = shiftSqref(sq, op);
      return v ? open + moveFormulasIn(inner, anchorMove(sq, v, op)) + `</${name}>` : whole;
    });
  }
  for (const name of ['x14:dataValidation', 'x14:conditionalFormatting']) {
    x = eachElem(x, name, (open, inner, whole) => {
      const sq = inner && /<xm:sqref>([\s\S]*?)<\/xm:sqref>/.exec(inner)?.[1];
      if (!inner || !sq) return whole;
      const v = shiftSqref(unesc(sq), op);
      return v ? open + moveFormulasIn(inner, anchorMove(unesc(sq), v, op)) + `</${name}>` : whole;
    });
  }
  return x;
}

/* ---------- シート ---------- */

function shiftSheetData(xml: string, op: StructOp): string {
  return xml.replace(/<sheetData(?=[\s>])[^>]*>([\s\S]*?)<\/sheetData>/, (whole, inner: string) => {
    const open = /^<sheetData[^>]*>/.exec(whole)![0];
    const rows = eachElem(inner, 'row', (rowOpen, rowInner) => {
      let ro = delAttr(rowOpen, 'spans');
      const r = Number(getAttr(ro, 'r'));
      let rr = r;
      if (op.axis === 'row' && r) {
        const v = shiftIndex(r, op);
        if (v === null) return null;
        rr = v;
        ro = setAttr(ro, 'r', String(rr));
      }
      if (rowInner === null) return ro;
      const cells = eachElem(rowInner, 'c', (cOpen, cInner) => {
        const ref = getAttr(cOpen, 'r');
        let co = cOpen;
        if (ref) {
          const p = parseRange(ref);
          if (p) {
            let col = p.c1;
            if (op.axis === 'col') {
              const v = shiftIndex(col, op);
              if (v === null) return null;
              col = v;
            }
            co = setAttr(co, 'r', addr(rr, col));
          }
        }
        // 配列数式・共有数式の範囲
        const body = cInner === null ? null : cInner.replace(/<f(?=[\s/>])[^>]*>/g, (fOpen) => {
          const fr = getAttr(fOpen, 'ref');
          return fr ? setAttr(fOpen, 'ref', shiftSqref(fr, op) || addr(rr, 1)) : fOpen;
        });
        return body === null ? co : co + body + '</c>';
      });
      return ro.replace(/\/>$/, '>') + cells + '</row>';
    });
    return open + rows + '</sheetData>';
  });
}

function shiftCols(xml: string, op: StructOp): string {
  if (op.axis !== 'col') return xml;
  const out = eachElem(xml, 'col', (open) => {
    const min = Number(getAttr(open, 'min'));
    const max = Number(getAttr(open, 'max'));
    if (!min || !max) return open;
    let s: [number, number] | null;
    if (op.n > 0) {
      // 範囲の途中に入れた列は、その範囲の幅になる（col 要素を分けない）
      s = min >= op.at ? [min + op.n, max + op.n] : max >= op.at ? [min, max + op.n] : [min, max];
      if (s[0] > MAX_COL) return null;
      s[1] = Math.min(MAX_COL, s[1]);
    } else s = shiftSpan(min, max, op);
    if (!s) return null;
    return setAttr(setAttr(open, 'min', String(s[0])), 'max', String(s[1]));
  });
  return out.replace(/<cols>\s*<\/cols>/, '');
}

function shiftBreaks(xml: string, op: StructOp): string {
  const box = op.axis === 'row' ? 'rowBreaks' : 'colBreaks';
  return eachElem(xml, box, (open, inner) => {
    if (inner === null) return open;
    const items = eachElem(inner, 'brk', (b) => {
      const id = Number(getAttr(b, 'id'));
      if (!id) return b;
      const v = shiftIndex(id, op);
      return v === null ? null : setAttr(b, 'id', String(v));
    });
    const n = (items.match(/<brk(?=[\s/>])/g) ?? []).length;
    if (!n) return null;
    const manual = (items.match(/<brk(?=[\s/>])[^>]*\sman="(1|true)"/g) ?? []).length;
    let o = open;
    if (getAttr(o, 'count') !== undefined) o = setAttr(o, 'count', String(n));
    if (getAttr(o, 'manualBreakCount') !== undefined) o = setAttr(o, 'manualBreakCount', String(manual));
    return o + items + `</${box}>`;
  });
}

function shiftAutoFilter(xml: string, op: StructOp): string {
  return eachElem(xml, 'autoFilter', (open, inner) => {
    const ref = getAttr(open, 'ref');
    const r = ref ? parseRange(ref) : null;
    if (!r) return open + (inner === null ? '' : inner + '</autoFilter>');
    const n = shiftRect(r, op);
    if (!n) return null;
    const o = setAttr(open, 'ref', rangeText(n));
    if (inner === null) return o;
    let body = inner;
    if (op.axis === 'col') {
      body = eachElem(body, 'filterColumn', (fo, fi) => {
        const id = Number(getAttr(fo, 'colId'));
        const v = shiftIndex(r.c1 + id, op);
        if (v === null) return null;
        const nfo = setAttr(fo, 'colId', String(v - n.c1));
        return fi === null ? nfo : nfo + fi + '</filterColumn>';
      });
    }
    body = eachElem(body, 'sortState', (so, si) => {
      const sr = getAttr(so, 'ref');
      const nso = sr ? setAttr(so, 'ref', shiftSqref(sr, op) || rangeText(n)) : so;
      if (si === null) return nso;
      const sb = eachElem(si, 'sortCondition', (co, ci) => {
        const cr = getAttr(co, 'ref');
        if (!cr) return co + (ci === null ? '' : ci + '</sortCondition>');
        const v = shiftSqref(cr, op);
        if (!v) return null;
        const nco = setAttr(co, 'ref', v);
        return ci === null ? nco : nco + ci + '</sortCondition>';
      });
      return nso + sb + '</sortState>';
    });
    return o + body + '</autoFilter>';
  });
}

/** 操作するシートの XML（数式はここでは触らない） */
export function shiftTargetSheet(xml: string, op: StructOp): string {
  let x = shiftSheetData(xml, op);
  x = shiftCols(x, op);
  x = eachElem(x, 'dimension', (open) => {
    const ref = getAttr(open, 'ref');
    return ref ? setAttr(open, 'ref', shiftSqref(ref, op) || 'A1') : open;
  });
  // 結合：消えたもの・1セルになったものは外す
  x = eachElem(x, 'mergeCell', (open) => {
    const ref = getAttr(open, 'ref');
    const r = ref ? parseRange(ref) : null;
    if (!r) return open;
    const n = shiftRect(r, op);
    if (!n || (n.r1 === n.r2 && n.c1 === n.c2)) return null;
    return setAttr(open, 'ref', rangeText(n));
  });
  x = fixCount(x, 'mergeCells', 'mergeCell');
  // sqref を持つもの：範囲が全部消えたら要素ごと消す
  for (const name of ['conditionalFormatting', 'dataValidation', 'protectedRange', 'ignoredError']) {
    x = eachElem(x, name, (open, inner) => {
      const sq = getAttr(open, 'sqref');
      if (sq === undefined) return open + (inner === null ? '' : inner + `</${name}>`);
      const v = shiftSqref(sq, op);
      if (!v) return null;
      const o = setAttr(open, 'sqref', v);
      return inner === null ? o : o + inner + `</${name}>`;
    });
  }
  x = fixCount(x, 'dataValidations', 'dataValidation');
  x = fixCount(x, 'protectedRanges', 'protectedRange');
  x = fixCount(x, 'ignoredErrors', 'ignoredError');
  // x14 の入力規則・条件付き書式（範囲は <xm:sqref>）
  for (const name of ['x14:dataValidation', 'x14:conditionalFormatting']) {
    x = eachElem(x, name, (open, inner, whole) => {
      if (inner === null) return whole;
      let gone = false;
      const body = inner.replace(/(<xm:sqref>)([\s\S]*?)(<\/xm:sqref>)/, (_, a: string, s: string, b: string) => {
        const v = shiftSqref(unesc(s), op);
        if (!v) gone = true;
        return a + escText(v) + b;
      });
      return gone ? null : open + body + `</${name}>`;
    });
  }
  x = fixCount(x, 'x14:dataValidations', 'x14:dataValidation');
  x = fixCount(x, 'x14:conditionalFormattings', 'x14:conditionalFormatting');
  // 中身が空になった拡張（<ext>）は消す
  x = x.replace(/<ext(?=[\s>])[^>]*>\s*<\/ext>/g, '').replace(/<extLst>\s*<\/extLst>/g, '');
  x = eachElem(x, 'hyperlink', (open) => {
    const ref = getAttr(open, 'ref');
    if (!ref) return open;
    const v = shiftSqref(ref, op);
    return v ? setAttr(open, 'ref', v) : null;
  });
  x = x.replace(/<hyperlinks>\s*<\/hyperlinks>/, '');
  x = shiftAutoFilter(x, op);
  x = eachElem(x, 'selection', (open) => {
    let o = open;
    const ac = getAttr(o, 'activeCell');
    if (ac) o = setAttr(o, 'activeCell', shiftCellOrNear(ac, op));
    const sq = getAttr(o, 'sqref');
    if (sq) o = setAttr(o, 'sqref', shiftSqref(sq, op) || getAttr(o, 'activeCell') || 'A1');
    return o;
  });
  x = eachElem(x, 'pane', (open) => {
    let o = open;
    const t = getAttr(o, 'topLeftCell');
    if (t) o = setAttr(o, 'topLeftCell', shiftCellOrNear(t, op));
    // ウィンドウ枠の固定：固定した行・列の中で挿入・削除したら、固定する本数も増減させる
    // （分割（split）の ySplit・xSplit は長さなので変えない。全部消えるときは1本残す）
    const state = getAttr(o, 'state');
    const key = op.axis === 'row' ? 'ySplit' : 'xSplit';
    const k = Number(getAttr(o, key));
    if ((state === 'frozen' || state === 'frozenSplit') && Number.isInteger(k) && k > 0) {
      let nk = k;
      if (op.n > 0) {
        if (op.at <= k) nk = k + op.n;
      } else {
        const end = op.at - op.n - 1;
        nk = k - Math.max(0, Math.min(end, k) - op.at + 1);
      }
      nk = Math.min(Math.max(nk, 1), axisMax(op) - 1);
      o = setAttr(o, key, String(nk));
      // スクロールする側の左上は固定した所より後ろにする（削除で固定の中へ寄ったときなど）
      const tl = parseRange(getAttr(o, 'topLeftCell') ?? '');
      if (tl) {
        const r = op.axis === 'row' ? Math.max(tl.r1, nk + 1) : tl.r1;
        const c = op.axis === 'col' ? Math.max(tl.c1, nk + 1) : tl.c1;
        o = setAttr(o, 'topLeftCell', addr(r, c));
      }
    }
    return o;
  });
  x = shiftBreaks(x, op);
  return x;
}

/* ---------- 図形 ---------- */

/** 図形の XML の from・to（0始まりの行・列）を付け替える */
export function shiftDrawingXml(xml: string, op: StructOp): string {
  const tag = op.axis === 'row' ? 'row' : 'col';
  return xml.replace(/<((?:\w+:)?)(from|to)>([\s\S]*?)<\/\1\2>/g, (whole, p: string, which: string, inner: string) => {
    const re = new RegExp(`(<${p}${tag}>)(\\d+)(</${p}${tag}>)`);
    const m = re.exec(inner);
    if (!m) return whole;
    const i = Number(m[2]) + 1;
    const v = shiftIndex(i, op);
    let body: string;
    if (v === null) {
      // 消えた行・列にかかる端は、消した所の始まりへ寄せる（位置のずれは 0）
      const at = Math.min(op.at, axisMax(op)) - 1;
      body = inner.replace(re, `$1${at}$3`).replace(new RegExp(`(<${p}${tag}Off>)-?\\d+(</${p}${tag}Off>)`), '$10$2');
    } else body = inner.replace(re, `$1${v - 1}$3`);
    return `<${p}${which}>${body}</${p}${which}>`;
  });
}

/**
 * グラフの XML の参照（c:f・c15:f・chartEx の cx:f dir="row"、フィルタで隠した系列の c15:sqref）を付け替える。
 * 閉じタグは開きタグと同じ名前のときだけ（後方参照はエディタで化けるので、関数の中で比べる）
 */
export function shiftChartRefs(xml: string, op: StructOp): string {
  return xml.replace(/<((?:[\w.-]+:)?(?:f|sqref))((?:\s[^>]*)?)>([^<]*)<\/((?:[\w.-]+:)?(?:f|sqref))>/g, (whole, open: string, attrs: string, body: string, close: string) => {
    if (open !== close || attrs.trimEnd().endsWith('/')) return whole;
    const f = unesc(body);
    const next = shiftFormula(f, undefined, op);
    return next === f ? whole : `<${open}${attrs}>${escText(next)}</${close}>`;
  });
}

/* ---------- ブック ---------- */

const isType = (t: string, kind: string) => new RegExp(`/relationships/${kind}$`).test(t);

/**
 * 行・列を挿入・削除した .xlsx を返す。できないときは StructError。
 * 入力は writeXlsx が書いた bytes（共有数式を展開済み）
 */
export async function applyStruct(bytes: Uint8Array, op: StructOp): Promise<Uint8Array> {
  if (!isStructOp(op)) throw new StructError('行・列の指定が正しくありません');
  const zip = await JSZip.loadAsync(bytes);
  const paths = await sheetPaths(zip);
  const target = [...paths.keys()].find((n) => sameSheet(n, op.sheet));
  if (!target) throw new StructError(`シート「${op.sheet}」が見つかりません`);
  const targetPath = paths.get(target)!;
  const rels = await readRels(zip, targetPath);
  const word = op.axis === 'row' ? '行' : '列';
  const verb = op.n > 0 ? '挿入' : '削除';
  if (rels.some((r) => isType(r.type, 'comments') || isType(r.type, 'threadedComment'))) {
    throw new StructError(`メモ（コメント）のあるシートでは${word}の${verb}はできません（Excel で行ってください）`);
  }
  // テーブル
  const tables: { path: string; xml: string }[] = [];
  for (const r of rels.filter((r) => isType(r.type, 'table'))) {
    const xml = await zip.file(r.path)?.async('string');
    if (xml) tables.push({ path: r.path, xml });
  }
  for (const t of tables) {
    const ref = getAttr(/<table(?=[\s>])[^>]*>/.exec(t.xml)?.[0] ?? '', 'ref');
    const r = ref ? parseRange(ref) : null;
    if (!r) continue;
    const name = getAttr(/<table(?=[\s>])[^>]*>/.exec(t.xml)![0], 'displayName') ?? '';
    if (op.axis === 'col') {
      const hit = op.n > 0 ? op.at > r.c1 && op.at <= r.c2 : op.at <= r.c2 && op.at - op.n - 1 >= r.c1;
      if (hit) throw new StructError(`テーブル「${name}」に交わる列の${verb}はできません（Excel で行ってください）`);
    } else if (op.n < 0) {
      const end = op.at - op.n - 1;
      const head = /<table(?=[\s>])[^>]*>/.exec(t.xml)![0];
      const totals = Number(getAttr(head, 'totalsRowCount') ?? 0) || 0;
      const hdr = getAttr(head, 'headerRowCount') === '0' ? 0 : 1;
      if (hdr && op.at <= r.r1 && end >= r.r1) throw new StructError(`テーブル「${name}」の見出しの行は削除できません（Excel で行ってください）`);
      // 集計行を消すと、テーブルの範囲と集計行の印が食い違って Excel で開けなくなる
      if (totals > 0 && op.at <= r.r2 && end >= r.r2 - totals + 1) throw new StructError(`テーブル「${name}」の集計行は削除できません（Excel で行ってください）`);
      // データ行が全部消えると、見出しだけのテーブルになって Excel で開けなくなる
      const d1 = r.r1 + hdr;
      const d2 = r.r2 - totals;
      if (d1 <= d2 && op.at <= d1 && end >= d2) throw new StructError(`テーブル「${name}」のデータ行をすべて削除することはできません（Excel で行ってください）`);
    }
  }
  // ピボットテーブル：範囲（ページフィールドを含む）に交わる操作は断り、外ならずらす
  const end = op.at - op.n - 1;
  const crosses = (a: number, b: number) => (op.n > 0 ? op.at > a && op.at <= b : op.at <= b && end >= a);
  const pivots: { path: string; xml: string }[] = [];
  for (const r of rels.filter((r) => isType(r.type, 'pivotTable'))) {
    const xml = await zip.file(r.path)?.async('string');
    const p = xml ? pivotRange(xml) : undefined;
    if (!xml || !p) continue;
    if (op.axis === 'row' ? crosses(p.r1, p.r2) : crosses(p.c1, p.c2)) {
      throw new StructError(`ピボットテーブル「${p.name}」に交わる${word}の${verb}はできません（Excel で行ってください）`);
    }
    pivots.push({ path: r.path, xml });
  }
  // このシートの範囲を元のデータにするピボットのキャッシュ。見出しの行・列の並びが変わる操作は断る
  const caches: { path: string; xml: string }[] = [];
  for (const r of (await readRels(zip, 'xl/workbook.xml')).filter((r) => isType(r.type, 'pivotCacheDefinition'))) {
    const xml = await zip.file(r.path)?.async('string');
    const ws = xml ? /<(?:[\w.-]+:)?worksheetSource(?=[\s/>])[^>]*>/.exec(xml)?.[0] : undefined;
    const ref = ws ? getAttr(ws, 'ref') : undefined;
    const src = ref ? parseRange(ref) : null;
    if (!xml || !ws || !src || !sameSheet(getAttr(ws, 'sheet'), target)) continue;
    const what = `ピボットテーブルの元のデータ（${ref}）`;
    if (op.axis === 'col') {
      if (crosses(src.c1, src.c2)) throw new StructError(`${what}に交わる列の${verb}はできません（Excel で行ってください）`);
    } else if (op.n < 0) {
      if (op.at <= src.r1 && end >= src.r1) throw new StructError(`${what}の見出しの行は削除できません（Excel で行ってください）`);
      if (src.r2 > src.r1 && op.at <= src.r1 + 1 && end >= src.r2) throw new StructError(`${what}のデータ行をすべて削除することはできません（Excel で行ってください）`);
    }
    caches.push({ path: r.path, xml });
  }
  // 挿入で押し出されてはみ出すセルがあれば断る
  const sheetXml = (await zip.file(targetPath)?.async('string')) ?? '';
  if (op.n > 0) {
    const max = axisMax(op);
    const dim = parseRange((getAttr(/<dimension[^>]*>/.exec(sheetXml)?.[0] ?? '', 'ref') ?? '').split(':').pop() ?? '');
    const last = dim ? (op.axis === 'row' ? dim.r2 : dim.c2) : 0;
    if (last >= op.at && last + op.n > max) throw new StructError(`表の端からはみ出すデータがあるため、${word}を挿入できません`);
  }

  // 各シート：数式（他のシートからの参照も）。操作するシートは番地も
  for (const [name, path] of paths) {
    const f = zip.file(path);
    if (!f) continue;
    let xml = path === targetPath ? moveRuleAnchors(sheetXml, op) : await f.async('string');
    xml = shiftFormulasIn(xml, name, op);
    if (path === targetPath) xml = shiftTargetSheet(xml, op);
    zip.file(path, xml);
  }
  // 図形
  for (const r of rels.filter((r) => isType(r.type, 'drawing'))) {
    const xml = await zip.file(r.path)?.async('string');
    if (xml) zip.file(r.path, shiftDrawingXml(xml, op));
  }
  // グラフの参照（c:f。シート名の付いた式なので、どのシートのグラフでもこのシートを指す所だけ変わる）
  for (const f of Object.values(zip.files)) {
    if (f.dir || !/^xl\/charts\/[^/]+\.xml$/i.test(f.name)) continue;
    const xml = await f.async('string');
    const next = shiftChartRefs(xml, op);
    if (next !== xml) zip.file(f.name, next);
  }
  // テーブルの範囲（行の操作のみ。列はテーブルの外だけを許しているので、ずらすだけ）
  for (const t of tables) {
    let xml = t.xml;
    xml = xml.replace(/<(table|autoFilter|sortState|sortCondition)(?=[\s/>])[^>]*>/g, (open) => {
      const ref = getAttr(open, 'ref');
      return ref ? setAttr(open, 'ref', shiftSqref(ref, op) || ref) : open;
    });
    xml = shiftFormulasIn(xml, target, op);
    zip.file(t.path, xml);
  }
  // ピボットテーブルの位置と、元のデータの範囲（交わるものは上で断っているので、ずらすか広げるだけ）
  for (const p of pivots) {
    zip.file(p.path, p.xml.replace(/<(?:[\w.-]+:)?location(?=[\s/>])[^>]*>/, (open) => {
      const ref = getAttr(open, 'ref');
      return ref ? setAttr(open, 'ref', shiftSqref(ref, op) || ref) : open;
    }));
  }
  for (const c of caches) {
    zip.file(c.path, c.xml.replace(/<(?:[\w.-]+:)?worksheetSource(?=[\s/>])[^>]*>/, (open) => {
      const ref = getAttr(open, 'ref');
      return ref ? setAttr(open, 'ref', shiftSqref(ref, op) || ref) : open;
    }));
  }
  // 他のシートのテーブルの計算列・集計行の式（このシートを指す参照だけ変わる）
  for (const [name, path] of paths) {
    if (path === targetPath) continue;
    for (const r of (await readRels(zip, path)).filter((r) => isType(r.type, 'table'))) {
      const xml = await zip.file(r.path)?.async('string');
      if (xml) zip.file(r.path, shiftFormulasIn(xml, name, op));
    }
  }
  // 名前の定義
  const wbFile = zip.file('xl/workbook.xml');
  if (wbFile) {
    let wb = await wbFile.async('string');
    wb = wb.replace(/(<definedName(?=[\s>])[^>]*>)([\s\S]*?)(<\/definedName>)/g, (_, o: string, body: string, c: string) => {
      const f = unesc(body);
      const next = shiftFormula(f, undefined, op);
      return o + (next === f ? body : escText(next)) + c;
    });
    zip.file('xl/workbook.xml', wb);
  }
  await dropCalcChain(zip);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function dropCalcChain(zip: JSZip) {
  if (!zip.file('xl/calcChain.xml')) return;
  zip.remove('xl/calcChain.xml');
  const ct = await zip.file('[Content_Types].xml')?.async('string');
  if (ct) zip.file('[Content_Types].xml', ct.replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, ''));
  const rels = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (rels) zip.file('xl/_rels/workbook.xml.rels', rels.replace(/<Relationship[^>]*Target="[^"]*calcChain\.xml"[^>]*\/>/, ''));
}

/* ---------- 開いたまま持っている番地の付け替え（ops・保存待ちの変更） ---------- */

/** セル1つ。消えたら null */
export function shiftCell(op: StructOp, sheet: string, row: number, col: number): { row: number; col: number } | null {
  if (!sameSheet(sheet, op.sheet)) return { row, col };
  if (op.axis === 'row') {
    const r = shiftIndex(row, op);
    return r === null ? null : { row: r, col };
  }
  const c = shiftIndex(col, op);
  return c === null ? null : { row, col: c };
}

/** 1本の行（axis='row'）か列の番号。別の軸・別のシートの操作では変えない。消えたら null */
export function shiftLine(op: StructOp, sheet: string, axis: 'row' | 'col', i: number): number | null {
  if (!sameSheet(sheet, op.sheet) || op.axis !== axis) return i;
  return shiftIndex(i, op);
}

/** 入力の文字（= で始まる数式なら参照を付け替える） */
export function shiftInput(op: StructOp, own: string, input: string): string {
  return input.startsWith('=') ? '=' + shiftFormula(input.slice(1), own, op) : input;
}

/** 図形のアンカー1つ（row・col は 1 始まり）。消えた行・列にかかる端は、消した所の始まりへ寄せる（XML の付け替えと同じ） */
function shiftAnchor<A extends { row: number; col: number; dx: number; dy: number }>(a: A, op: StructOp): A {
  const key = op.axis === 'row' ? 'row' : 'col';
  const v = shiftIndex(a[key], op);
  if (v !== null) return { ...a, [key]: v };
  const at = Math.min(op.at, axisMax(op));
  return { ...a, [key]: at, [op.axis === 'row' ? 'dy' : 'dx']: 0 };
}

/** 図形の位置。図形は消さない（Excel と同じく、消した所に寄せて残す） */
export function shiftShape<S extends { from: { row: number; col: number; dx: number; dy: number }; to: { row: number; col: number; dx: number; dy: number } }>(
  op: StructOp,
  sheet: string,
  s: S,
): S {
  if (!sameSheet(sheet, op.sheet)) return s;
  return { ...s, from: shiftAnchor(s.from, op), to: shiftAnchor(s.to, op) };
}

/** 入力規則（範囲と式）。own は規則のあるシート。範囲が全部消えたら null */
export function shiftRule<R extends { sqref: string; formula?: string }>(op: StructOp, own: string, r: R): R | null {
  let out = r;
  let f = r.formula;
  if (sameSheet(own, op.sheet)) {
    const sq = shiftSqref(r.sqref, op);
    if (!sq) return null;
    out = { ...out, sqref: sq };
    // 左上が消えたら、新しい左上から見た式にする（moveRuleAnchors と同じ。付け替えより前に行う）
    if (f !== undefined) f = moveRelative(f, ...anchorMove(r.sqref, sq, op));
  }
  // リストの '"a,b"' のような文字は参照を持たないので、そのまま返る
  if (f !== undefined) out = { ...out, formula: shiftFormula(f, own, op) };
  return out;
}
