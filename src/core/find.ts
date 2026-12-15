/**
 * 検索・置換（Excel の Ctrl+F・Ctrl+H と同じ考え方）。
 * - ワイルドカード：* は任意の文字列、? は任意の1文字、~*・~?・~~ はその文字そのもの
 * - 大文字と小文字・半角と全角は、指定しなければ区別しない（英数字・記号・空白の全角と半角）
 * - 「セル内容が完全に同一」なら、セルの文字全体が一致するものだけ
 * - 探す順は Excel の「行」と同じ（シートの順 → 行 → 列）。図形はそのシートのセルの後に、重なりの順で
 */
import { formatNumber } from './format';
import { type Cell, type Sheet, type Workbook, cellToInput, inputAsDate } from './model';

export interface FindOpts {
  query: string;
  matchCase?: boolean;
  wholeCell?: boolean;
  /** 半角と全角を区別する */
  matchWidth?: boolean;
}

export interface Matcher {
  test(text: string): boolean;
  /** 一致した所をすべて置き換えた文字（完全一致なら全体を置き換える） */
  replace(text: string, to: string): string;
}

/** 全角の英数字・記号・空白を半角に（文字数は変えない。一致した位置を元の文字に当てはめるため） */
export function foldWidth(s: string): string {
  return s.replace(/[！-～　]/g, (c) => (c === '　' ? ' ' : String.fromCharCode(c.charCodeAt(0) - 0xfee0)));
}

const ANY = '[\\s\\S]*';
const reEscape = (c: string) => (/[\\^$.*+?()[\]{}|/]/.test(c) ? '\\' + c : c);

/** 検索する文字列を正規表現にする（空なら null） */
export function compileFind(o: FindOpts): Matcher | null {
  const q = o.query;
  if (!q) return null;
  const fold = o.matchWidth ? (s: string) => s : foldWidth;
  const parts: string[] = [];
  for (let i = 0; i < q.length; i++) {
    const ch = q[i];
    if (ch === '~' && i + 1 < q.length && '*?~'.includes(q[i + 1])) parts.push(reEscape(q[++i]));
    else if (ch === '*') parts.push(ANY);
    else if (ch === '?') parts.push('[\\s\\S]');
    else parts.push(reEscape(fold(ch)));
  }
  const src = parts.join('');
  // 部分一致の判定では、先頭と末尾の * は意味がない（外さないと、長い文字で一致の試行が文字数の2乗に増える）
  let a = 0;
  let b = parts.length;
  while (a < b && parts[a] === ANY) a++;
  while (b > a && parts[b - 1] === ANY) b--;
  const flags = 'u' + (o.matchCase ? '' : 'i');
  const one = new RegExp(o.wholeCell ? `^(?:${src})$` : parts.slice(a, b).join(''), flags);
  const all = new RegExp(src, flags + 'g');
  return {
    test: (text) => text !== '' && one.test(fold(text)),
    replace(text, to) {
      if (text === '') return text;
      const hay = fold(text);
      if (o.wholeCell) return one.test(hay) ? to : text;
      all.lastIndex = 0;
      let out = '';
      let last = 0;
      for (let m = all.exec(hay); m; m = all.exec(hay)) {
        // 長さ0の一致（"*" だけで空の所など）は置き換えない
        if (!m[0].length) {
          all.lastIndex++;
          continue;
        }
        out += text.slice(last, m.index) + to;
        last = m.index + m[0].length;
      }
      return last ? out + text.slice(last) : text;
    },
  };
}

/** 見つかった所（セルか図形） */
export type FindHit = { sheet: string; row: number; col: number } | { sheet: string; shape: string };
export const isShapeHit = (h: FindHit): h is { sheet: string; shape: string } => 'shape' in h;

/** 数式バーに出す文字（数式は =…、日付は yyyy/m/d） */
export const inputText = (cell: Cell | undefined) => cellToInput(cell, (v, f) => formatNumber(v, f));

const isText = (cell: Cell | undefined): cell is Cell & { v: string } => !!cell && !cell.f && typeof cell.v === 'string';

/**
 * 検索の「数式」と置換が相手にする文字。数式バーの文字と同じだが、文字列のセルは先頭の ' を付けない生の値
 * （Excel も ' は探さない。' を含めると '001 の ' に一致したり、置き換えで ' が消えて数値になったりする）
 */
export const searchText = (cell: Cell | undefined) => (isText(cell) ? cell.v : inputText(cell));

/**
 * セルを置き換えた後に入力する文字。undefined は変わらない、'skip' は置き換えると壊れるので置き換えない
 * （時刻を含む日付は数式バーに日付だけが出るので、置き換えると時刻が消える）
 */
export function replaceInput(cell: Cell | undefined, m: Matcher, to: string): string | undefined | 'skip' {
  const text = searchText(cell);
  const next = m.replace(text, to);
  if (next === text) return undefined;
  // 文字列は文字列のまま（数値や日付に見えるなら ' を付け直す）
  if (isText(cell)) return cellToInput({ ...cell, v: next });
  if (cell && inputAsDate(cell) && !Number.isInteger(cell.v)) return 'skip';
  return next;
}

export interface FindWhere {
  /** 探すシート（この順で探す） */
  sheets: readonly Sheet[];
  /** formulas は数式バーの文字、values は画面に出ている文字 */
  lookIn: 'formulas' | 'values';
  /** 図形の文字も探すか */
  shapes: boolean;
  /** 画面に出ている文字（lookIn が values のとき） */
  shown?: (sheet: Sheet, row: number, col: number, cell: Cell) => string;
  /** 探さない行（フィルターで隠している行など） */
  skipRow?: (sheet: Sheet, row: number) => boolean;
}

/** 一致する所をすべて、探す順に返す */
export function findAll(m: Matcher, w: FindWhere): FindHit[] {
  const out: FindHit[] = [];
  for (const sh of w.sheets) {
    const cells: { row: number; col: number }[] = [];
    for (const [row, col, cell] of sh.entries()) {
      if (w.skipRow?.(sh, row)) continue;
      const text = w.lookIn === 'values' && w.shown ? w.shown(sh, row, col, cell) : searchText(cell);
      if (m.test(text)) cells.push({ row, col });
    }
    cells.sort((a, b) => a.row - b.row || a.col - b.col);
    for (const c of cells) out.push({ sheet: sh.name, row: c.row, col: c.col });
    if (w.shapes) for (const s of sh.shapes) if (m.test(s.text)) out.push({ sheet: sh.name, shape: s.id });
  }
  return out;
}

/** 探す順での位置（シートの番号, セルなら0・図形なら1, 行か図形の番号, 列） */
function orderKey(wb: Workbook, at: FindHit): number[] {
  const si = wb.sheets.findIndex((s) => s.name.toLowerCase() === at.sheet.toLowerCase());
  if (isShapeHit(at)) {
    const i = wb.sheets[si]?.shapes.findIndex((s) => s.id === at.shape) ?? -1;
    return [si, 1, i, 0];
  }
  return [si, 0, at.row, at.col];
}
const cmp = (a: number[], b: number[]) => {
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return a[i] - b[i];
  return 0;
};

/**
 * 今いる所（at）の次（back なら前）の一致。端まで行ったら反対の端から続ける。
 * 今いる所そのものは飛ばす（Excel と同じ。今のセルが一致していても次へ進む）
 */
export function nextHit(wb: Workbook, hits: FindHit[], at: FindHit, back = false): FindHit | undefined {
  if (!hits.length) return undefined;
  const k = orderKey(wb, at);
  if (back) {
    for (let i = hits.length - 1; i >= 0; i--) if (cmp(orderKey(wb, hits[i]), k) < 0) return hits[i];
    return hits[hits.length - 1];
  }
  for (const h of hits) if (cmp(orderKey(wb, h), k) > 0) return h;
  return hits[0];
}

export const sameHit = (a: FindHit, b: FindHit) =>
  a.sheet.toLowerCase() === b.sheet.toLowerCase() &&
  (isShapeHit(a) ? isShapeHit(b) && a.shape === b.shape : !isShapeHit(b) && a.row === b.row && a.col === b.col);
