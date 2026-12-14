/**
 * フィルター（自分の画面だけ）：表の範囲を求め、列ごとの値の一覧と隠す行を計算する。
 * .xlsx にも他の人にも影響しないので、ここではシートを書き換えない。
 * セルの見た目の文字は呼ぶ側が渡す（表示形式・数式の結果は画面と同じものを使う）。
 */
import type { Rect } from './cellMerge';

/** (r, c) に値か数式があるか */
export type FilledFn = (row: number, col: number) => boolean;
/** (r, c) の画面に出している文字（空のセルは ''） */
export type TextFn = (row: number, col: number) => string;

export interface FilterState {
  /** 見出しの行（▼ を出す行）。データは header+1 から r2 まで */
  header: number;
  c1: number;
  c2: number;
  r2: number;
  /** 列ごとの条件：見せる値（'' は空白セル）。条件の無い列は入れない */
  conds: Map<number, Set<string>>;
  /** 隠している行 */
  hidden: Set<number>;
}

/**
 * 表の範囲（Excel の「アクティブセル領域」と同じ）。(row, col) から、斜めも含めて隣に値のあるセルが続く限り広げる。
 * 周りにも値が無ければ null
 */
export function currentRegion(filled: FilledFn, row: number, col: number, maxRow: number, maxCol: number): Rect | null {
  let r1 = row;
  let r2 = row;
  let c1 = col;
  let c2 = col;
  const rowHas = (r: number, a: number, b: number) => {
    if (r < 1 || r > maxRow) return false;
    for (let c = Math.max(1, a); c <= Math.min(maxCol, b); c++) if (filled(r, c)) return true;
    return false;
  };
  const colHas = (c: number, a: number, b: number) => {
    if (c < 1 || c > maxCol) return false;
    for (let r = Math.max(1, a); r <= Math.min(maxRow, b); r++) if (filled(r, c)) return true;
    return false;
  };
  for (let grew = true; grew; ) {
    grew = false;
    while (rowHas(r1 - 1, c1 - 1, c2 + 1)) {
      r1--;
      grew = true;
    }
    while (rowHas(r2 + 1, c1 - 1, c2 + 1)) {
      r2++;
      grew = true;
    }
    while (colHas(c1 - 1, r1 - 1, r2 + 1)) {
      c1--;
      grew = true;
    }
    while (colHas(c2 + 1, r1 - 1, r2 + 1)) {
      c2++;
      grew = true;
    }
  }
  if (r1 === r2 && c1 === c2 && !filled(row, col)) return null;
  return { r1, c1, r2, c2 };
}

/** 表の下端を、続けて書き足した行まで伸ばす（c1..c2 のどれかに値がある行が続く限り） */
export function extendBottom(filled: FilledFn, st: Pick<FilterState, 'c1' | 'c2' | 'r2'>, maxRow: number): number {
  let r2 = st.r2;
  const has = (r: number) => {
    for (let c = st.c1; c <= st.c2; c++) if (filled(r, c)) return true;
    return false;
  };
  while (r2 < maxRow && has(r2 + 1)) r2++;
  return r2;
}

/** 値の並べ方：数字は数の小さい順で先に、ほかは文字の順。空白は最後 */
function compareValues(a: string, b: string) {
  if (a === '') return b === '' ? 0 : 1;
  if (b === '') return -1;
  const na = toNum(a);
  const nb = toNum(b);
  if (na !== null && nb !== null) return na - nb || a.localeCompare(b, 'ja');
  if (na !== null) return -1;
  if (nb !== null) return 1;
  return a.localeCompare(b, 'ja', { numeric: true });
}
function toNum(s: string): number | null {
  const t = s.replace(/[,¥$%\s]/g, '');
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(t)) return null;
  return Number(t);
}

/** 行 r が、列 skip 以外の条件で残るか */
function passes(st: FilterState, text: TextFn, r: number, skip?: number) {
  for (const [c, allow] of st.conds) {
    if (c === skip) continue;
    if (!allow.has(text(r, c))) return false;
  }
  return true;
}

/** 列 col の値の一覧（ほかの列の条件で残る行だけ）。重なりは1つにまとめて並べる */
export function columnValues(st: FilterState, text: TextFn, col: number): string[] {
  const seen = new Set<string>();
  for (let r = st.header + 1; r <= st.r2; r++) {
    if (!passes(st, text, r, col)) continue;
    seen.add(text(r, col));
  }
  return [...seen].sort(compareValues);
}

/** 条件から隠す行を求める */
export function hiddenRows(st: FilterState, text: TextFn): Set<number> {
  const out = new Set<number>();
  if (!st.conds.size) return out;
  for (let r = st.header + 1; r <= st.r2; r++) if (!passes(st, text, r)) out.add(r);
  return out;
}
