/**
 * フィルター（自分の画面だけ）：表の範囲を求め、列ごとの値の一覧と隠す行を計算する。
 * .xlsx にも他の人にも影響しないので、ここではシートを書き換えない。
 * セルの見た目の文字は呼ぶ側が渡す（表示形式・数式の結果は画面と同じものを使う）。
 */
import type { Rect } from './cellMerge';
import type { CellStyle } from './style';

/** (r, c) に値か数式があるか */
export type FilledFn = (row: number, col: number) => boolean;
/** (r, c) の画面に出している文字（空のセルは ''） */
export type TextFn = (row: number, col: number) => string;

/** セルの見え方。num は値が数のときだけ数を返す。style は色のフィルター・並べ替えに使う */
export interface Look {
  text: TextFn;
  num?: (row: number, col: number) => number | null;
  style?: (row: number, col: number) => CellStyle | undefined;
}
type LookArg = TextFn | Look;
const look = (l: LookArg): Look => (typeof l === 'function' ? { text: l } : l);

/** テキスト・数値フィルターの比べ方 */
export type RuleOp = 'eq' | 'ne' | 'gt' | 'ge' | 'lt' | 'le' | 'begins' | 'nbegins' | 'ends' | 'nends' | 'has' | 'nhas';
export interface Rule {
  op: RuleOp;
  v: string;
}
/** 色のどれを見るか（塗り・文字色）。color が null は「塗りつぶしなし」「自動」 */
export type ColorTarget = 'fill' | 'color';

/** 列1つの条件（Excel と同じく、1つの列に1種類だけ） */
export type ColCond =
  | { kind: 'values'; allow: Set<string> }
  | { kind: 'color'; target: ColorTarget; color: string | null }
  | { kind: 'custom'; a: Rule; b?: Rule; or?: boolean }
  | { kind: 'top'; n: number; bottom?: boolean; percent?: boolean }
  | { kind: 'avg'; below?: boolean };

/** 条件を写す（記録が後の変更で書き換わらないように） */
export const cloneCond = (c: ColCond): ColCond =>
  c.kind === 'values'
    ? { kind: 'values', allow: new Set(c.allow) }
    : c.kind === 'custom'
      ? { ...c, a: { ...c.a }, ...(c.b ? { b: { ...c.b } } : {}) }
      : { ...c };

export interface FilterState {
  /** 見出しの行（▼ を出す行）。データは header+1 から r2 まで */
  header: number;
  c1: number;
  c2: number;
  r2: number;
  /** 列ごとの条件。条件の無い列は入れない */
  conds: Map<number, ColCond>;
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

/** (r, c) の数。値が数でなくても、見た目が数なら数として扱う。空白は null */
function numOf(l: Look, r: number, c: number): number | null {
  const text = l.text(r, c);
  if (text === '') return null;
  return l.num?.(r, c) ?? toNum(text);
}

const escRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** * と ? の入った値を正規表現にする（Excel のテキストフィルターと同じ。~ の後ろはそのままの文字） */
function wildcard(v: string): RegExp {
  let out = '';
  for (let i = 0; i < v.length; i++) {
    const ch = v[i];
    if (ch === '~' && i + 1 < v.length) out += escRe(v[++i]);
    else if (ch === '*') out += '.*';
    else if (ch === '?') out += '.';
    else out += escRe(ch);
  }
  return new RegExp(`^${out}$`, 'is');
}

/** 1つの比べ方に合うか。数どうしなら数で、ほかは大文字・小文字を区別せずに文字で比べる */
export function matchRule(rule: Rule, text: string, num: number | null): boolean {
  const t = text.toLowerCase();
  const v = rule.v.toLowerCase();
  const rn = toNum(rule.v);
  const both = num !== null && rn !== null;
  // 大きい・小さいは、数どうしか文字どうしで比べる（空白はどちらにも入れない）
  const cmp = () => (both ? num - rn : text === '' || num !== null ? NaN : t.localeCompare(v, 'ja', { numeric: true }));
  switch (rule.op) {
    case 'eq':
      return both ? num === rn : wildcard(rule.v).test(text);
    case 'ne':
      return !(both ? num === rn : wildcard(rule.v).test(text));
    case 'gt':
      return cmp() > 0;
    case 'ge':
      return cmp() >= 0;
    case 'lt':
      return cmp() < 0;
    case 'le':
      return cmp() <= 0;
    case 'begins':
      return t.startsWith(v);
    case 'nbegins':
      return !t.startsWith(v);
    case 'ends':
      return t.endsWith(v);
    case 'nends':
      return !t.endsWith(v);
    case 'has':
      return t.includes(v);
    case 'nhas':
      return !t.includes(v);
  }
}

/** 列ごとの「行 r が残るか」 */
type Prepared = Map<number, (r: number) => boolean>;

/** 列 c の数（表のデータ行すべて。トップテン・平均は、ほかの列の条件を見ずに決める。Excel と同じ） */
function columnNums(st: FilterState, l: Look, c: number): number[] {
  const out: number[] = [];
  for (let r = st.header + 1; r <= st.r2; r++) {
    const n = numOf(l, r, c);
    if (n !== null) out.push(n);
  }
  return out;
}

/** 列ごとに「行 r が残るか」を返す関数を作る（トップテン・平均は先に境目を求めておく） */
function prepare(st: FilterState, l: Look): Prepared {
  const out: Prepared = new Map();
  for (const [c, cond] of st.conds) {
    switch (cond.kind) {
      case 'values':
        out.set(c, (r) => cond.allow.has(l.text(r, c)));
        break;
      case 'color':
        out.set(c, (r) => (l.style?.(r, c)?.[cond.target] ?? null) === cond.color);
        break;
      case 'custom':
        out.set(c, (r) => {
          const text = l.text(r, c);
          const n = numOf(l, r, c);
          const a = matchRule(cond.a, text, n);
          if (!cond.b) return a;
          const b = matchRule(cond.b, text, n);
          return cond.or ? a || b : a && b;
        });
        break;
      case 'top': {
        const nums = columnNums(st, l, c).sort((x, y) => (cond.bottom ? x - y : y - x));
        const k = cond.percent ? Math.floor((nums.length * cond.n) / 100) : cond.n;
        const edge = nums[Math.min(nums.length, Math.max(1, k)) - 1];
        out.set(c, (r) => {
          const n = numOf(l, r, c);
          return n !== null && edge !== undefined && (cond.bottom ? n <= edge : n >= edge);
        });
        break;
      }
      case 'avg': {
        const nums = columnNums(st, l, c);
        const avg = nums.reduce((a, b) => a + b, 0) / (nums.length || 1);
        out.set(c, (r) => {
          const n = numOf(l, r, c);
          return n !== null && (cond.below ? n < avg : n > avg);
        });
        break;
      }
    }
  }
  return out;
}

/** 行 r が、列 skip 以外の条件で残るか */
function passes(p: Prepared, r: number, skip?: number) {
  for (const [c, ok] of p) {
    if (c === skip) continue;
    if (!ok(r)) return false;
  }
  return true;
}

/** 列 col の値の一覧（ほかの列の条件で残る行だけ）。重なりは1つにまとめて並べる */
export function columnValues(st: FilterState, la: LookArg, col: number): string[] {
  const l = look(la);
  const p = prepare(st, l);
  const seen = new Set<string>();
  for (let r = st.header + 1; r <= st.r2; r++) {
    if (!passes(p, r, col)) continue;
    seen.add(l.text(r, col));
  }
  return [...seen].sort(compareValues);
}

/** 列 col に使われている色（ほかの列の条件で残る行だけ）。null は「塗りつぶしなし」「自動」で、最後に置く */
export function columnColors(st: FilterState, la: LookArg, col: number, target: ColorTarget): (string | null)[] {
  const l = look(la);
  const p = prepare(st, l);
  const seen = new Set<string | null>();
  for (let r = st.header + 1; r <= st.r2; r++) {
    if (!passes(p, r, col)) continue;
    seen.add(l.style?.(r, col)?.[target] ?? null);
  }
  const out: (string | null)[] = [...seen].filter((c) => c !== null);
  return seen.has(null) ? [...out, null] : out;
}

/** 「数値フィルター」を出す列か（空でない値の半分以上が数）。そうでなければ「テキストフィルター」 */
export function isNumberColumn(st: FilterState, la: LookArg, col: number): boolean {
  const l = look(la);
  let n = 0;
  let all = 0;
  for (let r = st.header + 1; r <= st.r2; r++) {
    if (l.text(r, col) === '') continue;
    all++;
    if (numOf(l, r, col) !== null) n++;
  }
  return all > 0 && n * 2 >= all;
}

/** 条件から隠す行を求める */
export function hiddenRows(st: FilterState, la: LookArg): Set<number> {
  const out = new Set<number>();
  if (!st.conds.size) return out;
  const p = prepare(st, look(la));
  for (let r = st.header + 1; r <= st.r2; r++) if (!passes(p, r)) out.add(r);
  return out;
}

/** 並べ替えの決め方：昇順・降順か、指定の色の行を先に出す */
export type SortKey = { desc?: boolean } | { target: ColorTarget; color: string | null };

/**
 * 並べ替えたあとの行の順番。rows（見えているデータ行）の位置ごとに、どの行を持ってくるかを返す。
 * 数は文字より先、空白はどちらの向きでも最後（Excel と同じ）。同じ値の行は元の順番のまま
 */
export function sortOrder(rows: number[], la: LookArg, col: number, key: SortKey): number[] {
  const l = look(la);
  if ('target' in key) {
    const has = (r: number) => (l.style?.(r, col)?.[key.target] ?? null) === key.color;
    return [...rows.filter(has), ...rows.filter((r) => !has(r))];
  }
  const sign = key.desc ? -1 : 1;
  const k = rows.map((r) => ({ r, text: l.text(r, col), num: numOf(l, r, col) }));
  k.sort((a, b) => {
    if (a.text === '' || b.text === '') return a.text === '' ? (b.text === '' ? 0 : 1) : -1;
    if (a.num !== null && b.num !== null) return sign * (a.num - b.num);
    if (a.num !== null) return -sign;
    if (b.num !== null) return sign;
    return sign * a.text.localeCompare(b.text, 'ja', { numeric: true, sensitivity: 'base' });
  });
  return k.map((x) => x.r);
}
