/**
 * 数式の計算。部品は fast-formula-parser（MIT）。
 * - 必要になったセルだけを計算してキャッシュする（変更があればキャッシュを捨てる）
 * - 循環参照は #REF! にして印を付ける
 * - 部品の中身が空の関数・不具合のある関数は、ここで上書きする（CUSTOM の一覧）
 * - 文字列の比較を Excel と同じく大文字・小文字を区別しないようにし、& の数値は15桁で丸める
 */
import FormulaParser from 'fast-formula-parser';
import operators from 'fast-formula-parser/formulas/operators.js';
import { nameToCol } from './addr';
import { formatGeneral, formatNumber } from './format';
import { type Cell, type Value, Sheet, Workbook, functionNames, isError, mapOutsideStrings, parseDate, parseNumber, stripXlfn } from './model';
import { externalize, parseExternalSheet } from './externalLinks';
import { ALIASES, type Arg, type Helpers, findX, moreFunctions, percentile, modeOf, variance } from './functions';
import { expandNames } from './names';

const FormulaError: any = (FormulaParser as any).FormulaError;

/* ---------- 演算子の補正（部品のモジュールを直接書き換える） ---------- */

const Infix = ((operators as any).default ?? operators).Infix;
if (!Infix.__coeditPatched) {
  const origCompare = Infix.compareOp;
  Infix.compareOp = (v1: any, infix: string, v2: any, a1: boolean, a2: boolean) => {
    if (a1) v1 = v1[0][0];
    if (a2) v2 = v2[0][0];
    if (typeof v1 === 'string' && typeof v2 === 'string') {
      v1 = v1.toLowerCase();
      v2 = v2.toLowerCase();
    }
    // 空白と "" は等しい（Excel の動き）
    if (v1 == null && typeof v2 === 'string') v1 = '';
    if (v2 == null && typeof v1 === 'string') v2 = '';
    return origCompare(v1, infix, v2, false, false);
  };
  Infix.concatOp = (v1: any, _infix: string, v2: any, a1: boolean, a2: boolean) => {
    if (a1) v1 = v1[0][0];
    if (a2) v2 = v2[0][0];
    return toText(v1) + toText(v2);
  };
  Infix.__coeditPatched = true;
}

/** Excel が文字列に変えるときの形（数値は有効15桁、真偽値は TRUE/FALSE） */
export function toText(v: unknown): string {
  if (v == null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return String(Number(v.toPrecision(15)));
  return String(v);
}

/* ---------- 引数の扱い ---------- */

const isFErr = (v: unknown) => v instanceof FormulaError;

function flat(arg: Arg | undefined): any[] {
  if (!arg) return [];
  const v = arg.value;
  if (Array.isArray(v)) return v.flat();
  return [v];
}

function grid(arg: Arg): any[][] {
  const v = arg.value;
  if (Array.isArray(v)) return v;
  return [[v]];
}

function scalar(arg: Arg | undefined): any {
  if (!arg) return undefined;
  const v = arg.value;
  if (Array.isArray(v)) return v[0]?.[0];
  return v;
}

/** 数値への変換（直接の引数用）。変換できなければ #VALUE! を投げる */
function num(v: any): number {
  if (isFErr(v)) throw v;
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const n = parseNumber(String(v)) ?? parseDate(String(v));
  if (n === null) throw FormulaError.VALUE;
  return n;
}

function str(v: any): string {
  if (isFErr(v)) throw v;
  return toText(v);
}

/** MAX・MIN などの数値の集め方。範囲の中は数値だけ、直接の引数は変換する */
function numbers(args: Arg[]): number[] {
  const out: number[] = [];
  for (const a of args) {
    if (a.isRangeRef || a.isArray) {
      for (const v of flat(a)) {
        if (isFErr(v)) throw v;
        if (typeof v === 'number') out.push(v);
      }
    } else {
      const v = a.value;
      if (isFErr(v)) throw v;
      if (a.isCellRef) {
        if (typeof v === 'number') out.push(v);
      } else if (v != null) out.push(num(v));
    }
  }
  return out;
}

/* ---------- COUNTIF などの条件 ---------- */

type Pred = (v: any) => boolean;

function wildcardRe(s: string): RegExp {
  let re = '';
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (c === '~' && i + 1 < s.length) {
      re += s[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    } else if (c === '*') re += '.*';
    else if (c === '?') re += '.';
    else re += c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp('^' + re + '$', 'is');
}

export function criteria(c: any): Pred {
  if (isFErr(c)) throw c;
  if (typeof c === 'number') return (v) => typeof v === 'number' ? v === c : typeof v === 'string' && parseNumber(v) === c;
  if (typeof c === 'boolean') return (v) => v === c;
  if (c == null) return (v) => v == null || v === '';
  const s = String(c);
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(s)!;
  const op = m[1] ?? '=';
  const rest = m[2];
  const n = rest === '' ? null : parseNumber(rest) ?? parseDate(rest);
  const boolRest = /^(true|false)$/i.test(rest) ? /^true$/i.test(rest) : null;
  const cmp = (a: number | string, b: number | string) => (a < b ? -1 : a > b ? 1 : 0);
  const test = (r: number) =>
    op === '=' ? r === 0 : op === '<>' ? r !== 0 : op === '<' ? r < 0 : op === '>' ? r > 0 : op === '<=' ? r <= 0 : r >= 0;
  if (rest === '') {
    if (op === '=') return (v) => v == null || v === '';
    if (op === '<>') return (v) => !(v == null || v === '');
    return () => false;
  }
  if (n !== null) {
    return (v) => {
      if (typeof v === 'number') return test(cmp(v, n));
      if (op === '=' && typeof v === 'string') return parseNumber(v) === n;
      if (op === '<>') return true;
      return false;
    };
  }
  if (boolRest !== null) {
    return (v) => (op === '=' ? v === boolRest : op === '<>' ? v !== boolRest : false);
  }
  if (op === '=' || op === '<>') {
    const re = wildcardRe(rest);
    return (v) => {
      const hit = typeof v === 'string' && re.test(v);
      return op === '=' ? hit : !hit;
    };
  }
  const low = rest.toLowerCase();
  return (v) => typeof v === 'string' && test(cmp(v.toLowerCase(), low));
}

/** 条件の組（範囲, 条件, 範囲, 条件, …）で一致する位置の一覧 */
function matchMask(pairs: Arg[]): boolean[][] {
  if (pairs.length < 2 || pairs.length % 2) throw FormulaError.VALUE;
  const first = grid(pairs[0]);
  const rows = first.length;
  const cols = first[0]?.length ?? 0;
  const mask = first.map((r) => r.map(() => true));
  for (let i = 0; i < pairs.length; i += 2) {
    const g = grid(pairs[i]);
    if (g.length !== rows || (g[0]?.length ?? 0) !== cols) throw FormulaError.VALUE;
    const pred = criteria(scalar(pairs[i + 1]));
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) if (mask[r][c] && !pred(g[r][c])) mask[r][c] = false;
  }
  return mask;
}

function sumWhere(target: Arg, mask: boolean[][]): { sum: number; count: number } {
  const g = grid(target);
  let sum = 0;
  let count = 0;
  for (let r = 0; r < mask.length; r++)
    for (let c = 0; c < mask[r].length; c++) {
      if (!mask[r][c]) continue;
      const v = g[r]?.[c];
      if (isFErr(v)) throw v;
      if (typeof v === 'number') {
        sum += v;
        count++;
      }
    }
  return { sum, count };
}

const countMask = (mask: boolean[][]) => mask.reduce((a, r) => a + r.filter(Boolean).length, 0);

/* ---------- 上書き・追加する関数 ---------- */

function lookupEq(a: any, b: any): boolean {
  if (typeof a === 'string' && typeof b === 'string') return a.toLowerCase() === b.toLowerCase();
  return a === b;
}

function nth(args: Arg[], k: Arg, largest: boolean) {
  const xs = numbers([args[0]]).sort((a, b) => (largest ? b - a : a - b));
  const i = Math.floor(num(scalar(k)));
  if (i < 1 || i > xs.length) return FormulaError.NUM;
  return xs[i - 1];
}

function median(xs: number[]) {
  if (!xs.length) return FormulaError.NUM;
  const s = [...xs].sort((a, b) => a - b);
  const m = s.length >> 1;
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}

function stdev(xs: number[], sample: boolean) {
  const n = xs.length;
  if (n < (sample ? 2 : 1)) return FormulaError.DIV0;
  const mean = xs.reduce((a, b) => a + b, 0) / n;
  return Math.sqrt(xs.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - (sample ? 1 : 0)));
}

function wrap(fn: (...args: Arg[]) => any) {
  return (...args: Arg[]) => {
    try {
      return fn(...args);
    } catch (e) {
      if (isFErr(e)) return e;
      throw e;
    }
  };
}

const HELPERS: Helpers = { FE: FormulaError, isErr: isFErr, num, str, scalar, flat, grid, numbers, eq: lookupEq, wildcard: wildcardRe };

export interface EvalHooks {
  onLink(url: string): void;
  /** SUBTOTAL・FORMULATEXT など、参照先のセルそのものを見る関数のためのブック */
  workbook?(): Workbook;
}

function customFunctions(hooks: EvalHooks): Record<string, (...a: Arg[]) => any> {
  const isBlank = (v: any) => v == null || v === '';
  const fns: Record<string, (...a: Arg[]) => any> = {
    SUBSTITUTE: (text, oldT, newT, inst) => {
      const s = str(scalar(text));
      const o = str(scalar(oldT));
      const n = str(scalar(newT));
      if (o === '') return s;
      if (inst === undefined) return s.split(o).join(n);
      const k = Math.floor(num(scalar(inst)));
      if (k < 1) return FormulaError.VALUE;
      let idx = -1;
      for (let i = 0; i < k; i++) {
        idx = s.indexOf(o, idx + 1);
        if (idx < 0) return s;
      }
      return s.slice(0, idx) + n + s.slice(idx + o.length);
    },
    COUNTA: (...args) => {
      let c = 0;
      for (const a of args) {
        if (a.isRangeRef || a.isCellRef) c += flat(a).filter((v) => v != null).length;
        else c += flat(a).length;
      }
      return c;
    },
    COUNTBLANK: (range) => flat(range).filter(isBlank).length,
    // 部品の IF は条件のセル参照を値に直さずに受け取るため、IF(A1,…) が A1 の値に関係なく真になる。そこで自前で持つ
    IF: (test, ifTrue, ifFalse) => {
      const t = scalar(test);
      if (isFErr(t)) return t;
      let ok: boolean;
      if (t == null) ok = false;
      else if (typeof t === 'boolean') ok = t;
      else if (typeof t === 'number') ok = t !== 0;
      else {
        const u = String(t).toUpperCase();
        if (u !== 'TRUE' && u !== 'FALSE') return FormulaError.VALUE;
        ok = u === 'TRUE';
      }
      const pick = ok ? ifTrue : ifFalse;
      // 偽の値を省いたら FALSE。空のセルを返すときは 0（Excel と同じ）
      if (!pick) return ok ? 0 : false;
      return pick.value ?? 0;
    },
    HYPERLINK: (link, name) => {
      const url = str(scalar(link));
      hooks.onLink(url);
      const label = name === undefined ? url : scalar(name);
      return label == null ? 0 : label;
    },
    COUNTIF: (range, crit) => countMask(matchMask([range, crit])),
    COUNTIFS: (...pairs) => countMask(matchMask(pairs)),
    SUMIF: (range, crit, sumRange) => sumWhere(sumRange ?? range, matchMask([range, crit])).sum,
    SUMIFS: (sumRange, ...pairs) => sumWhere(sumRange, matchMask(pairs)).sum,
    AVERAGEIF: (range, crit, avgRange) => {
      const r = sumWhere(avgRange ?? range, matchMask([range, crit]));
      return r.count ? r.sum / r.count : FormulaError.DIV0;
    },
    AVERAGEIFS: (avgRange, ...pairs) => {
      const r = sumWhere(avgRange, matchMask(pairs));
      return r.count ? r.sum / r.count : FormulaError.DIV0;
    },
    MAX: (...args) => {
      const xs = numbers(args);
      return xs.length ? Math.max(...xs) : 0;
    },
    MIN: (...args) => {
      const xs = numbers(args);
      return xs.length ? Math.min(...xs) : 0;
    },
    MAXIFS: (range, ...pairs) => {
      const mask = matchMask(pairs);
      const g = grid(range);
      const xs = mask.flatMap((r, i) => r.flatMap((ok, j) => (ok && typeof g[i]?.[j] === 'number' ? [g[i][j]] : [])));
      return xs.length ? Math.max(...xs) : 0;
    },
    MINIFS: (range, ...pairs) => {
      const mask = matchMask(pairs);
      const g = grid(range);
      const xs = mask.flatMap((r, i) => r.flatMap((ok, j) => (ok && typeof g[i]?.[j] === 'number' ? [g[i][j]] : [])));
      return xs.length ? Math.min(...xs) : 0;
    },
    LARGE: (range, k) => nth([range], k, true),
    SMALL: (range, k) => nth([range], k, false),
    MEDIAN: (...args) => median(numbers(args)),
    'STDEV.S': (...args) => stdev(numbers(args), true),
    'STDEV.P': (...args) => stdev(numbers(args), false),
    MATCH: (value, range, type) => {
      const v = scalar(value);
      if (isFErr(v)) return v;
      const xs = flat(range);
      const t = type === undefined ? 1 : num(scalar(type));
      if (t === 0) {
        const pred = typeof v === 'string' ? criteria(v.replace(/^([<>=])/, '~$1')) : (x: any) => lookupEq(x, v);
        const i = xs.findIndex((x) => pred(x));
        return i < 0 ? FormulaError.NA : i + 1;
      }
      // 並んでいる前提の近似一致（1: 以下で最大 / -1: 以上で最小）
      let found = -1;
      for (let i = 0; i < xs.length; i++) {
        const x = xs[i];
        if (x == null || typeof x !== typeof v) continue;
        const c = typeof x === 'string' ? x.toLowerCase().localeCompare((v as string).toLowerCase()) : x - v;
        if (t > 0 ? c <= 0 : c >= 0) found = i;
        else break;
      }
      return found < 0 ? FormulaError.NA : found + 1;
    },
    XLOOKUP: (value, lookup, ret, ifNotFound, mode, search) => {
      const v = scalar(value);
      if (isFErr(v)) return v;
      const opt = (a: Arg | undefined, def: number) => (a === undefined || a.omitted ? def : Math.trunc(num(scalar(a))));
      const i = findX(HELPERS, v, flat(lookup), opt(mode, 0), opt(search, 1));
      if (i < 0) return ifNotFound === undefined || ifNotFound.omitted ? FormulaError.NA : scalar(ifNotFound);
      const g = grid(ret);
      const vertical = grid(lookup).length > 1;
      return (vertical ? g[i]?.[0] : g[0]?.[i]) ?? 0;
    },
    CHOOSE: (index, ...values) => {
      const i = Math.floor(num(scalar(index)));
      if (i < 1 || i > values.length) return FormulaError.VALUE;
      return values[i - 1].value;
    },
    SWITCH: (expr, ...rest) => {
      const v = scalar(expr);
      if (isFErr(v)) return v;
      for (let i = 0; i + 1 < rest.length; i += 2) if (lookupEq(scalar(rest[i]), v)) return scalar(rest[i + 1]);
      return rest.length % 2 ? scalar(rest[rest.length - 1]) : FormulaError.NA;
    },
    TEXTJOIN: (delim, ignoreEmpty, ...args) => {
      const d = str(scalar(delim));
      const ign = !!scalar(ignoreEmpty);
      const parts: string[] = [];
      for (const a of args)
        for (const v of flat(a)) {
          if (isFErr(v)) return v;
          if (ign && (v == null || v === '')) continue;
          parts.push(toText(v));
        }
      return parts.join(d);
    },
    TEXT: (value, format) => {
      const v = scalar(value);
      const f = str(scalar(format));
      if (isFErr(v)) return v;
      if (typeof v === 'string') {
        const n = parseNumber(v) ?? parseDate(v);
        return n === null ? v : formatNumber(n, f);
      }
      return formatNumber(num(v), f);
    },
    UPPER: (t) => str(scalar(t)).toUpperCase(),
    VALUE: (t) => {
      const v = scalar(t);
      if (typeof v === 'number') return v;
      return num(str(v).trim());
    },
    'RANK.EQ': (value, range, order) => {
      const v = num(scalar(value));
      const xs = numbers([range]);
      if (!xs.includes(v)) return FormulaError.NA;
      const asc = order !== undefined && num(scalar(order)) !== 0;
      return xs.filter((x) => (asc ? x < v : x > v)).length + 1;
    },
  };
  fns.RANK = fns['RANK.EQ'];
  fns.STDEV = fns['STDEV.S'];
  fns.STDEVP = fns['STDEV.P'];
  Object.assign(fns, moreFunctions(HELPERS));
  for (const [old, now] of Object.entries(ALIASES)) if (fns[now]) fns[old] = fns[now];
  const out: Record<string, (...a: Arg[]) => any> = {};
  for (const [k, f] of Object.entries(fns)) out[k] = wrap(f);
  return out;
}

/* ---------- 参照のまま受け取る関数（INDEX・OFFSET・INDIRECT・SUBTOTAL など） ---------- */

/** 部品が渡す参照。1つのセルなら row・col、範囲なら from・to */
interface RawRef {
  sheet?: string;
  row?: number;
  col?: number;
  from?: { row: number; col: number };
  to?: { row: number; col: number };
}

function contextFunctions(hooks: EvalHooks): Record<string, (ctx: any, ...a: any[]) => any> {
  const isRef = (a: any): a is { ref: RawRef } => !!a && typeof a === 'object' && !!a.ref;
  const val = (ctx: any, a: any): any => {
    const v = a == null ? a : ctx.utils.extractRefValue(a).val;
    return Array.isArray(v) ? v[0]?.[0] : v;
  };
  const int = (ctx: any, a: any, def?: number): number => {
    if (a == null) {
      if (def === undefined) throw FormulaError.VALUE;
      return def;
    }
    return Math.trunc(num(val(ctx, a)));
  };
  const rect = (ctx: any, a: any) => {
    if (isFErr(a)) throw a;
    if (!isRef(a)) throw FormulaError.VALUE;
    const r = a.ref;
    const f = r.from ?? { row: r.row!, col: r.col! };
    const t = r.to ?? f;
    return { sheet: r.sheet ?? (ctx.position.sheet as string), r1: f.row || 1, c1: f.col || 1, r2: t.row || 1048576, c2: t.col || 16384 };
  };
  const toRef = (sheet: string, r1: number, c1: number, r2: number, c2: number) => {
    if (r1 < 1 || c1 < 1 || r2 > 1048576 || c2 > 16384) throw FormulaError.REF;
    return r1 === r2 && c1 === c2 ? { ref: { sheet, row: r1, col: c1 } } : { ref: { sheet, from: { row: r1, col: c1 }, to: { row: r2, col: c2 } } };
  };
  const cellOf = (ctx: any, a: any) => {
    const r = rect(ctx, a);
    return hooks.workbook?.().sheet(r.sheet)?.get(r.r1, r.c1);
  };

  /** SUBTOTAL・AGGREGATE に渡す値。中にある SUBTOTAL・AGGREGATE のセル、隠した行、エラーを除く */
  const collect = (ctx: any, args: any[], skip: { nested: boolean; hidden: boolean; errors: boolean }): any[] => {
    const out: any[] = [];
    for (const a of args) {
      if (isFErr(a)) throw a;
      if (!isRef(a)) {
        const v = ctx.utils.extractRefValue(a).val;
        out.push(...(Array.isArray(v) ? v.flat() : [v]));
        continue;
      }
      const r = rect(ctx, a);
      const sh = hooks.workbook?.().sheet(r.sheet);
      const got = ctx.retrieveRef(a);
      const g: any[][] = Array.isArray(got) ? got : [[got]];
      g.forEach((line, i) =>
        line.forEach((v, j) => {
          const row = r.r1 + i;
          if (skip.hidden && sh?.hiddenRows.has(row)) return;
          if (skip.nested && /(^|[^A-Za-z0-9_.])(SUBTOTAL|AGGREGATE)\s*\(/i.test(sh?.get(row, r.c1 + j)?.f ?? '')) return;
          out.push(v);
        }),
      );
    }
    const kept = skip.errors ? out.filter((v) => !isFErr(v)) : out;
    return kept;
  };
  const total = (fn: number, vs: any[]): any => {
    if (fn === 3) return vs.filter((v) => v != null).length;
    if (fn === 2) return vs.filter((v) => typeof v === 'number').length;
    const bad = vs.find(isFErr);
    if (bad) throw bad;
    const xs = vs.filter((v): v is number => typeof v === 'number');
    const add = () => xs.reduce((a, b) => a + b, 0);
    switch (fn) {
      case 1:
        return xs.length ? add() / xs.length : FormulaError.DIV0;
      case 4:
        return xs.length ? xs.reduce((a, b) => Math.max(a, b)) : 0;
      case 5:
        return xs.length ? xs.reduce((a, b) => Math.min(a, b)) : 0;
      case 6:
        return xs.length ? xs.reduce((a, b) => a * b, 1) : 0;
      case 7:
      case 8:
        return Math.sqrt(variance(xs, fn === 7, FormulaError));
      case 9:
        return add();
      case 10:
      case 11:
        return variance(xs, fn === 10, FormulaError);
      case 12:
        return median(xs);
      case 13:
        return modeOf(xs, FormulaError);
      default:
        throw FormulaError.VALUE;
    }
  };

  const fns: Record<string, (ctx: any, ...a: any[]) => any> = {
    INDEX: (ctx, range, rowArg, colArg, areaArg) => {
      if (isFErr(range)) return range;
      let src = range;
      const area = int(ctx, areaArg, 1);
      if (range?.refs) src = range.refs[area - 1];
      if (!src || (!range?.refs && area !== 1)) throw FormulaError.REF;
      let r = int(ctx, rowArg, 0);
      let c = int(ctx, colArg, 0);
      const box = isRef(src) ? rect(ctx, src) : null;
      const arr: any[][] | null = box ? null : Array.isArray(src) ? src : [[src]];
      const rows = box ? box.r2 - box.r1 + 1 : arr!.length;
      const cols = box ? box.c2 - box.c1 + 1 : arr![0].length;
      // 1行だけの範囲で番号が1つなら、列の番号（Excel と同じ）
      if (colArg === undefined && rows === 1 && cols > 1) [r, c] = [1, r];
      else if (colArg === undefined && cols === 1) c = 1;
      if (r < 0 || c < 0) throw FormulaError.VALUE;
      if (r > rows || c > cols) throw FormulaError.REF;
      if (box) return toRef(box.sheet, r ? box.r1 + r - 1 : box.r1, c ? box.c1 + c - 1 : box.c1, r ? box.r1 + r - 1 : box.r2, c ? box.c1 + c - 1 : box.c2);
      if (r && c) return arr![r - 1][c - 1] ?? 0;
      return arr!.filter((_, i) => !r || i === r - 1).map((l) => (c ? [l[c - 1]] : l));
    },
    OFFSET: (ctx, base, dr, dc, height, width) => {
      const b = rect(ctx, base);
      let r1 = b.r1 + int(ctx, dr, 0);
      let c1 = b.c1 + int(ctx, dc, 0);
      const hh = int(ctx, height, b.r2 - b.r1 + 1);
      const ww = int(ctx, width, b.c2 - b.c1 + 1);
      if (!hh || !ww) throw FormulaError.REF;
      if (hh < 0) r1 += hh + 1;
      if (ww < 0) c1 += ww + 1;
      return toRef(b.sheet, r1, c1, r1 + Math.abs(hh) - 1, c1 + Math.abs(ww) - 1);
    },
    INDIRECT: (ctx, text, a1) => {
      let t = str(val(ctx, text)).trim();
      const wb = hooks.workbook?.();
      const here = wb?.sheet(ctx.position.sheet);
      if (wb && here) t = expandNames(wb, t, here, ctx.position.row, ctx.position.col);
      const m = /^(?:'((?:[^']|'')+)'!|([^'!]+)!)?([^!]+)$/.exec(t);
      if (!m) throw FormulaError.REF;
      const sheet = m[1]?.replace(/''/g, "'") ?? m[2] ?? ctx.position.sheet;
      if (!wb?.sheet(sheet)) throw FormulaError.REF;
      const old = a1 != null && num(val(ctx, a1)) === 0;
      const one = (s: string): [number | null, number | null] => {
        if (old) {
          const q = /^R(?:(\d+)|\[(-?\d+)\])?C(?:(\d+)|\[(-?\d+)\])?$/i.exec(s);
          if (!q) throw FormulaError.REF;
          return [q[1] ? Number(q[1]) : ctx.position.row + Number(q[2] ?? 0), q[3] ? Number(q[3]) : ctx.position.col + Number(q[4] ?? 0)];
        }
        const q = /^\$?([A-Z]{1,3})?\$?(\d{1,7})?$/i.exec(s);
        if (!q || (!q[1] && !q[2])) throw FormulaError.REF;
        return [q[2] ? Number(q[2]) : null, q[1] ? nameToCol(q[1]) : null];
      };
      const ends = m[3].split(':').map((s) => one(s.trim()));
      if (ends.length > 2) throw FormulaError.REF;
      const [p, q] = [ends[0], ends[1] ?? ends[0]];
      if (ends.length === 1 && (p[0] === null || p[1] === null)) throw FormulaError.REF;
      if ((p[0] === null) !== (q[0] === null) || (p[1] === null) !== (q[1] === null)) throw FormulaError.REF;
      const [r1, r2] = p[0] === null ? [1, 1048576] : [Math.min(p[0], q[0]!), Math.max(p[0], q[0]!)];
      const [c1, c2] = p[1] === null ? [1, 16384] : [Math.min(p[1], q[1]!), Math.max(p[1], q[1]!)];
      return toRef(sheet, r1, c1, r2, c2);
    },
    SUBTOTAL: (ctx, fnum, ...args) => {
      const f = int(ctx, fnum);
      const n = f > 100 ? f - 100 : f;
      if (n < 1 || n > 11) throw FormulaError.VALUE;
      return total(n, collect(ctx, args, { nested: true, hidden: f > 100, errors: false }));
    },
    AGGREGATE: (ctx, fnum, option, ...args) => {
      const n = int(ctx, fnum);
      const o = int(ctx, option, 0);
      if (n < 1 || n > 19 || o < 0 || o > 7) throw FormulaError.VALUE;
      const skip = { nested: o <= 3, hidden: o % 2 === 1, errors: [2, 3, 6, 7].includes(o) };
      if (n <= 13) return total(n, collect(ctx, args, skip));
      const k = num(val(ctx, args[1]));
      const vs = collect(ctx, [args[0]], skip);
      const bad = vs.find(isFErr);
      if (bad) throw bad;
      const xs = vs.filter((v): v is number => typeof v === 'number').sort((a, b) => a - b);
      if (n <= 15) {
        const i = Math.ceil(k);
        if (i < 1 || i > xs.length) throw FormulaError.NUM;
        return n === 14 ? xs[xs.length - i] : xs[i - 1];
      }
      return percentile(xs, n === 16 || n === 18 ? k : Math.trunc(k) / 4, n === 16 || n === 17, FormulaError);
    },
    FORMULATEXT: (ctx, a) => {
      const f = cellOf(ctx, a)?.f;
      return f ? '=' + stripXlfn(f) : FormulaError.NA;
    },
    ISFORMULA: (ctx, a) => !!cellOf(ctx, a)?.f,
    SHEET: (ctx, a) => {
      const name = a == null ? ctx.position.sheet : isRef(a) ? rect(ctx, a).sheet : str(val(ctx, a));
      const i = hooks.workbook?.().sheets.findIndex((s) => s.name.toLowerCase() === String(name).toLowerCase()) ?? -1;
      return i < 0 ? FormulaError.NA : i + 1;
    },
    SHEETS: (_ctx, a) => (a == null ? (hooks.workbook?.().sheets.length ?? 1) : 1),
  };
  const out: Record<string, (ctx: any, ...a: any[]) => any> = {};
  for (const [k, f] of Object.entries(fns))
    out[k] = (...a) => {
      try {
        return f(...(a as [any, ...any[]]));
      } catch (e) {
        if (isFErr(e)) return e;
        throw e;
      }
    };
  return out;
}

/** 自前で用意した関数の名前 */
export const CUSTOM_FUNCTIONS = [...Object.keys(customFunctions({ onLink() {} })), ...Object.keys(contextFunctions({ onLink() {} }))];

/* ---------- 対応している関数の一覧 ---------- */

let supportedCache: Set<string> | null = null;
export function supportedFunctions(): Set<string> {
  if (supportedCache) return supportedCache;
  const p = new (FormulaParser as any)({});
  const set = new Set<string>();
  for (const [name, f] of Object.entries(p.functions as Record<string, Function>)) {
    // 中身が空の関数（部品の未実装）は除く
    if (/=>\s*\{\s*(\/\/[^\n]*\s*)*\}\s*$/.test(f.toString())) continue;
    set.add(name);
  }
  for (const name of Object.keys(p.functionsNeedContext ?? {})) set.add(name);
  for (const name of CUSTOM_FUNCTIONS) set.add(name);
  for (const [old, now] of Object.entries(ALIASES)) if (set.has(now)) set.add(old);
  set.add('NORMSDIST');
  supportedCache = set;
  return set;
}

export function unsupportedIn(formula: string): string[] {
  const s = supportedFunctions();
  return functionNames(formula).filter((n) => !s.has(n));
}

/* ---------- 計算 ---------- */

export interface Evaluated {
  value: Value;
  /** HYPERLINK のリンク先 */
  link?: string;
  /** 未対応の関数があり、ファイルに保存されていた値を出している */
  unsupported?: string[];
  circular?: boolean;
}

const toModelValue = (v: any): Value => {
  if (isFErr(v)) return { error: v.error ?? String(v) };
  if (Array.isArray(v)) return toModelValue(v[0]?.[0]);
  if (v === undefined) return null;
  if (typeof v === 'number' && !Number.isFinite(v)) return { error: '#NUM!' };
  return v as Value;
};

const toParserValue = (v: Value): any => {
  if (isError(v)) return new FormulaError(v.error);
  return v;
};

interface Ref {
  sheet: string;
  row?: number;
  col?: number;
  from?: { row: number; col: number };
  to?: { row: number; col: number };
}

interface Node {
  sheet: Sheet;
  row: number;
  col: number;
  cell: Cell;
  key: string;
  deps?: Node[];
  i: number;
  circular?: boolean;
}

const cellKey = (sheet: Sheet, row: number, col: number) => `${sheet.name} ${row} ${col}`;

/**
 * 部品の parser は計算の途中で別の数式を計算させる（再入する）と壊れる。
 * そこで、計算の前に DepParser で参照先を調べ、参照先の数式を先に計算してキャッシュに入れておく。
 * 参照先をたどるのは再帰でなくループなので、数千行の連鎖（A2=A1+1 …）でもスタックが溢れない。
 */
/** 番地だけを使い、そこのセルの値を読まない引数（=ROW(A1) を A1 に書いても循環ではない） */
const ADDR_ONLY =
  /\b(OFFSET|ROWS?|COLUMNS?|ISFORMULA|FORMULATEXT|SHEET|ISREF)\s*\(\s*(?:(?:'(?:[^']|'')+'|[^\s'"!:()+\-*/^&=<>,;{}[\]%]+)!)?[A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?(?=\s*[,)])/gi;

export class Engine {
  private cache = new Map<string, Evaluated>();
  private parser: any;
  private depParser: any;
  private link: string | undefined;
  private circularHit = false;
  /** 他のブックの控えが無いシートを参照した（保存されていた値を出す） */
  private externalMiss = false;
  /** 計算して初めて分かった参照先（INDIRECT・OFFSET など）で、まだ計算していない数式 */
  private needed = new Map<string, Node>();

  constructor(private wb: Workbook) {
    /** 他のブックのシートの控え。控えが無ければ undefined（externalMiss を立てる） */
    const external = (name: string) => {
      const ext = parseExternalSheet(name);
      if (!ext) return undefined;
      const sh = this.wb.externals?.get(ext.book)?.get(ext.sheet.toLowerCase());
      if (!sh) this.externalMiss = true;
      return sh ?? null;
    };
    const read = (sh: Sheet, r: number, c: number) => {
      const cell = sh.get(r, c);
      if (!cell) return null;
      if (!cell.f) return toParserValue(cell.v);
      const hit = this.cache.get(cellKey(sh, r, c));
      if (hit) return toParserValue(hit.value);
      // 先に計算できなかった。参照先を計算してからやり直す（それでも駄目なら循環している）
      this.circularHit = true;
      const key = cellKey(sh, r, c);
      this.needed.set(key, { sheet: sh, row: r, col: c, cell, key, i: 0 });
      return FormulaError.REF;
    };
    const hooks: EvalHooks = {
      onLink: (url) => {
        this.link = url;
      },
      workbook: () => this.wb,
    };
    this.parser = new (FormulaParser as any)({
      onCell: (ref: { sheet: string; row: number; col: number }) => {
        const ext = external(ref.sheet);
        if (ext !== undefined) {
          if (!ext) return FormulaError.REF;
          // 控えに無いセル（リンク先を読んだ後に足した式など）は、保存されていた値にする
          const key = `${ref.row},${ref.col}`;
          if (!ext.cells.has(key)) this.externalMiss = true;
          return toParserValue(ext.cells.get(key) ?? null);
        }
        const sh = this.wb.sheet(ref.sheet);
        if (!sh) return FormulaError.REF;
        return read(sh, ref.row, ref.col);
      },
      onRange: (ref: { sheet: string; from: { row: number; col: number }; to: { row: number; col: number } }) => {
        const ext = external(ref.sheet);
        if (ext !== undefined) {
          if (!ext) return FormulaError.REF;
          const out: any[][] = [];
          // 切り詰めるのは列全体・行全体の指定だけ（A1:A10 は ROWS・COUNTBLANK・INDEX のため形を保つ）
          const toRow = ref.to.row >= 1048576 ? Math.max(ref.from.row, Math.min(ref.to.row, ext.maxRow)) : ref.to.row;
          const toCol = ref.to.col >= 16384 ? Math.max(ref.from.col, Math.min(ref.to.col, ext.maxCol)) : ref.to.col;
          for (let r = ref.from.row; r <= toRow; r++) {
            const row: any[] = [];
            for (let c = ref.from.col; c <= toCol; c++) row.push(toParserValue(ext.cells.get(`${r},${c}`) ?? null));
            out.push(row);
          }
          return out;
        }
        const sh = this.wb.sheet(ref.sheet);
        if (!sh) return FormulaError.REF;
        // A:A のような列全体の指定と、とても広い範囲は、使っている範囲まで縮める（ほかは COUNTBLANK・VLOOKUP などのため形を保つ）
        const usedRow = Math.max(ref.from.row, Math.min(ref.to.row, sh.maxRow));
        const usedCol = Math.max(ref.from.col, Math.min(ref.to.col, sh.maxCol));
        const width = ref.to.col - ref.from.col + 1;
        const toRow = ref.to.row >= 1048576 || (ref.to.row - ref.from.row + 1) * width > 100000 ? usedRow : ref.to.row;
        const toCol = ref.to.col >= 16384 || (toRow - ref.from.row + 1) * width > 1000000 ? usedCol : ref.to.col;
        const out: any[][] & { openRow?: boolean; openCol?: boolean } = [];
        // 縮めたことを VLOOKUP・HLOOKUP に知らせる（縮めた外の行・列は空であって、範囲の外ではない）
        if (toRow !== ref.to.row) out.openRow = true;
        if (toCol !== ref.to.col) out.openCol = true;
        for (let r = ref.from.row; r <= toRow; r++) {
          const row: any[] = [];
          for (let c = ref.from.col; c <= toCol; c++) row.push(read(sh, r, c));
          out.push(row);
        }
        return out;
      },
      functions: customFunctions(hooks),
      functionsNeedContext: contextFunctions(hooks),
    });
    const fns = this.parser.functions;
    for (const [old, now] of Object.entries(ALIASES)) if (!CUSTOM_FUNCTIONS.includes(old) && fns[now]) fns[old] = fns[now];
    fns.NORMSDIST = (z: Arg) => fns['NORM.S.DIST'](z, { value: true, isArray: false, isRangeRef: false, isCellRef: false });
    // 参照のまま受け取る関数には、値に直さずに渡す
    this.parser.funsNeedContextAndNoDataRetrieve.push(...Object.keys(contextFunctions(hooks)));
    this.parser.funsPreserveRef = this.parser.funsPreserveRef.filter((n: string) => !CUSTOM_FUNCTIONS.includes(n));
    // 部品は SUMIF・AVERAGEIF・CHOOSE・IF を特別扱いし、上書きした関数に違う形の引数を渡すので外す
    const own = ['SUMIF', 'AVERAGEIF', 'CHOOSE', 'IF'];
    this.parser.funsNeedContextAndNoDataRetrieve = this.parser.funsNeedContextAndNoDataRetrieve.filter((n: string) => !own.includes(n));
    this.parser.funsNeedContext = this.parser.funsNeedContext.filter((n: string) => !own.includes(n));
    this.depParser = new (FormulaParser as any).DepParser({});
  }

  /** セルの変更があったら呼ぶ（全部捨てて、表示に必要な分だけ計算し直す） */
  invalidate() {
    this.cache.clear();
  }

  value(sheet: Sheet, row: number, col: number): Evaluated {
    const cell = sheet.get(row, col);
    if (!cell) return { value: null };
    if (!cell.f) return { value: cell.v };
    const key = cellKey(sheet, row, col);
    return this.cache.get(key) ?? this.run({ sheet, row, col, cell, key, i: 0 }, true);
  }

  /** 保存されていない数式を試しに計算する（入力中の確認・テスト用） */
  evaluate(sheet: Sheet, row: number, col: number, formula: string): Evaluated {
    return this.run({ sheet, row, col, cell: { v: null, f: formula }, key: 'tmp', i: 0 }, false);
  }

  /** 参照先の数式を、参照される側から順に計算する */
  private run(root: Node, cacheRoot: boolean): Evaluated {
    const path: Node[] = [root];
    const onPath = new Map<string, number>([[root.key, 0]]);
    let rootResult: Evaluated = { value: null };
    while (path.length) {
      const t = path[path.length - 1];
      t.deps ??= this.formulaDeps(t);
      let pushed = false;
      while (t.i < t.deps.length) {
        const d = t.deps[t.i++];
        if (this.cache.has(d.key)) continue;
        const at = onPath.get(d.key);
        if (at !== undefined) {
          for (let k = at; k < path.length; k++) path[k].circular = true;
          continue;
        }
        onPath.set(d.key, path.length);
        path.push(d);
        pushed = true;
        break;
      }
      if (pushed) continue;
      this.needed.clear();
      const res = t.circular ? { value: { error: '#REF!' }, circular: true } : this.compute(t);
      // 計算して初めて分かった参照先があれば、それを先に計算してからこのセルをやり直す
      const more = t.circular ? [] : [...this.needed.values()].filter((n) => !t.deps!.some((d) => d.key === n.key));
      if (more.length) {
        t.deps.push(...more);
        continue;
      }
      path.pop();
      onPath.delete(t.key);
      if (t === root) {
        rootResult = res;
        if (cacheRoot) this.cache.set(t.key, res);
      } else this.cache.set(t.key, res);
    }
    return rootResult;
  }

  /** 名前と構造化参照を普通の参照に直した数式 */
  private plain(t: Node): string {
    // $ は計算には要らない。部品は $A:$A・$1:$2 を読み違えるので外す
    return mapOutsideStrings(expandNames(this.wb, stripXlfn(t.cell.f!), t.sheet, t.row, t.col), (s) => s.replace(/\$(?=[A-Za-z0-9])/g, ''));
  }

  /** 数式が参照しているセルのうち、数式が入っているもの */
  private formulaDeps(t: Node): Node[] {
    const { formula, unresolved } = externalize(this.plain(t));
    if (unresolved || unsupportedIn(formula).length) return [];
    let refs: Ref[];
    try {
      refs = this.depParser.parse(formula.replace(ADDR_ONLY, '$1(0'), { sheet: t.sheet.name, row: t.row, col: t.col });
    } catch {
      return [];
    }
    const out: Node[] = [];
    const seen = new Set<string>();
    const add = (sh: Sheet, r: number, c: number, cell: Cell) => {
      if (!cell.f) return;
      const key = cellKey(sh, r, c);
      if (seen.has(key)) return;
      seen.add(key);
      out.push({ sheet: sh, row: r, col: c, cell, key, i: 0 });
    };
    for (const ref of refs) {
      const sh = this.wb.sheet(ref.sheet);
      if (!sh) continue;
      if (ref.from && ref.to) {
        const r1 = ref.from.row;
        const c1 = ref.from.col;
        const r2 = Math.min(ref.to.row, sh.maxRow);
        const c2 = Math.min(ref.to.col, sh.maxCol);
        if (r2 < r1 || c2 < c1) continue;
        if ((r2 - r1 + 1) * (c2 - c1 + 1) > sh.cells.size) {
          for (const [r, c, cell] of sh.entries()) if (r >= r1 && r <= r2 && c >= c1 && c <= c2) add(sh, r, c, cell);
        } else {
          for (let r = r1; r <= r2; r++)
            for (let c = c1; c <= c2; c++) {
              const cell = sh.get(r, c);
              if (cell) add(sh, r, c, cell);
            }
        }
      } else if (ref.row && ref.col) {
        const cell = sh.get(ref.row, ref.col);
        if (cell) add(sh, ref.row, ref.col, cell);
      }
    }
    return out;
  }

  private compute(t: Node): Evaluated {
    const { formula, unresolved } = externalize(this.plain(t));
    const unsupported = unsupportedIn(formula);
    if (unsupported.length) return { value: t.cell.v, unsupported };
    // 他のブックの控えから引けない形（[1]!名前など）は、保存されていた値
    if (unresolved) return { value: t.cell.v };
    this.link = undefined;
    this.circularHit = false;
    this.externalMiss = false;
    try {
      const raw = this.parser.parse(formula, { sheet: t.sheet.name, row: t.row, col: t.col });
      if (this.externalMiss) return { value: t.cell.v };
      let value = toModelValue(raw);
      // =A1 で A1 が空白のときは 0
      if (value === null) value = 0;
      if (this.circularHit) return { value: { error: '#REF!' }, circular: true };
      return { value, link: this.link };
    } catch (e: any) {
      // 部品の #ERROR!（知らない名前・読めない式）は Excel に無いエラーなので、#NAME? にする
      if (isFErr(e)) return { value: { error: e.error && e.error !== '#ERROR!' ? e.error : '#NAME?' } };
      return { value: { error: '#NAME?' } };
    }
  }
}

/** 表示用の文字列 */
export function displayText(v: Value, fmt: string | undefined): string {
  if (v === null) return '';
  if (isError(v)) return v.error;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return fmt ? formatNumber(v, fmt) : formatGeneral(v);
  return v;
}
