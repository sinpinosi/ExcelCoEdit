/**
 * 部品（fast-formula-parser）に無い関数。formula.ts が自前の関数として足す。
 * 正しさは Excel 2019 で計算させた結果（tests/unit/fixtures/excel-functions.json）と比べて確かめている。
 */

/** 部品から渡される引数 */
export interface Arg {
  value: any;
  isArray: boolean;
  isRangeRef: boolean;
  isCellRef: boolean;
  /** , だけで中身を書かなかった引数 */
  omitted?: boolean;
}

/** formula.ts の道具（循環 import を避けるため渡してもらう） */
export interface Helpers {
  FE: any;
  isErr(v: unknown): boolean;
  num(v: any): number;
  str(v: any): string;
  scalar(a: Arg | undefined): any;
  flat(a: Arg | undefined): any[];
  grid(a: Arg): any[][];
  numbers(args: Arg[]): number[];
  eq(a: any, b: any): boolean;
  wildcard(s: string): RegExp;
}

export type Fn = (...a: Arg[]) => any;

const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
const mean = (xs: number[]) => sum(xs) / xs.length;

/* ---------- 統計（AGGREGATE からも使う） ---------- */

export function variance(xs: number[], sample: boolean, FE: any): number {
  if (xs.length < (sample ? 2 : 1)) throw FE.DIV0;
  const m = mean(xs);
  return sum(xs.map((x) => (x - m) ** 2)) / (xs.length - (sample ? 1 : 0));
}

export function percentile(xs: number[], k: number, inc: boolean, FE: any): number {
  const s = [...xs].sort((a, b) => a - b);
  const n = s.length;
  if (!n || (inc ? k < 0 || k > 1 : k <= 0 || k >= 1)) throw FE.NUM;
  const p = inc ? k * (n - 1) : k * (n + 1) - 1;
  if (p < 0 || p > n - 1) throw FE.NUM;
  const i = Math.floor(p);
  return i + 1 < n ? s[i] + (p - i) * (s[i + 1] - s[i]) : s[i];
}

export function modeOf(xs: number[], FE: any): number {
  const count = new Map<number, number>();
  for (const x of xs) count.set(x, (count.get(x) ?? 0) + 1);
  let best: number | undefined;
  for (const [x, n] of count) if (n > 1 && (best === undefined || n > count.get(best)!)) best = x;
  if (best === undefined) throw FE.NA;
  return best;
}

/* ---------- 検索 ---------- */

const rank = (v: any) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : -1);
/** 同じ種類の値の大小（種類が違えば undefined） */
export function compare(a: any, b: any): number | undefined {
  if (rank(a) < 0 || rank(a) !== rank(b)) return undefined;
  if (typeof a === 'string') return a.toLowerCase().localeCompare(b.toLowerCase());
  return Number(a) - Number(b);
}

/** 昇順に並んでいる前提で、v 以下の最後の位置（二分探索。種類の違う値は飛ばす）。無ければ -1 */
export function lastNotAbove(xs: any[], v: any): number {
  const idx: number[] = [];
  xs.forEach((x, i) => {
    if (rank(x) === rank(v)) idx.push(i);
  });
  let lo = 0;
  let hi = idx.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (compare(xs[idx[mid]], v)! <= 0) lo = mid + 1;
    else hi = mid;
  }
  return lo ? idx[lo - 1] : -1;
}

/** XLOOKUP・XMATCH の探し方。mode は 0:一致 / -1:次に小さい / 1:次に大きい / 2:ワイルドカード、search は 1:先頭から / -1:末尾から（±2 は同じ結果になる） */
export function findX(h: Helpers, v: any, xs: any[], mode: number, search: number): number {
  if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) throw h.FE.VALUE;
  const order = xs.map((_, i) => i);
  if (search < 0) order.reverse();
  const re = mode === 2 && typeof v === 'string' ? h.wildcard(v) : null;
  const blank = v === null || v === undefined;
  const hit = order.find((i) => (re ? typeof xs[i] === 'string' && re.test(xs[i]) : blank ? xs[i] == null || xs[i] === '' : h.eq(xs[i], v)));
  if (hit !== undefined) return hit;
  if (mode !== 1 && mode !== -1) return -1;
  let best = -1;
  for (const i of order) {
    const c = compare(xs[i], v);
    if (c === undefined || c * mode < 0) continue;
    if (best < 0 || compare(xs[i], xs[best])! * mode < 0) best = i;
  }
  return best;
}

/* ---------- 単位の変換（CONVERT） ---------- */

/** 種類 → 単位 → 基準の単位での大きさ */
const UNITS: Record<string, Record<string, number>> = {
  mass: { g: 1, sg: 14593.9029372064, lbm: 453.59237, u: 1.660538782e-24, ozm: 28.349523125, grain: 0.06479891, stone: 6350.29318, ton: 907184.74 },
  length: { m: 1, mi: 1609.344, Nmi: 1852, in: 0.0254, ft: 0.3048, yd: 0.9144, ang: 1e-10, ell: 1.143, ly: 9460730472580800, Pica: 0.0254 / 72, pica: 0.0254 / 6 },
  time: { yr: 31557600, day: 86400, d: 86400, hr: 3600, mn: 60, min: 60, sec: 1, s: 1 },
  pressure: { Pa: 1, p: 1, atm: 101325, at: 101325, mmHg: 133.322, psi: 6894.75729316836, Torr: 133.322368421053 },
  force: { N: 1, dyn: 1e-5, dy: 1e-5, lbf: 4.4482216152605, pond: 0.00980665 },
  energy: { J: 1, e: 1e-7, c: 4.184, cal: 4.1868, eV: 1.602176487e-19, HPh: 2684519.53769617, hh: 2684519.53769617, Wh: 3600, wh: 3600, flb: 1.3558179483314, BTU: 1055.05585262, btu: 1055.05585262 },
  power: { W: 1, w: 1, HP: 745.69987158227, h: 745.69987158227, PS: 735.49875 },
  volume: { l: 1, L: 1, lt: 1, tsp: 0.00492892159375, tspm: 0.005, tbs: 0.01478676478125, oz: 0.0295735295625, cup: 0.2365882365, pt: 0.473176473, us_pt: 0.473176473, uk_pt: 0.56826125, qt: 0.946352946, gal: 3.785411784, m3: 1000, 'm^3': 1000, ft3: 28.316846592, 'ft^3': 28.316846592, in3: 0.016387064, 'in^3': 0.016387064, yd3: 764.554857984, 'yd^3': 764.554857984 },
  area: { m2: 1, 'm^2': 1, ft2: 0.09290304, 'ft^2': 0.09290304, in2: 0.00064516, 'in^2': 0.00064516, yd2: 0.83612736, 'yd^2': 0.83612736, mi2: 2589988.110336, 'mi^2': 2589988.110336, ha: 10000, ar: 100, uk_acre: 4046.8564224 },
  speed: { 'm/s': 1, 'm/sec': 1, 'm/h': 1 / 3600, 'm/hr': 1 / 3600, mph: 0.44704, kn: 1852 / 3600 },
  info: { bit: 1, byte: 8 },
};
const PREFIX: Record<string, number> = { Y: 24, Z: 21, E: 18, P: 15, T: 12, G: 9, M: 6, k: 3, h: 2, da: 1, e: 1, d: -1, c: -2, m: -3, u: -6, n: -9, p: -12, f: -15, a: -18, z: -21, y: -24 };
/** 接頭辞（k・m など）を付けられる単位 */
const METRIC = new Set(['g', 'u', 'm', 'ang', 'sec', 's', 'Pa', 'p', 'atm', 'at', 'mmHg', 'N', 'dyn', 'dy', 'J', 'e', 'c', 'cal', 'eV', 'Wh', 'wh', 'W', 'w', 'l', 'L', 'lt', 'm2', 'm^2', 'm3', 'm^3', 'ar', 'm/s', 'm/sec', 'm/h', 'm/hr', 'bit', 'byte']);

function unitOf(name: string): { kind: string; k: number } | null {
  for (const [kind, us] of Object.entries(UNITS)) if (Object.prototype.hasOwnProperty.call(us, name)) return { kind, k: us[name] };
  for (const p of Object.keys(PREFIX)) {
    const base = name.slice(p.length);
    if (!name.startsWith(p) || !METRIC.has(base)) continue;
    const u = unitOf(base)!;
    const pow = /\^?2$/.test(base) ? 2 : /\^?3$/.test(base) ? 3 : 1;
    return { kind: u.kind, k: u.k * 10 ** (PREFIX[p] * pow) };
  }
  return null;
}
const TEMP: Record<string, [(x: number) => number, (k: number) => number]> = {
  C: [(x) => x + 273.15, (k) => k - 273.15],
  F: [(x) => ((x - 32) * 5) / 9 + 273.15, (k) => ((k - 273.15) * 9) / 5 + 32],
  K: [(x) => x, (k) => k],
  Rank: [(x) => (x * 5) / 9, (k) => (k * 9) / 5],
  Reau: [(x) => x * 1.25 + 273.15, (k) => (k - 273.15) * 0.8],
};
const TEMP_ALIAS: Record<string, string> = { cel: 'C', fah: 'F', kel: 'K' };

/* ---------- 財務 ---------- */

const fvOf = (r: number, n: number, pmt: number, pv: number, type: number) =>
  r === 0 ? -(pv + pmt * n) : -(pv * (1 + r) ** n + (pmt * (1 + r * type) * ((1 + r) ** n - 1)) / r);
const pmtOf = (r: number, n: number, pv: number, fv: number, type: number) =>
  r === 0 ? -(pv + fv) / n : (-r * (fv + pv * (1 + r) ** n)) / ((1 + r * type) * ((1 + r) ** n - 1));
function ipmtOf(r: number, per: number, n: number, pv: number, fv: number, type: number): number {
  const p = pmtOf(r, n, pv, fv, type);
  if (type && per === 1) return 0;
  const bal = fvOf(r, per - 1, p, pv, type);
  return type ? (bal * r) / (1 + r) : bal * r;
}

/** f(x)=0 を、割線法と二分法で解く（x > -1 の範囲） */
function solve(f: (x: number) => number, guess: number): number | null {
  let x0 = guess;
  let x1 = guess + 0.01;
  let f0 = f(x0);
  let f1 = f(x1);
  for (let i = 0; i < 60 && Number.isFinite(f1); i++) {
    if (Math.abs(f1) < 1e-11 || (Math.abs(x1 - x0) < 1e-14 && Math.abs(f1) < 1e-6)) return x1;
    if (f1 === f0) break;
    const x2 = x1 - (f1 * (x1 - x0)) / (f1 - f0);
    if (!(x2 > -1)) break;
    [x0, f0, x1, f1] = [x1, f1, x2, f(x2)];
  }
  // 符号の変わる所を探して二分する
  const grid = [-0.9999, -0.99, -0.9, -0.7, -0.5, -0.3, -0.1, -0.01, 0.0001, 0.01, 0.05, 0.1, 0.2, 0.5, 1, 2, 5, 10, 100, 1000];
  for (let i = 1; i < grid.length; i++) {
    let [a, b] = [grid[i - 1], grid[i]];
    let fa = f(a);
    const fb = f(b);
    if (!Number.isFinite(fa) || !Number.isFinite(fb) || fa * fb > 0) continue;
    for (let k = 0; k < 200; k++) {
      const m = (a + b) / 2;
      const fm = f(m);
      if (fa * fm <= 0) b = m;
      else [a, fa] = [m, fm];
    }
    return (a + b) / 2;
  }
  return null;
}

/* ---------- 関数の一覧 ---------- */

export function moreFunctions(h: Helpers): Record<string, Fn> {
  const { FE, num, str, scalar, flat, numbers } = h;
  /** 省いたら def */
  const n = (a: Arg | undefined, def?: number): number => {
    if (a === undefined || (a.omitted && def !== undefined)) {
      if (def === undefined) throw FE.VALUE;
      return def;
    }
    return num(scalar(a));
  };
  const int = (a: Arg | undefined, def?: number) => Math.trunc(n(a, def));
  const type = (a: Arg | undefined) => (n(a, 0) ? 1 : 0);
  /** 2つの範囲の、両方が数値の組 */
  const pairs = (a: Arg, b: Arg): [number, number][] => {
    const x = flat(a);
    const y = flat(b);
    if (x.length !== y.length) throw FE.NA;
    const out: [number, number][] = [];
    x.forEach((v, i) => {
      if (h.isErr(v)) throw v;
      if (h.isErr(y[i])) throw y[i];
      if (typeof v === 'number' && typeof y[i] === 'number') out.push([v, y[i]]);
    });
    return out;
  };
  /** 回帰に使う和（y, x の順の範囲） */
  const reg = (ya: Arg, xa: Arg) => {
    const p = pairs(ya, xa);
    if (!p.length) throw FE.DIV0;
    const my = mean(p.map((q) => q[0]));
    const mx = mean(p.map((q) => q[1]));
    return { n: p.length, my, mx, sxy: sum(p.map(([y, x]) => (x - mx) * (y - my))), sxx: sum(p.map((q) => (q[1] - mx) ** 2)), syy: sum(p.map((q) => (q[0] - my) ** 2)) };
  };
  const div = (a: number, b: number) => {
    if (b === 0) throw FE.DIV0;
    return a / b;
  };
  /** MAXA・AVERAGEA などの集め方：範囲の中の文字は 0、真偽値は 1/0 */
  const valuesA = (args: Arg[]): number[] =>
    args.flatMap((a) =>
      flat(a).flatMap((v) => {
        if (h.isErr(v)) throw v;
        if (v == null) return [];
        if (typeof v === 'number') return [v];
        if (typeof v === 'boolean') return [v ? 1 : 0];
        return a.isRangeRef || a.isCellRef || a.isArray ? [0] : [num(v)];
      }),
    );
  const percentRank = (range: Arg, x: Arg, sig: Arg | undefined, inc: boolean) => {
    const s = numbers([range]).sort((a, b) => a - b);
    const v = n(x);
    const digits = int(sig, 3);
    if (digits < 1 || !s.length) throw FE.NUM;
    if (v < s[0] || v > s[s.length - 1]) throw FE.NA;
    let i = 0;
    while (i + 1 < s.length && s[i + 1] <= v) i++;
    const first = s.indexOf(s[i]);
    const at = s[i] === v ? first : i + (v - s[i]) / (s[i + 1] - s[i]);
    const p = inc ? (s.length === 1 ? 1 : at / (s.length - 1)) : (at + 1) / (s.length + 1);
    const k = 10 ** digits;
    return Math.floor(p * k + 1e-9) / k;
  };
  const skew = (xs: number[], sample: boolean) => {
    const c = xs.length;
    if (c < 3) throw FE.DIV0;
    const m = mean(xs);
    const sd = Math.sqrt(variance(xs, sample, FE));
    if (!sd) throw FE.DIV0;
    const t = sum(xs.map((x) => ((x - m) / sd) ** 3));
    return sample ? (t * c) / ((c - 1) * (c - 2)) : t / c;
  };
  const cum = (part: 'i' | 'p') => (rate: Arg, nper: Arg, pv: Arg, start: Arg, end: Arg, ty: Arg) => {
    const [r, m, p, a, b, t] = [n(rate), int(nper), n(pv), int(start), int(end), type(ty)];
    if (r <= 0 || m <= 0 || p <= 0 || a < 1 || b < a || b > m) throw FE.NUM;
    let out = 0;
    for (let k = a; k <= b; k++) {
      const i = ipmtOf(r, k, m, p, 0, t);
      out += part === 'i' ? i : pmtOf(r, m, p, 0, t) - i;
    }
    return out;
  };
  /** 現金の流れと日付 */
  const flows = (values: Arg, dates: Arg) => {
    const v = flat(values).map((x) => num(x));
    const d = flat(dates).map((x) => Math.trunc(num(x)));
    if (v.length !== d.length || !v.length || d.some((x) => x < d[0])) throw FE.NUM;
    return { v, d };
  };
  const xnpv = (r: number, v: number[], d: number[]) => sum(v.map((x, i) => x / (1 + r) ** ((d[i] - d[0]) / 365)));

  /** TEXTBEFORE・TEXTAFTER */
  const textSplit = (after: boolean) => (text: Arg, delim: Arg, inst?: Arg, mode?: Arg, end?: Arg, none?: Arg) => {
    const s = str(scalar(text));
    const ds = flat(delim).map((d) => str(d));
    const k = int(inst, 1);
    if (k === 0 || Math.abs(k) > Math.max(1, s.length)) throw FE.VALUE;
    const ci = n(mode, 0) === 1;
    const hay = ci ? s.toLowerCase() : s;
    if (ds.includes('')) return after === k > 0 ? s : '';
    const at: [number, number][] = [];
    for (let i = 0; i <= s.length; ) {
      const d = ds.filter((x) => hay.startsWith(ci ? x.toLowerCase() : x, i)).sort((a, b) => b.length - a.length)[0];
      if (d) {
        at.push([i, i + d.length]);
        i += d.length;
      } else i++;
    }
    if (n(end, 0) === 1) {
      if (k > 0) at.push([s.length, s.length]);
      else at.unshift([0, 0]);
    }
    const hit = k > 0 ? at[k - 1] : at[at.length + k];
    if (!hit) {
      if (none === undefined || none.omitted) throw FE.NA;
      return scalar(none);
    }
    return after ? s.slice(hit[1]) : s.slice(0, hit[0]);
  };

  const table = (a: Arg): any[][] => {
    const g = h.grid(a);
    if (g.length === 1 && h.isErr(g[0][0])) throw g[0][0];
    return g;
  };
  /** VLOOKUP・HLOOKUP。keys は探す列（行） */
  const lookupIn = (value: Arg, keys: any[], approx: Arg | undefined): number => {
    const v = scalar(value) ?? 0;
    if (h.isErr(v)) throw v;
    const near = approx === undefined ? true : approx.omitted ? false : !!num(boolish(scalar(approx)));
    const i = near
      ? lastNotAbove(keys, v)
      : typeof v === 'string' && /[*?~]/.test(v)
        ? ((re) => keys.findIndex((x) => typeof x === 'string' && re.test(x)))(h.wildcard(v))
        : keys.findIndex((x) => h.eq(x, v));
    if (i < 0) throw FE.NA;
    return i;
  };
  const boolish = (v: any) => (typeof v === 'string' && /^(true|false)$/i.test(v) ? /^true$/i.test(v) : v);

  return {
    /* 検索 */
    VLOOKUP: (value, range, col, approx) => {
      const g = table(range);
      const c = int(col);
      if (c < 1) throw FE.VALUE;
      if (c > (g[0]?.length ?? 0) && !(g as any).openCol) throw FE.REF;
      return g[lookupIn(value, g.map((r) => r[0]), approx)][c - 1] ?? 0;
    },
    HLOOKUP: (value, range, row, approx) => {
      const g = table(range);
      const r = int(row);
      if (r < 1) throw FE.VALUE;
      if (r > g.length && !(g as any).openRow) throw FE.REF;
      const at = lookupIn(value, g[0], approx);
      return g[r - 1]?.[at] ?? 0;
    },
    LOOKUP: (value, range, result) => {
      const v = scalar(value);
      if (h.isErr(v)) throw v;
      const g = table(range);
      if (result) {
        const i = lastNotAbove(g.flat(), v);
        if (i < 0) throw FE.NA;
        return flat(result)[i] ?? 0;
      }
      // 配列形式：長い方の辺の先頭で探し、反対の端の値を返す
      const wide = (g[0]?.length ?? 0) > g.length;
      const i = lastNotAbove(wide ? g[0] : g.map((r) => r[0]), v);
      if (i < 0) throw FE.NA;
      return (wide ? g[g.length - 1][i] : g[i][g[i].length - 1]) ?? 0;
    },
    XMATCH: (value, range, mode, search) => {
      const v = scalar(value);
      if (h.isErr(v)) throw v;
      const i = findX(h, v, flat(range), int(mode, 0), int(search, 1));
      if (i < 0) throw FE.NA;
      return i + 1;
    },

    /* 文字 */
    TEXTBEFORE: textSplit(false),
    TEXTAFTER: textSplit(true),

    /* 統計 */
    'VAR.S': (...a) => variance(numbers(a), true, FE),
    'VAR.P': (...a) => variance(numbers(a), false, FE),
    VARA: (...a) => variance(valuesA(a), true, FE),
    VARPA: (...a) => variance(valuesA(a), false, FE),
    STDEVA: (...a) => Math.sqrt(variance(valuesA(a), true, FE)),
    STDEVPA: (...a) => Math.sqrt(variance(valuesA(a), false, FE)),
    MAXA: (...a) => valuesA(a).reduce((x, y) => Math.max(x, y), -Infinity) || 0,
    MINA: (...a) => valuesA(a).reduce((x, y) => Math.min(x, y), Infinity) || 0,
    'MODE.SNGL': (...a) => modeOf(numbers(a), FE),
    'PERCENTILE.INC': (r, k) => percentile(numbers([r]), n(k), true, FE),
    'PERCENTILE.EXC': (r, k) => percentile(numbers([r]), n(k), false, FE),
    'QUARTILE.INC': (r, k) => percentile(numbers([r]), int(k) / 4, true, FE),
    'QUARTILE.EXC': (r, k) => percentile(numbers([r]), int(k) / 4, false, FE),
    'PERCENTRANK.INC': (r, x, s) => percentRank(r, x, s, true),
    'PERCENTRANK.EXC': (r, x, s) => percentRank(r, x, s, false),
    'RANK.AVG': (value, range, order) => {
      const v = n(value);
      const xs = numbers([range]);
      const same = xs.filter((x) => x === v).length;
      if (!same) throw FE.NA;
      const asc = n(order, 0) !== 0;
      return xs.filter((x) => (asc ? x < v : x > v)).length + (same + 1) / 2;
    },
    TRIMMEAN: (range, p) => {
      const xs = numbers([range]).sort((a, b) => a - b);
      const r = n(p);
      if (r < 0 || r >= 1 || !xs.length) throw FE.NUM;
      const cut = Math.floor((xs.length * r) / 2);
      return mean(xs.slice(cut, xs.length - cut));
    },
    SLOPE: (y, x) => {
      const r = reg(y, x);
      return div(r.sxy, r.sxx);
    },
    PEARSON: (a, b) => {
      const r = reg(a, b);
      return div(r.sxy, Math.sqrt(r.sxx * r.syy));
    },
    RSQ: (a, b) => {
      const r = reg(a, b);
      return div(r.sxy ** 2, r.sxx * r.syy);
    },
    STEYX: (y, x) => {
      const r = reg(y, x);
      if (r.n < 3) throw FE.DIV0;
      return Math.sqrt((r.syy - div(r.sxy ** 2, r.sxx)) / (r.n - 2));
    },
    SKEW: (...a) => skew(numbers(a), true),
    'SKEW.P': (...a) => skew(numbers(a), false),
    PERMUT: (a, b) => {
      const [x, k] = [int(a), int(b)];
      if (x < 0 || k < 0 || x < k) throw FE.NUM;
      let out = 1;
      for (let i = 0; i < k; i++) out *= x - i;
      return out;
    },
    PERMUTATIONA: (a, b) => {
      const [x, k] = [int(a), int(b)];
      if (x < 0 || k < 0) throw FE.NUM;
      return x ** k;
    },

    /* 財務 */
    PMT: (r, m, pv, fv, t) => {
      if (n(m) === 0) throw FE.NUM;
      return pmtOf(n(r), n(m), n(pv), n(fv, 0), type(t));
    },
    FV: (r, m, pmt, pv, t) => fvOf(n(r), n(m), n(pmt, 0), n(pv, 0), type(t)),
    PV: (rate, m, pmt, fv, t) => {
      const [r, k, p, f, ty] = [n(rate), n(m), n(pmt, 0), n(fv, 0), type(t)];
      return r === 0 ? -(f + p * k) : -(f + (p * (1 + r * ty) * ((1 + r) ** k - 1)) / r) / (1 + r) ** k;
    },
    NPER: (rate, pmt, pv, fv, t) => {
      const [r, p, v, f, ty] = [n(rate), n(pmt), n(pv), n(fv, 0), type(t)];
      if (r === 0) return div(-(v + f), p);
      const a = p * (1 + r * ty);
      const q = (a - f * r) / (a + v * r);
      if (!(q > 0)) throw FE.NUM;
      return Math.log(q) / Math.log(1 + r);
    },
    RATE: (m, pmt, pv, fv, t, guess) => {
      const [k, p, v, f, ty] = [n(m), n(pmt, 0), n(pv), n(fv, 0), type(t)];
      if (k <= 0) throw FE.NUM;
      const x = solve((r) => fvOf(r, k, p, v, ty) - f, n(guess, 0.1));
      if (x === null) throw FE.NUM;
      return Math.abs(x) < 1e-12 ? 0 : x;
    },
    IPMT: (r, per, m, pv, fv, t) => {
      if (n(per) < 1 || n(per) > n(m)) throw FE.NUM;
      return ipmtOf(n(r), n(per), n(m), n(pv), n(fv, 0), type(t));
    },
    PPMT: (r, per, m, pv, fv, t) => {
      if (n(per) < 1 || n(per) > n(m)) throw FE.NUM;
      return pmtOf(n(r), n(m), n(pv), n(fv, 0), type(t)) - ipmtOf(n(r), n(per), n(m), n(pv), n(fv, 0), type(t));
    },
    CUMIPMT: cum('i'),
    CUMPRINC: cum('p'),
    NPV: (rate, ...vals) => {
      const r = n(rate);
      if (r === -1) throw FE.DIV0;
      return sum(numbers(vals).map((v, i) => v / (1 + r) ** (i + 1)));
    },
    IRR: (values, guess) => {
      const v = numbers([values]);
      if (!v.some((x) => x > 0) || !v.some((x) => x < 0)) throw FE.NUM;
      const x = solve((r) => sum(v.map((c, i) => c / (1 + r) ** i)), n(guess, 0.1));
      if (x === null) throw FE.NUM;
      return x;
    },
    XNPV: (rate, values, dates) => {
      const { v, d } = flows(values, dates);
      return xnpv(n(rate), v, d);
    },
    XIRR: (values, dates, guess) => {
      const { v, d } = flows(values, dates);
      if (!v.some((x) => x > 0) || !v.some((x) => x < 0)) throw FE.NUM;
      const x = solve((r) => xnpv(r, v, d), n(guess, 0.1));
      if (x === null) throw FE.NUM;
      return x;
    },
    SLN: (cost, salvage, life) => div(n(cost) - n(salvage), n(life)),
    SYD: (cost, salvage, life, per) => {
      const [l, p] = [n(life), n(per)];
      if (l <= 0 || p < 1 || p > l) throw FE.NUM;
      return ((n(cost) - n(salvage)) * (l - p + 1) * 2) / (l * (l + 1));
    },
    DB: (cost, salvage, life, per, month) => {
      const [c, s, l, p, m] = [n(cost), n(salvage), n(life), int(per), int(month, 12)];
      if (c < 0 || s < 0 || l <= 0 || p < 1 || m < 1 || m > 12 || p > (m < 12 ? l + 1 : l)) throw FE.NUM;
      if (c === 0) return 0;
      const r = Math.round((1 - (s / c) ** (1 / l)) * 1000) / 1000;
      let done = (c * r * m) / 12;
      if (p === 1) return done;
      let d = 0;
      for (let i = 2; i <= p; i++) {
        d = i > l ? ((c - done) * r * (12 - m)) / 12 : (c - done) * r;
        done += d;
      }
      return d;
    },
    DDB: (cost, salvage, life, per, factor) => {
      const [c, s, l, p, f] = [n(cost), n(salvage), n(life), n(per), n(factor, 2)];
      if (c < 0 || s < 0 || l <= 0 || p < 1 || p > l || f <= 0) throw FE.NUM;
      let done = 0;
      let d = 0;
      for (let i = 1; i <= p; i++) {
        d = Math.max(0, Math.min((c - done) * Math.min(1, f / l), c - s - done));
        done += d;
      }
      return d;
    },
    EFFECT: (rate, m) => {
      const [r, k] = [n(rate), int(m)];
      if (r <= 0 || k < 1) throw FE.NUM;
      return (1 + r / k) ** k - 1;
    },
    NOMINAL: (rate, m) => {
      const [r, k] = [n(rate), int(m)];
      if (r <= 0 || k < 1) throw FE.NUM;
      return k * ((1 + r) ** (1 / k) - 1);
    },
    RRI: (m, pv, fv) => {
      const [k, p, f] = [n(m), n(pv), n(fv)];
      if (k <= 0 || p === 0) throw FE.NUM;
      return (f / p) ** (1 / k) - 1;
    },
    PDURATION: (rate, pv, fv) => {
      const [r, p, f] = [n(rate), n(pv), n(fv)];
      if (r <= 0 || p <= 0 || f <= 0) throw FE.NUM;
      return (Math.log(f) - Math.log(p)) / Math.log(1 + r);
    },

    CONVERT: (value, from, to) => {
      const v = n(value);
      const [a, b] = [str(scalar(from)), str(scalar(to))];
      const [ta, tb] = [TEMP[TEMP_ALIAS[a] ?? a], TEMP[TEMP_ALIAS[b] ?? b]];
      if (ta && tb) return a === b ? v : Number(tb[1](ta[0](v)).toPrecision(15));
      const [ua, ub] = [unitOf(a), unitOf(b)];
      if (!ua || !ub || ua.kind !== ub.kind) throw FE.NA;
      return (v * ua.k) / ub.k;
    },
  };
}

/** 昔の名前 → 今の名前（引数が同じもの） */
export const ALIASES: Record<string, string> = {
  VAR: 'VAR.S', VARP: 'VAR.P', MODE: 'MODE.SNGL', PERCENTILE: 'PERCENTILE.INC', QUARTILE: 'QUARTILE.INC', PERCENTRANK: 'PERCENTRANK.INC',
  NORMDIST: 'NORM.DIST', NORMINV: 'NORM.INV', NORMSINV: 'NORM.S.INV', BINOMDIST: 'BINOM.DIST', CRITBINOM: 'BINOM.INV', POISSON: 'POISSON.DIST',
  CONFIDENCE: 'CONFIDENCE.NORM', EXPONDIST: 'EXPON.DIST', WEIBULL: 'WEIBULL.DIST', GAMMADIST: 'GAMMA.DIST', GAMMAINV: 'GAMMA.INV', LOGINV: 'LOGNORM.INV',
  BETAINV: 'BETA.INV', CHIDIST: 'CHISQ.DIST.RT', CHIINV: 'CHISQ.INV.RT', CHITEST: 'CHISQ.TEST', FDIST: 'F.DIST.RT', FINV: 'F.INV.RT', FTEST: 'F.TEST',
  TINV: 'T.INV.2T', COVAR: 'COVARIANCE.P', 'ERF.PRECISE': 'ERF', 'ERFC.PRECISE': 'ERFC', JIS: 'DBCS',
};

/** Excel 2010 より後に入り、ファイルに書くとき _xlfn. を付ける関数（Excel 2019 で保存して確かめたものと、それより新しい XLOOKUP など） */
export const XLFN_NAMES = (
  'AGGREGATE RRI PDURATION MODE.SNGL QUARTILE.INC QUARTILE.EXC PERCENTILE.INC PERCENTILE.EXC PERCENTRANK.INC PERCENTRANK.EXC VAR.S VAR.P RANK.AVG SKEW.P PERMUTATIONA ' +
  'FORMULATEXT ISFORMULA SHEET SHEETS BITAND CEILING.MATH CEILING.PRECISE FLOOR.MATH FLOOR.PRECISE NUMBERVALUE BASE DECIMAL UNICHAR UNICODE ENCODEURL GAUSS PHI XOR ARABIC ' +
  'BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITLSHIFT BITOR BITRSHIFT BITXOR CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST COMBINA ' +
  'CONFIDENCE.NORM CONFIDENCE.T ACOT ACOTH COT COTH CSC CSCH SEC SECH COVARIANCE.P COVARIANCE.S EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FORECAST.LINEAR ' +
  'GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HYPGEOM.DIST IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN LOGNORM.DIST LOGNORM.INV NEGBINOM.DIST NORM.DIST NORM.INV ' +
  'NORM.S.DIST NORM.S.INV POISSON.DIST T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T WEIBULL.DIST RANK.EQ STDEV.S STDEV.P IFNA IFS SWITCH CONCAT TEXTJOIN MAXIFS MINIFS DAYS ISOWEEKNUM ' +
  'XLOOKUP XMATCH TEXTBEFORE TEXTAFTER UNIQUE SEQUENCE ERF.PRECISE ERFC.PRECISE MUNIT WEBSERVICE'
).split(' ');
