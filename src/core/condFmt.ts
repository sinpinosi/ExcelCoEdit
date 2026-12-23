/**
 * 条件付き書式。
 * ExcelJS は「重複する値」「〜で始まる・終わる」「〜を含まない」などの種類と「条件を満たす場合は停止」を保存で落とすので、
 * 元の XML（conditionalFormatting・x14 の extLst・書式の dxf）を取っておき、保存のときに書き戻す。
 * 画面には、読めた種類を重ねて出す（ツールでは編集しない。別シートを参照するものなど x14 だけにある規則は、残すだけで画面には出さない）。
 */
import JSZip from 'jszip';
import type { Rect } from './cellMerge';
import { type XNode, parseXml, sheetPaths } from './drawing';
import { type Value, type Workbook, Sheet, isError } from './model';
import { appendDxfs } from './pivots';
import { appendExts } from './slicers';
import { moveRelative } from './structure';
import { type CellStyle, resolveColor } from './style';
import { parseSqref } from './validation';

const CF_EXT = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}';

export interface KeptCondFmt {
  /** シート名 → 元の <conditionalFormatting>（並びのまま）と、x14 の <ext> */
  sheets: Map<string, { blocks: string[]; ext?: string }>;
  dxfs: Map<number, string>;
}

type Cfvo = { type: string; val?: string; gte: boolean };
export interface CondRule {
  type: string;
  rects: Rect[];
  priority: number;
  stop: boolean;
  op?: string;
  formulas: string[];
  style: CellStyle;
  /** 書式で明示的に外すもの（太字なしなど） */
  off: (keyof CellStyle)[];
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  above?: boolean;
  equal?: boolean;
  stdDev?: number;
  cfvo?: Cfvo[];
  colors?: string[];
  iconSet?: string;
  reverse?: boolean;
  hideValue?: boolean;
}

const kid = (n: XNode | undefined, local: string) => n?.children.find((c) => c.local === local);
const kids = (n: XNode | undefined, local: string) => n?.children.filter((c) => c.local === local) ?? [];
const yes = (v: string | undefined, def = false) => (v === undefined ? def : v === '1' || v === 'true');

/** 色の要素（rgb・theme・indexed・tint）を #rrggbb にする */
function colorOf(n: XNode | undefined, theme: string[]): string | undefined {
  if (!n) return undefined;
  const num = (k: string) => (n.attrs[k] === undefined ? undefined : Number(n.attrs[k]));
  return resolveColor({ argb: n.attrs.rgb, theme: num('theme'), indexed: num('indexed'), tint: num('tint') } as Parameters<typeof resolveColor>[0], theme);
}

/** dxf の書式。塗りつぶしは、セルの書式と違って bgColor が塗りの色 */
function dxfStyle(n: XNode | undefined, theme: string[]): { style: CellStyle; off: (keyof CellStyle)[] } {
  const style: CellStyle = {};
  const off: (keyof CellStyle)[] = [];
  const font = kid(n, 'font');
  const color = colorOf(kid(font, 'color'), theme);
  if (color) style.color = color;
  for (const [tag, key] of [['b', 'bold'], ['i', 'italic'], ['strike', 'strike']] as const) {
    const t = kid(font, tag);
    if (!t) continue;
    if (yes(t.attrs.val, true)) style[key] = true;
    else off.push(key);
  }
  const u = kid(font, 'u');
  if (u) {
    if (u.attrs.val === 'none') off.push('underline');
    else style.underline = /^double/.test(u.attrs.val ?? '') ? 'double' : 'single';
  }
  const pat = kid(kid(n, 'fill'), 'patternFill');
  if (pat) {
    const fill = colorOf(kid(pat, 'bgColor'), theme) ?? colorOf(kid(pat, 'fgColor'), theme);
    if (fill) style.fill = fill;
    else if (pat.attrs.patternType === 'none') off.push('fill');
  }
  const border = kid(n, 'border');
  for (const [tag, key] of [['top', 'bt'], ['bottom', 'bb'], ['left', 'bl'], ['right', 'br']] as const) {
    const b = kid(border, tag);
    if (b?.attrs.style && b.attrs.style !== 'none') style[key] = `${b.attrs.style} ${colorOf(kid(b, 'color'), theme) ?? '#000000'}`;
  }
  return { style, off };
}

function readRule(n: XNode, rects: Rect[], dxfs: XNode[], theme: string[]): CondRule {
  const a = n.attrs;
  const body = kid(n, 'colorScale') ?? kid(n, 'dataBar') ?? kid(n, 'iconSet');
  return {
    type: a.type ?? '',
    rects,
    priority: Number(a.priority ?? 0),
    stop: yes(a.stopIfTrue),
    op: a.operator,
    formulas: kids(n, 'formula').map((f) => f.text),
    ...dxfStyle(a.dxfId === undefined ? undefined : dxfs[Number(a.dxfId)], theme),
    rank: a.rank === undefined ? undefined : Number(a.rank),
    percent: yes(a.percent),
    bottom: yes(a.bottom),
    above: yes(a.aboveAverage, true),
    equal: yes(a.equalAverage),
    stdDev: Number(a.stdDev ?? 0),
    cfvo: body && kids(body, 'cfvo').map((c) => ({ type: c.attrs.type ?? 'num', val: c.attrs.val, gte: yes(c.attrs.gte, true) })),
    colors: body && kids(body, 'color').map((c) => colorOf(c, theme) ?? '#ffffff'),
    iconSet: body?.local === 'iconSet' ? (body.attrs.iconSet ?? '3TrafficLights1') : undefined,
    reverse: yes(body?.attrs.reverse),
    hideValue: body ? !yes(body.attrs.showValue, true) : false,
  };
}

/** 元のファイルの条件付き書式。kept は書き戻し用、rules は画面用（優先順位の順） */
export async function readCondFmt(bytes: Uint8Array, theme: string[]): Promise<{ kept?: KeptCondFmt; rules: Map<string, CondRule[]> }> {
  const zip = await JSZip.loadAsync(bytes);
  const stylesXml = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  let dxfs: XNode[] | undefined;
  const kept: KeptCondFmt = { sheets: new Map(), dxfs: new Map() };
  const rules = new Map<string, CondRule[]>();
  for (const [name, path] of await sheetPaths(zip)) {
    const xml = await zip.file(path)?.async('string');
    if (!xml || !/<(?:[\w.-]+:)?conditionalFormatting/.test(xml)) continue;
    const ws = parseXml(xml).children.find((c) => c.local === 'worksheet');
    if (!ws) continue;
    dxfs ??= kids(kid(parseXml(stylesXml).children.find((c) => c.local === 'styleSheet'), 'dxfs'), 'dxf');
    const blocks: string[] = [];
    const list: CondRule[] = [];
    for (const b of kids(ws, 'conditionalFormatting')) {
      blocks.push(carryNs(xml.slice(b.start, b.end), b, ws));
      const rects = parseSqref(b.attrs.sqref ?? '');
      for (const r of kids(b, 'cfRule')) {
        const d = r.attrs.dxfId === undefined ? undefined : dxfs[Number(r.attrs.dxfId)];
        if (d) kept.dxfs.set(Number(r.attrs.dxfId), stylesXml.slice(d.start, d.end));
        if (rects.length) list.push(readRule(r, rects, dxfs, theme));
      }
    }
    const ext = kids(kid(ws, 'extLst'), 'ext').find((e) => e.attrs.uri?.toUpperCase() === CF_EXT);
    kept.sheets.set(name, { blocks, ...(ext ? { ext: carryNs(xml.slice(ext.start, ext.end), ext, ws) } : {}) });
    if (list.length) rules.set(name, list.sort((a, b) => a.priority - b.priority));
  }
  return { ...(kept.sheets.size ? { kept } : {}), rules };
}

/** 切り出した要素が使う接頭辞を、ルートで宣言していれば要素に書き写す（ExcelJS が書くルートには宣言が無い） */
function carryNs(raw: string, n: XNode, root: XNode): string {
  let add = '';
  for (const [k, v] of Object.entries(root.attrs)) {
    if (!k.startsWith('xmlns') || n.attrs[k] !== undefined) continue;
    const p = k.slice(6);
    if (p && new RegExp(`[<\\s/]${p.replace(/[.\-]/g, '\\$&')}:`).test(raw)) add += ` ${k}="${v.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}"`;
  }
  const at = n.name.length + 1;
  return add ? raw.slice(0, at) + add + raw.slice(at) : raw;
}

/** conditionalFormatting より後に来る、worksheet 直下の要素 */
const AFTER = new Set(['dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);

/** 取っておいた条件付き書式を書き戻す（ExcelJS には書かせていない） */
export async function restoreCondFmt(bytes: Uint8Array, kept: KeptCondFmt | undefined): Promise<Uint8Array> {
  if (!kept?.sheets.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const { xml: styles, map } = appendDxfs((await zip.file('xl/styles.xml')?.async('string')) ?? '', kept.dxfs);
  if (kept.dxfs.size) zip.file('xl/styles.xml', styles);
  const paths = await sheetPaths(zip);
  for (const [name, k] of kept.sheets) {
    const path = paths.get(name);
    let xml = path ? await zip.file(path)?.async('string') : undefined;
    if (!path || !xml) continue;
    const blocks = k.blocks
      // 指す先の無い dxfId は外す（Excel が開けなくなる）
      .map((b) => b.replace(/(<(?:[\w.-]+:)?cfRule\b(?:[^>"']|"[^"]*"|'[^']*')*?)\sdxfId\s*=\s*["'](\d+)["']/g, (_m, head: string, id: string) => head + (map.has(Number(id)) ? ` dxfId="${map.get(Number(id))}"` : '')))
      .join('');
    const next = parseXml(xml).children.find((c) => c.local === 'worksheet')?.children.find((c) => AFTER.has(c.local));
    const at = next ? next.start : xml.lastIndexOf('</');
    xml = xml.slice(0, at) + blocks + xml.slice(at);
    if (k.ext) xml = appendExts(xml, 'worksheet', [k.ext]);
    zip.file(path, xml);
  }
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

/* ---------- 画面に出す書式を求める ---------- */

export interface CondLook {
  style: CellStyle;
  off: (keyof CellStyle)[];
  /** データバー：左端と右端（0〜1） */
  bar?: { from: number; to: number; color: string };
  icon?: { shape: 'arrow' | 'dot' | 'flag' | 'bars'; color: string; turn: number };
  hideValue?: boolean;
}

/** 数式を計算する（Engine.evaluate） */
type Evaluate = (sheet: Sheet, row: number, col: number, f: string) => Value;
const inRect = (g: Rect, r: number, c: number) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
const truthy = (v: Value) => (typeof v === 'number' ? v !== 0 : v === true);
const low = (v: Value) => (typeof v === 'string' ? `s${v.toLowerCase()}` : `${typeof v}${isError(v) ? v.error : String(v)}`);
/** Excel の大小の順（数値 < 文字 < 真偽値） */
function compare(a: Value, b: Value): number {
  const rank = (v: Value) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
  const [x, y] = [a ?? (typeof b === 'string' ? '' : 0), b ?? (typeof a === 'string' ? '' : 0)];
  if (rank(x) !== rank(y)) return rank(x) - rank(y);
  if (typeof x === 'string') return x.toLowerCase() === String(y).toLowerCase() ? 0 : x.toLowerCase() < String(y).toLowerCase() ? -1 : 1;
  return Number(x) - Number(y);
}
const mix = (a: string, b: string, t: number) =>
  '#' + [1, 3, 5].map((i) => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, '0')).join('');

/** 1シート分の条件付き書式の計算。セルの中身が変わったら作り直す */
export class CondView {
  private stats = new Map<CondRule, { nums: number[]; counts: Map<string, number>; avg: number; sd: number }>();
  private looks = new Map<number, CondLook | null>();

  constructor(
    private wb: Workbook,
    private sheet: Sheet,
    private value: (sheet: Sheet, row: number, col: number) => Value,
    private evaluate: Evaluate,
  ) {}

  look(row: number, col: number): CondLook | undefined {
    const key = Sheet.key(row, col);
    let v = this.looks.get(key);
    if (v === undefined) {
      v = this.compute(row, col);
      this.looks.set(key, v);
    }
    return v ?? undefined;
  }

  private compute(row: number, col: number): CondLook | null {
    const out: CondLook = { style: {}, off: [] };
    let hit = false;
    for (const rule of this.sheet.condRules ?? []) {
      if (!rule.rects.some((g) => inRect(g, row, col))) continue;
      let ok = false;
      try {
        ok = this.apply(rule, row, col, out);
      } catch {
        // 計算できない規則は出さない
      }
      if (!ok) continue;
      hit = true;
      // 先の規則が決めた項目は変えない
      for (const k of Object.keys(rule.style) as (keyof CellStyle)[]) if (!(k in out.style) && !out.off.includes(k)) Object.assign(out.style, { [k]: rule.style[k] });
      for (const k of rule.off) if (!(k in out.style) && !out.off.includes(k)) out.off.push(k);
      if (rule.stop) break;
    }
    return hit ? out : null;
  }

  private stat(rule: CondRule) {
    let s = this.stats.get(rule);
    if (s) return s;
    const nums: number[] = [];
    const counts = new Map<string, number>();
    for (const [r, c, cell] of this.sheet.entries()) {
      if ((cell.v === null && !cell.f) || !rule.rects.some((g) => inRect(g, r, c))) continue;
      const v = this.value(this.sheet, r, c);
      if (v === null || v === '') continue;
      if (typeof v === 'number') nums.push(v);
      counts.set(low(v), (counts.get(low(v)) ?? 0) + 1);
    }
    nums.sort((a, b) => a - b);
    const avg = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
    const sd = nums.length ? Math.sqrt(nums.reduce((a, b) => a + (b - avg) ** 2, 0) / nums.length) : 0;
    s = { nums, counts, avg, sd };
    this.stats.set(rule, s);
    return s;
  }

  /** 式を、範囲の左上から見た書き方のまま、このセルから見た式に直して計算する */
  private calc(rule: CondRule, f: string, row: number, col: number): Value {
    const r0 = Math.min(...rule.rects.map((g) => g.r1));
    const c0 = Math.min(...rule.rects.map((g) => g.c1));
    return this.evaluate(this.sheet, row, col, moveRelative(f, row - r0, col - c0, true));
  }

  private point(rule: CondRule, p: Cfvo, row: number, col: number, end: 'min' | 'max'): number {
    const { nums } = this.stat(rule);
    const [lo, hi] = [nums[0], nums[nums.length - 1]];
    const val = () => {
      const n = Number(p.val);
      if (p.val !== undefined && p.val !== '' && !Number.isNaN(n)) return n;
      const v = this.calc(rule, p.val ?? '0', row, col);
      if (typeof v !== 'number') throw new Error('数値でない');
      return v;
    };
    switch (p.type) {
      case 'min':
        return lo;
      case 'max':
        return hi;
      case 'autoMin':
        return Math.min(0, lo);
      case 'autoMax':
        return Math.max(0, hi);
      case 'percent':
        return lo + ((hi - lo) * val()) / 100;
      case 'percentile': {
        const k = ((nums.length - 1) * val()) / 100;
        const i = Math.floor(k);
        return nums[i] + ((nums[i + 1] ?? nums[i]) - nums[i]) * (k - i);
      }
      case 'num':
      case 'formula':
        return val();
      default:
        return end === 'min' ? lo : hi;
    }
  }

  private apply(rule: CondRule, row: number, col: number, out: CondLook): boolean {
    const v = this.value(this.sheet, row, col);
    const num = typeof v === 'number' ? v : null;
    switch (rule.type) {
      case 'cellIs': {
        if (isError(v)) return false;
        const x = this.calc(rule, rule.formulas[0] ?? '', row, col);
        if (isError(x)) return false;
        const d = compare(v, x);
        // 空のセルは、文字との比較や大小では当たらない（=0・<>x などは Excel と同じく当たる）
        switch (rule.op) {
          case 'equal':
            return d === 0;
          case 'notEqual':
            return d !== 0;
          case 'greaterThan':
            return d > 0;
          case 'lessThan':
            return d < 0;
          case 'greaterThanOrEqual':
            return d >= 0;
          case 'lessThanOrEqual':
            return d <= 0;
        }
        const y = this.calc(rule, rule.formulas[1] ?? '', row, col);
        if (isError(y)) return false;
        const [a, b] = compare(x, y) <= 0 ? [x, y] : [y, x];
        const inside = compare(v, a) >= 0 && compare(v, b) <= 0;
        return rule.op === 'between' ? inside : rule.op === 'notBetween' ? !inside : false;
      }
      case 'duplicateValues':
      case 'uniqueValues': {
        if (v === null || v === '') return false;
        const n = this.stat(rule).counts.get(low(v)) ?? 0;
        return rule.type === 'duplicateValues' ? n > 1 : n === 1;
      }
      case 'top10': {
        if (num === null) return false;
        const { nums } = this.stat(rule);
        const n = Math.max(1, rule.percent ? Math.floor((nums.length * (rule.rank ?? 10)) / 100) : (rule.rank ?? 10));
        return rule.bottom ? num <= nums[Math.min(n, nums.length) - 1] : num >= nums[Math.max(0, nums.length - n)];
      }
      case 'aboveAverage': {
        if (num === null) return false;
        const { avg, sd } = this.stat(rule);
        const line = avg + (rule.above ? 1 : -1) * (rule.stdDev ?? 0) * sd;
        return (rule.above ? num > line : num < line) || (!!rule.equal && num === line);
      }
      case 'colorScale': {
        if (num === null || !rule.cfvo?.length || out.style.fill) return false;
        const ps = rule.cfvo.map((p, i) => this.point(rule, p, row, col, i ? 'max' : 'min'));
        const cs = rule.colors!;
        let i = 0;
        while (i < ps.length - 2 && num > ps[i + 1]) i++;
        const t = ps[i + 1] === ps[i] ? (num >= ps[i + 1] ? 1 : 0) : Math.min(1, Math.max(0, (num - ps[i]) / (ps[i + 1] - ps[i])));
        out.style.fill = mix(cs[i], cs[i + 1] ?? cs[i], t);
        return true;
      }
      case 'dataBar': {
        if (num === null || rule.cfvo?.length !== 2 || out.bar) return false;
        const lo = Math.min(0, this.point(rule, rule.cfvo[0], row, col, 'min'));
        const hi = Math.max(0, this.point(rule, rule.cfvo[1], row, col, 'max'));
        const at = (x: number) => (hi === lo ? 0 : Math.min(1, Math.max(0, (x - lo) / (hi - lo))));
        out.bar = { from: Math.min(at(0), at(num)), to: Math.max(at(0), at(num)), color: num < 0 ? '#ff0000' : (rule.colors![0] ?? '#638ec6') };
        out.hideValue ||= rule.hideValue;
        return true;
      }
      case 'iconSet': {
        if (num === null || !rule.cfvo?.length || out.icon) return false;
        const n = rule.cfvo.length;
        let i = 0;
        rule.cfvo.forEach((p, k) => {
          if (!k) return;
          const x = this.point(rule, p, row, col, 'max');
          if (p.gte ? num >= x : num > x) i = k;
        });
        if (rule.reverse) i = n - 1 - i;
        const set = rule.iconSet!;
        const t = n > 1 ? i / (n - 1) : 1;
        const gray = /Gray/.test(set);
        const color = gray ? '#808080' : t < 0.34 ? '#d9534f' : t > 0.66 ? '#4caf50' : '#e8a90c';
        out.icon = { shape: /Arrows/.test(set) ? 'arrow' : /Flags/.test(set) ? 'flag' : /Rating|Quarters/.test(set) ? 'bars' : 'dot', color, turn: 180 - t * 180 };
        out.hideValue ||= rule.hideValue;
        return true;
      }
      default:
        // expression・containsText・beginsWith・containsBlanks・timePeriod など。Excel はどれにも同じ意味の式を書く
        return !!rule.formulas[0] && truthy(this.calc(rule, rule.formulas[0], row, col));
    }
  }
}
