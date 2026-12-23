/**
 * 保存時の3方向の比較（save 方式）。
 * 比べるのはセルの「入力の文字列」（cellToInput）。基準＝自分が触る前、自分＝今の手元、相手＝今の .xlsx。
 */
import { formatNumber } from './format';
import { type Cell, type Workbook, Sheet, cellToInput, parseInput } from './model';
import { type CellStyle, STYLE_KEYS, sameStyle } from './style';

/**
 * .xlsx の中身の指紋（cyrb53 ＋ 大きさ）。更新時刻だけだと、ファイルサーバの時刻の粒度（1〜2秒）の中で
 * 別の人が書いたときに見落とすので、中身でも比べる。暗号用ではない（偶然の一致を避けるだけ）
 */
export function contentHash(b: Uint8Array): string {
  let h1 = 0xdeadbeef;
  let h2 = 0x41c6ce57;
  for (let i = 0; i < b.length; i++) {
    h1 = Math.imul(h1 ^ b[i], 2654435761);
    h2 = Math.imul(h2 ^ b[i], 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  const hex = (n: number) => (n >>> 0).toString(16).padStart(8, '0');
  return `${b.length}:${hex(h2)}${hex(h1)}`;
}

const showDate = (v: number, f: string) => formatNumber(v, f);

/**
 * 自分の値を相手の .xlsx に当てるときのセル。
 * 自分が表示形式を変えていなければ、相手の表示形式（相手が後から付けたものかもしれない）を残す。
 * ただし相手の表示形式にすると自分の入力の見え方（日付・%）が変わるなら、自分の表示形式のまま
 * （自分が標準なら 'General' を明示する。fmt が無いと、書き戻しのときに相手の表示形式がファイルに残る）
 */
export function keepMineCell(mine: Cell | undefined, baseFmt: string | undefined, theirsFmt: string | undefined): Cell | undefined {
  const m = mine ? { ...mine } : undefined;
  if (m?.fmt !== baseFmt || theirsFmt === baseFmt) return m;
  const out: Cell = { ...(m ?? { v: null }) };
  if (theirsFmt) out.fmt = theirsFmt;
  else delete out.fmt;
  if (cellToInput(out, showDate) !== cellToInput(m, showDate)) return m?.fmt ? m : { ...m!, fmt: 'General' };
  return out;
}

export interface CellPos {
  sheet: string;
  row: number;
  col: number;
}

export const cellKey = (p: CellPos) => `${p.sheet.toLowerCase()}\u0000${p.row}\u0000${p.col}`;

export interface Change {
  key: string;
  pos: CellPos;
  /** 自分が触る前の入力 */
  base: string;
  /** 自分の入力 */
  mine: string;
  /** 今の .xlsx の入力（シートが無ければ null） */
  theirs: string | null;
  /** 表示形式（入力の文字列に出ない違い。日付の形式など） */
  baseFmt?: string;
  mineFmt?: string;
  theirsFmt?: string;
  /** 書式（値とは別に、項目ごとに3方向で合わせる） */
  baseStyle?: CellStyle;
  mineStyle?: CellStyle;
  theirsStyle?: CellStyle;
}

export type Choice = 'mine' | 'theirs';

/** 前の回で利用者が選んだもの。相手の値がその時と同じなら、もう聞かない */
export type Choices = Map<string, { choice: Choice; theirs: string | null }>;

export interface MergePlan {
  /** 自分の値を新しい .xlsx に当てるセル（自分だけが変えた・ぶつかって自分を選んだ） */
  keepMine: Change[];
  /** 自分の変更を捨てるセル（相手と同じ値になった・ぶつかって相手を選んだ・シートが無くなった） */
  dropMine: Change[];
  /** まだ選んでいない、ぶつかったセル */
  conflicts: Change[];
  /** 値は変えず書式だけ変えたセル（値は相手のまま、書式だけ合わせる） */
  styleOnly: Change[];
  /** 値は変えず表示形式だけ変えたセルで、相手が値を変えたもの（値は相手のまま、表示形式は自分のもの） */
  fmtOnly: Change[];
}

/**
 * 書式を項目ごとに3方向で合わせる。自分が変えた項目は自分の値、それ以外は相手の値
 * （同じ項目を両方が違う値にしていたら自分を優先する。値のように選ばせるほどではないため）
 */
export function mergeStyle(base: CellStyle | undefined, mine: CellStyle | undefined, theirs: CellStyle | undefined): CellStyle | undefined {
  const out: Record<string, unknown> = {};
  for (const k of STYLE_KEYS) {
    const v = (mine?.[k] ?? undefined) !== (base?.[k] ?? undefined) ? mine?.[k] : theirs?.[k];
    if (v !== undefined) out[k] = v;
  }
  return Object.keys(out).length ? (out as CellStyle) : undefined;
}

/** 表示形式による入力の見え方（0.5 と 50%）を除いて、同じ値か */
function sameValue(a: string, b: string): boolean {
  if (a === b) return true;
  const [x, y] = [parseInput(a), parseInput(b)];
  if (x.f || y.f) return x.f === y.f;
  if (typeof x.v === 'number' && typeof y.v === 'number') return Math.abs(x.v - y.v) <= Math.abs(x.v) * 1e-14;
  return JSON.stringify(x.v) === JSON.stringify(y.v);
}

export function planMerge(changes: Change[], choices: Choices = new Map()): MergePlan {
  const plan: MergePlan = { keepMine: [], dropMine: [], conflicts: [], styleOnly: [], fmtOnly: [] };
  for (const c of changes) {
    // シートが無くなった
    if (c.theirs === null) {
      plan.dropMine.push(c);
      continue;
    }
    // 値も表示形式も変えていない（書式だけ変えた）
    if (c.mine === c.base && c.mineFmt === c.baseFmt) {
      plan.styleOnly.push(c);
      continue;
    }
    // 入力が相手と同じでも、自分だけが表示形式を変えていたら、その表示形式を書く
    if (c.theirs === c.mine && c.mineFmt !== c.theirsFmt && c.mineFmt !== c.baseFmt) plan.keepMine.push(c);
    else if (c.theirs === c.mine) plan.dropMine.push(c);
    else if (c.theirs === c.base) plan.keepMine.push(c);
    // 自分は表示形式だけを変えた：値は相手のものにする。相手が表示形式だけを変えたなら、値は自分のもの
    else if (sameValue(c.mine, c.base)) plan.fmtOnly.push(c);
    else if (sameValue(c.theirs, c.base)) plan.keepMine.push(c);
    else {
      const ch = choices.get(c.key);
      if (ch && ch.theirs === c.theirs) (ch.choice === 'mine' ? plan.keepMine : plan.dropMine).push(c);
      else plan.conflicts.push(c);
    }
  }
  return plan;
}

/** before と after で入力か書式が違うセル（両方にあるシートだけ）。skip のセルは除く */
export function changedCells(before: Workbook, after: Workbook, skip: Set<string> = new Set()): CellPos[] {
  const out: CellPos[] = [];
  for (const sa of after.sheets) {
    const sb = before.sheet(sa.name);
    if (!sb) continue;
    const seen = new Set<number>();
    const check = (row: number, col: number) => {
      const p = { sheet: sa.name, row, col };
      if (skip.has(cellKey(p))) return;
      if (cellToInput(sb.get(row, col)) !== cellToInput(sa.get(row, col)) || !sameStyle(sb.style(row, col), sa.style(row, col))) out.push(p);
    };
    // 値か書式のあるセル
    const visit = (sh: typeof sa) => {
      for (const [row, col] of [...sh.entries(), ...sh.styledCells()]) {
        const k = Sheet.key(row, col);
        if (seen.has(k)) continue;
        seen.add(k);
        check(row, col);
      }
    };
    visit(sa);
    visit(sb);
  }
  return out;
}
