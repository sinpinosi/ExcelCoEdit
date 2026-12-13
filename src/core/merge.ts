/**
 * 保存時の3方向の比較（save 方式）。
 * 比べるのはセルの「入力の文字列」（cellToInput）。基準＝自分が触る前、自分＝今の手元、相手＝今の .xlsx。
 */
import { type Workbook, cellToInput } from './model';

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
}

export function planMerge(changes: Change[], choices: Choices = new Map()): MergePlan {
  const plan: MergePlan = { keepMine: [], dropMine: [], conflicts: [] };
  for (const c of changes) {
    if (c.theirs === null || c.theirs === c.mine) plan.dropMine.push(c);
    else if (c.theirs === c.base) plan.keepMine.push(c);
    else {
      const ch = choices.get(c.key);
      if (ch && ch.theirs === c.theirs) (ch.choice === 'mine' ? plan.keepMine : plan.dropMine).push(c);
      else plan.conflicts.push(c);
    }
  }
  return plan;
}

/** before と after で入力が違うセル（両方にあるシートだけ）。skip のセルは除く */
export function changedCells(before: Workbook, after: Workbook, skip: Set<string> = new Set()): CellPos[] {
  const out: CellPos[] = [];
  for (const sa of after.sheets) {
    const sb = before.sheet(sa.name);
    if (!sb) continue;
    const seen = new Set<number>();
    const check = (row: number, col: number) => {
      const p = { sheet: sa.name, row, col };
      if (skip.has(cellKey(p))) return;
      if (cellToInput(sb.get(row, col)) !== cellToInput(sa.get(row, col))) out.push(p);
    };
    for (const [row, col] of sa.entries()) {
      seen.add(row * 16384 + col);
      check(row, col);
    }
    for (const [row, col] of sb.entries()) if (!seen.has(row * 16384 + col)) check(row, col);
  }
  return out;
}
