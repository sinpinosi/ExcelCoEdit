/**
 * セルの結合の範囲（"A1:B2"）の扱い。
 * 共同編集では範囲ごとに「結合する／解除する」を後勝ちで当て、重なった結合は後に書いた方を残す。
 */
import { nameToCol, toAddr } from './addr';

export interface Rect {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

const MAX_ROW = 1048576;
const MAX_COL = 16384;

/** "A1:B2" を範囲にする（角の順は問わない）。読めなければ null */
export function parseRange(a: string): Rect | null {
  const m = /^([A-Z]{1,3})(\d{1,7}):([A-Z]{1,3})(\d{1,7})$/i.exec(a);
  if (!m) return null;
  const ra = Number(m[2]);
  const rb = Number(m[4]);
  const ca = nameToCol(m[1]);
  const cb = nameToCol(m[3]);
  const r = { r1: Math.min(ra, rb), c1: Math.min(ca, cb), r2: Math.max(ra, rb), c2: Math.max(ca, cb) };
  if (r.r1 < 1 || r.c1 < 1 || r.r2 > MAX_ROW || r.c2 > MAX_COL) return null;
  return r;
}

export const rangeText = (r: Rect) => `${toAddr(r.r1, r.c1)}:${toAddr(r.r2, r.c2)}`;

/** 揃えた書き方（大文字・左上:右下）。結合にならない範囲（1セル）や読めない範囲は null */
export function normRange(a: string): string | null {
  const r = parseRange(a);
  if (!r || (r.r1 === r.r2 && r.c1 === r.c2)) return null;
  return rangeText(r);
}

export const overlaps = (a: Rect, b: Rect) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

/**
 * 結合の一覧を求める。base はファイルにあった結合、changes は範囲ごとの最新の記録（新しい順に並べて渡す）。
 * 解除の記録がある範囲は base から外し、結合の記録は新しい方から、既に残したものと重ならなければ残す。
 * base は記録より古いものとして、どれとも重ならなければ残す。
 */
export function resolveMerges(base: string[], changes: { range: string; on: boolean }[]): string[] {
  const off = new Set(changes.filter((c) => !c.on).map((c) => c.range));
  const kept: Rect[] = [];
  const out: string[] = [];
  const take = (a: string) => {
    const r = parseRange(a);
    if (!r || kept.some((k) => overlaps(k, r))) return;
    kept.push(r);
    out.push(rangeText(r));
  };
  for (const c of changes) if (c.on) take(c.range);
  for (const b of base) {
    const n = normRange(b);
    if (n && !off.has(n)) take(n);
  }
  return out;
}

/** 結合の一覧を1範囲分変える（結合するときは、重なる結合を外す）。新しい一覧を返す */
export function putMerge(merges: string[], range: string, on: boolean): string[] {
  const r = parseRange(range)!;
  const rest = merges.filter((m) => {
    const x = parseRange(m);
    return on ? !x || !overlaps(x, r) : normRange(m) !== range;
  });
  return on ? [...rest, range] : rest;
}

/** 範囲に一部だけ重なる結合があれば、それを含むまで広げる（Excel と同じ） */
export function expandToMerges(r: Rect, merges: Rect[]): Rect {
  const x = { ...r };
  for (let changed = true; changed; ) {
    changed = false;
    for (const m of merges) {
      if (!overlaps(x, m)) continue;
      if (m.r1 < x.r1 || m.c1 < x.c1 || m.r2 > x.r2 || m.c2 > x.c2) {
        x.r1 = Math.min(x.r1, m.r1);
        x.c1 = Math.min(x.c1, m.c1);
        x.r2 = Math.max(x.r2, m.r2);
        x.c2 = Math.max(x.c2, m.c2);
        changed = true;
      }
    }
  }
  return x;
}
