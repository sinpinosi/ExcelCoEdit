/**
 * 罫線。セルの書式の bt・bb・bl・br（上・下・左・右）に「線の種類 色」の文字列で持つ（例: "thin #000000"）。
 * Excel と同じく、隣り合うセルのどちらかに線があれば、その境目に線を引く。
 */
import type { CellStyle, StylePatch } from './style';

export const BORDER_STYLES = [
  'thin',
  'medium',
  'thick',
  'dashed',
  'dotted',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
] as const;
export type BorderStyle = (typeof BORDER_STYLES)[number];

export const BORDER_RE = new RegExp(`^(${BORDER_STYLES.join('|')}) #[0-9a-f]{6}$`);

export type Side = 'bt' | 'bb' | 'bl' | 'br';
export const SIDES: Side[] = ['bt', 'bb', 'bl', 'br'];

export function parseBorder(s: string | undefined): { style: BorderStyle; color: string } | undefined {
  if (!s || !BORDER_RE.test(s)) return undefined;
  const [style, color] = s.split(' ');
  return { style: style as BorderStyle, color };
}

/** 画面の線（CSS の border の値と、線の太さ） */
export function borderCss(s: string | undefined): { css: string; w: number; color: string } | undefined {
  const b = parseBorder(s);
  if (!b) return undefined;
  const [w, kind] = (
    {
      thin: [1, 'solid'],
      hair: [1, 'dotted'],
      dotted: [1, 'dotted'],
      dashed: [1, 'dashed'],
      dashDot: [1, 'dashed'],
      dashDotDot: [1, 'dashed'],
      medium: [2, 'solid'],
      mediumDashed: [2, 'dashed'],
      mediumDashDot: [2, 'dashed'],
      mediumDashDotDot: [2, 'dashed'],
      slantDashDot: [2, 'dashed'],
      thick: [3, 'solid'],
      double: [3, 'double'],
    } as const
  )[b.style];
  return { css: `${w}px ${kind} ${b.color}`, w, color: b.color };
}

/** ツールバーの罫線の種類（Excel の「罫線」ボタンの一覧と同じ並び） */
export const BORDER_KINDS = [
  ['bottom', '下罫線'],
  ['top', '上罫線'],
  ['left', '左罫線'],
  ['right', '右罫線'],
  ['none', '枠なし'],
  ['all', '格子'],
  ['outside', '外枠'],
  ['thickOutside', '太い外枠'],
  ['doubleBottom', '下二重罫線'],
  ['thickBottom', '下太罫線'],
] as const;
export type BorderKind = (typeof BORDER_KINDS)[number][0];

import type { Rect } from './cellMerge';

/**
 * 範囲に罫線を引く・消すときの、セルごとの書式の変更。
 * 線を引く辺の向こう側のセルに違う線があれば消す（Excel と同じく、境目の線を1本にする）。
 * 枠なしは、範囲の外側のセルが持つ、範囲に接する線も消す。
 * max は表の端（その外のセルは見ない）。
 * 結合セルは左上のセルが外周の4辺の線を持つ（中の辺は引かない）。mergeAt はセルを含む結合の範囲。
 * open は、列・行をまるごと選んだのを値のある所までに詰めた側（下・右）。詰めた端は本当の端ではないので、外枠・下罫線などを引かない
 */
export function borderPatches(
  g: Rect,
  kind: BorderKind,
  styleOf: (r: number, c: number) => CellStyle | undefined,
  color = '#000000',
  max = { row: 1048576, col: 16384 },
  mergeAt: (r: number, c: number) => Rect | undefined = () => undefined,
  open: { bottom?: boolean; right?: boolean } = {},
): { row: number; col: number; patch: StylePatch }[] {
  const out = new Map<string, { row: number; col: number; patch: StylePatch }>();
  /** 辺の線を持つセル（結合の中の辺なら null） */
  const owner = (row: number, col: number, side: Side): [number, number] | null => {
    const m = mergeAt(row, col);
    if (!m) return [row, col];
    const edge = side === 'bt' ? row === m.r1 : side === 'bb' ? row === m.r2 : side === 'bl' ? col === m.c1 : col === m.c2;
    return edge ? [m.r1, m.c1] : null;
  };
  const styleAt = (row: number, col: number, side: Side) => {
    const o = owner(row, col, side);
    return o ? styleOf(o[0], o[1])?.[side] : undefined;
  };
  /** 決めた線。範囲に引く線（strong）は、向こう側の線を消す指示より優先する */
  const decided = new Map<string, { row: number; col: number; side: Side; v: string | null; strong: boolean }>();
  const put = (row0: number, col0: number, side: Side, v: string | null, strong: boolean) => {
    if (row0 < 1 || col0 < 1 || row0 > max.row || col0 > max.col) return;
    const o = owner(row0, col0, side);
    if (!o) return;
    const k = `${o[0]},${o[1]},${side}`;
    const prev = decided.get(k);
    if (prev && (prev.strong || !strong)) {
      if (strong) prev.v = v;
      return;
    }
    decided.set(k, { row: o[0], col: o[1], side, v, strong });
  };
  const opposite: Record<Side, [Side, number, number]> = { bt: ['bb', -1, 0], bb: ['bt', 1, 0], bl: ['br', 0, -1], br: ['bl', 0, 1] };
  /** 辺に線を引く（向こう側のセルの違う線は消す） */
  const draw = (row: number, col: number, side: Side, v: string | null) => {
    put(row, col, side, v, true);
    const [os, dr, dc] = opposite[side];
    const o = styleAt(row + dr, col + dc, os);
    if (o && o !== v) put(row + dr, col + dc, os, null, false);
  };
  const line = (s: string) => `${s} ${color}`;
  const { r1, c1, r2, c2 } = g;
  const edges = (v: (side: Side) => string | null, sides: Side[]) => {
    for (let c = c1; c <= c2; c++) {
      if (sides.includes('bt')) draw(r1, c, 'bt', v('bt'));
      if (sides.includes('bb') && !open.bottom) draw(r2, c, 'bb', v('bb'));
    }
    for (let r = r1; r <= r2; r++) {
      if (sides.includes('bl')) draw(r, c1, 'bl', v('bl'));
      if (sides.includes('br') && !open.right) draw(r, c2, 'br', v('br'));
    }
  };
  switch (kind) {
    case 'bottom':
      edges(() => line('thin'), ['bb']);
      break;
    case 'top':
      edges(() => line('thin'), ['bt']);
      break;
    case 'left':
      edges(() => line('thin'), ['bl']);
      break;
    case 'right':
      edges(() => line('thin'), ['br']);
      break;
    case 'doubleBottom':
      edges(() => line('double'), ['bb']);
      break;
    case 'thickBottom':
      edges(() => line('thick'), ['bb']);
      break;
    case 'outside':
      edges(() => line('thin'), SIDES);
      break;
    case 'thickOutside':
      edges(() => line('thick'), SIDES);
      break;
    case 'all':
      for (let r = r1; r <= r2; r++)
        for (let c = c1; c <= c2; c++)
          for (const s of SIDES) if (!(s === 'bb' && r === r2 && open.bottom) && !(s === 'br' && c === c2 && open.right)) draw(r, c, s, line('thin'));
      break;
    case 'none':
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) for (const s of SIDES) draw(r, c, s, null);
      break;
  }
  for (const d of decided.values()) {
    if ((styleOf(d.row, d.col)?.[d.side] ?? null) === d.v) continue;
    const k = `${d.row},${d.col}`;
    let e = out.get(k);
    if (!e) out.set(k, (e = { row: d.row, col: d.col, patch: {} }));
    e.patch[d.side] = d.v;
  }
  return [...out.values()];
}

/**
 * 結合を解除するときの書式の変更。結合セルの外周の線は左上のセルがまとめて持つので、
 * 解除したあとも Excel と同じく外周に線が残るよう、外周の各セルへ配り直す（左上のセルは自分の辺だけ残す）
 */
export function splitMergeBorders(m: Rect, styleOf: (r: number, c: number) => CellStyle | undefined): { row: number; col: number; patch: StylePatch }[] {
  const top = styleOf(m.r1, m.c1);
  if (!top || !SIDES.some((s) => top[s])) return [];
  const out = new Map<string, { row: number; col: number; patch: StylePatch }>();
  const set = (row: number, col: number, side: Side, v: string | null) => {
    if ((styleOf(row, col)?.[side] ?? null) === v) return;
    const k = `${row},${col}`;
    let e = out.get(k);
    if (!e) out.set(k, (e = { row, col, patch: {} }));
    e.patch[side] = v;
  };
  for (let c = m.c1; c <= m.c2; c++) {
    if (top.bt) set(m.r1, c, 'bt', top.bt);
    if (top.bb) set(m.r2, c, 'bb', top.bb);
  }
  for (let r = m.r1; r <= m.r2; r++) {
    if (top.bl) set(r, m.c1, 'bl', top.bl);
    if (top.br) set(r, m.c2, 'br', top.br);
  }
  if (m.r2 > m.r1 && top.bb) set(m.r1, m.c1, 'bb', null);
  if (m.c2 > m.c1 && top.br) set(m.r1, m.c1, 'br', null);
  return [...out.values()];
}
