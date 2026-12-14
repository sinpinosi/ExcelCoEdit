import { describe, expect, it } from 'vitest';
import {
  type ColCond,
  type FilterState,
  type Look,
  columnColors,
  columnValues,
  currentRegion,
  extendBottom,
  hiddenRows,
  isNumberColumn,
  matchRule,
  sortOrder,
} from '../../src/core/filter';
import type { CellStyle } from '../../src/core/style';

/** 行ごとの文字の配列から、filled と text を作る（1行目・1列目から） */
function grid(rows: string[][]) {
  const text = (r: number, c: number) => rows[r - 1]?.[c - 1] ?? '';
  const filled = (r: number, c: number) => text(r, c) !== '';
  return { text, filled };
}

const table = grid([
  ['名前', '部署', '点'],
  ['佐藤', '営業', '10'],
  ['鈴木', '開発', '2'],
  ['高橋', '営業', ''],
  ['田中', '総務', '10'],
]);

const state = (conds: [number, string[]][] = []): FilterState => ({
  header: 1,
  c1: 1,
  c2: 3,
  r2: 5,
  conds: new Map(conds.map(([c, v]) => [c, { kind: 'values', allow: new Set(v) }])),
  hidden: new Set(),
});

/** 条件を1つ付けた状態 */
const withCond = (col: number, cond: ColCond, r2 = 5): FilterState => ({ ...state(), r2, conds: new Map([[col, cond]]) });

describe('表の範囲', () => {
  it('表の中のどのセルからでも、周りの続いたデータまで広げる', () => {
    expect(currentRegion(table.filled, 3, 2, 100, 100)).toEqual({ r1: 1, c1: 1, r2: 5, c2: 3 });
    expect(currentRegion(table.filled, 1, 1, 100, 100)).toEqual({ r1: 1, c1: 1, r2: 5, c2: 3 });
  });
  it('空のセルでも、斜めの隣に値があれば表に入れる。周りにも無ければ null', () => {
    const g = grid([['a', ''], ['', ''], ['', '', '', 'x']]);
    expect(currentRegion(g.filled, 2, 2, 100, 100)).toEqual({ r1: 1, c1: 1, r2: 2, c2: 2 });
    expect(currentRegion(g.filled, 5, 5, 100, 100)).toBeNull();
  });
  it('空の行・列で区切られた別の表は含めない', () => {
    const g = grid([['a', 'b', '', 'z'], ['1', '2'], [], ['9']]);
    expect(currentRegion(g.filled, 1, 1, 100, 100)).toEqual({ r1: 1, c1: 1, r2: 2, c2: 2 });
  });
  it('書き足した行まで下端を伸ばす', () => {
    const g = grid([['h', 'h'], ['1', ''], ['', '2'], ['', ''], ['3', '']]);
    expect(extendBottom(g.filled, { c1: 1, c2: 2, r2: 2 }, 100)).toBe(3);
  });
});

describe('値の一覧と隠す行', () => {
  it('値は重なりをまとめ、数字は数の順、空白は最後に並べる', () => {
    expect(columnValues(state(), table.text, 3)).toEqual(['2', '10', '']);
    expect(columnValues(state(), table.text, 2)).toEqual(['営業', '開発', '総務'].sort((a, b) => a.localeCompare(b, 'ja')));
  });
  it('ほかの列の条件で隠れる行の値は、一覧に出さない（自分の列の条件は見ない）', () => {
    const st = state([
      [2, ['営業']],
      [3, ['10']],
    ]);
    expect(columnValues(st, table.text, 3)).toEqual(['10', '']);
    expect(columnValues(st, table.text, 2)).toEqual(['営業', '総務'].sort((a, b) => a.localeCompare(b, 'ja')));
  });
  it('条件に合わない行を隠す。見出しと表の外は隠さない', () => {
    expect([...hiddenRows(state([[2, ['営業']]]), table.text)]).toEqual([3, 5]);
    expect([...hiddenRows(state([[3, ['']]]), table.text)]).toEqual([2, 3, 5]);
    expect([...hiddenRows(state([[2, ['営業']], [3, ['10']]]), table.text)]).toEqual([3, 4, 5]);
    expect(hiddenRows(state(), table.text).size).toBe(0);
  });
});

describe('色フィルター', () => {
  const fills: Record<number, CellStyle> = { 2: { fill: '#ffff00' }, 4: { fill: '#ffff00', color: '#ff0000' }, 5: { color: '#ff0000' } };
  const l: Look = { text: table.text, style: (r, c) => (c === 1 ? fills[r] : undefined) };
  it('列で使われている色を出す。塗りなし・自動は最後', () => {
    expect(columnColors(state(), l, 1, 'fill')).toEqual(['#ffff00', null]);
    expect(columnColors(state(), l, 1, 'color')).toEqual(['#ff0000', null]);
    expect(columnColors(state(), l, 2, 'fill')).toEqual([null]);
  });
  it('選んだ色の行だけ残す。null は塗りの無い行', () => {
    expect([...hiddenRows(withCond(1, { kind: 'color', target: 'fill', color: '#ffff00' }), l)]).toEqual([3, 5]);
    expect([...hiddenRows(withCond(1, { kind: 'color', target: 'fill', color: null }), l)]).toEqual([2, 4]);
    expect([...hiddenRows(withCond(1, { kind: 'color', target: 'color', color: '#ff0000' }), l)]).toEqual([2, 3]);
  });
});

describe('テキスト・数値フィルター', () => {
  it('文字の比べ方（大文字・小文字は区別しない。= は * と ? が使える）', () => {
    expect(matchRule({ op: 'begins', v: 'ab' }, 'ABC', null)).toBe(true);
    expect(matchRule({ op: 'nends', v: 'c' }, 'abc', null)).toBe(false);
    expect(matchRule({ op: 'has', v: '業' }, '営業', null)).toBe(true);
    expect(matchRule({ op: 'nhas', v: '業' }, '総務', null)).toBe(true);
    expect(matchRule({ op: 'eq', v: '営*' }, '営業', null)).toBe(true);
    expect(matchRule({ op: 'eq', v: '?業' }, '営業部', null)).toBe(false);
    expect(matchRule({ op: 'eq', v: 'a~*' }, 'a*', null)).toBe(true);
    expect(matchRule({ op: 'eq', v: 'a.b' }, 'axb', null)).toBe(false);
    expect(matchRule({ op: 'ne', v: '営業' }, '開発', null)).toBe(true);
  });
  it('数どうしは数で比べる。空白は大きい・小さいのどちらにも入らない', () => {
    expect(matchRule({ op: 'gt', v: '9' }, '10', 10)).toBe(true);
    expect(matchRule({ op: 'le', v: '2' }, '2', 2)).toBe(true);
    expect(matchRule({ op: 'eq', v: '10' }, '10.0', 10)).toBe(true);
    expect(matchRule({ op: 'lt', v: '5' }, '', null)).toBe(false);
    expect(matchRule({ op: 'gt', v: '5' }, '', null)).toBe(false);
  });
  it('2つの条件を「かつ」「または」でつなぐ', () => {
    const and: ColCond = { kind: 'custom', a: { op: 'ge', v: '2' }, b: { op: 'lt', v: '10' } };
    expect([...hiddenRows(withCond(3, and), table.text)]).toEqual([2, 4, 5]);
    const or: ColCond = { kind: 'custom', a: { op: 'eq', v: '佐藤' }, b: { op: 'eq', v: '田中' }, or: true };
    expect([...hiddenRows(withCond(1, or), table.text)]).toEqual([3, 4]);
  });
  it('数値フィルターを出す列は、空でない値の半分以上が数の列', () => {
    expect(isNumberColumn(state(), table.text, 3)).toBe(true);
    expect(isNumberColumn(state(), table.text, 2)).toBe(false);
  });
});

describe('トップテン・平均', () => {
  const nums = grid([['点'], ['5'], ['1'], ['9'], [''], ['3'], ['7']]);
  const st = (cond: ColCond) => withCond(1, cond, 7);
  it('上位・下位の項目数と、パーセント（同じ値は全部残す）', () => {
    expect([...hiddenRows(st({ kind: 'top', n: 2 }), nums.text)]).toEqual([2, 3, 5, 6]);
    expect([...hiddenRows(st({ kind: 'top', n: 2, bottom: true }), nums.text)]).toEqual([2, 4, 5, 7]);
    expect([...hiddenRows(st({ kind: 'top', n: 40, percent: true }), nums.text)]).toEqual([2, 3, 5, 6]);
    expect([...hiddenRows(st({ kind: 'top', n: 10 }), nums.text)]).toEqual([5]);
  });
  it('平均（5）より上・下。空白は残さない', () => {
    expect([...hiddenRows(st({ kind: 'avg' }), nums.text)]).toEqual([2, 3, 5, 6]);
    expect([...hiddenRows(st({ kind: 'avg', below: true }), nums.text)]).toEqual([2, 4, 5, 7]);
  });
});

describe('並べ替えの順番', () => {
  const g = grid([['h'], ['b'], ['10'], [''], ['2'], ['A'], ['2']]);
  const rows = [2, 3, 4, 5, 6, 7];
  it('昇順は数→文字の順、空白は最後。同じ値は元の順のまま', () => {
    expect(sortOrder(rows, g.text, 1, {})).toEqual([5, 7, 3, 6, 2, 4]);
  });
  it('降順は文字→数の順、空白はやはり最後', () => {
    expect(sortOrder(rows, g.text, 1, { desc: true })).toEqual([2, 6, 3, 5, 7, 4]);
  });
  it('色で並べ替えは、選んだ色の行を先に（ほかは元の順）', () => {
    const l: Look = { text: g.text, style: (r) => (r === 4 || r === 6 ? { fill: '#00ff00' } : undefined) };
    expect(sortOrder(rows, l, 1, { target: 'fill', color: '#00ff00' })).toEqual([4, 6, 2, 3, 5, 7]);
  });
});
