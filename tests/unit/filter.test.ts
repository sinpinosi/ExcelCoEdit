import { describe, expect, it } from 'vitest';
import { type FilterState, columnValues, currentRegion, extendBottom, hiddenRows } from '../../src/core/filter';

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
  conds: new Map(conds.map(([c, v]) => [c, new Set(v)])),
  hidden: new Set(),
});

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
