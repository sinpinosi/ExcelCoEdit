import { describe, expect, it } from 'vitest';
import { Sheet } from '../../src/core/model';

/** 1列目に 1〜3 行・6〜7 行、3列目に 2 行・空のあと 5 行がある表 */
function sheet() {
  const s = new Sheet('S');
  for (const r of [1, 2, 3, 6, 7]) s.set(r, 1, { v: r });
  s.set(2, 3, { v: 'x' });
  s.set(2, 5, { v: 'y' });
  s.set(4, 1, { v: null, fmt: '0.0' }); // 表示形式だけのセルは空とみなす
  return s;
}

describe('Ctrl+矢印の行き先', () => {
  it('データの中からは続いているデータの端へ', () => {
    expect(sheet().jump(1, 1, 1, 0)).toEqual({ row: 3, col: 1 });
    expect(sheet().jump(7, 1, -1, 0)).toEqual({ row: 6, col: 1 });
  });
  it('データの端からは次のデータへ（表示形式だけのセルは飛ばす）', () => {
    expect(sheet().jump(3, 1, 1, 0)).toEqual({ row: 6, col: 1 });
    expect(sheet().jump(6, 1, -1, 0)).toEqual({ row: 3, col: 1 });
  });
  it('空のセルからは次のデータへ', () => {
    expect(sheet().jump(5, 1, 1, 0)).toEqual({ row: 6, col: 1 });
    expect(sheet().jump(2, 2, 0, 1)).toEqual({ row: 2, col: 3 });
    expect(sheet().jump(2, 3, 0, 1)).toEqual({ row: 2, col: 5 });
  });
  it('先にデータが無ければシートの端へ', () => {
    expect(sheet().jump(7, 1, 1, 0)).toEqual({ row: 1048576, col: 1 });
    expect(sheet().jump(2, 5, 0, 1)).toEqual({ row: 2, col: 16384 });
    expect(sheet().jump(10, 4, -1, 0)).toEqual({ row: 1, col: 4 });
    expect(sheet().jump(10, 4, 0, -1)).toEqual({ row: 10, col: 1 });
  });
  it('端ではその場にとどまる', () => {
    expect(sheet().jump(1, 1, -1, 0)).toEqual({ row: 1, col: 1 });
    expect(sheet().jump(1, 1, 0, -1)).toEqual({ row: 1, col: 1 });
  });
  it('Ctrl+End は値のある最後の行と列', () => {
    expect(sheet().lastUsed()).toEqual({ row: 7, col: 5 });
  });
});
