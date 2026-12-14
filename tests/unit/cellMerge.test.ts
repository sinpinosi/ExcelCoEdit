import { describe, expect, it } from 'vitest';
import { expandToMerges, normRange, parseRange, resolveMerges } from '../../src/core/cellMerge';

describe('結合の範囲', () => {
  it('角の順・大文字小文字を揃え、1セルや読めない範囲は null', () => {
    expect(normRange('b2:a1')).toBe('A1:B2');
    expect(normRange('A2:B1')).toBe('A1:B2');
    expect(normRange('A1:A1')).toBeNull();
    expect(normRange('A1')).toBeNull();
    expect(normRange('A0:B2')).toBeNull();
    expect(normRange('XFE1:XFE2')).toBeNull();
    expect(parseRange('C3:A1')).toEqual({ r1: 1, c1: 1, r2: 3, c2: 3 });
  });

  it('新しい記録から順に残し、重なる古い結合とファイルの結合は外す。解除の記録はファイルの結合を外す', () => {
    // 新しい順：A1:B2 の結合、C1:D1 の解除、B2:C3 の結合（A1:B2 と重なるので消える）
    const out = resolveMerges(['C1:D1', 'E5:F6', 'B1:C1'], [
      { range: 'A1:B2', on: true },
      { range: 'C1:D1', on: false },
      { range: 'B2:C3', on: true },
    ]);
    expect(out).toEqual(['A1:B2', 'E5:F6']);
  });

  it('一部だけ重なる結合を含むまで広げる（連なっていても）', () => {
    const ms = [parseRange('B2:C3')!, parseRange('C4:D5')!];
    expect(expandToMerges(parseRange('A1:B2')!, ms)).toEqual({ r1: 1, c1: 1, r2: 3, c2: 3 });
    expect(expandToMerges(parseRange('A1:C4')!, ms)).toEqual({ r1: 1, c1: 1, r2: 5, c2: 4 });
    expect(expandToMerges(parseRange('E1:F1')!, ms)).toEqual({ r1: 1, c1: 5, r2: 1, c2: 6 });
  });
});
