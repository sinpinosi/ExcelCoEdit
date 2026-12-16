import { describe, expect, it } from 'vitest';
import { findRefs, pointSpan, refColors } from '../../src/core/refs';

const pick = (t: string) => findRefs(t).map((r) => ({ s: t.slice(r.start, r.end), sheet: r.sheet, box: [r.r1, r.c1, r.r2, r.c2] }));

describe('findRefs', () => {
  it('= で始まらなければ参照なし', () => {
    expect(findRefs('A1+B2')).toEqual([]);
  });
  it('セル・範囲・$ 付き', () => {
    expect(pick('=A1+$B$2*SUM(C3:D$4)')).toEqual([
      { s: 'A1', sheet: undefined, box: [1, 1, 1, 1] },
      { s: '$B$2', sheet: undefined, box: [2, 2, 2, 2] },
      { s: 'C3:D$4', sheet: undefined, box: [3, 3, 4, 4] },
    ]);
  });
  it('逆向きの範囲は左上・右下に並べ直す', () => {
    expect(pick('=SUM(B5:A1)')[0].box).toEqual([1, 1, 5, 2]);
  });
  it('列まるごと・行まるごと', () => {
    expect(pick('=SUM(A:B)+SUM(2:3)').map((r) => r.box)).toEqual([
      [1, 1, 1048576, 2],
      [2, 1, 3, 16384],
    ]);
  });
  it('シート名付き', () => {
    expect(pick("=Sheet2!A1+'売上 表'!B2:C3+売上!D4")).toEqual([
      { s: 'Sheet2!A1', sheet: 'Sheet2', box: [1, 1, 1, 1] },
      { s: "'売上 表'!B2:C3", sheet: '売上 表', box: [2, 2, 3, 3] },
      { s: '売上!D4', sheet: '売上', box: [4, 4, 4, 4] },
    ]);
  });
  it('文字列・関数名・表の外は参照にしない', () => {
    expect(pick('=IF(A1="B2",LOG10(C3),XFE1)').map((r) => r.s)).toEqual(['A1', 'C3']);
  });
  it('後ろにもシート名を書いた範囲・" を含むシート名・構造化参照', () => {
    expect(pick('=SUM(Sheet2!A1:Sheet2!B2)')).toEqual([{ s: 'Sheet2!A1:Sheet2!B2', sheet: 'Sheet2', box: [1, 1, 2, 2] }]);
    expect(pick(`='a"b'!A1+B2`).map((r) => r.s)).toEqual([`'a"b'!A1`, 'B2']);
    expect(pick('=Tbl1[Col]+A1').map((r) => r.s)).toEqual(['A1']);
    // 列名がセル番地に見えても […] の中は参照ではない（入れ子・' の印も）
    expect(pick('=Table1[@Q1]*2+B2').map((r) => r.s)).toEqual(['B2']);
    expect(pick('=SUM(Table1[[#This Row],[Q1]:[Q2]])+C3').map((r) => r.s)).toEqual(['C3']);
    expect(pick("=Table1[A'[1']]+D4").map((r) => r.s)).toEqual(['D4']);
  });
  it('入力の途中（A1: まで）でも A1 は参照', () => {
    expect(pick('=SUM(A1:').map((r) => r.s)).toEqual(['A1']);
  });
});

describe('refColors', () => {
  it('同じ範囲は同じ色、違う範囲は次の色', () => {
    expect(refColors(findRefs('=A1+B1+$A$1+Sheet2!A1'))).toEqual([0, 1, 0, 2]);
  });
});

describe('pointSpan', () => {
  const at = (t: string, i = t.length, j = i) => pointSpan(t, i, j);
  it('= ( , 演算子 の直後なら入れられる', () => {
    for (const t of ['=', '=SUM(', '=SUM(A1,', '=A1+', '=A1*', '=A1&', '=A1>=', '=SUM(A1:']) expect(at(t)).toEqual({ start: t.length, end: t.length });
  });
  it('番地・数値・閉じ括弧の直後や、= で始まらない入力では入れない', () => {
    for (const t of ['=A1', '=12', '=SUM(A1)', 'abc', '=50%']) expect(at(t)).toBeNull();
    expect(at('', 0)).toBeNull();
  });
  it('文字列の中・番地の直前では入れない', () => {
    expect(at('=IF(A1="x,')).toBeNull();
    expect(at('=IF(A1="a""b",')).toEqual({ start: 14, end: 14 });
    expect(at("='売上 (表)'!A1+")).toEqual({ start: 13, end: 13 });
    expect(at('=+A1', 2)).toBeNull();
    expect(at('=SUM(+)', 5)).toEqual({ start: 5, end: 5 });
  });
  it('選んだ文字は置き換える', () => {
    expect(at('=A1+B2', 4, 6)).toEqual({ start: 4, end: 6 });
  });
  it('前にクリックで入れた参照の直後なら、その参照を置き換える', () => {
    expect(pointSpan('=SUM(B3', 7, 7, { start: 5, end: 7, text: 'B3' })).toEqual({ start: 5, end: 7 });
    // 打ち直して中身が変わっていれば置き換えない
    expect(pointSpan('=SUM(B4', 7, 7, { start: 5, end: 7, text: 'B3' })).toBeNull();
  });
});
