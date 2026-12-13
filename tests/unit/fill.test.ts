import { describe, expect, it } from 'vitest';
import { copyCell, fillCopy, fillSeries, shiftFormula } from '../../src/core/fill';
import { dateToSerial } from '../../src/core/format';

describe('shiftFormula', () => {
  it('相対参照だけをずらす', () => {
    expect(shiftFormula('A1+$B$2+C$3+$D4', 2, 1)).toBe('B3+$B$2+D$3+$D6');
  });
  it('範囲・他シート・列や行まるごと', () => {
    expect(shiftFormula('SUM(A1:B2)', 1, 0)).toBe('SUM(A2:B3)');
    expect(shiftFormula("Sheet2!A1+'売上 表'!B2", 1, 0)).toBe("Sheet2!A2+'売上 表'!B3");
    expect(shiftFormula('SUM(A:A)+SUM(1:2)', 1, 1)).toBe('SUM(B:B)+SUM(2:3)');
  });
  it('文字列・関数名は触らない', () => {
    expect(shiftFormula('IF(A1="B2",LOG10(C3),0)', 1, 0)).toBe('IF(A2="B2",LOG10(C4),0)');
  });
  it('はみ出した参照は #REF!', () => {
    expect(shiftFormula('A1+B5', -1, 0)).toBe('#REF!+B4');
    expect(shiftFormula('SUM(A1:B5)', -1, 0)).toBe('SUM(#REF!)');
  });
});

const n = (v: number, fmt?: string) => ({ v, ...(fmt ? { fmt } : {}) });
const s = (v: string) => ({ v });

describe('fillSeries', () => {
  it('数値1つはそのまま、2つ以上は差ずつ', () => {
    expect(fillSeries([n(5)], 2).map((x) => x.input)).toEqual(['5', '5']);
    expect(fillSeries([n(1), n(3)], 3).map((x) => x.input)).toEqual(['5', '7', '9']);
    expect(fillSeries([n(1), n(3)], 2, true).map((x) => x.input)).toEqual(['-1', '-3']);
  });
  it('日付は1日ずつ、同じ日で月が進むなら月ずつ。表示形式も付ける', () => {
    const d = dateToSerial(2026, 12, 31);
    const r = fillSeries([n(d, 'yyyy/m/d')], 2);
    expect(r.map((x) => Number(x.input))).toEqual([d + 1, d + 2]);
    expect(r[0].fmt).toBe('yyyy/m/d');
    const m = fillSeries([n(dateToSerial(2026, 1, 31), 'yyyy/m/d'), n(dateToSerial(2026, 3, 31), 'yyyy/m/d')], 2);
    expect(m.map((x) => Number(x.input))).toEqual([dateToSerial(2026, 5, 31), dateToSerial(2026, 7, 31)]);
  });
  it('末尾の数字を増やす', () => {
    expect(fillSeries([s('第1回')], 2).map((x) => x.input)).toEqual(['第2回', '第3回']);
    expect(fillSeries([s('No.009')], 2).map((x) => x.input)).toEqual(['No.010', 'No.011']);
    expect(fillSeries([s('項目2'), s('項目4')], 2).map((x) => x.input)).toEqual(['項目6', '項目8']);
  });
  it('数字だけの文字列は文字列のまま、長すぎる数字は増やさない', () => {
    expect(fillSeries([s('001')], 2).map((x) => x.input)).toEqual(["'002", "'003"]);
    expect(fillSeries([s('ID12345678901234567')], 1).map((x) => x.input)).toEqual(['ID12345678901234567']);
  });
  it('文字は繰り返し、数式は参照をずらす', () => {
    expect(fillSeries([s('a'), s('b')], 3).map((x) => x.input)).toEqual(['a', 'b', 'a']);
    expect(fillSeries([{ v: 2, f: 'A1*2' }], 2).map((x) => x.input)).toEqual(['=A2*2', '=A3*2']);
    expect(fillSeries([{ v: 2, f: 'A1*2' }], 1, false, 'col').map((x) => x.input)).toEqual(['=B1*2']);
    expect(fillSeries([{ v: 2, f: 'B2' }], 1, true).map((x) => x.input)).toEqual(['=B1']);
  });
});

describe('copyCell・fillCopy', () => {
  it('数式は参照をずらし、値と表示形式はそのまま', () => {
    expect(copyCell({ v: 6, f: 'B2*C2', fmt: '#,##0' }, 4, 0)).toEqual({ input: '=B6*C6', fmt: '#,##0' });
    expect(copyCell({ v: 'abc' }, 1, 1)).toEqual({ input: 'abc', fmt: undefined });
  });
  it('空のセルは消す（表示形式は元のまま渡す）', () => {
    expect(copyCell(undefined, 1, 0)).toEqual({ input: '', fmt: undefined });
    expect(copyCell({ v: null, fmt: '0.0' }, 1, 0)).toEqual({ input: '', fmt: '0.0' });
  });
  it('Ctrl+D は数値を増やさずに繰り返す', () => {
    expect(fillCopy([n(1), n(3)], 3).map((x) => x.input)).toEqual(['1', '3', '1']);
    expect(fillCopy([{ v: 2, f: 'A1*2' }], 2).map((x) => x.input)).toEqual(['=A2*2', '=A3*2']);
    expect(fillCopy([{ v: 2, f: 'A1*2' }], 1, false, 'col').map((x) => x.input)).toEqual(['=B1*2']);
    expect(fillCopy([s('第1回')], 2).map((x) => x.input)).toEqual(['第1回', '第1回']);
  });
});
