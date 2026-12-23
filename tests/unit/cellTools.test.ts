import { describe, expect, it } from 'vitest';
import { moveRefs, splitText, sumRange, uniqueRows } from '../../src/core/cellTools';
import { callAt, wordAt } from '../../src/core/funcHelp';
import { FMT_PRESETS, fmtError, stepDecimals } from '../../src/core/numfmt';
import { formatNumber } from '../../src/core/format';
import { cycleAbs } from '../../src/core/refs';
import { cellToInput, parseInput } from '../../src/core/model';

describe('切り取って貼ったときの参照', () => {
  const mv = { from: { sheet: 'S', r1: 1, c1: 1, r2: 2, c2: 2 }, to: { sheet: 'S', row: 5, col: 4 } };
  it('動かした範囲を指す参照だけが付いてくる', () => {
    expect(moveRefs('=A1+$B$2+C1+SUM(A1:B2)+SUM(A1:A9)', 'S', mv, false)).toBe('=D5+$E$6+C1+SUM(D5:E6)+SUM(A1:A9)');
    expect(moveRefs('=S!A1&"A1"', '別', mv, false)).toBe('=S!D5&"A1"');
    expect(moveRefs('=A1', '別', mv, false)).toBe('=A1');
    expect(moveRefs('A1', 'S', mv, false)).toBe('A1');
  });
  it('別のシートへ動かすと、シート名を付ける', () => {
    const far = { ...mv, to: { sheet: '集計 表', row: 1, col: 1 } };
    expect(moveRefs('=B1+C9', 'S', far, true)).toBe('=B1+S!C9');
    expect(moveRefs('=A1*2', 'S', far, false)).toBe("='集計 表'!A1*2");
  });
});

it('重複する行を除く（大文字・小文字は同じとみなす）', () => {
  const t = [['a', '1'], ['A', '1'], ['a', '2'], ['a', '1']];
  expect(uniqueRows([1, 2, 3, 4], [1, 2], (r, c) => t[r - 1][c - 1])).toEqual([1, 3]);
  expect(uniqueRows([1, 2, 3, 4], [1], (r, c) => t[r - 1][c - 1])).toEqual([1]);
});

it('区切り位置', () => {
  expect(splitText('a,b,,c', [','])).toEqual(['a', 'b', '', 'c']);
  expect(splitText('a  b', [' '], true)).toEqual(['a', 'b']);
  expect(splitText('"a,b","c""d"', [','])).toEqual(['a,b', 'c"d']);
});

it('オートSUM の範囲', () => {
  const nums = new Set(['2,1', '3,1', '5,2', '5,3']);
  const is = (r: number, c: number) => nums.has(`${r},${c}`);
  expect(sumRange(4, 1, is)).toEqual({ r1: 2, r2: 3, c1: 1, c2: 1 });
  expect(sumRange(5, 4, is)).toEqual({ r1: 5, r2: 5, c1: 2, c2: 3 });
  expect(sumRange(9, 9, is)).toBeNull();
});

it('F4 で $ の付き方が順に変わる', () => {
  const run = (t: string, n: number) => {
    for (let i = 0; i < n; i++) t = cycleAbs(t, 3)!.text;
    return t;
  };
  expect([1, 2, 3, 4].map((n) => run('=A1+1', n))).toEqual(['=$A$1+1', '=A$1+1', '=$A1+1', '=A1+1']);
  expect(run('=A1:B2', 1)).toBe('=$A$1:$B$2');
  expect(run('=A:B', 1)).toBe('=$A:$B');
  expect(run('=$1:$2', 1)).toBe('=1:2');
  expect(cycleAbs("='a!b'!A1", 9)!.text).toBe("='a!b'!$A$1");
  expect(cycleAbs('=1+2', 3)).toBeNull();
});

it('入力候補：書きかけの名前と、今の引数', () => {
  expect(wordAt('=SU', 3)).toEqual({ start: 1, word: 'SU' });
  expect(wordAt('=1+vl', 5)).toEqual({ start: 3, word: 'vl' });
  expect(wordAt('="SU', 4)).toBeNull();
  expect(wordAt('=A1', 3)).toEqual({ start: 1, word: 'A1' });
  expect(wordAt('=SUM(', 5)).toBeNull();
  expect(callAt('=IF(A1,SUM(1,2),', 16)).toEqual({ name: 'IF', arg: 2 });
  expect(callAt('=IF(A1,SUM(1,"a,b",', 19)).toEqual({ name: 'SUM', arg: 2 });
  expect(callAt('=SUM(1)', 7)).toBeNull();
});

describe('レビューで見つかった境目', () => {
  it('何枚ものシートにまたがる参照は、1枚のセルを動かしても変えない', () => {
    const mv = { from: { sheet: 'Mar', r1: 1, c1: 1, r2: 1, c2: 1 }, to: { sheet: 'Mar', row: 5, col: 2 } };
    expect(moveRefs('=SUM(Jan:Mar!A1)+Mar!A1', 'S', mv, false)).toBe('=SUM(Jan:Mar!A1)+Mar!B5');
  });
  it('会計の形式でも小数の桁を変えられ、末尾の空白は残る', () => {
    const acc = FMT_PRESETS.find((p) => p.id === 'accounting')!.fmt;
    expect(stepDecimals(acc, 1)).toBe('_ "¥"* #,##0.0_ ;_ "¥"* -#,##0.0_ ;_ "¥"* "-"_ ;_ @_ ');
  });
  it('Excel が開けなくなる形式を断り、一覧の形式は通す', () => {
    for (const p of FMT_PRESETS) expect([p.id, fmtError(p.fmt)]).toEqual([p.id, null]);
    for (const f of ['[h]:mm', '[>=100]0;[<0]-0;0.0', '[Color 10]0', 'h:mm AM/PM', '0.00E+00', '0"個"', '#,##0;[Red]-#,##0', '[DBNum1]0', 'ge.m.d', 'mm:ss.000', '[ss].00', '# ??/16', '0.0%', '0;-0;0;@', '"金"General', '[Red]General', '0;@', 'm"月"d"日"', '0\\m', '#,##0,"千"']) expect([f, fmtError(f)]).toEqual([f, null]);
    for (const f of ['0_', '0*', '0\\', '[赤]0', '0"個', '0;0;0;@;0', '0kg', '0]', '0:00', '0m', '#,##0m', '0.0g', '0d', '0s', '0.0h', '0b', '0r', '0e', '0yyyy', 'yyyy0', 's0', '[h]0', 'General0', '0General', '@0', '0@', '@;@', '0%%', '0/0/0', '//', 'E+00', '0E+', '[h][m]', '[Red][Blue]0', '0;0;0;0', '[<1]0;[<2]0;[<3]0;0', 'hh:mm:ss.0000']) expect([f, fmtError(f) !== null]).toEqual([f, true]);
  });
  it('通貨の [Red] を日付と見ず、\' で始まる文字列は \' を足して出す', () => {
    expect(cellToInput({ v: 1234.5, fmt: '"¥"#,##0;[Red]"¥"-#,##0' }, () => '日付')).toBe('1234.5');
    expect(cellToInput({ v: 1, fmt: 'yyyy/m/d' }, () => '日付')).toBe('日付');
    expect(parseInput(cellToInput({ v: "'abc" })).v).toBe("'abc");
  });
});

describe('表示形式', () => {
  it('小数点以下の桁を増減する', () => {
    expect(stepDecimals('#,##0', 1)).toBe('#,##0.0');
    expect(stepDecimals('0.00%', -1)).toBe('0.0%');
    expect(stepDecimals('0.0', -1)).toBe('0');
    expect(stepDecimals('0', -1)).toBe('0');
    expect(stepDecimals('"¥"#,##0;[Red]"¥"-#,##0', 1)).toBe('"¥"#,##0.0;[Red]"¥"-#,##0.0');
    expect(stepDecimals('0.00E+00', 1)).toBe('0.000E+00');
    expect(stepDecimals('yyyy/m/d', 1)).toBeNull();
    expect(stepDecimals('@', 1)).toBeNull();
    expect(stepDecimals(undefined, -1, '3.142')).toBe('0.00');
    expect(stepDecimals(undefined, 1, '3')).toBe('0.0');
  });
  it('一覧の表示形式が、Excel と同じ見た目になる', () => {
    const show = (id: string, v: number) => formatNumber(v, FMT_PRESETS.find((p) => p.id === id)!.fmt).trim();
    expect(show('number', 1234.5)).toBe('1,235');
    expect(show('currency', -1234)).toBe('¥-1,234');
    expect(show('percent', 0.256)).toBe('26%');
    expect(show('weekday', 46380)).toBe('2026/12/24(木)');
    expect(show('wareki', 46380)).toBe('令和8年12月24日');
    expect(show('time', 0.5)).toBe('12:00:00');
    expect(show('scientific', 12345)).toBe('1.23E+04');
  });
});
