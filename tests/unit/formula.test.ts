import { describe, expect, it } from 'vitest';
import { Engine, criteria, displayText, supportedFunctions, unsupportedIn } from '../../src/core/formula';
import { dateToSerial } from '../../src/core/format';
import { Sheet, Workbook, addXlfn, cellToInput, functionNames, parseInput } from '../../src/core/model';
import { parseAddr } from '../../src/core/addr';

function book(data: Record<string, string>, extra?: Record<string, Record<string, string>>) {
  const wb = new Workbook();
  const add = (name: string, d: Record<string, string>) => {
    const sh = new Sheet(name);
    wb.sheets.push(sh);
    for (const [a, raw] of Object.entries(d)) put(sh, a, raw);
    return sh;
  };
  const sh = add('Sheet1', data);
  for (const [n, d] of Object.entries(extra ?? {})) add(n, d);
  const eng = new Engine(wb);
  const val = (a: string, s: Sheet = sh) => {
    const { row, col } = parseAddr(a);
    return eng.value(s, row, col).value;
  };
  const calc = (f: string) => eng.evaluate(sh, 100, 100, f).value;
  return { wb, sh, eng, val, calc };
}
function put(sh: Sheet, a: string, raw: string) {
  const { row, col } = parseAddr(a);
  const p = parseInput(raw, 2026);
  sh.set(row, col, p.v === null && !p.f ? undefined : { v: p.v, f: p.f, fmt: p.fmt });
}

describe('入力の解釈', () => {
  it('種類の振り分け', () => {
    expect(parseInput('=SUM(A1:A3)')).toEqual({ v: null, f: 'SUM(A1:A3)' });
    expect(parseInput('123').v).toBe(123);
    expect(parseInput('1,234')).toEqual({ v: 1234, fmt: '#,##0' });
    expect(parseInput('１２３').v).toBe(123);
    expect(parseInput("'0123").v).toBe('0123');
    expect(parseInput('0123').v).toBe(123);
    expect(parseInput('true').v).toBe(true);
    expect(parseInput('12%').v).toBeCloseTo(0.12);
    expect(parseInput('2026/12/13').v).toBe(dateToSerial(2026, 12, 13));
    expect(parseInput('2026年12月13日').v).toBe(dateToSerial(2026, 12, 13));
    expect(parseInput('12/13', 2026).v).toBe(dateToSerial(2026, 12, 13));
    expect(parseInput('2026/2/30').v).toBe('2026/2/30');
    expect(parseInput('9:30').v).toBeCloseTo(9.5 / 24);
    expect(parseInput('abc').v).toBe('abc');
    expect(parseInput('1-2').v).toBe('1-2');
    expect(parseInput('').v).toBe(null);
  });
  it('入力欄に戻す', () => {
    expect(cellToInput({ v: '0123' })).toBe("'0123");
    expect(cellToInput({ v: 'abc' })).toBe('abc');
    expect(cellToInput({ v: 0.1 + 0.2 })).toBe('0.3');
    expect(cellToInput({ v: null, f: '_xlfn.IFS(A1>1,1,TRUE,2)' })).toBe('=IFS(A1>1,1,TRUE,2)');
  });
  it('関数名の抽出と _xlfn.', () => {
    expect(functionNames('SUM(A1:A3)+IF(B1="MAX(",1,COUNTIF(C:C,">5"))')).toEqual(['SUM', 'IF', 'COUNTIF']);
    expect(functionNames("'SUM(シート'!A1+_xlfn.XLOOKUP(1,A:A,B:B)")).toEqual(['XLOOKUP']);
    expect(addXlfn('IFS(A1>1,"IFS(",TRUE,TEXTJOIN(",",TRUE,A1:A3))')).toBe(
      '_xlfn.IFS(A1>1,"IFS(",TRUE,_xlfn.TEXTJOIN(",",TRUE,A1:A3))',
    );
    expect(addXlfn('_xlfn.IFS(1,2)')).toBe('_xlfn.IFS(1,2)');
    expect(addXlfn('SUM(A1)')).toBe('SUM(A1)');
  });
});

describe('必須の関数', () => {
  const { val, calc, sh, eng } = book({
    A1: '10',
    A2: '20',
    A3: '30',
    A4: 'abc',
    B1: '=SUM(A1:A3)',
    B2: '=AVERAGE(A1:A3)',
    B3: '=IF(B1>50,"多い","少ない")',
    B4: '=B1*2',
    B5: '=B4+A1',
    C1: 'りんご',
    D1: '100',
    C2: 'みかん',
    D2: '80',
    E1: '=VLOOKUP("みかん",C1:D2,2,FALSE)',
    E2: '=SUBSTITUTE("2026-12-13","-","/")',
    E3: '=A1&"個"',
    E4: '=C1&"は"&D1&"円"',
    E5: '="合計:"&B1',
    E6: '=Z99&"x"',
    E7: '=0.1+0.2&""',
    F1: '2026/12/13',
    F2: '=TEXT(F1,"yyyy年m月d日")&"締切"',
    F3: '=F1&""',
  });
  it('SUM・AVERAGE・IF・参照の連鎖', () => {
    expect(val('B1')).toBe(60);
    expect(val('B2')).toBe(20);
    expect(val('B3')).toBe('多い');
    expect(val('B5')).toBe(130);
  });
  it('VLOOKUP・SUBSTITUTE・& の連結', () => {
    expect(val('E1')).toBe(80);
    expect(val('E2')).toBe('2026/12/13');
    expect(val('E3')).toBe('10個');
    expect(val('E4')).toBe('りんごは100円');
    expect(val('E5')).toBe('合計:60');
    expect(val('E6')).toBe('x');
    expect(val('E7')).toBe('0.3');
    expect(val('F2')).toBe('2026年12月13日締切');
    expect(val('F3')).toBe(String(dateToSerial(2026, 12, 13)));
  });
  it('入力を変えると結果が変わる', () => {
    put(sh, 'A1', '40');
    eng.invalidate();
    expect(val('B1')).toBe(90);
    expect(val('B3')).toBe('多い');
    expect(val('B5')).toBe(220);
    put(sh, 'A1', '1');
    put(sh, 'A2', '');
    eng.invalidate();
    expect(val('B1')).toBe(31);
    expect(val('B2')).toBe(15.5);
    expect(val('B3')).toBe('少ない');
  });
  it('SUBSTITUTE の何番目か指定', () => {
    expect(calc('SUBSTITUTE("a-b-c","-","+",2)')).toBe('a-b+c');
    expect(calc('SUBSTITUTE("a-b-c","-","")')).toBe('abc');
  });
});

describe('記事の14関数', () => {
  const { val, calc } = book({
    A1: '5',
    A2: '10',
    A3: 'x',
    A4: 'TRUE',
    A6: '7',
    A7: '=""',
    B1: '=COUNT(A1:A7)',
    B2: '=COUNTA(A1:A7)',
    B3: '=COUNTBLANK(A1:A7)',
    B4: '=COUNTIF(A1:A7,">5")',
    B5: '=COUNTIF(A1:A7,"x")',
    B6: '=HYPERLINK("https://example.com/","開く")',
  });
  it('COUNT・COUNTA・COUNTBLANK・COUNTIF', () => {
    expect(val('B1')).toBe(3);
    expect(val('B2')).toBe(6); // "" を返す数式も数える
    expect(val('B3')).toBe(2); // 空白と "" を数える
    expect(val('B4')).toBe(2); // 文字列・TRUE は数えない
    expect(val('B5')).toBe(1);
  });
  it('TEXT・TODAY・DATE・REPLACE・HYPERLINK', () => {
    expect(calc('TEXT(DATE(2026,12,13),"yyyy/mm/dd(aaa)")')).toBe('2026/12/13(日)');
    expect(calc('TEXT(1234.5,"#,##0")')).toBe('1,235');
    expect(calc('DATE(2026,12,13)')).toBe(dateToSerial(2026, 12, 13));
    const now = new Date();
    expect(calc('TODAY()')).toBe(dateToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate()));
    expect(calc('REPLACE("090-1234-5678",5,4,"****")')).toBe('090-****-5678');
    expect(val('B6')).toBe('開く');
  });
});

describe('条件の判定（COUNTIF など）', () => {
  it('演算子・ワイルドカード・空白', () => {
    const p = criteria('>=5');
    expect([4, 5, '6', true].map(p)).toEqual([false, true, false, false]);
    expect(['abc', 'ABD', 'xbc'].map(criteria('a*'))).toEqual([true, true, false]);
    expect(['abc', 'ab'].map(criteria('a?c'))).toEqual([true, false]);
    expect([null, '', 'a'].map(criteria(''))).toEqual([true, true, false]);
    expect([null, '', 'a', 0].map(criteria('<>'))).toEqual([false, false, true, true]);
    expect([5, '5', 6].map(criteria(5))).toEqual([true, true, false]);
    expect(['a', 'b'].map(criteria('<>a'))).toEqual([false, true]);
    expect([dateToSerial(2026, 1, 1), dateToSerial(2025, 12, 31)].map(criteria('>=2026/1/1'))).toEqual([true, false]);
  });
  it('SUMIF・SUMIFS・COUNTIFS・AVERAGEIF', () => {
    const { calc } = book({
      A1: '東', B1: '10', C1: '済',
      A2: '西', B2: '20', C2: '未',
      A3: '東', B3: '30', C3: '未',
    });
    expect(calc('SUMIF(A1:A3,"東",B1:B3)')).toBe(40);
    expect(calc('SUMIFS(B1:B3,A1:A3,"東",C1:C3,"未")')).toBe(30);
    expect(calc('COUNTIFS(A1:A3,"東",B1:B3,">15")')).toBe(1);
    expect(calc('AVERAGEIF(A1:A3,"東",B1:B3)')).toBe(20);
    expect(calc('SUMIF(B1:B3,">15")')).toBe(50);
  });
});

describe('部品で空だった関数', () => {
  const { calc } = book({ A1: '3', A2: '9', A3: 'x', A4: '1', B1: 'a', B2: 'b', B3: 'c' });
  it('MAX・MIN・MATCH・CHOOSE など', () => {
    expect(calc('MAX(A1:A4)')).toBe(9);
    expect(calc('MIN(A1:A4)')).toBe(1);
    expect(calc('MAX(A3)')).toBe(0);
    expect(calc('MATCH("b",B1:B3,0)')).toBe(2);
    expect(calc('MATCH("z",B1:B3,0)')).toEqual({ error: '#N/A' });
    expect(calc('INDEX(B1:B3,MATCH("C",B1:B3,0))')).toBe('c');
    expect(calc('CHOOSE(2,"x","y","z")')).toBe('y');
    expect(calc('LARGE(A1:A4,2)')).toBe(3);
    expect(calc('MEDIAN(A1:A4)')).toBe(3);
    expect(calc('TEXTJOIN(",",TRUE,B1:B3)')).toBe('a,b,c');
    expect(calc('SUBTOTAL(9,A1:A4)')).toBe(13);
    expect(calc('XLOOKUP("c",B1:B3,A1:A3)')).toBe('x');
    expect(calc('RANK(3,A1:A4)')).toBe(2);
    expect(calc('IFERROR(1/0,"エラー")')).toBe('エラー');
  });
  it('文字列の比較は大文字・小文字を区別しない', () => {
    expect(calc('"a"="A"')).toBe(true);
    expect(calc('IF(Z1="",1,2)')).toBe(1);
  });
});

describe('参照・エラー・循環', () => {
  it('別シートの参照と列全体', () => {
    const { val, wb } = book({ A1: "='売上 表'!B2*2", A2: '=SUM(\'売上 表\'!B:B)' }, { '売上 表': { B1: '1', B2: '5', B3: '=B2+1' } });
    expect(val('A1')).toBe(10);
    expect(val('A2')).toBe(12);
    expect(wb.sheets.length).toBe(2);
  });
  it('エラー', () => {
    const { calc } = book({});
    expect(calc('1/0')).toEqual({ error: '#DIV/0!' });
    expect(calc('NoSheet!A1')).toEqual({ error: '#REF!' });
    expect(calc('SUM(1,')).toHaveProperty('error');
    expect(calc('"a"+1')).toEqual({ error: '#VALUE!' });
  });
  it('循環参照', () => {
    const { eng, sh } = book({ A1: '=B1+1', B1: '=A1+1', C1: '=5' });
    expect(eng.value(sh, 1, 1)).toMatchObject({ circular: true });
    expect(eng.value(sh, 1, 2)).toMatchObject({ circular: true });
    expect(eng.value(sh, 1, 3).value).toBe(5);
  });
  it('自分自身を参照・循環に頼るセル', () => {
    const { eng, sh, val } = book({ A1: '=A1+1', B1: '=C1+1', C1: '=B1', D1: '=B1*2' });
    expect(eng.value(sh, 1, 1)).toMatchObject({ circular: true });
    expect(eng.value(sh, 1, 2)).toMatchObject({ circular: true });
    expect(val('D1')).toEqual({ error: '#REF!' });
  });
  it('5000行の連鎖（累計）を計算でき、入力の変更が末尾まで届く', () => {
    const data: Record<string, string> = { A1: '1' };
    for (let r = 2; r <= 5000; r++) data[`A${r}`] = `=A${r - 1}+1`;
    data.B1 = '=SUM(A:A)';
    const { val, sh, eng } = book(data);
    const t = Date.now();
    expect(val('A5000')).toBe(5000);
    expect(val('B1')).toBe((5000 * 5001) / 2);
    put(sh, 'A1', '11');
    eng.invalidate();
    expect(val('A5000')).toBe(5010);
    expect(Date.now() - t).toBeLessThan(3000);
  });
  it('未対応の関数はファイルの値を出す', () => {
    const { eng, sh } = book({});
    sh.set(1, 1, { v: 42, f: 'CUBEVALUE("B1")' });
    expect(eng.value(sh, 1, 1)).toEqual({ value: 42, unsupported: ['CUBEVALUE'] });
    expect(unsupportedIn('SUM(A1)+FOO(1)')).toEqual(['FOO']);
    expect(supportedFunctions().has('SUBSTITUTE')).toBe(true);
    expect(supportedFunctions().has('SUBTOTAL')).toBe(true);
  });
  it('HYPERLINK のリンク先', () => {
    const { eng, sh } = book({ A1: '=HYPERLINK("https://example.com/a")' });
    expect(eng.value(sh, 1, 1)).toEqual({ value: 'https://example.com/a', link: 'https://example.com/a' });
  });
  it('表示', () => {
    expect(displayText(dateToSerial(2026, 12, 13), 'yyyy/m/d')).toBe('2026/12/13');
    expect(displayText(true, undefined)).toBe('TRUE');
    expect(displayText({ error: '#N/A' }, undefined)).toBe('#N/A');
  });
});

describe('IF のいろいろな書き方', () => {
  const { val, calc } = book(
    {
      A1: '75',
      A2: '',
      A3: 'abc',
      A4: '0',
      B1: '=IF(A1>=80,"A",IF(A1>=60,"B","C"))',
      B2: '=IF(AND(A1>50,A1<100),"範囲内","範囲外")',
      B3: '=IF(OR(A1<0,A3="abc"),1,0)',
      B4: '=IF(A2="","空","入力あり")',
      B5: '=IF(A1>100,"大")',
      B6: '=IFERROR(1/A4,"ゼロ割り")',
      B7: '=IFS(A1>=80,"A",A1>=60,"B",TRUE,"C")',
      B8: '=IF(マスタ!A1="有効",マスタ!B1*2,0)',
      B9: '=IF(A1,"真","偽")',
      B10: '=IF(A4,"真","偽")',
      B11: '=SUM(IF(A1>50,A1,0),5)',
      B12: '=IF(NOT(ISBLANK(A2)),"x","blank")',
    },
    { マスタ: { A1: '有効', B1: '21' } },
  );
  it('入れ子・AND・OR・空欄の判定', () => {
    expect(val('B1')).toBe('B');
    expect(val('B2')).toBe('範囲内');
    expect(val('B3')).toBe(1);
    expect(val('B4')).toBe('空');
  });
  it('偽の値を省くと FALSE', () => {
    expect(val('B5')).toBe(false);
  });
  it('IFERROR・IFS・別シートの参照・数値を条件にする', () => {
    expect(val('B6')).toBe('ゼロ割り');
    expect(val('B7')).toBe('B');
    expect(val('B8')).toBe(42);
    expect(val('B9')).toBe('真');
    expect(val('B10')).toBe('偽');
    expect(val('B11')).toBe(80);
    expect(val('B12')).toBe('blank');
  });
  it('文字列の比較は大文字・小文字を区別しない（Excel と同じ）', () => {
    expect(calc('IF("ABC"="abc",1,0)')).toBe(1);
    expect(calc('IF(TRUE,Z99)')).toBe(0);
    expect(calc('IF(1/0,1,2)')).toEqual({ error: "#DIV/0!" });
  });
});
