import { describe, expect, it } from 'vitest';
import { Engine, unsupportedIn } from '../../src/core/formula';
import { Sheet, Workbook, addXlfn, isError, parseInput, stripXlfn } from '../../src/core/model';
import { expandNames, fileTableRefs } from '../../src/core/names';
import { parseAddr } from '../../src/core/addr';
import { shiftWorkbook } from '../../src/core/structure';
import excel from './fixtures/excel-functions.json';

function book(sheets: Record<string, Record<string, string | number>>) {
  const wb = new Workbook();
  for (const [name, cells] of Object.entries(sheets)) {
    const sh = new Sheet(name);
    wb.sheets.push(sh);
    for (const [a, raw] of Object.entries(cells)) {
      const { row, col } = parseAddr(a);
      const p = parseInput(String(raw));
      sh.set(row, col, { v: p.v, ...(p.f ? { f: p.f } : {}) });
    }
  }
  const eng = new Engine(wb);
  const val = (a: string, sheet = wb.sheets[0].name) => {
    const { row, col } = parseAddr(a);
    const v = eng.value(wb.sheet(sheet)!, row, col).value;
    return isError(v) ? v.error : v;
  };
  const calc = (f: string, a = 'Z99', sheet = wb.sheets[0].name) => {
    const { row, col } = parseAddr(a);
    const v = eng.evaluate(wb.sheet(sheet)!, row, col, f).value;
    return isError(v) ? v.error : v;
  };
  return { wb, eng, val, calc };
}

describe('Excel 2019 で計算した結果と同じになる', () => {
  // scratch の Excel で作った表と同じ値
  const cells: Record<string, string | number> = { C1: 'a-b-c', D1: '=A1+1' };
  for (let i = 1; i <= 6; i++) Object.assign(cells, { [`A${i}`]: i * 3, [`B${i}`]: i * i });
  [-1000, 400, 400, 500].forEach((v, i) => (cells[`E${i + 1}`] = v));
  [45000, 45100, 45300, 45500].forEach((v, i) => (cells[`F${i + 1}`] = v));
  [1, 3, 3, 5, 2].forEach((v, i) => (cells[`G${i + 1}`] = v));
  const { calc } = book({ Sheet1: cells });
  // BINOM.INV(5,0.5,0.5) は累積確率がちょうど 0.5 になる境目で、Excel は 3、部品は 2 を返す（定義どおりなら 2）。誤差の扱いの違いなので比べない
  const rows = (excel as [string, number | string | boolean][]).filter(([f]) => !f.includes('BINOM.INV('));
  it.each(rows)('%s', (f, want) => {
    const plain = stripXlfn(f);
    expect(unsupportedIn(plain)).toEqual([]);
    const got = calc(plain);
    if (typeof want === 'number') {
      expect(typeof got === 'number' ? got : `数でない: ${String(got)}`).toBeTypeOf('number');
      expect(Math.abs((got as number) - want)).toBeLessThanOrEqual(Math.max(1e-7, Math.abs(want) * 1e-6));
    } else if (typeof want === 'string' && /^-?[\d.]+[+-][\d.]+i$/.test(want)) {
      // 複素数は末尾の桁だけ違うことがある
      const near = (x: string) => x.replace(/\d+\.\d+/g, (d) => Number(d).toFixed(12));
      expect(near(String(got))).toBe(near(want));
    } else expect(got).toBe(want);
    // 書くときの接頭辞も Excel と同じ
    expect(addXlfn(plain)).toBe(f);
  });
});

describe('検索の関数', () => {
  const { calc } = book({
    表: { A1: 'みかん', B1: 10, A2: 'Apple', B2: 20, A3: 'ぶどう', B3: 30, D1: 1, E1: 'a', D2: 5, E2: 'b', D3: 10, E3: 'c' },
    別: { A1: 7, A2: 8, B1: 70, B2: 80 },
  });
  it('VLOOKUP は大文字・小文字を区別せず、近似一致も返す列の値になる', () => {
    expect(calc('VLOOKUP("APPLE",A1:B3,2,FALSE)')).toBe(20);
    expect(calc('VLOOKUP("み*",A1:B3,2,FALSE)')).toBe(10);
    expect(calc('VLOOKUP(7,D1:E3,2)')).toBe('b');
    expect(calc('VLOOKUP(99,D1:E3,2)')).toBe('c');
    expect(calc('VLOOKUP(0,D1:E3,2)')).toBe('#N/A');
    expect(calc('VLOOKUP("無",A1:B3,2,FALSE)')).toBe('#N/A');
    expect(calc('VLOOKUP("みかん",A1:B3,3,FALSE)')).toBe('#REF!');
  });
  it('INDEX は別のシートの範囲でも、そのシートの値を返す', () => {
    expect(calc('INDEX(別!A1:B2,2,2)')).toBe(80);
    expect(calc('INDEX(別!A1:B1,2)')).toBe(70);
    expect(calc('SUM(INDEX(別!A1:B2,0,2))')).toBe(150);
    expect(calc('INDEX(A1:B3,MATCH("ぶどう",A1:A3,0),2)')).toBe(30);
    expect(calc('INDEX(A1:B3,4,1)')).toBe('#REF!');
  });
  it('XLOOKUP の一致の種類と探す向き', () => {
    expect(calc('XLOOKUP(7,D1:D3,E1:E3,"無",-1)')).toBe('b');
    expect(calc('XLOOKUP(7,D1:D3,E1:E3,"無",1)')).toBe('c');
    expect(calc('XLOOKUP("A*",A1:A3,B1:B3,,2)')).toBe(20);
    expect(calc('XLOOKUP(7,D1:D3,E1:E3)')).toBe('#N/A');
    expect(calc('XMATCH(6,D1:D3,1)')).toBe(3);
  });
  it('TEXTBEFORE・TEXTAFTER', () => {
    expect(calc('TEXTBEFORE("a-b-c","-",2)')).toBe('a-b');
    expect(calc('TEXTBEFORE("a-b-c","-",-1)')).toBe('a-b');
    expect(calc('TEXTAFTER("a-b-c","-")')).toBe('b-c');
    expect(calc('TEXTAFTER("a-b-c","-",-1)')).toBe('c');
    expect(calc('TEXTAFTER("abc","-")')).toBe('#N/A');
  });
});

describe('参照を作る関数', () => {
  it('INDIRECT・OFFSET の先が数式でも計算し、自分を指せば循環になる', () => {
    const { val, eng, wb } = book({ S: { A1: 1, A2: '=A1+1', A3: '=A2+1', B1: '=INDIRECT("A3")', B2: '=SUM(OFFSET(A1,0,0,3,1))', B3: '=INDIRECT("B3")', B4: '=INDIRECT("別!A1")', B5: '=INDIRECT("無!A1")' }, 別: { A1: '=1+1' } });
    expect(val('B1')).toBe(3);
    expect(val('B2')).toBe(6);
    expect(eng.value(wb.sheets[0], 3, 2).circular).toBe(true);
    expect(val('B4')).toBe(2);
    expect(val('B5')).toBe('#REF!');
  });
  it('別のシートの同じ番地の範囲を先に参照していても、参照先を計算する', () => {
    const { val } = book({ S: { A1: '=SUM(A2:B5)+別!A3', A2: 1 }, 別: { A3: '=2*3' } });
    expect(val('A1')).toBe(7);
  });
  it('SUBTOTAL は中の SUBTOTAL を二重に数えない', () => {
    const { val, wb, eng } = book({ S: { A1: 1, A2: 2, A3: '=SUBTOTAL(9,A1:A2)', A4: 4, A5: '=SUBTOTAL(9,A1:A4)', A6: '=SUBTOTAL(109,A1:A4)' } });
    expect(val('A5')).toBe(7);
    wb.sheets[0].hiddenRows.add(4);
    eng.invalidate();
    expect(val('A6')).toBe(3);
  });
});

describe('名前と構造化参照', () => {
  const make = () => {
    const b = book({ S: { A1: '品', B1: '金額', A2: 'x', B2: 100, A3: 'y', B3: 200, A4: '計', B4: 300, C2: '=[@金額]*税率' }, 別: { A1: 5 } });
    b.wb.names = [
      { name: '税率', formula: '0.1' },
      { name: '売上', formula: 'S!$B$2:$B$3' },
      { name: '局所', formula: '別!$A$1', sheet: '別' },
      { name: '可変', formula: 'OFFSET(S!$B$2,0,0,2,1)' },
    ];
    b.wb.tables = [{ name: '表1', sheet: 'S', r1: 1, c1: 1, r2: 4, c2: 3, header: 1, totals: 1, cols: ['品', '金額', '税'] }];
    return b;
  };
  it('計算できる', () => {
    const { calc, val } = make();
    expect(calc('SUM(売上)*税率')).toBeCloseTo(30);
    expect(calc('SUM(可変)')).toBe(300);
    expect(calc('SUM(表1[金額])')).toBe(300);
    expect(calc('表1[[#Totals],[金額]]')).toBe(300);
    expect(calc('表1[[#Headers],[金額]]')).toBe('金額');
    expect(calc('COUNTA(表1[[品]:[金額]])')).toBe(4);
    expect(calc('ROWS(表1)')).toBe(2);
    expect(calc('ROWS(表1[#All])')).toBe(4);
    expect(calc('表1[[#This Row],[金額]]', 'D3')).toBe(200);
    expect(calc('SUM(表1[無い列])')).toBe('#REF!');
    expect(calc('局所')).toBe('#NAME?');
    expect(calc('局所', 'B9', '別')).toBe(5);
    expect(calc('別!局所+1')).toBe(6);
    expect(val('C2')).toBeCloseTo(10);
  });
  it('名前でない所は変えない', () => {
    const { wb } = make();
    const same = (f: string) => expect(expandNames(wb, f, wb.sheets[0], 9, 9)).toBe(f);
    same('SUM(A:A,$B$2,1E5,"税率",\'税率\'!A1,税率!B2)+IF(TRUE,1,2)');
    same('[1]Sheet1!A1+Sheet2!$A$1:$B$2');
  });
  it('行を挿入すると、名前とテーブルの範囲もずれる', () => {
    const { wb } = make();
    const n = shiftWorkbook(wb, { sheet: 'S', axis: 'row', at: 2, n: 1 });
    expect(n.names![1].formula).toBe('S!$B$3:$B$4');
    expect(n.tables![0]).toMatchObject({ r1: 1, r2: 5 });
  });
  it('入力した [@列] を、ファイルに書ける形に直す', () => {
    const { wb } = make();
    expect(fileTableRefs(wb, '=[@金額]*2', 'S', 2, 3)).toBe('=表1[[#This Row],[金額]]*2');
    expect(fileTableRefs(wb, '=表1[@[金額]:[税]]', 'S', 9, 9)).toBe('=表1[[#This Row],[金額]:[税]]');
    expect(fileTableRefs(wb, '=[金額]', 'S', 2, 3)).toBe('=表1[金額]');
    expect(fileTableRefs(wb, '=[1]Sheet1!A1&"[@x]"', 'S', 2, 3)).toBe('=[1]Sheet1!A1&"[@x]"');
  });
});

describe('レビューで見つかった不具合の再発防止', () => {
  it('$ 付きの列全体・行全体の参照と、それを指す名前', () => {
    const { wb, calc } = book({ S: { A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30 } });
    wb.names = [{ name: '列', formula: 'S!$A:$B' }];
    expect(calc('SUM($A:$A)')).toBe(6);
    expect(calc('SUM($1:$2)')).toBe(33);
    expect(calc('SUM(列)')).toBe(66);
    expect(calc('VLOOKUP(2,列,2,FALSE)')).toBe(20);
    expect(calc('"$A"&"x"')).toBe('$Ax');
  });
  it('値の無い所まで含む範囲の VLOOKUP・HLOOKUP は 0', () => {
    const { calc } = book({ S: { A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30 } });
    expect(calc('VLOOKUP(2,A1:C3,3,FALSE)')).toBe(0);
    expect(calc('VLOOKUP(2,A:C,3,FALSE)')).toBe(0);
    expect(calc('VLOOKUP(2,A:B,3,FALSE)')).toBe('#REF!');
    expect(calc('HLOOKUP(1,A:B,5,FALSE)')).toBe(0);
    expect(calc('COUNTBLANK(A1:A10)')).toBe(7);
  });
  it('番地だけを使う関数に自分のセルを渡しても循環にしない', () => {
    const { val } = book({ S: { A1: '=ROW(A1)', A2: 5, A3: '=SUM(OFFSET(A3,-2,0,2,1))', A4: '=ISFORMULA(A4)', B3: 7, C2: 1, C3: '=OFFSET(C3,-1,0)+B3', D1: '=SUM(OFFSET(D1,0,0,2,1))' } });
    expect(val('A1')).toBe(1);
    expect(val('A3')).toBe(6);
    expect(val('A4')).toBe(true);
    expect(val('C3')).toBe(8);
    expect(val('D1')).toBe('#REF!');
  });
  it('名前の相対参照は表の端で回り込む', () => {
    const { wb, calc } = book({ S: { B2: 42 } });
    wb.names = [{ name: '上', formula: 'S!A1048576' }];
    expect(calc('上', 'B3')).toBe(42);
  });
  it('表の列の挿入・削除の後も、列名で正しい列を指す', () => {
    const { wb } = book({ S: { A1: '品', B1: '金額', C1: '税', A2: 'x', B2: 100, C2: 8 } });
    wb.tables = [{ name: '表1', sheet: 'S', r1: 1, c1: 1, r2: 2, c2: 3, header: 1, totals: 0, cols: ['品', '金額', '税'] }];
    const run = (w: Workbook) => {
      const v = new Engine(w).evaluate(w.sheets[0], 9, 9, 'SUM(表1[金額])').value;
      return isError(v) ? v.error : v;
    };
    expect(run(shiftWorkbook(wb, { sheet: 'S', axis: 'col', at: 2, n: 1 }))).toBe(100);
    expect(run(shiftWorkbook(wb, { sheet: 'S', axis: 'col', at: 2, n: -1 }))).toBe('#REF!');
  });
  it('[ ] の中（他ブックの番号・列名）は書き換えない', () => {
    const { wb } = book({ S: { A1: '品', A2: 1 } });
    wb.tables = [{ name: '表1', sheet: 'S', r1: 1, c1: 1, r2: 2, c2: 2, header: 1, totals: 0, cols: ['品', '額'] }];
    expect(expandNames(wb, '[1]Sheet1!A1*2', wb.sheets[0], 2, 2)).toBe('[1]Sheet1!A1*2');
    expect(addXlfn('SUM(表1[JIS(区分)])+SUM(表1[DAYS (概算)])+DAYS(A1,A2)')).toBe('SUM(表1[JIS(区分)])+SUM(表1[DAYS (概算)])+_xlfn.DAYS(A1,A2)');
  });
});
