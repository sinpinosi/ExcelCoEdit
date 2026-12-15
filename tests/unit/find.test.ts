import { describe, expect, it } from 'vitest';
import { type FindHit, compileFind, findAll, foldWidth, nextHit, replaceInput, searchText } from '../../src/core/find';
import { Sheet, Workbook } from '../../src/core/model';
import type { Shape } from '../../src/core/drawing';

const m = (query: string, o: Partial<Parameters<typeof compileFind>[0]> = {}) => compileFind({ query, ...o })!;

describe('一致の判定と置き換え', () => {
  it('空の文字列は探さない', () => {
    expect(compileFind({ query: '' })).toBeNull();
  });
  it('部分一致。大文字と小文字は既定で区別しない', () => {
    expect(m('abc').test('xxABCyy')).toBe(true);
    expect(m('abc', { matchCase: true }).test('xxABCyy')).toBe(false);
    expect(m('abc').replace('abc-ABC-aBc', 'Z')).toBe('Z-Z-Z');
    expect(m('abc', { matchCase: true }).replace('abc-ABC', 'Z')).toBe('Z-ABC');
  });
  it('半角と全角は既定で区別しない。置き換えた所以外の文字は元のまま', () => {
    expect(foldWidth('ＡＢ１２　（）')).toBe('AB12 ()');
    expect(m('a1').test('ＡＢＣ：Ａ１')).toBe(true);
    expect(m('a1', { matchWidth: true }).test('ＡＢＣ：Ａ１')).toBe(false);
    expect(m('a1').replace('ＸＹ Ａ１ ＸＹ', 'b2')).toBe('ＸＹ b2 ＸＹ');
  });
  it('完全一致', () => {
    expect(m('東京', { wholeCell: true }).test('東京都')).toBe(false);
    expect(m('東京', { wholeCell: true }).test('東京')).toBe(true);
    expect(m('東京', { wholeCell: true }).replace('東京', '大阪')).toBe('大阪');
    expect(m('東京', { wholeCell: true }).replace('東京都', '大阪')).toBe('東京都');
  });
  it('ワイルドカード（* ? と ~ で文字そのもの）', () => {
    expect(m('a*c').test('xabbbcx')).toBe(true);
    expect(m('a?c').test('abc')).toBe(true);
    expect(m('a?c').test('abbc')).toBe(false);
    expect(m('a~*c').test('abc')).toBe(false);
    expect(m('a~*c').test('a*c')).toBe(true);
    expect(m('~?').replace('なに?', '！')).toBe('なに！');
    expect(m('~~').test('a~b')).toBe(true);
    // ~ の後が * ? ~ でなければ ~ そのもの
    expect(m('a~b').test('a~b')).toBe(true);
    expect(m('*', { wholeCell: true }).replace('なんでも', '空')).toBe('空');
    // * だけなら空の所は置き換えない
    expect(m('*').replace('abc', 'X')).toBe('X');
    // 全角の ～ は ~ の印にしない
    expect(m('a～*').test('a～bc')).toBe(true);
  });
  it('正規表現の記号はそのままの文字として探す', () => {
    expect(m('(1+2)').test('=SUM(1+2)')).toBe(true);
    expect(m('$A$1').replace('=$A$1*2', '$B$1')).toBe('=$B$1*2');
    expect(m('.').test('abc')).toBe(false);
  });
  it('置き換える文字の $ や & はそのままの文字', () => {
    expect(m('a').replace('a', '$&$1')).toBe('$&$1');
  });
  it('絵文字なども1文字として ? に当たる', () => {
    expect(m('a?b', { wholeCell: true }).test('a😀b')).toBe(true);
  });
});

function book() {
  const wb = new Workbook();
  const a = new Sheet('A');
  const b = new Sheet('B');
  wb.sheets.push(a, b);
  a.set(1, 1, { v: 'りんご' });
  a.set(3, 2, { v: 'りんごジュース' });
  a.set(2, 5, { v: null, f: 'IF(B3="りんご",1,0)' });
  a.set(4, 1, { v: 46372, fmt: 'yyyy/m/d' });
  b.set(1, 1, { v: 'みかん' });
  b.set(5, 3, { v: 'りんご' });
  const shape = (id: string, text: string): Shape => ({ id, kind: 'rect', from: { row: 1, col: 1, dx: 0, dy: 0 }, to: { row: 2, col: 2, dx: 0, dy: 0 }, fill: null, line: null, text });
  a.shapes.push(shape('s1', 'りんごの説明'), shape('s2', 'ほか'));
  return { wb, a, b };
}

describe('探す範囲と順番', () => {
  it('シートの順 → 行 → 列。図形はそのシートのセルの後', () => {
    const { wb } = book();
    const hits = findAll(m('りんご'), { sheets: wb.sheets, lookIn: 'formulas', shapes: true });
    expect(hits).toEqual([
      { sheet: 'A', row: 1, col: 1 },
      { sheet: 'A', row: 2, col: 5 },
      { sheet: 'A', row: 3, col: 2 },
      { sheet: 'A', shape: 's1' },
      { sheet: 'B', row: 5, col: 3 },
    ]);
  });
  it('図形を含めないなら図形は探さない', () => {
    const { wb } = book();
    expect(findAll(m('説明'), { sheets: wb.sheets, lookIn: 'formulas', shapes: false })).toEqual([]);
  });
  it('数式：数式の文字に当たる。値：画面の文字に当たる', () => {
    const { wb, a } = book();
    const where = { sheets: [a], shapes: false } as const;
    expect(findAll(m('IF('), { ...where, lookIn: 'formulas' })).toEqual([{ sheet: 'A', row: 2, col: 5 }]);
    const shown = (_s: Sheet, _r: number, _c: number, cell: { f?: string; v: unknown }) => (cell.f ? '0' : String(cell.v));
    expect(findAll(m('IF('), { ...where, lookIn: 'values', shown })).toEqual([]);
  });
  it('日付は数式バーと同じ yyyy/m/d の文字で探す', () => {
    const { a } = book();
    expect(findAll(m('2026/12/16'), { sheets: [a], lookIn: 'formulas', shapes: false })).toEqual([{ sheet: 'A', row: 4, col: 1 }]);
  });
  it('隠している行は飛ばす', () => {
    const { a } = book();
    expect(findAll(m('りんご'), { sheets: [a], lookIn: 'formulas', shapes: false, skipRow: (_s, r) => r === 3 })).toHaveLength(2);
  });
});

describe('次を検索', () => {
  const { wb } = book();
  const hits = findAll(m('りんご'), { sheets: wb.sheets, lookIn: 'formulas', shapes: true });
  const at = (h: FindHit) => nextHit(wb, hits, h);
  it('今いる所の次へ。今のセルが一致していても次へ進む', () => {
    expect(at({ sheet: 'A', row: 1, col: 1 })).toEqual({ sheet: 'A', row: 2, col: 5 });
    expect(at({ sheet: 'A', row: 2, col: 1 })).toEqual({ sheet: 'A', row: 2, col: 5 });
  });
  it('セルの後は図形、その後は次のシート、最後まで行ったら先頭へ', () => {
    expect(at({ sheet: 'A', row: 3, col: 2 })).toEqual({ sheet: 'A', shape: 's1' });
    expect(at({ sheet: 'A', shape: 's1' })).toEqual({ sheet: 'B', row: 5, col: 3 });
    expect(at({ sheet: 'B', row: 5, col: 3 })).toEqual({ sheet: 'A', row: 1, col: 1 });
  });
  it('前を検索（先頭より前なら最後へ）', () => {
    expect(nextHit(wb, hits, { sheet: 'B', row: 1, col: 1 }, true)).toEqual({ sheet: 'A', shape: 's1' });
    expect(nextHit(wb, hits, { sheet: 'A', row: 1, col: 1 }, true)).toEqual({ sheet: 'B', row: 5, col: 3 });
  });
  it('一致が無ければ undefined', () => {
    expect(nextHit(wb, [], { sheet: 'A', row: 1, col: 1 })).toBeUndefined();
  });
});

describe('先頭と末尾の *', () => {
  it('部分一致では、先頭と末尾の * があっても無くても同じ', () => {
    expect(m('*abc*').test('xxabcxx')).toBe(true);
    expect(m('*').test('何か')).toBe(true);
    expect(m('*').test('')).toBe(false);
    expect(m('a*c').test('xxabbbcx')).toBe(true);
    expect(m('*~*').test('a*b')).toBe(true);
    expect(m('*~*').test('ab')).toBe(false);
  });
  it('置き換えは * の分まで置き換える（Excel と同じ）', () => {
    expect(m('b*').replace('abcd', 'X')).toBe('aX');
    expect(m('*c').replace('abcd', 'X')).toBe('Xd');
  });
  it('完全一致では * を外さない', () => {
    expect(m('a*', { wholeCell: true }).test('abc')).toBe(true);
    expect(m('a*', { wholeCell: true }).test('xabc')).toBe(false);
  });
});

describe('セルの置き換え', () => {
  it("文字列のセルは ' を付けない値を探し、置き換えた後も文字列のまま", () => {
    expect(searchText({ v: '001' })).toBe('001');
    expect(m("'").test(searchText({ v: '001' }))).toBe(false);
    expect(replaceInput({ v: '001' }, m('0'), '9')).toBe("'991");
    expect(replaceInput({ v: 'abc' }, m('b'), '1')).toBe('a1c');
    expect(replaceInput({ v: 'a1' }, m('a'), '')).toBe("'1");
  });
  it('変わらなければ undefined', () => {
    expect(replaceInput({ v: 'abc' }, m('z'), '1')).toBeUndefined();
  });
  it('数値・数式は数式バーの文字を置き換える', () => {
    expect(replaceInput({ v: 120 }, m('2'), '5')).toBe('150');
    expect(replaceInput({ v: 3, f: 'A1+A2' }, m('A2'), 'B2')).toBe('=A1+B2');
  });
  it('時刻を含む日付は置き換えない（日付だけの日付は置き換える）', () => {
    expect(replaceInput({ v: 45000.5, fmt: 'yyyy/m/d h:mm' }, m('2023'), '2024')).toBe('skip');
    expect(replaceInput({ v: 45000, fmt: 'yyyy/m/d' }, m('2023'), '2024')).toBe('2024/3/15');
  });
});
