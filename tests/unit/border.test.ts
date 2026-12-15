import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { borderCss, borderPatches, parseBorder, splitMergeBorders } from '../../src/core/border';
import type { CellStyle } from '../../src/core/style';
import { cleanPatch } from '../../src/core/style';
import { applyCells, readXlsx, writeXlsx } from '../../src/core/xlsxio';

const T = 'thin #000000';
/** "r,c" → 書式 */
const sheetOf = (m: Record<string, CellStyle>) => (r: number, c: number) => m[`${r},${c}`];
/** 変更を "r,c" → patch にする */
const byCell = (ps: ReturnType<typeof borderPatches>) => Object.fromEntries(ps.map((p) => [`${p.row},${p.col}`, p.patch]));

describe('parseBorder・borderCss', () => {
  it('種類と色を読み、画面の線にする', () => {
    expect(parseBorder('thick #ff0000')).toEqual({ style: 'thick', color: '#ff0000' });
    expect(parseBorder('nope #000000')).toBeUndefined();
    expect(borderCss('double #000000')).toEqual({ css: '3px double #000000', w: 3, color: '#000000' });
    expect(borderCss(undefined)).toBeUndefined();
  });
  it('書式の変更として、正しい罫線だけを通す', () => {
    expect(cleanPatch({ bb: T, bt: null })).toEqual({ bb: T, bt: null });
    expect(cleanPatch({ bb: 'thin red' })).toBeFalsy();
  });
});

describe('borderPatches', () => {
  const g = { r1: 2, c1: 2, r2: 3, c2: 3 };
  it('下罫線は範囲の最下行の各セルに引く', () => {
    expect(byCell(borderPatches(g, 'bottom', sheetOf({})))).toEqual({ '3,2': { bb: T }, '3,3': { bb: T } });
  });
  it('外枠は外周の辺だけ、格子は全部の辺に引く', () => {
    const out = byCell(borderPatches(g, 'outside', sheetOf({})));
    expect(out).toEqual({ '2,2': { bt: T, bl: T }, '2,3': { bt: T, br: T }, '3,2': { bb: T, bl: T }, '3,3': { bb: T, br: T } });
    const all = byCell(borderPatches(g, 'all', sheetOf({})));
    expect(all['2,2']).toEqual({ bt: T, bb: T, bl: T, br: T });
    expect(Object.keys(all)).toHaveLength(4);
  });
  it('向こう側のセルの違う線は消し、同じ線は残す', () => {
    const out = byCell(borderPatches(g, 'bottom', sheetOf({ '4,2': { bt: 'thick #000000' }, '4,3': { bt: T } })));
    expect(out['4,2']).toEqual({ bt: null });
    expect(out['4,3']).toBeUndefined();
  });
  it('格子では、範囲の中の隣どうしで引く線を消さない', () => {
    const out = byCell(borderPatches(g, 'all', sheetOf({ '2,3': { bl: 'thick #000000' } })));
    expect(out['2,2'].br).toBe(T);
    expect(out['2,3'].bl).toBe(T);
  });
  it('枠なしは範囲の線と、外のセルが持つ接する線を消す', () => {
    const out = byCell(borderPatches(g, 'none', sheetOf({ '2,2': { bt: T, bold: true }, '1,2': { bb: T }, '2,4': { bl: T, br: T } })));
    expect(out).toEqual({ '2,2': { bt: null }, '1,2': { bb: null }, '2,4': { bl: null } });
  });
  it('今と同じなら変更なし', () => {
    expect(borderPatches(g, 'bottom', sheetOf({ '3,2': { bb: T }, '3,3': { bb: T } }))).toEqual([]);
  });
  it('表の端の外のセルは見ない', () => {
    const out = byCell(borderPatches({ r1: 1, c1: 1, r2: 1, c2: 1 }, 'none', sheetOf({ '1,1': { bt: T } })));
    expect(out).toEqual({ '1,1': { bt: null } });
  });
  it('結合セルは左上のセルが外周の線を持ち、中の辺は引かない', () => {
    const m = { r1: 2, c1: 2, r2: 3, c2: 3 };
    const mergeAt = (r: number, c: number) => (r >= 2 && r <= 3 && c >= 2 && c <= 3 ? m : undefined);
    const out = byCell(borderPatches(m, 'all', sheetOf({}), '#000000', undefined, mergeAt));
    expect(out).toEqual({ '2,2': { bt: T, bb: T, bl: T, br: T } });
  });
  it('列・行をまるごと選んで詰めた側（open）には、外枠・下罫線を引かない', () => {
    expect(borderPatches(g, 'bottom', sheetOf({}), '#000000', undefined, undefined, { bottom: true })).toEqual([]);
    const out = byCell(borderPatches(g, 'outside', sheetOf({ '4,2': { bt: T } }), '#000000', undefined, undefined, { bottom: true, right: true }));
    expect(out).toEqual({ '2,2': { bt: T, bl: T }, '2,3': { bt: T }, '3,2': { bl: T } });
    const all = byCell(borderPatches(g, 'all', sheetOf({}), '#000000', undefined, undefined, { bottom: true }));
    expect(all['3,2']).toEqual({ bt: T, bl: T, br: T });
    expect(all['2,2']).toEqual({ bt: T, bb: T, bl: T, br: T });
  });
});

describe('splitMergeBorders', () => {
  const m = { r1: 2, c1: 2, r2: 3, c2: 3 };
  it('左上のセルの外周の線を外周の各セルへ配り、左上は自分の辺だけ残す', () => {
    const out = byCell(splitMergeBorders(m, sheetOf({ '2,2': { bt: T, bb: T, bl: T, br: T } })));
    expect(out).toEqual({ '2,2': { bb: null, br: null }, '2,3': { bt: T, br: T }, '3,2': { bb: T, bl: T }, '3,3': { bb: T, br: T } });
  });
  it('線が無ければ何もしない', () => {
    expect(splitMergeBorders(m, sheetOf({ '2,2': { bold: true } }))).toEqual([]);
  });
});

describe('罫線の読み書き', () => {
  it('付けた罫線を保存して読み直せ、消した線は消える', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getCell('B1').border = { top: { style: 'thin', color: { argb: 'FF000000' } } };
    const loaded = await readXlsx('b.xlsx', new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer));
    const sh = loaded.wb.sheet('S')!;
    expect(sh.style(1, 2)?.bt).toBe(T);
    sh.setStyle(1, 1, { bb: 'double #ff0000' });
    sh.setStyle(1, 2, undefined);
    applyCells(loaded, [{ sheet: 'S', row: 1, col: 1 }, { sheet: 'S', row: 1, col: 2 }], (ref) => sh.get(ref.row, ref.col)?.v ?? null);
    const again = await readXlsx('b.xlsx', await writeXlsx(loaded));
    expect(again.wb.sheet('S')!.style(1, 1)).toEqual({ bb: 'double #ff0000' });
    expect(again.wb.sheet('S')!.style(1, 2)?.bt).toBeUndefined();
  });

  it('結合セルの罫線は外周のセルそれぞれに書き、読むと左上のセルにまとまる', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('S');
    ws.getCell('B2').value = '結合';
    ws.mergeCells('B2:C3');
    const loaded = await readXlsx('m.xlsx', new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer));
    const sh = loaded.wb.sheet('S')!;
    sh.setStyle(2, 2, { bt: T, bb: T, bl: T, br: T });
    applyCells(loaded, [{ sheet: 'S', row: 2, col: 2 }], (ref) => sh.get(ref.row, ref.col)?.v ?? null);
    const out = await writeXlsx(loaded);
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(out.slice().buffer as ArrayBuffer);
    const w = back.getWorksheet('S')!;
    expect(w.getCell('C3').border?.bottom?.style).toBe('thin');
    expect(w.getCell('C3').border?.right?.style).toBe('thin');
    expect(w.getCell('B3').border?.left?.style).toBe('thin');
    expect(w.getCell('C2').border?.top?.style).toBe('thin');
    expect(w.getCell('B2').border?.bottom).toBeUndefined();
    const again = await readXlsx('m.xlsx', out);
    expect(again.wb.sheet('S')!.style(2, 2)).toEqual({ bt: T, bb: T, bl: T, br: T });
  });
});
