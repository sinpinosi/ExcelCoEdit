import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import { readXlsx } from '../../src/core/xlsxio';
import { resolveColor, styleCss } from '../../src/core/style';

const OFFICE = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];

describe('色の解決', () => {
  it('argb・テーマ・indexed・tint', () => {
    expect(resolveColor({ argb: 'FFFF0000' }, OFFICE)).toBe('#ff0000');
    expect(resolveColor({ theme: 4 } as any, OFFICE)).toBe('#4472c4');
    expect(resolveColor({ indexed: 10 } as any, OFFICE)).toBe('#ff0000');
    expect(resolveColor({ indexed: 64 } as any, OFFICE)).toBeUndefined();
    // 白に 0.5 → そのまま白、黒に 0.5 → 灰色、白に -0.5 → 灰色
    expect(resolveColor({ theme: 1, tint: 0.5 } as any, OFFICE)).toBe('#808080');
    expect(resolveColor({ theme: 0, tint: -0.5 } as any, OFFICE)).toBe('#808080');
    expect(resolveColor(undefined, OFFICE)).toBeUndefined();
  });
});

describe('書式の読み込み', () => {
  it('文字色・塗り・フォント・太字・斜体・下線・取り消し線・寄せ・折り返し、書式だけの空セル', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('S');
    const a1 = ws.getCell('A1');
    a1.value = 'x';
    a1.font = { name: 'Meiryo', size: 14, bold: true, italic: true, underline: 'double', strike: true, color: { argb: 'FF0000FF' } };
    a1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    a1.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    ws.getCell('B2').fill = { type: 'pattern', pattern: 'solid', fgColor: { theme: 4 } as any };
    ws.getCell('C3').value = 1;
    // 一番多いフォント（既定とみなす）と同じ指定は消える
    for (const a of ['C3', 'C4', 'C5']) ws.getCell(a).font = { name: 'Calibri', size: 11, bold: a === 'C5' };
    ws.getCell('A5').value = '結合';
    ws.getCell('A5').alignment = { horizontal: 'right' };
    ws.mergeCells('A5:B6');
    const bytes = new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer);
    const { wb } = await readXlsx('s.xlsx', bytes);
    const s = wb.sheet('S')!;
    expect(s.style(1, 1)).toMatchObject({
      color: '#0000ff',
      fill: '#ffff00',
      font: 'Meiryo',
      size: 14,
      bold: true,
      italic: true,
      underline: 'double',
      strike: true,
      h: 'center',
      v: 'middle',
      wrap: true,
    });
    // 書式だけの空セルは書式を持つが、値のセルにはならない
    // テーマの色はファイルのテーマから読む（ExcelJS が書くテーマは Office 2007 版で、アクセント1が #4F81BD）
    expect(s.style(2, 2)?.fill).toBe('#4f81bd');
    expect(s.get(2, 2)).toBeUndefined();
    expect(s.filled(2, 2)).toBe(false);
    expect(s.style(3, 3)).toBeUndefined();
    expect(s.style(5, 3)).toEqual({ bold: true });
    expect(s.style(5, 1)?.h).toBe('right');
  });
  it('既定のフォントはブックで一番多いものとして持ち、大きさはそのまま持つ。網かけは前景色を薄く混ぜる', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('S');
    for (const a of ['A1', 'A2', 'A3']) ws.getCell(a).font = { name: 'MS Gothic', size: 10 };
    ws.getCell('B1').font = { name: 'MS Gothic', size: 20 };
    ws.getCell('C1').fill = { type: 'pattern', pattern: 'darkGray', fgColor: { argb: 'FF000000' } };
    ws.getCell('C2').fill = { type: 'pattern', pattern: 'lightGray', fgColor: { argb: 'FFFF0000' }, bgColor: { argb: 'FF0000FF' } };
    const bytes = new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer);
    const s = (await readXlsx('s.xlsx', bytes)).wb.sheet('S')!;
    expect(s.style(1, 1)).toBeUndefined();
    expect(s.style(1, 2)).toEqual({ size: 20 });
    expect((await readXlsx('s.xlsx', bytes)).wb.defaultFont).toEqual({ name: 'MS Gothic', size: 10 });
    expect(s.style(1, 3)?.fill).toBe('#bfbfbf');
    expect(s.style(2, 3)?.fill).toBe('#4000bf');
  });
});

describe('表示用の CSS', () => {
  it('塗り・文字色は変数で渡す。標準の大きさは書かない', () => {
    const css = styleCss({ fill: '#ffff00', color: '#ff0000', size: 11, bold: true, underline: 'single', strike: true, h: 'right' }, false);
    expect(css).toContain('--fill:#ffff00;');
    expect(css).toContain('--fc:#ff0000;');
    expect(css).not.toContain('font-size');
    expect(css).toContain('font-weight:700;');
    expect(css).toContain('text-decoration:underline line-through;');
    expect(css).toContain('text-align:right;');
    expect(styleCss({ size: 22 }, false)).toContain('font-size:26px;');
    // 既定が 10pt のブックでは 20pt が 26px、10pt は書かない
    expect(styleCss({ size: 20 }, false, { name: 'MS Gothic', size: 10 })).toContain('font-size:26px;');
    expect(styleCss({ size: 10 }, false, { name: 'MS Gothic', size: 10 })).not.toContain('font-size');
  });
  it('結合セルは flex の寄せ', () => {
    expect(styleCss({ h: 'left', v: 'top' }, true)).toContain('justify-content:flex-start;');
    expect(styleCss({ h: 'left', v: 'top' }, true)).toContain('align-items:flex-start;');
  });
  it('フォント名の記号は落とす', () => {
    expect(styleCss({ font: 'a";}x' }, false)).toContain('font-family:"ax"');
  });
});
