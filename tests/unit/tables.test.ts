import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { syncHeaderNames } from '../../src/core/tables';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';

const XML =
  '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="区分表" displayName="区分表" ref="D1:E3" totalsRowShown="0">' +
  '<autoFilter ref="D1:E3"/><tableColumns count="2"><tableColumn id="1" name="区分"/><tableColumn id="2" name="件数"/></tableColumns>' +
  '<tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>';

describe('syncHeaderNames', () => {
  it('見出しのセルが変わっていなければ元のまま', () => {
    expect(syncHeaderNames(XML, () => null)).toBe(XML);
  });
  it('見出しのセルを変えたら列名を合わせ、記号はエスケープする', () => {
    const out = syncHeaderNames(XML, (r, c) => (r === 1 && c === 5 ? '件数<&>"' : null));
    expect(out).toContain('<tableColumn id="1" name="区分"/>');
    expect(out).toContain('<tableColumn id="2" name="件数&lt;&amp;&gt;&quot;"/>');
  });
  it('列名が重なるなら元のまま', () => {
    expect(syncHeaderNames(XML, (r, c) => (c === 5 ? '区分' : null))).toBe(XML);
  });
  it('見出し行の無いテーブルは触らない', () => {
    const x = XML.replace('totalsRowShown="0"', 'headerRowCount="0"');
    expect(syncHeaderNames(x, () => '別')).toBe(x);
  });
  it('見出しの改行は _x000a_、文字どおりの _xHHHH_ は _x005F_ を付けて書く', () => {
    const out = syncHeaderNames(XML, (r, c) => (c === 5 ? '件\n数_x0041_' : null));
    expect(out).toContain('<tableColumn id="2" name="件_x000a_数_x005F_x0041_"/>');
  });
});

describe('テーブルの書き戻し', () => {
  it('headerRowCount を省いた（Excel が書く形の）テーブルを、見出しなしに壊さずに書き戻す', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('表');
    ws.addTable({ name: '区分表', ref: 'A1', headerRow: true, columns: [{ name: '区分' }, { name: '件数' }], rows: [['甲', 1], ['乙', 2]] });
    // Excel と同じく headerRowCount を省いた形にする
    const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
    const part = Object.keys(zip.files).find((n) => /^xl\/tables\/.+\.xml$/.test(n))!;
    zip.file(part, XML.replace(/D1:E3/g, 'A1:B3'));
    const bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));

    const loaded = await readXlsx('t.xlsx', bytes);
    loaded.wb.sheet('表')!.set(1, 2, { v: '個数' });
    const out = await JSZip.loadAsync(await writeXlsx(loaded));
    const outPart = Object.keys(out.files).find((n) => /^xl\/tables\/.+\.xml$/.test(n))!;
    const xml = await out.file(outPart)!.async('string');
    expect(xml).not.toContain('headerRowCount="0"');
    expect(xml).not.toContain('hiddenButton="1"');
    expect(xml).toContain('name="個数"');
  });
});
