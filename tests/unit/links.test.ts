import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { linkAlive, sheetContent } from '../../src/core/links';
import { Sheet } from '../../src/core/model';
import { applyStruct, shiftWorkbook } from '../../src/core/structure';
import { applyCells, applyMerges, readXlsx, writeXlsx } from '../../src/core/xlsxio';

const SHEET = 'xl/worksheets/sheet1.xml';
const RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const LINKS = [
  '<hyperlink ref="A1" r:id="rId1" tooltip="説明&#10;&quot;2行目&quot;" display="d"/>',
  '<hyperlink ref="A2" location="\'T\'!A1:B2" display="d"/>',
  '<hyperlink ref="A3" r:id="rId2" location="sec"/>',
  '<hyperlink ref="A4:B4" r:id="rId1"/>',
  '<hyperlink ref="A5" r:id="rId1"/>',
  '<hyperlink ref="A6" r:id="rId1"/>',
  '<hyperlink ref="A7:B7" r:id="rId1"/>',
  '<hyperlink ref="A8" r:id="rId1"/>',
  '<hyperlink ref="D1:D1048576" r:id="rId1"/>',
];

async function source() {
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet('S');
  b.addWorksheet('T');
  for (const a of ['A1', 'A2', 'A3', 'A4', 'B4', 'A7']) ws.getCell(a).value = 't' + a;
  ws.getCell('A5').value = { formula: '1+1', result: 2 };
  ws.getCell('A6').value = 5;
  ws.mergeCells('A7:B7');
  const z = await JSZip.loadAsync((await b.xlsx.writeBuffer()) as ArrayBuffer);
  z.file(SHEET, (await z.file(SHEET)!.async('string')).replace('<pageMargins', `<hyperlinks>${LINKS.join('')}</hyperlinks><pageMargins`));
  z.file(
    RELS,
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${T}" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/><Relationship Id="rId2" Type="${T}" Target="https://example.com/p" TargetMode="External"/></Relationships>`,
  );
  return readXlsx('a.xlsx', await z.generateAsync({ type: 'uint8array' }));
}

/** ファイルのリンク（行き先は rels をたどって書く） */
async function linksIn(bytes: Uint8Array) {
  const z = await JSZip.loadAsync(bytes);
  const xml = await z.file(SHEET)!.async('string');
  const rels = new Map([...((await z.file(RELS)?.async('string')) ?? '').matchAll(/Id="([^"]+)"[^>]*?Target="([^"]+)" TargetMode="External"/g)].map((m) => [m[1], m[2]]));
  return [...xml.matchAll(/<hyperlink ref="([^"]+)"([^>]*)\/>/g)].map((m) => {
    const id = / r:id="([^"]+)"/.exec(m[2])?.[1];
    return [m[1], id ? rels.get(id) : undefined, / location="([^"]+)"/.exec(m[2])?.[1], / tooltip="([^"]+)"/.exec(m[2])?.[1]];
  });
}
const U = 'https://example.com/?a=1&amp;b=2';
const ALL = [
  ['A1', U, undefined, '説明&#10;&quot;2行目&quot;'],
  ['A2', undefined, "'T'!A1:B2", undefined],
  ['A3', 'https://example.com/p', 'sec', undefined],
  ['A4:B4', U, undefined, undefined],
  ['A5', U, undefined, undefined],
  ['A6', U, undefined, undefined],
  ['A7:B7', U, undefined, undefined],
  ['A8', U, undefined, undefined],
  ['D1:D1048576', U, undefined, undefined],
];

describe('セルに付いたリンク', () => {
  it('読み込みで画面用のリンクと説明文を持ち、数式・数値はそのまま', async () => {
    const sh = (await source()).wb.sheets[0];
    expect(sh.get(5, 1)?.f).toBe('1+1');
    expect(sh.get(6, 1)?.v).toBe(5);
    expect(sh.links.get(Sheet.key(2, 1))).toMatchObject({ url: "#'T'!A1:B2" });
    expect(sh.links.get(Sheet.key(3, 1))).toMatchObject({ url: 'https://example.com/p#sec' });
    expect(sh.links.get(Sheet.key(4, 2))).toMatchObject({ url: 'https://example.com/?a=1&b=2' });
    expect(sh.links.has(Sheet.key(7, 2))).toBe(false); // 結合したセルは左上だけ
    expect(sh.links.get(Sheet.key(1, 1))?.tip).toBe('説明\n"2行目"');
  });

  it('保存を2回くり返しても、すべてのリンクと数式・数値が残る', async () => {
    const once = await writeXlsx(await source());
    expect(await linksIn(once)).toEqual(ALL);
    const again = await readXlsx('a.xlsx', once);
    const twice = await writeXlsx(again);
    expect(await linksIn(twice)).toEqual(ALL);
    const sh = (await readXlsx('a.xlsx', twice)).wb.sheets[0];
    expect([sh.get(5, 1)?.f, sh.get(6, 1)?.v]).toEqual(['1+1', 5]);
  });

  it('書き換えではリンクが残り、中身を消すと外れる（範囲のリンクは丸ごと）', async () => {
    const loaded = await source();
    const sh = loaded.wb.sheets[0];
    sh.set(1, 1, { v: 9 });
    sh.set(2, 1, { v: null, f: '1+2' });
    sh.set(3, 1, undefined);
    sh.set(4, 2, { v: null, fmt: '@' });
    sh.styles.set(Sheet.key(8, 1), { bold: true }); // 元から空のセルの書式だけ
    const refs = [[1, 1], [2, 1], [3, 1], [4, 2], [8, 1]].map(([row, col]) => ({ sheet: 'S', row, col }));
    applyCells(loaded, refs, () => 3);
    expect((await linksIn(await writeXlsx(loaded))).map((l) => l[0])).toEqual(['A1', 'A2', 'A5', 'A6', 'A7:B7', 'A8', 'D1:D1048576']);
    const alive = (r: number, c: number) => linkAlive(sh.links.get(Sheet.key(r, c))!, sheetContent(sh));
    expect([alive(1, 1), alive(3, 1), alive(4, 1), alive(8, 1)]).toEqual([true, false, false, true]);
  });

  it('HYPERLINK 関数に替えると、元のリンクは外れる。範囲のリンクを含む結合でも外れる（Excel と同じ）', async () => {
    const loaded = await source();
    const sh = loaded.wb.sheets[0];
    sh.set(1, 1, { v: null, f: 'HYPERLINK("https://example.com/b")' });
    sh.set(8, 1, { v: null, f: 'HYPERLINK("https://example.com/b")' }); // 元から空のセル
    sh.set(4, 2, undefined);
    sh.merges = [...sh.merges, 'A4:B4'];
    // 同じ変更を当て直しても（realtime）結果は変わらない
    for (let i = 0; i < 2; i++) {
      applyMerges(loaded, ['S'], 'remove');
      applyCells(loaded, [{ sheet: 'S', row: 1, col: 1 }, { sheet: 'S', row: 8, col: 1 }, { sheet: 'S', row: 4, col: 2 }], () => 'b');
      applyMerges(loaded, ['S'], 'add');
      expect((await linksIn(await writeXlsx(loaded))).map((l) => l[0])).toEqual(['A2', 'A3', 'A5', 'A6', 'A7:B7', 'D1:D1048576']);
    }
  });

  it('消して保存しても、元に戻せばリンクも戻る', async () => {
    const loaded = await source();
    const ref = { sheet: 'S', row: 1, col: 1 };
    const old = loaded.wb.sheets[0].get(1, 1)!;
    loaded.wb.sheets[0].set(1, 1, { v: null });
    applyCells(loaded, [ref], () => null);
    expect((await linksIn(await writeXlsx(loaded)))[0][0]).toBe('A2');
    loaded.wb.sheets[0].set(1, 1, old);
    applyCells(loaded, [ref], () => null);
    expect(await linksIn(await writeXlsx(loaded))).toEqual(ALL);
  });

  it('前の版（ExcelJS）が行き先と場所に同じ文字を書いたリンクは、1つの行き先として読んで直す', async () => {
    const b = new ExcelJS.Workbook();
    b.addWorksheet('S').getCell('A1').value = { text: '6行目へ', hyperlink: '#S!B6' };
    const old = new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer);
    expect(await linksIn(old)).toEqual([['A1', '#S!B6', '#S!B6', undefined]]);
    const loaded = await readXlsx('a.xlsx', old);
    expect(loaded.wb.sheets[0].links.get(Sheet.key(1, 1))?.url).toBe('#S!B6');
    expect(await linksIn(await writeXlsx(loaded))).toEqual([['A1', '#S!B6', undefined, undefined]]);
  });

  it('行の挿入・削除で一緒にずれる', async () => {
    const loaded = await source();
    const op = { sheet: 'S', axis: 'row', at: 1, n: 2 } as const;
    const wb = shiftWorkbook(loaded.wb, op as never);
    expect(wb.sheets[0].links.get(Sheet.key(3, 1))?.tip).toBe('説明\n"2行目"');
    expect([...wb.sheets[0].links.get(Sheet.key(6, 2))!.cells.keys()]).toEqual([Sheet.key(6, 1), Sheet.key(6, 2)]);
    expect(linkAlive(wb.sheets[0].links.get(Sheet.key(6, 2))!, sheetContent(wb.sheets[0]))).toBe(true);
    const moved = await applyStruct(await writeXlsx(loaded), op as never);
    expect((await linksIn(moved)).slice(0, 4).map((l) => l[0])).toEqual(['A3', 'A4', 'A5', 'A6:B6']);
  });
});
