import ExcelJS from 'exceljs';
import { expect, it } from 'vitest';
import { applyCells, applyMerges, readXlsx, writeXlsx } from '../../src/core/xlsxio';

it('結合したまま同じ変更をもう一度当てても、左上の値が消えない', async () => {
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet('S');
  ws.getCell('A1').value = 'x';
  ws.getCell('B1').value = 'y';
  const loaded = await readXlsx('a.xlsx', new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
  const sh = loaded.wb.sheets[0];
  sh.set(1, 2, undefined);
  sh.merges = ['A1:B1'];
  // realtime は、開いてから変えたセルを保存のたびに当て直す
  for (let i = 0; i < 2; i++) {
    applyMerges(loaded, ['S'], 'remove');
    applyCells(loaded, [{ sheet: 'S', row: 1, col: 1 }, { sheet: 'S', row: 1, col: 2 }], () => null);
    applyMerges(loaded, ['S'], 'add');
    const out = await readXlsx('a.xlsx', await writeXlsx(loaded));
    expect([i, out.wb.sheets[0].get(1, 1)?.v, out.wb.sheets[0].merges]).toEqual([i, 'x', ['A1:B1']]);
  }
});

it('結合して保存した後に解除すると、解除が書かれ、左上の値だけが残る', async () => {
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet('S');
  ['A2', 'B2', 'A3', 'B3'].forEach((a) => (ws.getCell(a).value = a));
  const loaded = await readXlsx('a.xlsx', new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
  const sh = loaded.wb.sheets[0];
  const refs = [[2, 2], [3, 1], [3, 2]].map(([row, col]) => ({ sheet: 'S', row, col }));
  for (const r of refs) sh.set(r.row, r.col, undefined);
  const save = async (cells: typeof refs) => {
    applyMerges(loaded, ['S'], 'remove');
    applyCells(loaded, cells, () => null);
    applyMerges(loaded, ['S'], 'add');
    const o = (await readXlsx('a.xlsx', await writeXlsx(loaded))).wb.sheets[0];
    return [o.merges, o.get(2, 1)?.v, o.get(2, 2)?.v, o.get(3, 1)?.v];
  };
  sh.merges = ['A2:B3'];
  expect(await save(refs)).toEqual([['A2:B3'], 'A2', undefined, undefined]);
  sh.merges = [];
  expect(await save([])).toEqual([[], 'A2', undefined, undefined]);
  sh.merges = ['A2:B3'];
  await save(refs);
  sh.merges = [];
  expect(await save(refs)).toEqual([[], 'A2', undefined, undefined]);
});
