// 画面テスト用の .xlsx を作る／読み直す（Playwright の中から ExcelJS を読み込めないため別プロセスで動かす）
//   node xlsx-helper.mjs make <出力先>
//   node xlsx-helper.mjs check <xlsx>   → JSON を標準出力へ
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { readFileSync } from 'node:fs';

const [cmd, path] = process.argv.slice(2);

if (cmd === 'make') {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('売上');
  ws.columns = [{ width: 14 }, { width: 10 }, { width: 10 }, { width: 12 }];
  ws.addRow(['商品', '単価', '数量', '金額']);
  ws.addRow(['りんご', 120, 3, { formula: 'B2*C2' }]);
  ws.addRow(['みかん', 80, 5, { formula: 'B3*C3' }]);
  ws.addRow(['合計', null, null, { formula: 'SUM(D2:D3)' }]);
  ws.getRow(1).font = { bold: true };
  ws.getCell('D4').border = { top: { style: 'thin' } };
  const s2 = wb.addWorksheet('メモ');
  s2.getCell('A1').value = '担当';
  s2.mergeCells('A2:C2');
  s2.getCell('A2').value = '結合したセル';
  await wb.xlsx.writeFile(path);
} else if (cmd === 'views') {
  // 枠の固定・隠した行と列・メモ・リンク・条件付き書式
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S', { views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
  for (let r = 1; r <= 80; r++) for (let c = 1; c <= 20; c++) ws.getCell(r, c).value = r === 1 ? `見出し${c}` : r * 100 + c;
  ws.getRow(5).hidden = true;
  ws.getColumn(4).hidden = true;
  // 列全体が文字列の W 列（W3 はファイルに無い）
  ws.getColumn(23).numFmt = '@';
  ws.getCell('W2').value = '001';
  ws.getCell('W4').value = '003';
  ws.getCell('B3').note = '確認してください';
  ws.getCell('B4').value = { text: '6行目へ', hyperlink: '#S!B6', tooltip: '6行目の説明' };
  ws.addConditionalFormatting({ ref: 'C2:C10', rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [700], priority: 1, style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } }] });
  ws.addConditionalFormatting({ ref: 'E2:E10', rules: [{ type: 'dataBar', priority: 2, cfvo: [{ type: 'min' }, { type: 'max' }], color: { argb: 'FF638EC6' } }] });
  await wb.xlsx.writeFile(path);
} else if (cmd === 'check') {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(path);
  const ws = wb.getWorksheet('売上');
  // 図形は ExcelJS が読まないので、drawing の XML をそのまま返す
  const zip = await JSZip.loadAsync(readFileSync(path));
  const drawings = await Promise.all(Object.keys(zip.files).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n)).sort().map((n) => zip.file(n).async('string')));
  // 入力規則は ExcelJS 経由だと別シート参照（x14）が読めないので、シート1の XML から抜き出す
  const sheet1 = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const validations = [...sheet1.matchAll(/<(?:x14:)?dataValidation[\s>][\s\S]*?<\/(?:x14:)?dataValidation>/g)].map((m) => m[0]);
  console.log(
    JSON.stringify({
      C2: ws.getCell('C2').value,
      D4: ws.getCell('D4').value,
      bold: !!ws.getRow(1).font?.bold,
      merged: wb.getWorksheet('メモ').getCell('A2').isMerged,
      widths: [1, 2, 3, 4, 5, 6].map((c) => ws.getColumn(c).width ?? null),
      heights: [1, 2, 3, 4, 5, 6].map((r) => ws.getRow(r).height ?? null),
      merges: ws.model.merges ?? [],
      vals: ['A2', 'B2', 'A3', 'B3'].map((a) => ws.getCell(a).value ?? null),
      // 行・列の挿入・削除の後の位置
      cells: Object.fromEntries(['A1', 'A2', 'C1', 'A4', 'B2', 'C3', 'D5'].map((a) => [a, ws.getCell(a).value ?? null])),
      drawings,
      validations,
    }),
  );
}
