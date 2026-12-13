// お試し用フォルダ trial/ を作り直す（npm run trial）。
// dist/ の coedit.html・coedit.config.js と、試し用の .xlsx を置く。trial/ は git の管理外。
// testimage/ はコミットのたびにフックで空になるので、お試しの Excel はここに置く。
import { copyFileSync, existsSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import ExcelJS from 'exceljs';

const dir = 'trial';
mkdirSync(dir, { recursive: true });

for (const f of ['coedit.html', 'coedit.config.js']) {
  // 設定ファイルは、試しに書き換えた内容を消さないよう、無いときだけ置く
  if (f === 'coedit.config.js' && existsSync(join(dir, f))) continue;
  copyFileSync(join('dist', f), join(dir, f));
}

async function sales(path) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('売上');
  ws.columns = [
    { header: '日付', key: 'd', width: 12 },
    { header: '商品', key: 'n', width: 14 },
    { header: '単価', key: 'p', width: 10 },
    { header: '数量', key: 'q', width: 8 },
    { header: '金額', key: 'a', width: 12 },
  ];
  ws.getRow(1).font = { bold: true };
  const items = [
    ['りんご', 120, 10],
    ['みかん', 80, 25],
    ['ぶどう', 450, 4],
    ['もも', 300, 6],
    ['なし', 200, 8],
  ];
  items.forEach(([n, p, q], i) => {
    const r = i + 2;
    ws.addRow({ d: new Date(Date.UTC(2026, 11, 1 + i)), n, p, q, a: { formula: `C${r}*D${r}` } });
    ws.getCell(`A${r}`).numFmt = 'yyyy/mm/dd';
    ws.getCell(`C${r}`).numFmt = '#,##0';
    ws.getCell(`E${r}`).numFmt = '#,##0';
  });
  const last = items.length + 1;
  ws.getCell(`D${last + 1}`).value = '合計';
  ws.getCell(`E${last + 1}`).value = { formula: `SUM(E2:E${last})` };
  ws.getCell(`E${last + 1}`).numFmt = '#,##0';
  ws.getCell(`E${last + 1}`).font = { bold: true };

  const memo = wb.addWorksheet('メモ');
  memo.getCell('A1').value = '担当';
  memo.getCell('B1').value = '';
  memo.getCell('A2').value = '売上合計';
  memo.getCell('B2').value = { formula: `売上!E${last + 1}` };
  memo.getCell('B2').numFmt = '#,##0';
  await wb.xlsx.writeFile(path);
}

async function blank(path) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.getCell('A1').value = 'ここに自由に入力して試す';
  await wb.xlsx.writeFile(path);
}

// 既にある .xlsx は、試した結果を消さないよう上書きしない（作り直すときは消してから実行）
for (const [name, make] of [
  ['売上_お試し.xlsx', sales],
  ['白紙_お試し.xlsx', blank],
]) {
  const p = join(dir, name);
  if (!existsSync(p)) await make(p);
}
console.log(`${dir}/ を用意しました`);
