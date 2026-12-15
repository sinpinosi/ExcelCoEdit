// お試し用フォルダ trial/ を作り直す（npm run trial）。
// dist/ の coedit.html・coedit.config.js と、試し用の .xlsx を置く。trial/ は git の管理外。
// testimage/ はコミットのたびにフックで空になるので、お試しの Excel はここに置く。
import { copyFileSync, existsSync, mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';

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

// 図形入り（Excel で作ったときと同じ形の drawing XML を、ExcelJS で書いたファイルに差し込む）
const anchor = (c1, r1, c2, r2, id, body) =>
  `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
  `<xdr:to><xdr:col>${c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="図形 ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr>${body}</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
const geom = (prst, av = '') => `<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst>${av}</a:avLst></a:prstGeom>`;
const solid = (hex) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const text = (lines, algn = 'l', anchorV = 't', color) =>
  `<xdr:txBody><a:bodyPr wrap="square" anchor="${anchorV}"/><a:lstStyle/>` +
  lines.map((t) => `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="ja-JP" sz="1100">${color ? solid(color) : ''}</a:rPr><a:t>${t}</a:t></a:r></a:p>`).join('') +
  `</xdr:txBody>`;
const themeStyle =
  '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>' +
  '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>';
const SHAPES = [
  anchor(1, 8, 3, 12, 2, `<xdr:spPr>${geom('rect')}${solid('FFFF00')}<a:ln>${solid('FF0000')}</a:ln></xdr:spPr>${text(['四角（黄・赤枠）'], 'l', 't', '000000')}`),
  anchor(4, 8, 6, 12, 3, `<xdr:spPr>${geom('roundRect')}</xdr:spPr>${themeStyle}${text(['角丸（テーマの色）'], 'ctr', 'ctr')}`),
  anchor(1, 15, 3, 19, 4, `<xdr:spPr>${geom('wedgeRectCallout', '<a:gd name="adj1" fmla="val -40000"/><a:gd name="adj2" fmla="val 80000"/>')}${solid('FFFFFF')}<a:ln>${solid('000000')}</a:ln></xdr:spPr>${text(['吹き出し', '2行目'], 'l', 't', '000000')}`),
  anchor(5, 15, 7, 19, 5, `<xdr:spPr>${geom('wedgeRoundRectCallout', '<a:gd name="adj1" fmla="val -80000"/><a:gd name="adj2" fmla="val 10000"/><a:gd name="adj3" fmla="val 16667"/>')}${solid('CCE5FF')}<a:ln><a:noFill/></a:ln></xdr:spPr>${text(['角丸の吹き出し（枠なし）'], 'ctr', 'ctr', '1A5FB4')}`),
  // 扱えない図形（楕円）は画面に出さず、保存で残す
  anchor(8, 8, 10, 12, 6, `<xdr:spPr>${geom('ellipse')}${solid('99CC99')}</xdr:spPr>${text(['楕円（画面に出ない）'], 'ctr', 'ctr', '000000')}`),
];

async function shapes(path) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.getCell('A1').value = '図形のお試し';
  ws.getCell('A2').value = '保存すると図形が残るか、Excel で開いて確かめる（楕円は画面に出ないが残る）';
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  zip.file(
    'xl/drawings/drawing1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${SHAPES.join('')}</xdr:wsDr>`,
  );
  const ct = await zip.file('[Content_Types].xml').async('string');
  zip.file('[Content_Types].xml', ct.replace('</Types>', '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'));
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>',
  );
  let sheet = await zip.file('xl/worksheets/sheet1.xml').async('string');
  if (!sheet.includes('xmlns:r=')) sheet = sheet.replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
  zip.file('xl/worksheets/sheet1.xml', sheet.replace('</worksheet>', '<drawing r:id="rIdDr1"/></worksheet>'));
  writeFileSync(path, await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

// 既にある .xlsx は、試した結果を消さないよう上書きしない（作り直すときは消してから実行）
for (const [name, make] of [
  ['売上_お試し.xlsx', sales],
  ['白紙_お試し.xlsx', blank],
  ['図形_お試し.xlsx', shapes],
]) {
  const p = join(dir, name);
  if (!existsSync(p)) await make(p);
}
console.log(`${dir}/ を用意しました`);
