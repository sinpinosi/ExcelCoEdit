import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { findIssues } from '../../src/core/readonlyParts';
import { applyStruct } from '../../src/core/structure';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const CT = (k: string) => `application/vnd.openxmlformats-officedocument.${k}+xml`;
const rels = (items: string) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
const CHART = (pivot = false) =>
  `${HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">${pivot ? '<c:pivotSource><c:name>[a.xlsx]表!ピボット</c:name></c:pivotSource>' : ''}<c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>'表'!$A$1:$A$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
const DRAWING =
  `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
  `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="グラフ 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`;

/**
 * 表・グラフ1（グラフシート）・後ろ・最後 の並びのブック。
 * 名前：後ろ・最後のシートの印刷範囲と見出し行、グラフシートに付いた名前、activeTab="2" firstSheet="1"
 */
async function source(opts: { pivot?: boolean; missing?: boolean } = {}): Promise<Uint8Array> {
  const b = new ExcelJS.Workbook();
  for (const [n, v] of [['表', 1], ['後ろ', 2], ['最後', 3]] as const) b.addWorksheet(n).getCell('A1').value = v;
  const zip = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  let wbRels = (await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).replace('</Relationships>', `<Relationship Id="rId77" Type="${R}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`);
  zip.file('xl/_rels/workbook.xml.rels', wbRels);
  if (!opts.missing) {
    zip.file('xl/chartsheets/sheet1.xml', `${HEAD}<chartsheet xmlns="${MAIN}" xmlns:r="${R}"><sheetPr/><sheetViews><sheetView zoomToFit="1" workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`);
    zip.file('xl/chartsheets/_rels/sheet1.xml.rels', rels(`<Relationship Id="rId1" Type="${R}/drawing" Target="../drawings/drawing9.xml"/>`));
    zip.file('xl/drawings/drawing9.xml', DRAWING);
    zip.file('xl/drawings/_rels/drawing9.xml.rels', rels(`<Relationship Id="rId1" Type="${R}/chart" Target="../charts/chart9.xml"/>`));
    zip.file('xl/charts/chart9.xml', CHART(opts.pivot));
  }
  let ct = await zip.file('[Content_Types].xml')!.async('string');
  ct = ct.replace(
    '</Types>',
    `<Override PartName="/xl/chartsheets/sheet1.xml" ContentType="${CT('spreadsheetml.chartsheet')}"/><Override PartName="/xl/drawings/drawing9.xml" ContentType="${CT('drawing')}"/><Override PartName="/xl/charts/chart9.xml" ContentType="${CT('drawingml.chart')}"/></Types>`,
  );
  zip.file('[Content_Types].xml', ct);
  let wb = await zip.file('xl/workbook.xml')!.async('string');
  wb = wb
    .replace(/(<sheet [^>]*name="表"[^>]*\/>)/, '$1<sheet name="グラフ1" sheetId="9" r:id="rId77"/>')
    .replace(/<bookViews>[\s\S]*?<\/bookViews>/, '')
    .replace('<sheets>', '<bookViews><workbookView activeTab="2" firstSheet="1"/></bookViews><sheets>')
    .replace(
      /<definedNames\s*\/>|(?=<calcPr)/,
      '<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="2">後ろ!$1:$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="3">最後!$A$1:$B$2</definedName><definedName name="グラフ名" localSheetId="1">表!$A$1</definedName></definedNames>',
    );
  zip.file('xl/workbook.xml', wb);
  return zip.generateAsync({ type: 'uint8array' });
}

async function workbookOf(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const wb = await zip.file('xl/workbook.xml')!.async('string');
  const wbRels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
  return { zip, wb, wbRels, sheets: [...wb.matchAll(/<sheet\b[^>]*\sname="([^"]*)"/g)].map((m) => m[1]) };
}

describe('グラフシート', () => {
  it('読み取り専用にせず、ワークシートの名前（印刷範囲・見出し行）を正しいシートに読む', async () => {
    const loaded = await readXlsx('a.xlsx', await source());
    expect(loaded.readOnlyReasons).toEqual([]);
    expect(loaded.wb.sheets.map((s) => s.name)).toEqual(['表', '後ろ', '最後']);
    const ws = (n: string) => loaded.book.getWorksheet(n)!;
    expect(ws('後ろ').pageSetup.printTitlesRow).toBe('1:1');
    expect(ws('最後').pageSetup.printArea).toBe('A1:B2');
    expect(ws('表').pageSetup.printTitlesRow).toBeUndefined();
  });

  it('保存でグラフシートを元の位置に戻し、localSheetId・activeTab・firstSheet を元の並びにする', async () => {
    const loaded = await readXlsx('a.xlsx', await source());
    loaded.book.getWorksheet('表')!.getCell('B1').value = 5;
    const out = await writeXlsx(loaded);
    const { zip, wb, wbRels, sheets } = await workbookOf(out);
    expect(sheets).toEqual(['表', 'グラフ1', '後ろ', '最後']);
    const tag = /<sheet\b[^>]*name="グラフ1"[^>]*>/.exec(wb)![0];
    expect(tag).toContain('sheetId="9"');
    const rid = /r:id="([^"]*)"/.exec(tag)![1];
    const rel = new RegExp(`<Relationship Id="${rid}" Type="${R}/chartsheet" Target="([^"]*)"`).exec(wbRels);
    expect(rel).not.toBeNull();
    const csPath = `xl/${rel![1]}`;
    expect(await zip.file(csPath)?.async('string')).toContain('<drawing r:id="rId1"/>');
    // 子の部品（図形・グラフ）も付いてくる
    const csRels = await zip.file(csPath.replace(/([^/]+)$/, '_rels/$1.rels'))!.async('string');
    const drawingPath = `xl/drawings/${/Target="\.\.\/drawings\/([^"]+)"/.exec(csRels)![1]}`;
    expect(await zip.file(drawingPath)?.async('string')).toContain('グラフ 1');
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct).toContain(`PartName="/${csPath}" ContentType="${CT('spreadsheetml.chartsheet')}"`);
    // 名前
    expect(wb).toMatch(/<definedName name="_xlnm.Print_Titles" localSheetId="2">[^<]*後ろ[^<]*<\/definedName>/);
    expect(wb).toMatch(/<definedName name="_xlnm.Print_Area" localSheetId="3">[^<]*最後[^<]*\$A\$1:\$B\$2<\/definedName>/);
    expect(wb).toContain('<definedName name="グラフ名" localSheetId="1">表!$A$1</definedName>');
    expect(wb).toMatch(/<workbookView\b[^>]*activeTab="2"/);
    expect(wb).toMatch(/<workbookView\b[^>]*firstSheet="1"/);
    // もう一度読んでも同じ
    const again = await readXlsx('a.xlsx', out);
    expect(again.readOnlyReasons).toEqual([]);
    expect(again.wb.sheet('表')!.get(1, 2)?.v).toBe(5);
    expect(again.book.getWorksheet('最後')!.pageSetup.printArea).toBe('A1:B2');
    const twice = await workbookOf(await writeXlsx(again));
    expect(twice.sheets).toEqual(['表', 'グラフ1', '後ろ', '最後']);
    expect(Object.keys(twice.zip.files).filter((n) => /^xl\/chartsheets\/[^/]+\.xml$/.test(n))).toHaveLength(1);
  });

  it('activeTab がグラフシートを指していても保存で元に戻る', async () => {
    const zip = await JSZip.loadAsync(await source());
    zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml')!.async('string')).replace('activeTab="2"', 'activeTab="1"'));
    const loaded = await readXlsx('a.xlsx', await zip.generateAsync({ type: 'uint8array' }));
    const { wb } = await workbookOf(await writeXlsx(loaded));
    expect(wb).toMatch(/<workbookView\b[^>]*activeTab="1"/);
  });

  it('行の挿入で、グラフシートのグラフの参照もずれる', async () => {
    const loaded = await readXlsx('a.xlsx', await source());
    const out = await applyStruct(await writeXlsx(loaded), { sheet: '表', axis: 'row', at: 1, n: 2 });
    const chartOf = async (bytes: Uint8Array) => {
      const zip = await JSZip.loadAsync(bytes);
      const name = Object.keys(zip.files).find((n) => /^xl\/charts\/[^/]+\.xml$/.test(n))!;
      return zip.file(name)!.async('string');
    };
    expect(await chartOf(out)).toContain("<c:f>'表'!$A$3:$A$5</c:f>");
    const again = await writeXlsx(await readXlsx('a.xlsx', out));
    expect(await chartOf(again)).toContain("<c:f>'表'!$A$3:$A$5</c:f>");
    expect((await workbookOf(again)).sheets).toEqual(['表', 'グラフ1', '後ろ', '最後']);
  });

  it('部品が欠けたグラフシートは読み取り専用のまま', async () => {
    const loaded = await readXlsx('a.xlsx', await source({ missing: true }));
    expect(loaded.readOnlyReasons.join('\n')).toContain('グラフシート「グラフ1」');
  });

  it('子の部品（図形・グラフ）が欠けたグラフシートも読み取り専用にし、取り除く対象にする', async () => {
    for (const lost of ['xl/drawings/drawing9.xml', 'xl/charts/chart9.xml']) {
      const zip = await JSZip.loadAsync(await source());
      zip.remove(lost);
      const bytes = await zip.generateAsync({ type: 'uint8array' });
      const loaded = await readXlsx('a.xlsx', bytes);
      expect(loaded.readOnlyReasons.join('\n')).toContain('グラフシート');
      expect((await findIssues('a.xlsx', bytes)).map((i) => [i.kind, i.where])).toEqual([['chart', ['グラフシート「グラフ1」']]]);
    }
  });

  it('単引用符の localSheetId も詰めて読み、元の並びに戻す', async () => {
    const zip = await JSZip.loadAsync(await source());
    zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml')!.async('string')).replace(/localSheetId="(\d+)"/g, "localSheetId='$1'"));
    const loaded = await readXlsx('a.xlsx', await zip.generateAsync({ type: 'uint8array' }));
    expect(loaded.book.getWorksheet('最後')!.pageSetup.printArea).toBe('A1:B2');
    expect(loaded.book.getWorksheet('後ろ')!.pageSetup.printTitlesRow).toBe('1:1');
    const { wb } = await workbookOf(await writeXlsx(loaded));
    expect(wb).toMatch(/<definedName name="_xlnm.Print_Area" localSheetId="3">/);
    expect(wb).toContain('<definedName name="グラフ名" localSheetId=\'1\'>表!$A$1</definedName>');
  });

  it('ワークシートが無いブックや、ほかの種類のシートがあるブックは読み取り専用', async () => {
    // ワークシートをすべて外し、グラフシートだけにする
    const only = await JSZip.loadAsync(await source());
    only.file('xl/workbook.xml', (await only.file('xl/workbook.xml')!.async('string')).replace(/<sheet [^>]*name="(?:表|後ろ|最後)"[^>]*\/>/g, '').replace(/<definedNames>[\s\S]*<\/definedNames>/, ''));
    const a = await readXlsx('a.xlsx', await only.generateAsync({ type: 'uint8array' }));
    expect(a.readOnlyReasons.join('\n')).toContain('グラフシートだけのブック');
    // ダイアログシート（ExcelJS は読まない）
    const dlg = await JSZip.loadAsync(await source());
    dlg.file('xl/_rels/workbook.xml.rels', (await dlg.file('xl/_rels/workbook.xml.rels')!.async('string')).replace('</Relationships>', `<Relationship Id="rId88" Type="${R}/dialogsheet" Target="dialogsheets/sheet1.xml"/></Relationships>`));
    dlg.file('xl/dialogsheets/sheet1.xml', `${HEAD}<dialogsheet xmlns="${MAIN}"/>`);
    dlg.file('xl/workbook.xml', (await dlg.file('xl/workbook.xml')!.async('string')).replace('</sheets>', '<sheet name="ダイアログ" sheetId="10" r:id="rId88"/></sheets>'));
    const b = await readXlsx('a.xlsx', await dlg.generateAsync({ type: 'uint8array' }));
    expect(b.readOnlyReasons.join('\n')).toContain('「ダイアログ」');
  });

  it('取り除く対象はピボットグラフのグラフシートだけ', async () => {
    expect(await findIssues('a.xlsx', await source())).toEqual([]);
    const pivot = await findIssues('a.xlsx', await source({ pivot: true }));
    expect(pivot.map((i) => [i.kind, i.where])).toEqual([['chart', ['グラフシート「グラフ1」']]]);
  });
});
