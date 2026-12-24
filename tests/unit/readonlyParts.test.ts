import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { canRemoveAll, findIssues, issueText, removedName, removeIssues } from '../../src/core/readonlyParts';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const relsDoc = (items: string) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;

/** zip の部品を書き換える小道具 */
class Pkg {
  constructor(public zip: JSZip) {}
  static async book(build: (b: ExcelJS.Workbook) => void) {
    const b = new ExcelJS.Workbook();
    build(b);
    return new Pkg(await JSZip.loadAsync(await b.xlsx.writeBuffer()));
  }
  async text(p: string) {
    return (await this.zip.file(p)?.async('string')) ?? '';
  }
  async edit(p: string, f: (s: string) => string) {
    this.zip.file(p, f(await this.text(p)));
  }
  /** 部品を置き、owner の rels から指し、Override を足す */
  async add(owner: string, id: string, type: string, target: string, path: string, xml: string | Uint8Array, ct?: string) {
    const i = owner.lastIndexOf('/');
    const relsPath = owner === '' ? '_rels/.rels' : `${owner.slice(0, i)}/_rels/${owner.slice(i + 1)}.rels`;
    const old = await this.text(relsPath);
    const tag = `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
    this.zip.file(relsPath, old ? old.replace('</Relationships>', `${tag}</Relationships>`) : relsDoc(tag));
    this.zip.file(path, xml);
    if (ct) await this.edit('[Content_Types].xml', (s) => s.replace('</Types>', `<Override PartName="/${path}" ContentType="${ct}"/></Types>`));
  }
  async bytes() {
    return new Uint8Array(await this.zip.generateAsync({ type: 'uint8array' }));
  }
}

/** 書き戻せないピボット（どのシートからも指されていないピボットテーブルの部品）を置く */
const brokenPivot = (p: Pkg) => {
  p.zip.file('xl/pivotTables/pivotTable9.xml', `${HEAD}<pivotTableDefinition xmlns="${MAIN}" name="迷子" cacheId="9"/>`);
};

const anchor = (body: string) =>
  `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${body}<xdr:clientData/></xdr:twoCellAnchor>`;
const chartFrame = (name: string, rid: string) =>
  anchor(
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>`,
  );
const plainShape = anchor(
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="3" name="四角形 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>`,
);
const drawingXml = (anchors: string) => `${HEAD}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${R}">${anchors}</xdr:wsDr>`;
const CHART_XML = `${HEAD}<c:chartSpace xmlns:c="${C}"><c:chart/></c:chartSpace>`;
const CT = (k: string) => `application/vnd.openxmlformats-officedocument.${k}+xml`;

async function withChart(): Promise<Uint8Array> {
  const p = await Pkg.book((b) => {
    const ws = b.addWorksheet('売上');
    ws.getCell('A1').value = 10;
    b.addWorksheet('メモ').getCell('A1').value = 'x';
  });
  await p.add('xl/worksheets/sheet1.xml', 'rId50', 'drawing', '../drawings/drawing9.xml', 'xl/drawings/drawing9.xml', drawingXml(chartFrame('グラフ 1', 'rId1') + plainShape), CT('drawing'));
  await p.add('xl/drawings/drawing9.xml', 'rId1', 'chart', '../charts/chart1.xml', 'xl/charts/chart1.xml', CHART_XML, CT('drawingml.chart'));
  await p.edit('xl/worksheets/sheet1.xml', (s) => s.replace('</worksheet>', '<drawing r:id="rId50"/></worksheet>'));
  return await p.bytes();
}

/** 名前の付いたグラフを drawing から rels でたどり、グラフの部品の場所・中身・Content_Types を返す */
async function chartOf(bytes: Uint8Array, name: string) {
  const zip = await JSZip.loadAsync(bytes);
  for (const dp of Object.keys(zip.files).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n))) {
    const dr = await zip.file(dp)!.async('string');
    const frame = dr.split('<xdr:graphicFrame').find((s) => s.includes(`name="${name}"`));
    if (!frame) continue;
    const rid = /<c:chart [^>]*r:id="([^"]+)"/.exec(frame)![1];
    const rels = await zip.file(dp.replace('drawings/', 'drawings/_rels/') + '.rels')!.async('string');
    const target = new RegExp(`Id="${rid}"[^>]*Target="\\.\\./charts/([^"]+)"`).exec(rels)?.[1];
    expect(target, rels).toBeTruthy();
    const path = `xl/charts/${target}`;
    const ct = (await zip.file('[Content_Types].xml')!.async('string')).match(new RegExp(`<Override PartName="/${path}" ContentType="([^"]+)"`))?.[1] ?? '';
    return { path, xml: await zip.file(path)!.async('string'), ct };
  }
  throw new Error(`グラフ「${name}」が無い`);
}

describe('findIssues / removeIssues', () => {
  it('シートの上のグラフは読み取り専用にせず、保存してもグラフとその部品が残る', async () => {
    const p = new Pkg(await JSZip.loadAsync(await withChart()));
    // グラフ自身の rels が指す部品（色の設定）も一緒に残る
    await p.add('xl/charts/chart1.xml', 'rId1', 'chartColorStyle', 'colors1.xml', 'xl/charts/colors1.xml', `${HEAD}<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"/>`, 'application/vnd.ms-office.chartcolorstyle+xml');
    const src = await p.bytes();
    expect(await findIssues('a.xlsx', src)).toEqual([]);
    const loaded = await readXlsx('a.xlsx', src);
    expect(loaded.readOnlyReasons).toEqual([]);
    expect(loaded.wb.sheets[0].shapes.length).toBe(1);
    // 編集できる図形を変えても、グラフは元の重なり順のまま残る
    loaded.wb.sheets[0].shapes[0].text = '変更';
    const out = await writeXlsx(loaded);
    const chart = await chartOf(out, 'グラフ 1');
    expect(chart.xml).toBe(CHART_XML);
    expect(chart.ct).toContain('drawingml.chart+xml');
    const zip = await JSZip.loadAsync(out);
    const colors = (await zip.file(chart.path.replace('charts/', 'charts/_rels/') + '.rels')!.async('string')).match(/Target="([^"]+)"/)![1];
    expect(zip.file(`xl/charts/${colors}`)).not.toBeNull();
    const again = await readXlsx('a.xlsx', out);
    expect(again.readOnlyReasons).toEqual([]);
    expect(again.wb.sheets[0].shapes[0].text).toBe('変更');
    // 2回目の保存でも同じように残る
    expect((await chartOf(await writeXlsx(again), 'グラフ 1')).xml).toBe(CHART_XML);
    await new ExcelJS.Workbook().xlsx.load(out.slice().buffer as ArrayBuffer);
  });

  it('ExcelJS が書いた画像と同じ drawing にあるグラフは、重ならない rId に付け替える', async () => {
    const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));
    const p = await Pkg.book((b) => {
      const img = b.addImage({ buffer: PNG.buffer as ArrayBuffer, extension: 'png' });
      b.addWorksheet('S').addImage(img, 'F2:G4');
    });
    // 元のファイルでは画像を rId8・グラフを rId1 にする。保存で ExcelJS は画像を rId1 で書くので、グラフの rId1 は付け替えが要る
    await p.edit('xl/drawings/_rels/drawing1.xml.rels', (s) => s.replace('Id="rId1"', 'Id="rId8"'));
    await p.edit('xl/drawings/drawing1.xml', (s) => s.replace('r:embed="rId1"', 'r:embed="rId8"'));
    await p.add('xl/drawings/drawing1.xml', 'rId1', 'chart', '../charts/chart1.xml', 'xl/charts/chart1.xml', CHART_XML, CT('drawingml.chart'));
    await p.edit('xl/drawings/drawing1.xml', (s) => s.replace('</xdr:wsDr>', chartFrame('グラフ 1', 'rId1').replace('id="2"', 'id="9"') + '</xdr:wsDr>').replace(/<xdr:wsDr (?![^>]*xmlns:r=)/, `<xdr:wsDr xmlns:r="${R}" `));
    expect(await p.text('xl/drawings/drawing1.xml')).toContain('r:embed="rId8"');
    const loaded = await readXlsx('a.xlsx', await p.bytes());
    expect(loaded.readOnlyReasons).toEqual([]);
    const out = await writeXlsx(loaded);
    expect((await chartOf(out, 'グラフ 1')).xml).toBe(CHART_XML);
    const zip = await JSZip.loadAsync(out);
    const rels = await zip.file('xl/drawings/_rels/drawing1.xml.rels')!.async('string');
    const ids = [...rels.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    const dr = await zip.file('xl/drawings/drawing1.xml')!.async('string');
    const embed = /r:embed="([^"]+)"/.exec(dr)![1];
    expect(rels).toMatch(new RegExp(`Id="${embed}"[^>]*Target="../media/`));
    expect((await readXlsx('a.xlsx', out)).book.getWorksheet('S')!.getImages()).toHaveLength(1);
  });

  it('位置を固定した画像（absoluteAnchor）は、画像の部品ごと残す', async () => {
    const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));
    const p = await Pkg.book((b) => {
      b.addWorksheet('S').getCell('A1').value = 1;
    });
    const pic = `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9525" cy="9525"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="固定の画像"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:absoluteAnchor>`;
    await p.add('xl/worksheets/sheet1.xml', 'rId50', 'drawing', '../drawings/drawing1.xml', 'xl/drawings/drawing1.xml', drawingXml(pic), CT('drawing'));
    await p.add('xl/drawings/drawing1.xml', 'rId3', 'image', '../media/fixed.png', 'xl/media/fixed.png', PNG);
    await p.edit('[Content_Types].xml', (s) => (s.includes('Extension="png"') ? s : s.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>')));
    await p.edit('xl/worksheets/sheet1.xml', (s) => s.replace('</worksheet>', '<drawing r:id="rId50"/></worksheet>'));
    const src = await p.bytes();
    expect(await findIssues('a.xlsx', src)).toEqual([]);
    const loaded = await readXlsx('a.xlsx', src);
    expect(loaded.readOnlyReasons).toEqual([]);
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    const drPath = Object.keys(zip.files).find((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n))!;
    const dr = await zip.file(drPath)!.async('string');
    expect(dr).toContain('固定の画像');
    const rid = /r:embed="([^"]+)"/.exec(dr)![1];
    const rels = await zip.file(drPath.replace('drawings/', 'drawings/_rels/') + '.rels')!.async('string');
    const target = new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)![1];
    expect(await zip.file(`xl/drawings/${target}`.replace('drawings/../', ''))!.async('uint8array')).toEqual(PNG);
  });

  it('部品ごと残せない図形（SmartArt・解けない rId）は linkedShape、ピボットを書き戻せないときのピボットグラフは chart として挙げる', async () => {
    const kinds = async (anchors: string, extra?: (p: Pkg) => Promise<void>) => {
      const p = await Pkg.book((b) => {
        b.addWorksheet('S').getCell('A1').value = 1;
      });
      await p.add('xl/worksheets/sheet1.xml', 'rId50', 'drawing', '../drawings/drawing1.xml', 'xl/drawings/drawing1.xml', drawingXml(anchors), CT('drawing'));
      await p.edit('xl/worksheets/sheet1.xml', (s) => s.replace('</worksheet>', '<drawing r:id="rId50"/></worksheet>'));
      await extra?.(p);
      return (await findIssues('a.xlsx', await p.bytes())).map((i) => [i.kind, i.where]);
    };
    const smartArt = chartFrame('図表 1', 'rId1').replace(`uri="${C}"`, 'uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"');
    expect(await kinds(smartArt)).toEqual([['linkedShape', ['シート「S」の図形「図表 1」']]]);
    // rels に無い rId
    expect(await kinds(chartFrame('グラフ 1', 'rId7'))).toEqual([['linkedShape', ['シート「S」の図形「グラフ 1」']]]);
    // ピボットグラフ
    const pivotChart = `${HEAD}<c:chartSpace xmlns:c="${C}"><c:pivotSource><c:name>[a.xlsx]S!P</c:name></c:pivotSource><c:chart/></c:chartSpace>`;
    const addPivotChart = (p: Pkg) => p.add('xl/drawings/drawing1.xml', 'rId1', 'chart', '../charts/chart1.xml', 'xl/charts/chart1.xml', pivotChart, CT('drawingml.chart'));
    // ピボットを書き戻せるなら、ピボットグラフも部品ごと残すので対象にしない
    expect(await kinds(chartFrame('グラフ 2', 'rId1'), addPivotChart)).toEqual([]);
    const r = await kinds(chartFrame('グラフ 2', 'rId1'), async (p) => {
      await addPivotChart(p);
      brokenPivot(p);
    });
    expect(r).toEqual([
      ['chart', ['シート「S」のグラフ「グラフ 2」']],
      ['pivot', ['ブック全体（どのシートにも無いピボットテーブル）']],
    ]);
  });

  it('グラフシート（ピボットグラフ）：シートを外し、名前の localSheetId と activeTab を詰める', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('表').getCell('A1').value = 1;
      b.addWorksheet('後ろ').getCell('A1').value = 2;
    });
    await p.add('xl/workbook.xml', 'rId77', 'chartsheet', 'chartsheets/sheet1.xml', 'xl/chartsheets/sheet1.xml', `${HEAD}<chartsheet xmlns="${MAIN}" xmlns:r="${R}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`, CT('spreadsheetml.chartsheet'));
    await p.add('xl/chartsheets/sheet1.xml', 'rId1', 'drawing', '../drawings/drawing5.xml', 'xl/drawings/drawing5.xml', drawingXml(chartFrame('グラフ 2', 'rId1').replace('twoCellAnchor', 'absoluteAnchor')), CT('drawing'));
    await p.add('xl/drawings/drawing5.xml', 'rId1', 'chart', '../charts/chart5.xml', 'xl/charts/chart5.xml', `${HEAD}<c:chartSpace xmlns:c="${C}"><c:pivotSource><c:name>[a.xlsx]表!P</c:name></c:pivotSource><c:chart/></c:chartSpace>`, CT('drawingml.chart'));
    await p.edit('xl/workbook.xml', (s) =>
      s
        .replace(/(<sheet [^>]*name="表"[^>]*\/>)/, '$1<sheet name="グラフ1" sheetId="9" r:id="rId77"/>')
        .replace(/<bookViews>[\s\S]*?<\/bookViews>/, '')
        .replace('<sheets>', '<bookViews><workbookView activeTab="2"/></bookViews><sheets>')
        .replace(/<definedNames\s*\/>|(?=<calcPr)/, '<definedNames><definedName name="x" localSheetId="2">後ろ!$A$1</definedName><definedName name="y" localSheetId="1">\'グラフ1\'!$A$1</definedName></definedNames>'),
    );
    expect(await findIssues('a.xlsx', await p.bytes())).toEqual([]);
    brokenPivot(p);
    const src = await p.bytes();
    const issues = await findIssues('a.xlsx', src);
    expect(issues.map((i) => [i.kind, i.where])).toEqual([
      ['chart', ['グラフシート「グラフ1」']],
      ['pivot', ['ブック全体（どのシートにも無いピボットテーブル）']],
    ]);

    const out = await removeIssues('a.xlsx', src);
    expect(await findIssues('a.xlsx', out)).toEqual([]);
    const zip = await JSZip.loadAsync(out);
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    expect(wb).not.toContain('グラフ1');
    expect(wb).toContain('<definedName name="x" localSheetId="1">');
    expect(wb).toMatch(/activeTab="1"/);
    expect(zip.file('xl/chartsheets/sheet1.xml')).toBeNull();
    expect(zip.file('xl/drawings/drawing5.xml')).toBeNull();
    const loaded = await readXlsx('a.xlsx', out);
    expect(loaded.wb.sheets.map((s) => s.name)).toEqual(['表', '後ろ']);
    expect(loaded.readOnlyReasons).toEqual([]);
  });

  it('書き戻せないピボットテーブル：シートとブックの両方から外す', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('元').getCell('A1').value = 'a';
      b.addWorksheet('集計').getCell('A3').value = '合計';
    });
    await p.add('xl/workbook.xml', 'rId60', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml', 'xl/pivotCache/pivotCacheDefinition1.xml', `${HEAD}<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${R}" r:id="rId1"/>`, CT('spreadsheetml.pivotCacheDefinition'));
    await p.add('xl/pivotCache/pivotCacheDefinition1.xml', 'rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml', 'xl/pivotCache/pivotCacheRecords1.xml', `${HEAD}<pivotCacheRecords xmlns="${MAIN}"/>`, CT('spreadsheetml.pivotCacheRecords'));
    await p.add('xl/worksheets/sheet2.xml', 'rId9', 'pivotTable', '../pivotTables/pivotTable1.xml', 'xl/pivotTables/pivotTable1.xml', `${HEAD}<pivotTableDefinition xmlns="${MAIN}" name="ピボット1" cacheId="5"/>`, CT('spreadsheetml.pivotTable'));
    await p.add('xl/pivotTables/pivotTable1.xml', 'rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml', 'xl/pivotCache/pivotCacheDefinition1.xml', `${HEAD}<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${R}" r:id="rId1"/>`);
    await p.edit('xl/workbook.xml', (s) => s.replace('</sheets>', '</sheets><pivotCaches><pivotCache cacheId="5" r:id="rId60"/></pivotCaches>'));
    const src = await p.bytes();
    const issues = await findIssues('a.xlsx', src);
    expect(issues.map((i) => i.where)).toEqual([['シート「集計」のピボットテーブル「ピボット1」（部品が欠けている）']]);

    const out = await removeIssues('a.xlsx', src);
    expect(await findIssues('a.xlsx', out)).toEqual([]);
    const zip = await JSZip.loadAsync(out);
    expect(Object.keys(zip.files).filter((n) => /pivot/i.test(n))).toEqual([]);
    expect(await zip.file('xl/workbook.xml')!.async('string')).not.toContain('pivotCache');
    const loaded = await readXlsx('a.xlsx', out);
    expect(loaded.readOnlyReasons).toEqual([]);
    expect(loaded.wb.sheets[1].get(3, 1)?.v).toBe('合計');
  });

  /** マクロ付き（VBA は中身の無い部品）の .xlsm */
  const macroBook = async (missing = false) => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('S').getCell('A1').value = 1;
    });
    await p.add('xl/workbook.xml', 'rId70', 'vbaProject', 'vbaProject.bin', 'xl/vbaProject.bin', new Uint8Array([1, 2, 3]));
    await p.edit('xl/_rels/workbook.xml.rels', (s) => s.replace(`${R}/vbaProject`, 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'));
    await p.edit('[Content_Types].xml', (s) => s.replace(CT('spreadsheetml.sheet.main'), 'application/vnd.ms-excel.sheet.macroEnabled.main+xml').replace('</Types>', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'));
    if (missing) p.zip.remove('xl/vbaProject.bin');
    return p;
  };

  it('マクロの部品が欠けている：VBA の参照を外し、.xlsx の種類にする', async () => {
    const src = await (await macroBook(true)).bytes();
    const issues = await findIssues('a.xlsm', src);
    expect(issues.map((i) => i.kind)).toEqual(['macro']);
    expect(issues[0].where).toEqual(['ブック全体（マクロの部品が欠けている）']);
    expect((await readXlsx('a.xlsm', src)).readOnlyReasons).toEqual(issues.map(issueText));

    const out = await removeIssues('a.xlsm', src);
    const name = removedName('a.xlsm', issues, () => false);
    expect(name).toBe('a（除去版）.xlsx');
    expect(await findIssues(name, out)).toEqual([]);
    const zip = await JSZip.loadAsync(out);
    expect(await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).not.toContain('vbaProject');
    expect(await zip.file('[Content_Types].xml')!.async('string')).not.toContain('macroEnabled');
    expect((await readXlsx(name, out)).readOnlyReasons).toEqual([]);
  });

  it('書き戻せるマクロは理由にせず、ほかの部品を除くときも残して .xlsm のままにする', async () => {
    const p = await macroBook();
    expect(await findIssues('a.xlsm', await p.bytes())).toEqual([]);
    brokenPivot(p);
    const src = await p.bytes();
    const issues = await findIssues('a.xlsm', src);
    expect(issues.map((i) => i.kind)).toEqual(['pivot']);
    expect(removedName('a.xlsm', issues, () => false)).toBe('a（除去版）.xlsm');
    const zip = await JSZip.loadAsync(await removeIssues('a.xlsm', src));
    expect(zip.file('xl/vbaProject.bin')).not.toBeNull();
    expect(await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).toContain('vbaProject');
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('macroEnabled');
  });

  it('他のブックへのリンクの部品が欠けている：リンクを外し、リンクを使う式は値にする', async () => {
    const p = await Pkg.book((b) => {
      const ws = b.addWorksheet('D');
      ws.getCell('A1').value = { formula: '[1]Price!$A$1', result: 100 } as ExcelJS.CellFormulaValue;
      ws.getCell('A2').value = { formula: '[1]Price!B2&"[2]"', result: 'りんご' } as ExcelJS.CellFormulaValue;
      ws.getCell('A3').value = { formula: 'A1*2', result: 200 } as ExcelJS.CellFormulaValue;
    });
    await p.edit('xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId90" Type="${R}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`));
    await p.edit('xl/workbook.xml', (s) => s.replace('</sheets>', '</sheets><externalReferences><externalReference r:id="rId90"/></externalReferences>'));
    const src = await p.bytes();
    const issues = await findIssues('a.xlsx', src);
    expect(issues.map((i) => i.kind)).toEqual(['externalLink']);

    const out = await removeIssues('a.xlsx', src);
    expect(await findIssues('a.xlsx', out)).toEqual([]);
    const zip = await JSZip.loadAsync(out);
    expect(await zip.file('xl/workbook.xml')!.async('string')).not.toContain('externalReferences');
    const loaded = await readXlsx('a.xlsx', out);
    expect(loaded.readOnlyReasons).toEqual([]);
    const sh = loaded.wb.sheets[0];
    expect(sh.get(1, 1)?.f).toBeUndefined();
    expect(sh.get(1, 1)?.v).toBe(100);
    expect(sh.get(2, 1)?.f).toBeUndefined();
    expect(sh.get(2, 1)?.v).toBe('りんご');
    expect(sh.get(3, 1)?.f).toBe('A1*2');
  });

  it('データモデルがあると除けない', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('S');
    });
    await p.add('xl/workbook.xml', 'rId80', 'connections', 'connections.xml', 'xl/connections.xml', `${HEAD}<connections xmlns="${MAIN}"><connection id="1" name="ThisWorkbookDataModel"/></connections>`, CT('spreadsheetml.connections'));
    p.zip.file('xl/model/item.data', new Uint8Array([0]));
    const issues = await findIssues('a.xlsx', await p.bytes());
    expect(issues[0].kind).toBe('query');
    expect(issues[0].where).toContain('接続「ThisWorkbookDataModel」');
    expect(issues[0].removable).toBe(false);
    expect(canRemoveAll(issues)).toBe(false);
    await expect(removeIssues('a.xlsx', await p.bytes())).rejects.toThrow();
  });

  it('グラフシート：activeTab と firstSheet が両方あれば、それぞれ詰める', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('表').getCell('A1').value = 1;
      b.addWorksheet('後ろ').getCell('A1').value = 2;
    });
    // 部品が欠けたグラフシート（書き戻せないので除く対象）
    await p.edit('xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId77" Type="${R}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`));
    await p.edit('xl/workbook.xml', (s) =>
      s
        .replace(/(<sheet [^>]*name="表"[^>]*\/>)/, '$1<sheet name="グラフ1" sheetId="9" r:id="rId77"/>')
        .replace(/<bookViews>[\s\S]*?<\/bookViews>/, '')
        .replace('<sheets>', '<bookViews><workbookView firstSheet="1" activeTab="2"/></bookViews><sheets>'),
    );
    const out = await removeIssues('a.xlsx', await p.bytes());
    const wb = await (await JSZip.loadAsync(out)).file('xl/workbook.xml')!.async('string');
    expect(wb).toContain('firstSheet="0"');
    expect(wb).toContain('activeTab="1"');
  });

  it('他のブックへのリンク：自己終了の共有の式・数字の列名・条件付き書式・入力規則', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('D').getCell('A1').value = 1;
    });
    const X = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    await p.edit('xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId90" Type="${X}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`));
    await p.edit('xl/workbook.xml', (s) => s.replace('</sheets>', '</sheets><externalReferences><externalReference r:id="rId90"/></externalReferences>'));
    await p.edit('xl/worksheets/sheet1.xml', (s) =>
      s
        .replace(
          /<sheetData>[\s\S]*?<\/sheetData>|<sheetData\/>/,
          '<sheetData>' +
            '<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">[1]Price!B1</f><v>1</v></c><c r="B1"/><c r="C1"><f>SUM(表1[2024])</f><v>5</v></c></row>' +
            '<row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c><c r="B2"><f>B1+1</f><v>3</v></c><c r="C2"><f>表1[[#This Row],[2024]]</f><v>6</v></c></row>' +
            '</sheetData>',
        )
        .replace(
          '<pageMargins',
          '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>[1]Price!$A$1&gt;0</formula></cfRule></conditionalFormatting>' +
            '<conditionalFormatting sqref="B1"><cfRule type="expression" priority="2"><formula>B1&gt;0</formula></cfRule></conditionalFormatting>' +
            '<dataValidations count="2"><dataValidation type="list" sqref="D1"><formula1>[1]Price!$A$1:$A$3</formula1></dataValidation><dataValidation type="whole" sqref="D2"><formula1>1</formula1></dataValidation></dataValidations>' +
            '<pageMargins',
        ),
    );
    const out = await removeIssues('a.xlsx', await p.bytes());
    const xml = await (await JSZip.loadAsync(out)).file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).not.toContain('[1]');
    expect(xml).toContain('sqref="B1"');
    expect(xml).toContain('<dataValidations count="1">');
    expect(xml).toContain('sqref="D2"');
    const sh = (await readXlsx('a.xlsx', out)).wb.sheets[0];
    expect(sh.get(1, 1)?.f).toBeUndefined();
    expect(sh.get(1, 1)?.v).toBe(1);
    expect(sh.get(2, 1)?.f).toBeUndefined();
    expect(sh.get(2, 1)?.v).toBe(2);
    expect(sh.get(2, 2)?.f).toBe('B1+1');
    expect(sh.get(1, 3)?.f).toBe('SUM(表1[2024])');
    expect(sh.get(2, 3)?.f).toBe('表1[[#This Row],[2024]]');
  });

  it('他のブックへのリンク：3D 参照・外部を指す名前を使う式・x14 の入力規則・接頭辞付きのシート', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('D').getCell('A1').value = 1;
      b.addWorksheet('X').getCell('A1').value = 1;
    });
    await p.edit('xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId90" Type="${R}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`));
    await p.edit('xl/workbook.xml', (s) =>
      s
        .replace('</sheets>', '</sheets><externalReferences><externalReference r:id="rId90"/></externalReferences>')
        .replace(/<definedNames\s*\/>|(?=<calcPr)/, '<definedNames><definedName name="Rate">[1]Sheet1!$A$1</definedName><definedName name="Rate2">Rate*2</definedName><definedName name="残す">D!$A$1</definedName></definedNames>'),
    );
    await p.edit('xl/worksheets/sheet1.xml', (s) =>
      s
        .replace(
          /<sheetData>[\s\S]*?<\/sheetData>|<sheetData\/>/,
          '<sheetData><row r="1"><c r="A1"><f>A2*rate</f><v>10</v></c><c r="B1"><f>SUM([1]Sheet1:Sheet3!A1)</f><v>20</v></c><c r="C1"><f>Rate2+1</f><v>30</v></c><c r="D1"><f>"Rate"&amp;残す</f><v>0</v></c></row></sheetData>',
        )
        .replace(
          '</worksheet>',
          `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list"><x14:formula1><xm:f>'[1]マスタ'!$A$1:$A$9</xm:f></x14:formula1><xm:sqref>E1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>`,
        ),
    );
    p.zip.file(
      'xl/worksheets/sheet2.xml',
      `${HEAD}<x:worksheet xmlns:x="${MAIN}"><x:sheetData><x:row r="1"><x:c r="A1" t="str"><x:f>[1]P!A1</x:f><x:v>あ</x:v></x:c><x:c r="B1"><x:f>1+1</x:f><x:v>2</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
    );
    const out = await removeIssues('a.xlsx', await p.bytes());
    const zip = await JSZip.loadAsync(out);
    const s1 = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(s1).not.toContain('[1]');
    expect(s1).not.toContain('extLst');
    expect(s1).not.toMatch(/<f>(?:A2\*rate|Rate2\+1)/);
    expect(s1).toContain('<f>"Rate"&amp;残す</f>');
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    expect(wb).not.toContain('name="Rate"');
    expect(wb).not.toContain('name="Rate2"');
    expect(wb).toContain('name="残す"');
    const s2 = await zip.file('xl/worksheets/sheet2.xml')!.async('string');
    expect(s2).not.toContain('[1]');
    expect(s2).toContain('<x:c r="A1" t="inlineStr"><x:is><x:t xml:space="preserve">あ</x:t></x:is></x:c>');
    expect(s2).toContain('<x:f>1+1</x:f>');
  });

  it('どこからも指されていない vbaProject.bin も消す', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('S').getCell('A1').value = 1;
    });
    p.zip.file('xl/vbaProject.bin', new Uint8Array([1]));
    const src = await p.bytes();
    expect((await findIssues('a.xlsx', src)).map((i) => i.kind)).toEqual(['macro']);
    const out = await removeIssues('a.xlsx', src);
    expect(await findIssues('a.xlsx', out)).toEqual([]);
  });

  it('ピボットを除くと pivotSelection と条件付き書式の pivot 印も外す', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('集計').getCell('A3').value = '合計';
    });
    await p.add('xl/worksheets/sheet1.xml', 'rId9', 'pivotTable', '../pivotTables/pivotTable1.xml', 'xl/pivotTables/pivotTable1.xml', `${HEAD}<pivotTableDefinition xmlns="${MAIN}" name="P" cacheId="5"/>`, CT('spreadsheetml.pivotTable'));
    await p.edit('xl/worksheets/sheet1.xml', (s) =>
      s
        .replace('<sheetFormatPr', '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A3" sqref="A3"/><pivotSelection pane="topLeft" activeRow="2"><pivotArea dataOnly="0"/></pivotSelection></sheetView></sheetViews><sheetFormatPr')
        .replace('<pageMargins', '<conditionalFormatting sqref="A3" pivot="1"><cfRule type="expression" priority="1"><formula>A3&lt;&gt;""</formula></cfRule></conditionalFormatting><pageMargins'),
    );
    expect(await p.text('xl/worksheets/sheet1.xml')).toContain('<pivotSelection');
    const out = await removeIssues('a.xlsx', await p.bytes());
    const xml = await (await JSZip.loadAsync(out)).file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).not.toContain('pivotSelection');
    expect(xml).toContain('<conditionalFormatting sqref="A3">');
  });

  it('どこからも指されていないグラフの部品だけなら、読み取り専用にしない', async () => {
    const p = await Pkg.book((b) => {
      b.addWorksheet('S').getCell('A1').value = 1;
    });
    p.zip.file('xl/charts/chart3.xml', CHART_XML);
    await p.edit('[Content_Types].xml', (s) => s.replace('</Types>', `<Override PartName="/xl/charts/chart3.xml" ContentType="${CT('drawingml.chart')}"/></Types>`));
    const src = await p.bytes();
    expect(await findIssues('a.xlsx', src)).toEqual([]);
    expect((await readXlsx('a.xlsx', src)).readOnlyReasons).toEqual([]);
  });

  it('タイムライン：シートの extLst・ブックのキャッシュ・名前を外す', async () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
    const MSR = 'http://schemas.microsoft.com/office/2011/relationships';
    const p = await Pkg.book((b) => {
      b.addWorksheet('S').getCell('A1').value = 1;
    });
    p.zip.file('xl/timelines/timeline1.xml', `${HEAD}<timelines xmlns="${X14}"><timeline name="日付" cache="NativeTimeline_日付"/></timelines>`);
    p.zip.file('xl/timelineCaches/timelineCache1.xml', `${HEAD}<timelineCacheDefinition xmlns="${X14}" name="NativeTimeline_日付"/>`);
    p.zip.file('xl/worksheets/_rels/sheet1.xml.rels', relsDoc(`<Relationship Id="rIdT" Type="${MSR}/timeline" Target="../timelines/timeline1.xml"/>`));
    await p.edit('xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rIdTC" Type="${MSR}/timelineCache" Target="timelineCaches/timelineCache1.xml"/></Relationships>`));
    await p.edit('xl/worksheets/sheet1.xml', (s) =>
      s.replace('</worksheet>', `<extLst><ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:timelineRefs><x15:timelineRef r:id="rIdT"/></x15:timelineRefs></ext></extLst></worksheet>`),
    );
    await p.edit('xl/workbook.xml', (s) =>
      s
        .replace(/<definedNames\s*\/>|(?=<calcPr)/, '<definedNames><definedName name="NativeTimeline_日付">#N/A</definedName><definedName name="残す">S!$A$1</definedName></definedNames>')
        .replace('</workbook>', `<extLst><ext uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" xmlns:x15="${X14}"><x15:timelineCacheRefs><x15:timelineCacheRef r:id="rIdTC"/></x15:timelineCacheRefs></ext></extLst></workbook>`),
    );
    const src = await p.bytes();
    const issues = await findIssues('a.xlsx', src);
    expect(issues.map((i) => i.where)).toEqual([['タイムライン「NativeTimeline_日付」（つながるピボットテーブル・テーブルが無い）', 'シート「S」のタイムライン「日付」']]);

    const out = await removeIssues('a.xlsx', src);
    expect(await findIssues('a.xlsx', out)).toEqual([]);
    const zip = await JSZip.loadAsync(out);
    expect(Object.keys(zip.files).filter((n) => /timeline/i.test(n))).toEqual([]);
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheet).not.toContain('extLst');
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    expect(wb).not.toContain('timeline');
    expect(wb).not.toContain('NativeTimeline');
    expect(wb).toContain('name="残す"');
    expect((await readXlsx('a.xlsx', out)).readOnlyReasons).toEqual([]);
  });

  it('removedName：使われていれば番号を付ける', () => {
    const used = new Set(['売上（除去版）.xlsx', '売上（除去版2）.xlsx']);
    expect(removedName('売上.xlsx', [], (n) => used.has(n))).toBe('売上（除去版3）.xlsx');
  });
});
