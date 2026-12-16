import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { externalize, readExternalBook, unquoteExternalNames } from '../../src/core/externalLinks';
import { Engine } from '../../src/core/formula';
import { findRefs } from '../../src/core/refs';
import { applyStruct, shiftFormula } from '../../src/core/structure';
import { inspect, readXlsx, writeXlsx } from '../../src/core/xlsxio';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const LINK_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
const link = (sheets: string[], data: string) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><externalBook r:id="rId1">` +
  `<sheetNames>${sheets.map((s) => `<sheetName val="${s}"/>`).join('')}</sheetNames><sheetDataSet>${data}</sheetDataSet></externalBook></externalLink>`;
const LINK1 = link(
  ['Price', 'Other'],
  '<sheetData sheetId="0"><row r="1"><cell r="A1"><v>100</v></cell></row><row r="2"><cell r="A2"><v>200</v></cell><cell r="B2" t="str"><v>りんご</v></cell><cell r="C2" t="b"><v>1</v></cell><cell r="D2" t="e"><v>#N/A</v></cell></row></sheetData>' +
    '<sheetData sheetId="1"/>',
);
// 読み直しに失敗したシート（控えは使わない）
const LINK2 = link(['My Sheet'], '<sheetData sheetId="0" refreshError="1"><row r="3"><cell r="B3"><v>999</v></cell></row></sheetData>');
const linkRels = (file: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/externalLinkPath" Target="file:///C:\\共有\\${file}" TargetMode="External"/></Relationships>`;

/** Excel が書く形の、他のブック2つへのリンクを持つブック */
async function source(): Promise<Uint8Array> {
  const book = new ExcelJS.Workbook();
  const ws = book.addWorksheet('Data');
  ws.getCell('A1').value = { formula: '[1]Price!$A$1', result: 100 } as ExcelJS.CellFormulaValue;
  ws.getCell('B1').value = 5;
  ws.getCell('A2').value = { formula: 'SUM([1]Price!$A$1:$A$2)*2', result: 600 } as ExcelJS.CellFormulaValue;
  ws.getCell('B2').value = { formula: 'B1*A1', result: 500 } as ExcelJS.CellFormulaValue;
  ws.getCell('C1').value = { formula: "'[2]My Sheet'!B3+1", result: 8 } as ExcelJS.CellFormulaValue;
  ws.getCell('C2').value = { formula: '[1]Price!B2&[1]Price!C2', result: 'x' } as ExcelJS.CellFormulaValue;
  ws.getCell('C3').value = { formula: '[1]!ExtName*2', result: 42 } as ExcelJS.CellFormulaValue;
  ws.getCell('C4').value = { formula: '[1]Other!A1', result: 3 } as ExcelJS.CellFormulaValue;
  ws.getCell('C5').value = { formula: 'B1+[1]Price!A1', result: 105 } as ExcelJS.CellFormulaValue;
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  zip.file('xl/externalLinks/externalLink1.xml', LINK1);
  zip.file('xl/externalLinks/externalLink2.xml', LINK2);
  zip.file('xl/externalLinks/_rels/externalLink1.xml.rels', linkRels('単価.xlsx'));
  zip.file('xl/externalLinks/_rels/externalLink2.xml.rels', linkRels('別.xlsx'));
  let ct = await zip.file('[Content_Types].xml')!.async('string');
  ct = ct.replace('</Types>', `<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="${LINK_CT}"/><Override PartName="/xl/externalLinks/externalLink2.xml" ContentType="${LINK_CT}"/></Types>`);
  zip.file('[Content_Types].xml', ct);
  let rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
  rels = rels.replace(
    '</Relationships>',
    `<Relationship Id="rId90" Type="${R}/externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rId91" Type="${R}/externalLink" Target="externalLinks/externalLink2.xml"/></Relationships>`,
  );
  zip.file('xl/_rels/workbook.xml.rels', rels);
  let wb = await zip.file('xl/workbook.xml')!.async('string');
  wb = wb.replace('</sheets>', '</sheets><externalReferences><externalReference r:id="rId90"/><externalReference r:id="rId91"/></externalReferences>');
  wb = wb.replace(/<definedNames\s*\/>|(?=<calcPr)/, '<definedNames><definedName name="ExtPrice">[1]Price!$A$2</definedName></definedNames>');
  zip.file('xl/workbook.xml', wb);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
}

describe('externalize', () => {
  it('[n]Sheet! と引用符付きを parser が読める名前にする', () => {
    expect(externalize('[1]Price!$A$1*2')).toEqual({ formula: "'\uE0001\uE001Price'!$A$1*2", unresolved: false });
    expect(externalize("SUM('[2]My Sheet'!A1:B2)")).toEqual({ formula: "SUM('\uE0002\uE001My Sheet'!A1:B2)", unresolved: false });
    expect(externalize("'[1]O''Brien'!A1").formula).toBe("'\uE0001\uE001O''Brien'!A1");
  });
  it('文字列・構造化参照・普通のシート名は触らない', () => {
    expect(externalize('"[1]Price!A1"&Table1[列]&\'Sheet [x]\'!A1')).toEqual({ formula: '"[1]Price!A1"&Table1[列]&\'Sheet [x]\'!A1', unresolved: false });
    expect(externalize('Table1[[#This Row],[Q1]]+1').formula).toBe('Table1[[#This Row],[Q1]]+1');
  });
  it('他のブックの名前（[1]!Name）と 3D 参照は控えから引けない', () => {
    expect(externalize('[1]!ExtName*2').unresolved).toBe(true);
    expect(externalize("SUM('[1]A:B'!A1)").unresolved).toBe(true);
  });
  it('[0] は他のブックとして扱わない', () => {
    expect(externalize('[0]Price!A1')).toEqual({ formula: '[0]Price!A1', unresolved: false });
  });
});

describe('findRefs', () => {
  it('他のブックの参照は自分のブックの参照として返さない', () => {
    expect(findRefs('=[1]Price!$A$1+B1').map((r) => [r.sheet, r.r1, r.c1])).toEqual([[undefined, 1, 2]]);
    expect(findRefs("=SUM('[2]My Sheet'!A1:B2)+Data!C3").map((r) => [r.sheet, r.r1, r.c1])).toEqual([['Data', 3, 3]]);
    // 構造化参照の後ろは今までどおり
    expect(findRefs('=Table1[列]+A1').map((r) => r.c1)).toEqual([1]);
  });
  it('他のブックの 3D 参照の後ろ側のシートも返さない', () => {
    expect(findRefs('=SUM([1]Sheet1:Sheet3!A1)+B2').map((r) => [r.sheet, r.r1, r.c1])).toEqual([[undefined, 2, 2]]);
    expect(shiftFormula('SUM([1]Sheet1:Sheet3!A1)+A1', 'Sheet3', { sheet: 'Sheet3', axis: 'row', at: 1, n: 1 })).toBe('SUM([1]Sheet1:Sheet3!A1)+A2');
  });
  it('行の挿入で他のブックの参照は動かない', () => {
    expect(shiftFormula('[1]Price!$A$1+A1', 'Data', { sheet: 'Data', axis: 'row', at: 1, n: 1 })).toBe('[1]Price!$A$1+A2');
    expect(shiftFormula("'[1]Data'!A1+A1", 'Data', { sheet: 'Data', axis: 'row', at: 1, n: 1 })).toBe("'[1]Data'!A1+A2");
  });
});

describe('readExternalBook', () => {
  it('値の控えを型ごとに読み、refreshError のシートは控え無し', () => {
    const b = readExternalBook(LINK1);
    const p = b.get('price')!;
    expect([p.cells.get('1,1'), p.cells.get('2,1'), p.cells.get('2,2'), p.cells.get('2,3'), p.cells.get('2,4')]).toEqual([100, 200, 'りんご', true, { error: '#N/A' }]);
    expect([p.maxRow, p.maxCol]).toEqual([2, 4]);
    expect(b.get('other')?.cells.size).toBe(0);
    expect(readExternalBook(LINK2).size).toBe(0);
  });
});

describe('unquoteExternalNames', () => {
  it("名前の定義の '[1]Price'! を [1]Price! に戻し、引用符が要る名前はそのまま", () => {
    const xml = `<definedNames><definedName name="a">'[1]Price'!$A$2</definedName><definedName name="b">'[1]My Sheet'!$A$2</definedName><definedName name="c">&apos;[2]P&apos;!A1</definedName><definedName name="d">'[1]A1'!B1</definedName></definedNames>`;
    expect(unquoteExternalNames(xml)).toBe(
      `<definedNames><definedName name="a">[1]Price!$A$2</definedName><definedName name="b">'[1]My Sheet'!$A$2</definedName><definedName name="c">[2]P!A1</definedName><definedName name="d">'[1]A1'!B1</definedName></definedNames>`,
    );
  });
});

describe('外部リンクのあるブック', () => {
  it('読み取り専用にせず、値の控えで計算する', async () => {
    const bytes = await source();
    expect(inspect('a.xlsx', bytes).readOnlyReasons).toEqual([]);
    const l = await readXlsx('a.xlsx', bytes);
    expect(l.readOnlyReasons).toEqual([]);
    const sh = l.wb.sheets[0];
    const e = new Engine(l.wb);
    const v = (r: number, c: number) => e.value(sh, r, c).value;
    expect([v(1, 1), v(2, 1), v(2, 2), v(5, 3)]).toEqual([100, 600, 500, 105]);
    expect(v(2, 3)).toBe('りんごTRUE');
    // 控えが無い（refreshError）・他のブックの名前は保存されていた値
    expect(v(1, 3)).toBe(8);
    expect(v(3, 3)).toBe(42);
    // 控えのシートにあっても控えに無いセルは保存されていた値
    expect(v(4, 3)).toBe(3);
    // 自分のブックの値が変われば計算し直す
    sh.set(1, 2, { v: 7 });
    e.invalidate();
    expect([v(2, 2), v(5, 3)]).toEqual([700, 107]);
  });

  it('保存しても部品・数式・名前の定義が残り、読み直せる', async () => {
    const l = await readXlsx('a.xlsx', await source());
    const out = await writeXlsx(l);
    const zip = await JSZip.loadAsync(out);
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    const refs = [...wb.matchAll(/<externalReference r:id="([^"]+)"\/>/g)].map((m) => m[1]);
    expect(refs).toHaveLength(2);
    expect(wb.indexOf('</sheets><externalReferences>')).toBeGreaterThan(0);
    expect(wb).toContain('<definedName name="ExtPrice">[1]Price!$A$2</definedName>');
    const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
    const target = (id: string) => new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)?.[1];
    expect(refs.map(target)).toEqual(['externalLinks/externalLink1.xml', 'externalLinks/externalLink2.xml']);
    expect(new Set([...rels.matchAll(/Id="([^"]+)"/g)].map((m) => m[1])).size).toBe([...rels.matchAll(/Id="/g)].length);
    expect(await zip.file('xl/externalLinks/externalLink1.xml')!.async('string')).toBe(LINK1);
    expect(await zip.file('xl/externalLinks/_rels/externalLink2.xml.rels')!.async('string')).toContain('別.xlsx');
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct.match(/externalLink\+xml/g)).toHaveLength(2);
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<f>[1]Price!$A$1</f>');
    // 読み直して、もう一度保存しても同じ
    const again = await readXlsx('a.xlsx', out);
    expect(again.readOnlyReasons).toEqual([]);
    expect(new Engine(again.wb).value(again.wb.sheets[0], 2, 1).value).toBe(600);
    const z2 = await JSZip.loadAsync(await writeXlsx(again));
    expect(Object.keys(z2.files).filter((n) => n.startsWith('xl/externalLinks/') && !n.endsWith('/'))).toHaveLength(4);
  });

  it('行の挿入で他のブックの参照と名前の定義は動かない', async () => {
    const l = await readXlsx('a.xlsx', await source());
    const out = await applyStruct(await writeXlsx(l), { sheet: 'Data', axis: 'row', at: 1, n: 1 });
    const zip = await JSZip.loadAsync(out);
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheet).toContain('<f>[1]Price!$A$1</f>');
    expect(sheet).toContain('<f>B2*A2</f>');
    expect(await zip.file('xl/workbook.xml')!.async('string')).toContain('[1]Price!$A$2</definedName>');
  });

  it('部品が欠けていれば読み取り専用', async () => {
    const zip = await JSZip.loadAsync(await source());
    zip.remove('xl/externalLinks/externalLink2.xml');
    const l = await readXlsx('a.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    expect(l.readOnlyReasons.join()).toContain('他のブックへのリンク');
  });

  it('部品が丸ごと無ければ読み取り専用', async () => {
    const zip = await JSZip.loadAsync(await source());
    for (const n of Object.keys(zip.files).filter((f) => f.startsWith('xl/externalLinks/'))) zip.remove(n);
    const l = await readXlsx('a.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    expect(l.readOnlyReasons.join()).toContain('他のブックへのリンク');
  });

  it('externalReferences が無いのに部品だけあれば読み取り専用', async () => {
    const zip = await JSZip.loadAsync(await source());
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', wb.replace(/<externalReferences>.*?<\/externalReferences>/, ''));
    const l = await readXlsx('a.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    expect(l.readOnlyReasons.join()).toContain('他のブックへのリンク');
  });

  it('範囲は控えの外まで形を保ち、列全体だけ控えの大きさに縮める', async () => {
    const l = await readXlsx('a.xlsx', await source());
    const sh = l.wb.sheets[0];
    sh.set(6, 1, { f: 'ROWS([1]Price!A1:A10)', v: null });
    sh.set(7, 1, { f: 'COUNTBLANK([1]Price!A1:A10)', v: null });
    sh.set(8, 1, { f: 'SUM([1]Price!A:A)', v: null });
    const e = new Engine(l.wb);
    expect([6, 7, 8].map((r) => e.value(sh, r, 1).value)).toEqual([10, 8, 300]);
  });

  it('控えにある値の無いセルは空', async () => {
    const zip = await JSZip.loadAsync(await source());
    zip.file('xl/externalLinks/externalLink1.xml', LINK1.replace('<sheetData sheetId="1"/>', '<sheetData sheetId="1"><row r="1"><cell r="A1"/></row></sheetData>'));
    const l = await readXlsx('a.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    expect(new Engine(l.wb).value(l.wb.sheets[0], 4, 3).value).toBe(0);
  });
});
