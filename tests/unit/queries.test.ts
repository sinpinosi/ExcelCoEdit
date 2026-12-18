import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readQueries, restoreNames } from '../../src/core/queries';
import { findIssues, removeIssues } from '../../src/core/readonlyParts';
import { applyStruct } from '../../src/core/structure';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const OR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

/**
 * Excel が書く形の外部データの取り込みを持つブック（probe.xlsx と同じ形）。
 * - シート CSV の B2:C4：テーブルなしの外部データの範囲「取込」（接続 1。名前は localSheetId="0"）
 * - シート PQ の A1:B3：Power Query の結果のテーブル「固定表」（接続 2。名前 ExternalData_1 は localSheetId="1" hidden）
 * - Power Query の式（customXml）
 */
async function source(o: { badConn?: boolean; model?: boolean; dropQuery?: boolean } = {}): Promise<Uint8Array> {
  const b = new ExcelJS.Workbook();
  const csv = b.addWorksheet('CSV');
  csv.getCell('B2').value = '区分';
  csv.getCell('C2').value = '件数';
  csv.getCell('B3').value = '甲';
  csv.getCell('C3').value = 1;
  csv.getCell('B4').value = '乙';
  csv.getCell('C4').value = 2;
  const pq = b.addWorksheet('PQ');
  pq.addTable({ name: '固定表', ref: 'A1', headerRow: true, columns: [{ name: '区分' }, { name: '件数' }], rows: [['甲', 1], ['乙', 2]] });
  const zip = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  const edit = async (p: string, f: (s: string) => string) => zip.file(p, f((await zip.file(p)?.async('string')) ?? `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`));
  const tpart = Object.keys(zip.files).find((n) => /^xl\/tables\/[^/]+\.xml$/.test(n))!;
  await edit(tpart, (s) => s.replace(/<table\b/, '<table tableType="queryTable"').replace(/(<table\b[^>]*?)>/, '$1>').replace(/(<table\b[^>]*\sid=")\d+"/, '$11"'));
  await edit(tpart, (s) => s.replace(/<tableColumn id="(\d+)"/g, '<tableColumn id="$1" queryTableFieldId="$1"'));
  zip.file(
    'xl/connections.xml',
    `${HEAD}<connections xmlns="${MAIN}"><connection id="1" name="src" type="6" refreshedVersion="8" background="1" saveData="1"><textPr prompt="0" sourceFile="C:\\src.csv" comma="1"><textFields><textField/></textFields></textPr></connection>` +
      `<connection id="2" keepAlive="1" name="接続" type="5" refreshedVersion="8" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=固定表;Extended Properties=&quot;&quot;" command="SELECT * FROM [固定表]"/></connection></connections>`,
  );
  zip.file('xl/queryTables/queryTable1.xml', `${HEAD}<queryTable xmlns="${MAIN}" name="取込" connectionId="${o.badConn ? 9 : 1}" autoFormatId="0" applyNumberFormats="0"/>`);
  zip.file(
    'xl/queryTables/queryTable2.xml',
    `${HEAD}<queryTable xmlns="${MAIN}" name="ExternalData_1" backgroundRefresh="0" connectionId="2" autoFormatId="0"><queryTableRefresh nextId="3"><queryTableFields count="2"><queryTableField id="1" name="区分" tableColumnId="1"/><queryTableField id="2" name="件数" tableColumnId="2"/></queryTableFields></queryTableRefresh></queryTable>`,
  );
  zip.file('customXml/item1.xml', '<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">AAAA</DataMashup>');
  zip.file('customXml/itemProps1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{808BECBA-0F77-4476-B383-251278E35621}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs></ds:datastoreItem>`);
  zip.file('customXml/_rels/item1.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OR}/customXmlProps" Target="itemProps1.xml"/></Relationships>`);
  if (o.model) zip.file('xl/model/item.data', new Uint8Array([1, 2, 3]));
  await edit('xl/_rels/workbook.xml.rels', (s) =>
    s.replace('</Relationships>', `<Relationship Id="rId90" Type="${OR}/connections" Target="connections.xml"/><Relationship Id="rId91" Type="${OR}/customXml" Target="../customXml/item1.xml"/></Relationships>`),
  );
  if (!o.dropQuery) await edit('xl/worksheets/_rels/sheet1.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId1" Type="${OR}/queryTable" Target="../queryTables/queryTable1.xml"/></Relationships>`));
  const trels = tpart.replace(/([^/]+)$/, '_rels/$1.rels');
  await edit(trels, (s) => s.replace('</Relationships>', `<Relationship Id="rId1" Type="${OR}/queryTable" Target="../queryTables/queryTable2.xml"/></Relationships>`));
  await edit('xl/workbook.xml', (s) =>
    s.replace(/<definedNames\s*\/>|(?=<calcPr)/, '<definedNames><definedName name="ExternalData_1" localSheetId="1" hidden="1">PQ!$A$1:$B$3</definedName><definedName name="取込" localSheetId="0">CSV!$B$2:$C$4</definedName></definedNames>'),
  );
  await edit('[Content_Types].xml', (s) =>
    s.replace(
      '</Types>',
      `<Override PartName="/xl/connections.xml" ContentType="${CT}.connections+xml"/><Override PartName="/xl/queryTables/queryTable1.xml" ContentType="${CT}.queryTable+xml"/>` +
        `<Override PartName="/xl/queryTables/queryTable2.xml" ContentType="${CT}.queryTable+xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>`,
    ),
  );
  return zip.generateAsync({ type: 'uint8array' });
}

const relsOf = async (zip: JSZip, p: string) => (await zip.file(p.replace(/([^/]+)$/, '_rels/$1.rels'))?.async('string')) ?? '';
const tablePart = (zip: JSZip) => Object.keys(zip.files).find((n) => /^xl\/tables\/[^/]+\.xml$/.test(n))!;

async function check(out: Uint8Array) {
  const zip = await JSZip.loadAsync(out);
  const ct = await zip.file('[Content_Types].xml')!.async('string');
  const wbRels = await relsOf(zip, 'xl/workbook.xml');
  expect(wbRels).toContain(`Type="${OR}/connections" Target="connections.xml"`);
  expect(wbRels).toContain(`Type="${OR}/customXml" Target="../customXml/item1.xml"`);
  expect(wbRels.match(/\/connections"/g)).toHaveLength(1);
  expect(await zip.file('xl/connections.xml')!.async('string')).toContain('name="接続"');
  expect(ct).toContain(`PartName="/xl/connections.xml" ContentType="${CT}.connections+xml"`);
  expect(ct).toContain('PartName="/customXml/itemProps1.xml"');
  expect(await relsOf(zip, 'customXml/item1.xml')).toContain('Target="itemProps1.xml"');
  expect(await zip.file('customXml/item1.xml')!.async('string')).toContain('DataMashup');
  // テーブルなしの範囲はシートの rels、テーブルの結果はテーブルの rels
  const sheetRels = await relsOf(zip, 'xl/worksheets/sheet1.xml');
  const q1 = /Type="[^"]*\/queryTable" Target="\.\.\/queryTables\/([^"]+)"/.exec(sheetRels)?.[1];
  expect(await zip.file(`xl/queryTables/${q1}`)!.async('string')).toContain('name="取込"');
  const tpath = tablePart(zip);
  expect(await zip.file(tpath)!.async('string')).toContain('tableType="queryTable"');
  const q2 = /Type="[^"]*\/queryTable" Target="\.\.\/queryTables\/([^"]+)"/.exec(await relsOf(zip, tpath))?.[1];
  expect(await zip.file(`xl/queryTables/${q2}`)!.async('string')).toContain('name="ExternalData_1"');
  expect(ct.match(/queryTable\+xml/g)).toHaveLength(2);
  // 名前はシートの区別と hidden ごと戻し、ExcelJS が書いたブック全体の同じ名前は残さない
  const wb = await zip.file('xl/workbook.xml')!.async('string');
  expect(wb).toContain('<definedName name="ExternalData_1" localSheetId="1" hidden="1">PQ!$A$1:$B$3</definedName>');
  expect(wb).toContain('<definedName name="取込" localSheetId="0">CSV!$B$2:$C$4</definedName>');
  expect(wb.match(/name="取込"/g)).toHaveLength(1);
  expect(wb.match(/name="ExternalData_1"/g)).toHaveLength(1);
  return zip;
}

describe('クエリ・接続の読み込みと書き戻し', () => {
  it('読み取り専用にせず、接続・queryTable・customXml・名前を書き戻す（2回目の保存でも同じ）', async () => {
    const src = await source();
    const loaded = await readXlsx('a.xlsx', src);
    expect(loaded.readOnlyReasons).toEqual([]);
    expect(await findIssues('a.xlsx', src)).toEqual([]);
    const out = await writeXlsx(loaded);
    await check(out);
    const again = await readXlsx('a.xlsx', out);
    expect(again.readOnlyReasons).toEqual([]);
    await check(await writeXlsx(again));
  });

  it('接続に無い connectionId があれば読み取り専用にし、取り除く対象に挙げる', async () => {
    const src = await source({ badConn: true });
    const loaded = await readXlsx('a.xlsx', src);
    expect(loaded.readOnlyReasons.join('\n')).toContain('外部データの取り込み');
    const issue = (await findIssues('a.xlsx', src)).find((i) => i.kind === 'query');
    expect(issue?.removable).toBe(true);
    expect(issue?.where.join('\n')).toContain('シート「CSV」の外部データの範囲「取込」（接続が無い）');
    expect(issue?.where.join('\n')).toContain('接続「src」');
  });

  it('データモデルがあれば読み取り専用のまま（取り除けない）', async () => {
    const src = await source({ model: true });
    expect((await readXlsx('a.xlsx', src)).readOnlyReasons.join('\n')).toContain('外部データの取り込み');
    const issue = (await findIssues('a.xlsx', src)).find((i) => i.kind === 'query');
    expect(issue?.removable).toBe(false);
  });

  it('ほかに指されている queryTable があれば、どこからも指されていない部品が残っていても読み取り専用にしない', async () => {
    const src = await source({ dropQuery: true });
    expect((await readXlsx('a.xlsx', src)).readOnlyReasons).toEqual([]);
  });
});

describe('読み取り専用の部品を除いたファイル', () => {
  it('クエリ以外（マクロ）を除くときは、書き戻せるクエリ・接続を残す', async () => {
    const zip = await JSZip.loadAsync(await source());
    zip.file('xl/vbaProject.bin', new Uint8Array([1, 2, 3]));
    const src = await zip.generateAsync({ type: 'uint8array' });
    expect((await findIssues('a.xlsx', src)).map((i) => i.kind)).toEqual(['macro']);
    const out = await JSZip.loadAsync(await removeIssues('a.xlsx', src));
    expect(out.file('xl/vbaProject.bin')).toBeNull();
    expect(await relsOf(out, 'xl/workbook.xml')).toContain('/connections" Target="connections.xml"');
    expect(out.file('xl/connections.xml')).not.toBeNull();
    expect(await relsOf(out, 'xl/worksheets/sheet1.xml')).toContain('/queryTable"');
    const tpath = tablePart(out);
    expect(await relsOf(out, tpath)).toContain('/queryTable"');
    expect(await out.file(tpath)!.async('string')).toContain('tableType="queryTable"');
    expect(out.file('xl/queryTables/queryTable1.xml')).not.toBeNull();
    expect(out.file('xl/queryTables/queryTable2.xml')).not.toBeNull();
  });

  it('接続もクエリも無いブックの customXml は書き戻さない（クエリの部品として扱わない）', async () => {
    const zip = await JSZip.loadAsync(await source({ dropQuery: true }));
    zip.remove('xl/connections.xml');
    zip.remove('xl/queryTables/queryTable1.xml');
    zip.remove('xl/queryTables/queryTable2.xml');
    const tpath = tablePart(zip);
    zip.remove(tpath.replace(/([^/]+)$/, '_rels/$1.rels'));
    const wbRels = 'xl/_rels/workbook.xml.rels';
    zip.file(wbRels, (await zip.file(wbRels)!.async('string')).replace(/<Relationship Id="rId90"[^>]*\/>/, ''));
    expect(await readQueries(await zip.generateAsync({ type: 'uint8array' }))).toBeUndefined();
  });
});

describe('外部データの範囲の列・行の操作', () => {
  const written = async () => writeXlsx(await readXlsx('a.xlsx', await source()));

  it('範囲に交わる列の挿入・削除は断る', async () => {
    const out = await written();
    await expect(applyStruct(out, { sheet: 'CSV', axis: 'col', at: 3, n: 1 })).rejects.toThrow('外部データの範囲「取込」に交わる列の挿入');
    await expect(applyStruct(out, { sheet: 'CSV', axis: 'col', at: 2, n: -1 })).rejects.toThrow('外部データの範囲「取込」に交わる列の削除');
  });

  it('範囲の行を全部消す削除は断り、一部の削除と範囲の外の操作は名前ごとずらす', async () => {
    const out = await written();
    await expect(applyStruct(out, { sheet: 'CSV', axis: 'row', at: 2, n: -3 })).rejects.toThrow('外部データの範囲「取込」の行をすべて削除');
    const moved = await applyStruct(out, { sheet: 'CSV', axis: 'col', at: 1, n: 1 });
    const wb = await (await JSZip.loadAsync(moved)).file('xl/workbook.xml')!.async('string');
    expect(wb).toContain('<definedName name="取込" localSheetId="0">CSV!$C$2:$D$4</definedName>');
    const loaded = await readXlsx('a.xlsx', moved);
    expect(loaded.readOnlyReasons).toEqual([]);
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    expect(await zip.file('xl/workbook.xml')!.async('string')).toContain('<definedName name="取込" localSheetId="0">CSV!$C$2:$D$4</definedName>');
    // 別のシートの操作は範囲にかからない
    await expect(applyStruct(out, { sheet: 'PQ', axis: 'col', at: 5, n: 1 })).resolves.toBeInstanceOf(Uint8Array);
  });

  it('見出しの行の削除は断る', async () => {
    const out = await written();
    await expect(applyStruct(out, { sheet: 'CSV', axis: 'row', at: 2, n: -1 })).rejects.toThrow('外部データの範囲「取込」の見出しの行は削除できません');
    await expect(applyStruct(out, { sheet: 'CSV', axis: 'row', at: 3, n: -1 })).resolves.toBeInstanceOf(Uint8Array);
  });

  it('範囲の名前が引けなければ、列の操作は断る', async () => {
    const zip = await JSZip.loadAsync(await written());
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', wb.replace(/<definedName name="取込"[^>]*>[^<]*<\/definedName>/, ''));
    const out = await zip.generateAsync({ type: 'uint8array' });
    await expect(applyStruct(out, { sheet: 'CSV', axis: 'col', at: 10, n: 1 })).rejects.toThrow('外部データの範囲「取込」の場所が分からない');
  });
});

describe('restoreNames', () => {
  it('同じ名前がシートごとにあれば両方戻し、localSheetId は今のシートの並びで付ける', () => {
    const xml = `<workbook xmlns="${MAIN}"><sheets><sheet name="B" sheetId="2"/><sheet name="A" sheetId="1"/></sheets><definedNames><definedName name="範囲">A!$A$1</definedName><definedName name="他">A!$C$1</definedName></definedNames><calcPr/></workbook>`;
    const out = restoreNames(xml, [
      { attrs: [['name', '範囲']], body: 'A!$A$1:$B$2', sheet: 'A' },
      { attrs: [['name', '範囲'], ['hidden', '1']], body: 'B!$A$1:$B$2', sheet: 'B' },
    ]);
    expect(out).toContain('<definedName name="他">A!$C$1</definedName>');
    expect(out).toContain('<definedName name="範囲" localSheetId="1">A!$A$1:$B$2</definedName>');
    expect(out).toContain('<definedName name="範囲" localSheetId="0" hidden="1">B!$A$1:$B$2</definedName>');
    expect(out.match(/name="範囲"/g)).toHaveLength(2);
  });

  it('definedNames が無ければ calcPr の前に作る', () => {
    const xml = `<workbook xmlns="${MAIN}"><sheets><sheet name="A" sheetId="1"/></sheets><calcPr/></workbook>`;
    const out = restoreNames(xml, [{ attrs: [['name', 'ExternalData_1'], ['hidden', '1']], body: 'A!$A$1', sheet: 'A' }]);
    expect(out).toContain('</sheets><definedNames><definedName name="ExternalData_1" localSheetId="0" hidden="1">A!$A$1</definedName></definedNames><calcPr/>');
  });
});
