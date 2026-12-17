import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { MemDir } from '../../src/core/fs';
import { findIssues } from '../../src/core/readonlyParts';
import { pivotRange, readPivots } from '../../src/core/pivots';
import { MergeSession } from '../../src/core/mergeSession';
import { Session } from '../../src/core/session';
import { applyStruct } from '../../src/core/structure';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const CT = (k: string) => `application/vnd.openxmlformats-officedocument.spreadsheetml.${k}+xml`;
const rels = (items: string) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;

const CACHE = (ref = 'A1:B5') =>
  `${HEAD}<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${R}" r:id="rId1" refreshOnLoad="1" recordCount="0"><cacheSource type="worksheet"><worksheetSource ref="${ref}" sheet="データ"/></cacheSource>` +
  `<cacheFields count="2"><cacheField name="品名" numFmtId="0"><sharedItems/></cacheField><cacheField name="数量" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1"/></cacheField></cacheFields></pivotCacheDefinition>`;
const TABLE = (opts: { ref?: string; pages?: number; dxf?: boolean; style?: string } = {}) =>
  `${HEAD}<pivotTableDefinition xmlns="${MAIN}" name="品名別" cacheId="7" dataCaption="値"><location ref="${opts.ref ?? 'C3:D6'}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"${opts.pages ? ` rowPageCount="${opts.pages}" colPageCount="1"` : ''}/>` +
  `<pivotFields count="2"><pivotField axis="axisRow" showAll="0"><items count="1"><item t="default"/></items></pivotField><pivotField dataField="1" showAll="0"/></pivotFields>` +
  `<rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField name="合計 / 数量" fld="1" baseField="0" baseItem="0"/></dataFields>` +
  (opts.dxf ? '<formats count="1"><format dxfId="0"><pivotArea outline="0" fieldPosition="0"/></format></formats>' : '') +
  `<pivotTableStyleInfo name="${opts.style ?? 'PivotStyleLight16'}" showRowHeaders="1" showColHeaders="1"/></pivotTableDefinition>`;

/** データ（A1:B5 が元のデータ）・集計（C3:D6 にピボット「品名別」）のブック */
async function source(opts: { ref?: string; pages?: number; dxf?: boolean; style?: string; cacheRef?: string; tableStyle?: boolean } = {}): Promise<Uint8Array> {
  const b = new ExcelJS.Workbook();
  const d = b.addWorksheet('データ');
  for (const row of [['品名', '数量'], ['りんご', 3], ['みかん', 5], ['りんご', 2], ['ぶどう', 1]]) d.addRow(row);
  const s = b.addWorksheet('集計');
  s.getCell('A1').value = '外';
  for (const [a, v] of [['C3', '行ラベル'], ['D3', '合計 / 数量'], ['C4', 'りんご'], ['D4', 5], ['C5', 'みかん'], ['D5', 5], ['C6', '総計'], ['D6', 10]] as const) s.getCell(a).value = v;
  s.getCell('F8').value = '後ろ';
  const zip = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  zip.file('xl/_rels/workbook.xml.rels', (await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).replace('</Relationships>', `<Relationship Id="rId70" Type="${R}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`));
  zip.file('xl/pivotCache/pivotCacheDefinition1.xml', CACHE(opts.cacheRef));
  zip.file('xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', rels(`<Relationship Id="rId1" Type="${R}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/>`));
  zip.file('xl/pivotCache/pivotCacheRecords1.xml', `${HEAD}<pivotCacheRecords xmlns="${MAIN}" count="0"/>`);
  zip.file('xl/pivotTables/pivotTable1.xml', TABLE(opts));
  zip.file('xl/pivotTables/_rels/pivotTable1.xml.rels', rels(`<Relationship Id="rId1" Type="${R}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>`));
  zip.file('xl/worksheets/_rels/sheet2.xml.rels', rels(`<Relationship Id="rId9" Type="${R}/pivotTable" Target="../pivotTables/pivotTable1.xml"/>`));
  if (opts.dxf) {
    const st = await zip.file('xl/styles.xml')!.async('string');
    const dxf = '<dxf><font><b/><color rgb="FFFF0000"/></font></dxf>';
    zip.file('xl/styles.xml', /<dxfs[^>]*\/>/.test(st) ? st.replace(/<dxfs[^>]*\/>/, `<dxfs count="1">${dxf}</dxfs>`) : st.replace(/<dxfs[^>]*>[\s\S]*?<\/dxfs>/, `<dxfs count="1">${dxf}</dxfs>`).replace(/(?=<tableStyles)/, /<dxfs/.test(st) ? '' : `<dxfs count="1">${dxf}</dxfs>`));
  }
  if (opts.tableStyle) {
    // 独自のスタイル（dxf を 1 つ指す。xr9:uid は名前空間ごと付ける）
    let st = await zip.file('xl/styles.xml')!.async('string');
    const n = [...st.matchAll(/<dxf>/g)].length;
    const dxf = '<dxf><fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill></dxf>';
    st = /<dxfs[^>]*\/>/.test(st) ? st.replace(/<dxfs[^>]*\/>/, `<dxfs count="1">${dxf}</dxfs>`) : /<\/dxfs>/.test(st) ? st.replace(/<dxfs count="\d+"/, `<dxfs count="${n + 1}"`).replace('</dxfs>', `${dxf}</dxfs>`) : st.replace(/(<\/cellStyles>)/, `$1<dxfs count="1">${dxf}</dxfs>`);
    const def = `<tableStyle name="${opts.style}" table="0" count="1" xr9:uid="{1}"><tableStyleElement type="wholeTable" dxfId="${n}"/></tableStyle>`;
    st = st.replace(/<styleSheet /, '<styleSheet xmlns:xr9="http://schemas.microsoft.com/office/spreadsheetml/2016/revision9" ');
    st = /<tableStyles[^>]*\/>/.test(st) ? st.replace(/<tableStyles([^>]*)count="0"([^>]*)\/>/, `<tableStyles$1count="1"$2>${def}</tableStyles>`) : st.replace(/(<\/dxfs>)/, `$1<tableStyles count="1">${def}</tableStyles>`);
    zip.file('xl/styles.xml', st);
  }
  let ct = await zip.file('[Content_Types].xml')!.async('string');
  ct = ct.replace(
    '</Types>',
    `<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="${CT('pivotCacheDefinition')}"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="${CT('pivotCacheRecords')}"/><Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="${CT('pivotTable')}"/></Types>`,
  );
  zip.file('[Content_Types].xml', ct);
  const wb = (await zip.file('xl/workbook.xml')!.async('string')).replace(/(<calcPr[^>]*\/>)/, '$1<pivotCaches><pivotCache cacheId="7" r:id="rId70"/></pivotCaches>');
  zip.file('xl/workbook.xml', wb);
  return zip.generateAsync({ type: 'uint8array' });
}

const text = async (bytes: Uint8Array, path: string) => (await JSZip.loadAsync(bytes)).file(path)?.async('string');
async function pivotParts(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const sheetRels = (await zip.file('xl/worksheets/_rels/sheet2.xml.rels')?.async('string')) ?? '';
  const target = /Type="[^"]*\/pivotTable" Target="([^"]*)"/.exec(sheetRels)?.[1];
  const table = target ? await zip.file(`xl/worksheets/${target}`.replace(/worksheets\/\.\.\//, ''))?.async('string') : undefined;
  return { zip, sheetRels, table, wb: await zip.file('xl/workbook.xml')!.async('string'), wbRels: await zip.file('xl/_rels/workbook.xml.rels')!.async('string') };
}

describe('ピボットテーブルの範囲', () => {
  it('location の範囲。ページフィールドは上に1行空けて並ぶ', () => {
    expect(pivotRange(TABLE())).toEqual({ name: '品名別', r1: 3, c1: 3, r2: 6, c2: 4 });
    expect(pivotRange(TABLE({ ref: 'C5:D8', pages: 2 }))).toEqual({ name: '品名別', r1: 2, c1: 3, r2: 8, c2: 4 });
  });
});

describe('ピボットテーブルの読み込みと書き戻し', () => {
  it('読み取り専用にせず、範囲をシートに付ける', async () => {
    const bytes = await source();
    expect(await findIssues('a.xlsx', bytes)).toEqual([]);
    const loaded = await readXlsx('a.xlsx', bytes);
    expect(loaded.readOnlyReasons).toEqual([]);
    expect(loaded.wb.sheet('集計')!.pivots).toEqual([{ name: '品名別', r1: 3, c1: 3, r2: 6, c2: 4 }]);
    expect(loaded.wb.sheet('データ')!.pivots).toBeUndefined();
  });

  it('保存でピボットテーブル・キャッシュ・<pivotCaches> を書き戻す', async () => {
    const loaded = await readXlsx('a.xlsx', await source());
    loaded.book.getWorksheet('集計')!.getCell('A1').value = '変えた';
    const out = await writeXlsx(loaded);
    const { zip, sheetRels, table, wb, wbRels } = await pivotParts(out);
    expect(sheetRels).toMatch(/\/pivotTable"/);
    expect(table).toContain('name="品名別"');
    expect(wb).toMatch(/<pivotCaches><pivotCache cacheId="7" r:id="rId\d+"\/><\/pivotCaches>/);
    const id = /<pivotCache cacheId="7" r:id="(rId\d+)"/.exec(wb)![1];
    const target = new RegExp(`Id="${id}" Type="[^"]*/pivotCacheDefinition" Target="([^"]*)"`).exec(wbRels)![1];
    expect(await zip.file(`xl/${target}`)!.async('string')).toContain('<worksheetSource ref="A1:B5" sheet="データ"/>');
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct).toContain('pivotTable+xml');
    expect(ct).toContain('pivotCacheRecords+xml');
    // もう一度読んでも同じ範囲（書き戻したファイルをまた保存できる）
    const again = await readXlsx('a.xlsx', out);
    expect(again.readOnlyReasons).toEqual([]);
    expect(again.wb.sheet('集計')!.pivots).toEqual([{ name: '品名別', r1: 3, c1: 3, r2: 6, c2: 4 }]);
    expect(await text(await writeXlsx(again), 'xl/workbook.xml')).toContain('<pivotCaches>');
  });

  it('ピボットの書式が指す dxf を styles.xml に足して番号を付け替える', async () => {
    const loaded = await readXlsx('a.xlsx', await source({ dxf: true }));
    expect(loaded.readOnlyReasons).toEqual([]);
    const out = await writeXlsx(loaded);
    const { zip, table } = await pivotParts(out);
    const n = Number(/<format dxfId="(\d+)"/.exec(table!)![1]);
    const styles = await zip.file('xl/styles.xml')!.async('string');
    const dxfs = [...styles.matchAll(/<dxf>[\s\S]*?<\/dxf>/g)].map((m) => m[0]);
    expect(dxfs[n]).toContain('FFFF0000');
    expect(/<dxfs count="(\d+)"/.exec(styles)![1]).toBe(String(dxfs.length));
  });

  it('独自のスタイルは定義と指す dxf ごと styles.xml に書き戻す', async () => {
    const loaded = await readXlsx('a.xlsx', await source({ style: '自分の', tableStyle: true }));
    expect(loaded.readOnlyReasons).toEqual([]);
    const out = await writeXlsx(loaded);
    const { table } = await pivotParts(out);
    expect(table).toContain('<pivotTableStyleInfo name="自分の"');
    const styles = (await text(out, 'xl/styles.xml'))!;
    const def = /<tableStyle name="自分の"[\s\S]*?<\/tableStyle>/.exec(styles)![0];
    expect(def).not.toContain('xr9:');
    const n = Number(/dxfId="(\d+)"/.exec(def)![1]);
    const dxfs = [...styles.matchAll(/<dxf>[\s\S]*?<\/dxf>/g)].map((m) => m[0]);
    expect(dxfs[n]).toContain('FF00FF00');
    expect(/<tableStyles count="(\d+)"/.exec(styles)![1]).toBe(String([...styles.matchAll(/<tableStyle /g)].length));
    // もう一度読んで保存しても、同じ名前を二重に足さない
    const again = await readXlsx('a.xlsx', out);
    expect(again.readOnlyReasons).toEqual([]);
    const styles2 = (await text(await writeXlsx(again), 'xl/styles.xml'))!;
    expect([...styles2.matchAll(/<tableStyle name="自分の"/g)].length).toBe(1);
  });

  it('定義の読めない独自のスタイル・他のブックが元のデータ・部品が欠けているものは読み取り専用', async () => {
    expect((await readPivots(await source({ style: '自分の' })))!.unsupported).toEqual(['シート「集計」のピボットテーブル「品名別」（独自のスタイルの定義が読めない）']);
    const ext = await JSZip.loadAsync(await source());
    ext.file('xl/pivotCache/pivotCacheDefinition1.xml', CACHE().replace('<worksheetSource ', '<worksheetSource r:id="rId2" '));
    expect((await readPivots(await ext.generateAsync({ type: 'uint8array' })))!.unsupported).toEqual(['シート「集計」のピボットテーブル「品名別」（元のデータが他のブック）']);
    const lost = await JSZip.loadAsync(await source());
    lost.file('xl/workbook.xml', (await lost.file('xl/workbook.xml')!.async('string')).replace(/<pivotCaches>[\s\S]*?<\/pivotCaches>/, ''));
    const bytes = await lost.generateAsync({ type: 'uint8array' });
    const loaded = await readXlsx('a.xlsx', bytes);
    expect(loaded.readOnlyReasons.join('\n')).toContain('ピボットテーブル');
    expect((await findIssues('a.xlsx', bytes)).map((i) => i.kind)).toContain('pivot');
  });
});

describe('ピボットテーブルと行・列の操作', () => {
  it('範囲の上に行を挿入すると、ピボットの位置が下へずれる', async () => {
    const out = await applyStruct(await source(), { sheet: '集計', axis: 'row', at: 1, n: 2 });
    expect((await readPivots(out))!.ranges.get('集計')).toEqual([{ name: '品名別', r1: 5, c1: 3, r2: 8, c2: 4 }]);
  });

  it('範囲の左の列を削除すると、ピボットの位置が左へずれる', async () => {
    const out = await applyStruct(await source(), { sheet: '集計', axis: 'col', at: 1, n: -1 });
    expect((await readPivots(out))!.ranges.get('集計')).toEqual([{ name: '品名別', r1: 3, c1: 2, r2: 6, c2: 3 }]);
  });

  it('範囲に交わる行・列の挿入・削除は断る。範囲の外（下・右）は位置を変えない', async () => {
    const bytes = await source();
    await expect(applyStruct(bytes, { sheet: '集計', axis: 'row', at: 4, n: 1 })).rejects.toThrow('ピボットテーブル「品名別」に交わる行の挿入はできません');
    await expect(applyStruct(bytes, { sheet: '集計', axis: 'col', at: 4, n: -1 })).rejects.toThrow('ピボットテーブル「品名別」に交わる列の削除はできません');
    const out = await applyStruct(bytes, { sheet: '集計', axis: 'row', at: 8, n: 1 });
    expect((await readPivots(out))!.ranges.get('集計')).toEqual([{ name: '品名別', r1: 3, c1: 3, r2: 6, c2: 4 }]);
  });

  it('元のデータのシート：上に行を挿入すると範囲がずれ、データの途中なら広がる。列と見出しの行は断る', async () => {
    const bytes = await source();
    const ref = async (b: Uint8Array) => /<worksheetSource ref="([^"]*)"/.exec((await text(b, 'xl/pivotCache/pivotCacheDefinition1.xml'))!)![1];
    expect(await ref(await applyStruct(bytes, { sheet: 'データ', axis: 'row', at: 1, n: 1 }))).toBe('A2:B6');
    expect(await ref(await applyStruct(bytes, { sheet: 'データ', axis: 'row', at: 3, n: 2 }))).toBe('A1:B7');
    expect(await ref(await applyStruct(bytes, { sheet: 'データ', axis: 'row', at: 3, n: -1 }))).toBe('A1:B4');
    await expect(applyStruct(bytes, { sheet: 'データ', axis: 'col', at: 2, n: 1 })).rejects.toThrow('ピボットテーブルの元のデータ（A1:B5）に交わる列の挿入はできません');
    await expect(applyStruct(bytes, { sheet: 'データ', axis: 'row', at: 1, n: -1 })).rejects.toThrow('見出しの行は削除できません');
    await expect(applyStruct(bytes, { sheet: 'データ', axis: 'row', at: 2, n: -4 })).rejects.toThrow('データ行をすべて削除することはできません');
    // 元のデータの右の列は自由に挿入できる
    expect(await ref(await applyStruct(bytes, { sheet: 'データ', axis: 'col', at: 4, n: 1 }))).toBe('A1:B5');
  });
});

describe('ピボットテーブルの中の編集', () => {
  async function open() {
    const t = { now: 1_800_000_000_000 };
    const root = new MemDir('share', () => t.now);
    await root.write('集計.xlsx', await source());
    const s = new Session({ dir: root, fileName: '集計.xlsx', id: 'a', name: 'A', now: () => t.now, sleep: async (ms) => void (t.now += ms) });
    await s.open();
    const blocked: string[] = [];
    s.onBlocked = (m) => blocked.push(m);
    const val = (row: number, col: number) => s.engine.value(s.workbook.sheet('集計')!, row, col).value;
    return { s, blocked, val };
  }
  const P = (row: number, col: number) => ({ sheet: '集計', row, col });

  it('範囲のセルの確定は断ってトーストの文を渡し、外のセルは確定する', async () => {
    const { s, blocked, val } = await open();
    await s.commit(P(4, 4), '99');
    expect(val(4, 4)).toBe(5);
    expect(blocked).toEqual(['ピボットテーブル「品名別」の中は編集できません（Excel で行ってください）']);
    await s.commit(P(7, 4), '99');
    expect(val(7, 4)).toBe(99);
    expect(blocked).toHaveLength(1);
  });

  it('まとめての確定（貼り付け・Delete）は範囲のセルだけ除き、断りは1回', async () => {
    const { s, blocked, val } = await open();
    await s.commitMany([
      { pos: P(2, 3), input: 'x' },
      { pos: P(3, 3), input: 'y' },
      { pos: P(4, 3), input: 'z' },
    ]);
    expect(val(2, 3)).toBe('x');
    expect(val(3, 3)).toBe('行ラベル');
    expect(val(4, 3)).toBe('りんご');
    expect(blocked).toHaveLength(1);
  });

  it('範囲に重なる結合は断る', async () => {
    const { s, blocked } = await open();
    await s.setMerges([{ sheet: '集計', range: 'B2:C3', on: true }]);
    expect(s.workbook.sheet('集計')!.merges ?? []).toEqual([]);
    expect(blocked).toEqual(['ピボットテーブル「品名別」の中は編集できません（Excel で行ってください）']);
  });
});

describe('save 方式で、相手がピボットを広げたとき', () => {
  it('保存で当て直す自分の値・結合のうち、相手のピボットに重なるものは書かずに知らせる', async () => {
    const t = { now: 1_800_000_000_000 };
    const root = new MemDir('share', () => t.now);
    await root.write('集計.xlsx', await source({ ref: 'C3:D5' }));
    const s = new MergeSession({ dir: root, fileName: '集計.xlsx', id: 'a', name: 'A', now: () => t.now, sleep: async (ms) => void (t.now += ms) });
    await s.open();
    const blocked: string[] = [];
    s.onBlocked = (m) => blocked.push(m);
    await s.commit({ sheet: '集計', row: 7, col: 4 }, '99');
    await s.commit({ sheet: '集計', row: 2, col: 1 }, '外の値');
    await s.setMerges([{ sheet: '集計', range: 'C8:D8', on: true }]);
    expect(blocked).toEqual([]);
    // 別の人が Excel でピボットを C3:D8 に広げて保存した
    t.now += 2000;
    await root.write('集計.xlsx', await source({ ref: 'C3:D8' }));
    t.now += 2000;
    const res = await s.save();
    expect(res.ok, JSON.stringify(res)).toBe(true);
    expect(blocked).toEqual(['ピボットテーブル「品名別」の中は編集できません（Excel で行ってください）']);
    const saved = (await readXlsx('集計.xlsx', (await root.read('集計.xlsx'))!.bytes)).wb.sheet('集計')!;
    expect(saved.get(7, 4)?.v ?? null).toBe(null);
    expect(saved.merges ?? []).toEqual([]);
    expect(saved.get(2, 1)?.v).toBe('外の値');
  });
});
