import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { findIssues } from '../../src/core/readonlyParts';
import { applyCells, readXlsx, writeXlsx } from '../../src/core/xlsxio';

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const MSR = 'http://schemas.microsoft.com/office/2007/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** Excel が書く形のテーブル用スライサーのキャッシュ */
const CACHE = (o: { tableId?: string; olap?: boolean } = {}) =>
  `${HEAD}<slicerCacheDefinition xmlns="${X14}" xmlns:x="${MAIN}" name="スライサー_区分" sourceName="区分">` +
  (o.olap
    ? '<data><olap pivotCacheId="1"><levels count="0"/></olap></data>'
    : `<extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="${X15}"><x15:tableSlicerCache tableId="${o.tableId ?? '1'}" column="1"/></x:ext></extLst>`) +
  '</slicerCacheDefinition>';

/** 表（A1:B3 にテーブル「区分表」）に、区分の列のスライサーを付けたブック */
/** rootNs：ext の中の接頭辞をルートでだけ宣言する（Excel 以外のソフトが書く形）。workbook は x15、worksheet は x14 */
async function source(o: { tableId?: string; olap?: boolean; style?: string; dropCache?: boolean; rootNs?: boolean } = {}): Promise<Uint8Array> {
  const x15 = o.rootNs ? '' : ` xmlns:x15="${X15}"`;
  const x14 = o.rootNs ? '' : ` xmlns:x14="${X14}"`;
  // ExcelJS の workbook のルートは x15 を宣言済み
  const root = (s: string, tag: string, p: string, ns: string) =>
    o.rootNs && !s.includes(`xmlns:${p}="${ns}"`) ? s.replace(new RegExp(`<${tag}(?=[\\s>])`), `<${tag} xmlns:${p}="${ns}"`) : s;
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet('表');
  ws.addTable({ name: '区分表', ref: 'A1', headerRow: true, columns: [{ name: '区分' }, { name: '件数' }], rows: [['甲', 1], ['乙', 2]] });
  const zip = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  const edit = async (p: string, f: (s: string) => string) => zip.file(p, f((await zip.file(p)!.async('string'))));
  // ExcelJS のテーブルの id を 1 にそろえる
  const tpart = Object.keys(zip.files).find((n) => /^xl\/tables\/.+\.xml$/.test(n))!;
  await edit(tpart, (s) => s.replace(/(<table\b[^>]*\sid=")\d+"/, '$11"'));
  if (!o.dropCache) zip.file('xl/slicerCaches/slicerCache1.xml', CACHE(o));
  zip.file('xl/slicers/slicer1.xml', `${HEAD}<slicers xmlns="${X14}"><slicer name="区分" cache="スライサー_区分" caption="区分" rowHeight="257175"${o.style ? ` style="${o.style}"` : ''}/></slicers>`);
  await edit('xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId90" Type="${MSR}/slicerCache" Target="slicerCaches/slicerCache1.xml"/></Relationships>`));
  await edit('xl/workbook.xml', (s) =>
    root(s, 'workbook', 'x15', X15)
      .replace(/<definedNames\s*\/>|(?=<calcPr)/, '<definedNames><definedName name="スライサー_区分">#N/A</definedName></definedNames>')
      .replace('</workbook>', `<extLst><ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}"${x15}><x15:slicerCaches xmlns:x14="${X14}"><x14:slicerCache r:id="rId90"/></x15:slicerCaches></ext></extLst></workbook>`),
  );
  const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels';
  await edit(relsPath, (s) => s.replace('</Relationships>', `<Relationship Id="rId91" Type="${MSR}/slicer" Target="../slicers/slicer1.xml"/></Relationships>`));
  await edit('xl/worksheets/sheet1.xml', (s) =>
    root(s, 'worksheet', 'x14', X14).replace('</worksheet>', `<extLst><ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}"${x15}><x14:slicerList${x14}><x14:slicer r:id="rId91"/></x14:slicerList></ext></extLst></worksheet>`),
  );
  await edit('[Content_Types].xml', (s) =>
    s.replace(
      '</Types>',
      `<Override PartName="/xl/slicerCaches/slicerCache1.xml" ContentType="application/vnd.ms-excel.slicerCache+xml"/><Override PartName="/xl/slicers/slicer1.xml" ContentType="application/vnd.ms-excel.slicer+xml"/></Types>`,
    ),
  );
  return zip.generateAsync({ type: 'uint8array' });
}

/** rels の中で type の関係が指す部品の XML（owner からの相対を解く） */
async function target(zip: JSZip, rels: string, type: string, base: string) {
  const t = new RegExp(`Type="${MSR}/${type}" Target="([^"]*)"`).exec(rels)?.[1];
  if (!t) return undefined;
  const parts = `${base}/${t}`.split('/');
  const out: string[] = [];
  for (const p of parts) p === '..' ? out.pop() : out.push(p);
  return zip.file(out.join('/'))?.async('string');
}

describe('スライサーの読み込みと書き戻し', () => {
  it('読み取り専用にせず、部品・rels・extLst・名前を書き戻す', async () => {
    const src = await source();
    const loaded = await readXlsx('a.xlsx', src);
    expect(loaded.readOnlyReasons).toEqual([]);
    expect(await findIssues('a.xlsx', src)).toEqual([]);

    const out = await writeXlsx(loaded);
    const zip = await JSZip.loadAsync(out);
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    const wbRels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
    expect(wb).toContain('<definedName name="スライサー_区分">#N/A</definedName>');
    const cacheId = /<x14:slicerCache r:id="([^"]+)"\/>/.exec(wb)?.[1];
    expect(cacheId).toBeTruthy();
    expect(wbRels).toContain(`Id="${cacheId}" Type="${MSR}/slicerCache"`);
    expect(await target(zip, wbRels, 'slicerCache', 'xl')).toContain('<x15:tableSlicerCache tableId="1" column="1"/>');

    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    const sheetRels = await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string');
    const sid = /<x14:slicer r:id="([^"]+)"\/>/.exec(sheet)?.[1];
    expect(sid).toBeTruthy();
    expect(sheetRels).toContain(`Id="${sid}" Type="${MSR}/slicer"`);
    expect(await target(zip, sheetRels, 'slicer', 'xl/worksheets')).toContain('cache="スライサー_区分"');
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct).toContain('application/vnd.ms-excel.slicerCache+xml');
    expect(ct).toContain('application/vnd.ms-excel.slicer+xml');

    // 書き戻したファイルをもう一度読んでも読み取り専用にならず、同じ形で書ける
    const again = await readXlsx('a.xlsx', out);
    expect(again.readOnlyReasons).toEqual([]);
    const out2 = await JSZip.loadAsync(await writeXlsx(again));
    expect(Object.keys(out2.files).filter((n) => /^xl\/slicer/i.test(n) && !out2.files[n].dir).sort()).toEqual(['xl/slicerCaches/slicerCache1.xml', 'xl/slicers/slicer1.xml']);
  });

  it('見出しのセルを書き換えたら、テーブル用スライサーの sourceName も新しい列名にする', async () => {
    const loaded = await readXlsx('a.xlsx', await source());
    const zip0 = await JSZip.loadAsync(await writeXlsx(loaded));
    expect(await target(zip0, await zip0.file('xl/_rels/workbook.xml.rels')!.async('string'), 'slicerCache', 'xl')).toContain('sourceName="区分"');

    loaded.wb.sheet('表')!.set(1, 1, { v: '分類&種別' });
    applyCells(loaded, [{ sheet: '表', row: 1, col: 1 }], () => null);
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    const cache = await target(zip, await zip.file('xl/_rels/workbook.xml.rels')!.async('string'), 'slicerCache', 'xl');
    expect(cache).toContain('sourceName="分類&amp;種別"');
    expect(cache).toContain('name="スライサー_区分"');
  });

  it('ext の中の接頭辞をルートでだけ宣言していても、ext に宣言を書き写して書き戻す', async () => {
    const loaded = await readXlsx('a.xlsx', await source({ rootNs: true }));
    expect(loaded.readOnlyReasons).toEqual([]);
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    const extTag = (xml: string, uri: string) => xml.match(/<ext\b[^>]*>/g)?.find((t) => t.includes(uri));
    expect(extTag(wb, '{46BE6895-7355-4a93-B00E-2C351335B9C9}')).toContain(`xmlns:x15="${X15}"`);
    expect(extTag(sheet, '{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}')).toContain(`xmlns:x14="${X14}"`);
  });

  const cases: [string, Parameters<typeof source>[0], string][] = [
    ['データモデル（OLAP）', { olap: true }, 'スライサー「スライサー_区分」（データモデルのデータ）'],
    ['つながるテーブルが無い', { tableId: '9' }, 'スライサー「スライサー_区分」（つながるテーブルの列が無い）'],
    ['独自のスタイル', { style: '私のスライサー' }, 'シート「表」のスライサー「区分」（独自のスタイル）'],
    ['キャッシュの部品が欠けている', { dropCache: true }, 'ブック全体（スライサーの部品が欠けている）'],
  ];
  for (const [title, opts, reason] of cases) {
    it(`書き戻せない形は読み取り専用にする：${title}`, async () => {
      const src = await source(opts);
      const loaded = await readXlsx('a.xlsx', src);
      expect(loaded.readOnlyReasons.length).toBeGreaterThan(0);
      expect(loaded.slicers?.unsupported).toContain(reason);
      expect((await findIssues('a.xlsx', src)).some((i) => i.kind === 'slicer')).toBe(true);
    });
  }
});
