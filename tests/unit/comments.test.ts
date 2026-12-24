import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyCells, readXlsx, writeXlsx } from '../../src/core/xlsxio';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const COMMENTS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">' +
  '<authors><author>山田</author><author>tc={11111111-2222-3333-4444-555555555555}</author></authors><commentList>' +
  '<comment ref="A1" authorId="0" shapeId="0" xr:uid="{4EBE7357-5ADD-4FBC-8550-00F9D6BB3899}"><text><r><t>値ありのメモ</t></r></text></comment>' +
  '<comment ref="C3" authorId="0" shapeId="0" xr:uid="{44BC3BFB-57DA-4EC9-AC80-E9D15E139CF2}"><text><r><t>空のセルのメモ</t></r></text></comment>' +
  '<comment ref="D4" authorId="1" shapeId="0" xr:uid="{11111111-2222-3333-4444-555555555555}"><text><t>[スレッド形式のコメント]</t></text></comment>' +
  '</commentList></comments>';
const VML =
  '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
  '<v:shape id="_x0000_s1025" style="position:absolute;margin-left:65.25pt;width:96pt;height:59.25pt"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 0, 2, 2, 71, 3, 6</x:Anchor><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>' +
  '<v:shape id="_x0000_s1026" style="position:absolute;margin-left:173.25pt;width:96pt;height:59.25pt"><x:ClientData ObjectType="Note"><x:Anchor>3, 15, 1, 2, 4, 71, 5, 6</x:Anchor><x:Row>2</x:Row><x:Column>2</x:Column></x:ClientData></v:shape>' +
  '</xml>';
const THREADED =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="D4" dT="2026-12-01T00:00:00.00" personId="{AAAAAAAA-0000-0000-0000-000000000001}" id="{11111111-2222-3333-4444-555555555555}"><text>スレッドの本文</text></threadedComment></ThreadedComments>';
const PERSONS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="山田" id="{AAAAAAAA-0000-0000-0000-000000000001}" userId="yamada" providerId="None"/></personList>';

/** Excel が書く形のメモ（値の無いセル C3 のメモ・スレッド形式のコメント付き）を持つブック */
async function source(threaded: boolean, opt: { noValue?: boolean; vml?: string } = {}): Promise<Uint8Array> {
  const book = new ExcelJS.Workbook();
  const ws = book.addWorksheet('メモ');
  ws.getCell(opt.noValue ? 'Z9' : 'A1').value = '値';
  book.addWorksheet('別').getCell('A1').value = 1;
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const sheet = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(sheet)!.async('string');
  zip.file(sheet, xml.replace('</worksheet>', `<legacyDrawing xmlns:r="${R}" r:id="rId91"/></worksheet>`));
  const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels';
  const old = (await zip.file(relsPath)?.async('string')) ?? '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  const add =
    `<Relationship Id="rId92" Type="${R}/comments" Target="../comments1.xml"/>` +
    `<Relationship Id="rId91" Type="${R}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>` +
    (threaded ? '<Relationship Id="rId93" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>' : '');
  zip.file(relsPath, old.replace('</Relationships>', `${add}</Relationships>`));
  zip.file('xl/comments1.xml', COMMENTS);
  zip.file('xl/drawings/vmlDrawing1.vml', opt.vml ?? VML);
  let ct = await zip.file('[Content_Types].xml')!.async('string');
  ct = ct.replace(
    '</Types>',
    '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>',
  );
  if (!/Extension="vml"/.test(ct)) ct = ct.replace('</Types>', '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>');
  if (threaded) {
    zip.file('xl/threadedComments/threadedComment1.xml', THREADED);
    zip.file('xl/persons/person.xml', PERSONS);
    ct = ct.replace(
      '</Types>',
      '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>' +
        '<Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/></Types>',
    );
    const wbRels = 'xl/_rels/workbook.xml.rels';
    const w = await zip.file(wbRels)!.async('string');
    zip.file(wbRels, w.replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>'));
  }
  zip.file('[Content_Types].xml', ct);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
}

async function partOf(zip: JSZip, sheetPath: string, kind: string): Promise<string | undefined> {
  const rels = (await zip.file(sheetPath.replace(/([^/]+)$/, '_rels/$1.rels'))?.async('string')) ?? '';
  const m = new RegExp(`<Relationship [^>]*Type="[^"]*/${kind}"[^>]*Target="([^"]*)"`).exec(rels) ?? new RegExp(`<Relationship [^>]*Target="([^"]*)"[^>]*Type="[^"]*/${kind}"`).exec(rels);
  if (!m) return undefined;
  const parts = sheetPath.split('/').slice(0, -1);
  for (const p of m[1].split('/')) p === '..' ? parts.pop() : parts.push(p);
  return parts.join('/');
}

describe('メモ（コメント）の書き戻し', () => {
  it('値の無いセルのメモ・作成者・xr:uid・吹き出しの vml を元のまま残す（セルを書き換えても）', async () => {
    const loaded = await readXlsx('m.xlsx', await source(false));
    loaded.wb.sheet('メモ')!.set(1, 1, { v: '変えた' });
    loaded.wb.sheet('メモ')!.set(3, 3, { v: '空に書いた' });
    applyCells(loaded, [{ sheet: 'メモ', row: 1, col: 1 }, { sheet: 'メモ', row: 3, col: 3 }], () => null);
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    const sheet = 'xl/worksheets/sheet1.xml';
    const comments = await partOf(zip, sheet, 'comments');
    expect(await zip.file(comments!)!.async('string')).toBe(COMMENTS);
    const vml = await partOf(zip, sheet, 'vmlDrawing');
    expect(await zip.file(vml!)!.async('string')).toBe(VML);
    // legacyDrawing は vml の rel を指し、メモの部品は1組だけ
    const xml = await zip.file(sheet)!.async('string');
    const rid = /<legacyDrawing [^>]*r:id="([^"]*)"/.exec(xml)?.[1];
    const rels = await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string');
    expect(rels).toMatch(new RegExp(`Id="${rid}"[^>]*vmlDrawing`));
    expect((xml.match(/<legacyDrawing\b/g) ?? []).length).toBe(1);
    expect(Object.keys(zip.files).filter((n) => /comments\d*\.xml$|\.vml$/.test(n))).toHaveLength(2);
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct).toContain(`PartName="/${comments}"`);
    expect(ct).toMatch(/Extension="vml"/);
    // 値は書き換わっている
    const again = await readXlsx('m.xlsx', await zip.generateAsync({ type: 'uint8array' }));
    expect(again.wb.sheet('メモ')!.get(3, 3)?.v).toBe('空に書いた');
    // 2回目の保存でも崩れない
    const zip2 = await JSZip.loadAsync(await writeXlsx(again));
    expect(await zip2.file((await partOf(zip2, sheet, 'comments'))!)!.async('string')).toBe(COMMENTS);
  });

  it('スレッド形式のコメントと persons も残す', async () => {
    const loaded = await readXlsx('m.xlsx', await source(true));
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    const tc = await partOf(zip, 'xl/worksheets/sheet1.xml', 'threadedComment');
    expect(await zip.file(tc!)!.async('string')).toBe(THREADED);
    const wbRels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
    const target = /Type="[^"]*\/person" Target="([^"]*)"/.exec(wbRels)?.[1];
    expect(await zip.file(`xl/${target}`)!.async('string')).toBe(PERSONS);
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct).toContain('application/vnd.ms-excel.threadedcomments+xml');
    expect(ct).toContain('application/vnd.ms-excel.person+xml');
  });

  it('値のあるセルにメモが無く ExcelJS がメモを書かないシートでも、元のメモと legacyDrawing を戻す', async () => {
    const loaded = await readXlsx('m.xlsx', await source(false, { noValue: true }));
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    const sheet = 'xl/worksheets/sheet1.xml';
    expect(await zip.file((await partOf(zip, sheet, 'comments'))!)!.async('string')).toBe(COMMENTS);
    expect(await zip.file((await partOf(zip, sheet, 'vmlDrawing'))!)!.async('string')).toBe(VML);
    const xml = await zip.file(sheet)!.async('string');
    expect(xml).toMatch(/<legacyDrawing r:id="rId\d+"\/>/);
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct).toMatch(/Extension="vml"/);
  });

  it('メモと同じ vml に入っているフォーム コントロールも、元の vml のまま戻す', async () => {
    const box =
      '<v:shape id="_x0000_s2049" style="position:absolute"/>' +
      '<v:shape id="_x0000_s2050" style="position:absolute"><x:ClientData ObjectType="Checkbox"><x:Anchor>5, 0, 5, 0, 6, 0, 6, 0</x:Anchor></x:ClientData></v:shape>';
    const vml = VML.replace('</xml>', `${box}</xml>`);
    const loaded = await readXlsx('m.xlsx', await source(false, { vml }));
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    expect(await zip.file((await partOf(zip, 'xl/worksheets/sheet1.xml', 'vmlDrawing'))!)!.async('string')).toBe(vml);
  });

  it('メモの無いブックはそのまま', async () => {
    const book = new ExcelJS.Workbook();
    book.addWorksheet('a').getCell('A1').value = 1;
    const loaded = await readXlsx('n.xlsx', new Uint8Array(await book.xlsx.writeBuffer()));
    expect(loaded.comments).toBeUndefined();
    const zip = await JSZip.loadAsync(await writeXlsx(loaded));
    expect(Object.keys(zip.files).some((n) => /comment|vml/i.test(n))).toBe(false);
  });
});
