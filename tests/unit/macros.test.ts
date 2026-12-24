import JSZip from 'jszip';
import { beforeAll, describe, expect, it } from 'vitest';
// @ts-expect-error 型の無い .mjs
import { macroBase } from '../../scripts/excel-compat/make-macro-base.mjs';
import { findIssues } from '../../src/core/readonlyParts';
import { applyStruct } from '../../src/core/structure';
import { applyCells, readXlsx, writeXlsx } from '../../src/core/xlsxio';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MS = 'http://schemas.microsoft.com/office/2006/relationships';
const MACRO_CT = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const VML = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="b" o:spid="_x0000_s1025"><x:ClientData ObjectType="Drop"><x:Anchor>1, 0, 3, 0, 3, 0, 4, 0</x:Anchor><x:FmlaRange>一覧!$A$2:$A$4</x:FmlaRange></x:ClientData></v:shape></xml>`;
const CTRL = `${HEAD}<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Drop" fmlaLink="$D$1" fmlaRange="一覧!$A$2:$A$4"/>`;

const text = (zip: JSZip, p: string) => zip.file(p)!.async('string');
const edit = async (zip: JSZip, p: string, f: (s: string) => string) => {
  const a = await text(zip, p);
  const b = f(a);
  expect(b, p).not.toBe(a);
  zip.file(p, b);
};
const bytes = async (zip: JSZip) => new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));

/** VBA・署名・リボン・コード名と、「操作」シートのボタン（一覧を指すドロップダウン）、「一覧」シートのあるブック */
async function source(change?: (zip: JSZip) => Promise<void> | void): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await macroBase());
  await edit(zip, 'xl/workbook.xml', (s) => s.replace('</sheets>', '<sheet name="一覧" sheetId="2" r:id="rId3"/></sheets>'));
  await edit(zip, 'xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId3" Type="${R}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`));
  await edit(zip, '_rels/.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId9" Type="${MS}/ui/extensibility" Target="customUI/customUI.xml"/></Relationships>`));
  zip.file('customUI/customUI.xml', '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui"/>');
  zip.file('xl/_rels/vbaProject.bin.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${MS}/vbaProjectSignature" Target="vbaProjectSignature.bin"/></Relationships>`);
  zip.file('xl/vbaProjectSignature.bin', new Uint8Array([9, 8, 7]));
  zip.file('xl/worksheets/sheet2.xml', `${HEAD}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr codeName="一&amp;覧"><tabColor rgb="FFFF0000"/></sheetPr><sheetData><row r="2"><c r="A2"><v>1</v></c></row></sheetData></worksheet>`);
  zip.file(
    'xl/worksheets/sheet1.xml',
    `${HEAD}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:rr="${R}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:mc="${MC}"><sheetPr codeName="Sheet1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><legacyDrawing rr:id="rId7"/><mc:AlternateContent><mc:Choice Requires="x14"><controls><control shapeId="1025" rr:id="rId8" name="b"><controlPr linkedCell="$D$1" listFillRange="一覧!$A$2:$A$4"/></control></controls></mc:Choice></mc:AlternateContent></worksheet>`,
  );
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="${R}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId8" Type="${R}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>`);
  zip.file('xl/drawings/vmlDrawing1.vml', VML);
  zip.file('xl/ctrlProps/ctrlProp1.xml', CTRL);
  await edit(zip, '[Content_Types].xml', (s) =>
    s
      .replace('</Types>', '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/><Override PartName="/xl/ctrlProps/ctrlProp1.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'),
  );
  await change?.(zip);
  return bytes(zip);
}

describe('マクロとボタンの書き戻し', () => {
  let src: Uint8Array;
  let out: JSZip;
  beforeAll(async () => {
    src = await source();
    const loaded = await readXlsx('a.xlsm', src);
    expect(loaded.readOnlyReasons).toEqual([]);
    loaded.wb.sheet('操作')!.set(1, 1, { v: 5 });
    applyCells(loaded, [{ sheet: '操作', row: 1, col: 1 }], () => null);
    // 2回保存しても崩れない
    out = await JSZip.loadAsync(await writeXlsx(await readXlsx('a.xlsm', await writeXlsx(loaded))));
  });

  it('VBA・署名・リボンが元のまま残り、ブックの種類も .xlsm のまま', async () => {
    const orig = await JSZip.loadAsync(src);
    for (const p of ['xl/vbaProject.bin', 'xl/vbaProjectSignature.bin', 'customUI/customUI.xml']) expect(await out.file(p)!.async('base64'), p).toBe(await orig.file(p)!.async('base64'));
    expect(await text(out, 'xl/_rels/workbook.xml.rels')).toContain(`Type="${MS}/vbaProject" Target="vbaProject.bin"`);
    expect(await text(out, 'xl/_rels/vbaProject.bin.rels')).toContain('Target="vbaProjectSignature.bin"');
    expect(await text(out, '_rels/.rels')).toContain('Target="customUI/customUI.xml"');
    const ct = await text(out, '[Content_Types].xml');
    expect(ct.match(new RegExp(`PartName="/xl/workbook.xml" ContentType="${MACRO_CT.replace(/[.+]/g, '\\$&')}"`, 'g'))).toHaveLength(1);
    expect(ct).toContain('<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>');
  });

  it('コード名が残る（sheetPr がある・無いのどちらでも）', async () => {
    expect(await text(out, 'xl/workbook.xml')).toMatch(/<workbookPr\b[^>]*codeName="ThisWorkbook"/);
    expect(await text(out, 'xl/worksheets/sheet1.xml')).toMatch(/<worksheet\b[^>]*><sheetPr codeName="Sheet1"\/>/);
    const s2 = await text(out, 'xl/worksheets/sheet2.xml');
    expect(s2).toMatch(/<sheetPr codeName="一&amp;覧"><tabColor/);
    expect(s2.match(/<sheetPr\b/g)).toHaveLength(1);
  });

  it('ボタンは controls・ctrlProps・vml が揃って残り、rId がつながっている', async () => {
    const xml = await text(out, 'xl/worksheets/sheet1.xml');
    const rels = await text(out, 'xl/worksheets/_rels/sheet1.xml.rels');
    const target = (id: string) => new RegExp(`Id="${id}"[^>]*Target="\\.\\./([^"]*)"`).exec(rels)?.[1];
    expect(await text(out, `xl/${target(/<control\b[^>]*\srr:id="([^"]*)"/.exec(xml)![1])}`)).toBe(CTRL);
    expect(await text(out, `xl/${target(/<legacyDrawing [^>]*:id="([^"]*)"/.exec(xml)![1])}`)).toBe(VML);
    expect(xml.indexOf('<legacyDrawing')).toBeLessThan(xml.indexOf('<controls>'));
    expect(xml.match(/<controls>/g)).toHaveLength(1);
    // 取り出した要素だけで名前空間が読める
    expect(/<mc:AlternateContent\b[^>]*>/.exec(xml)![0]).toContain(`xmlns:rr="${R}"`);
  });

  it('ほかのシートの行を挿入すると、ボタンが指すセルもずれる。ボタンのあるシートの操作は断る', async () => {
    const now = await bytes(out);
    const zip = await JSZip.loadAsync(await applyStruct(now, { sheet: '一覧', axis: 'row', at: 1, n: 2 }));
    expect(await text(zip, 'xl/ctrlProps/ctrlProp1.xml')).toContain('fmlaLink="$D$1" fmlaRange="一覧!$A$4:$A$6"');
    expect(await text(zip, 'xl/worksheets/sheet1.xml')).toContain('linkedCell="$D$1" listFillRange="一覧!$A$4:$A$6"');
    const vml = Object.keys(zip.files).find((n) => n.endsWith('.vml'))!;
    expect(await text(zip, vml)).toContain('<x:FmlaRange>一覧!$A$4:$A$6</x:FmlaRange>');
    await expect(applyStruct(now, { sheet: '操作', axis: 'row', at: 1, n: 1 })).rejects.toThrow('ボタンなど');
  });
});

describe('マクロとボタンの読み取り専用の判定', () => {
  it('拡張子の .bin がほかの種類で決まっていても、VBA の種類を間違えない', async () => {
    const src = await source((z) => edit(z, '[Content_Types].xml', (s) => s.replace('<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>', '<Default Extension="bin" ContentType="application/vnd.ms-office.activeX"/><Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>')));
    const zip = await JSZip.loadAsync(await writeXlsx(await readXlsx('a.xlsm', src)));
    expect(await text(zip, '[Content_Types].xml')).toContain('PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"');
  });

  it('Excel 4.0 のマクロシートがあれば読み取り専用（除いたファイルも作れない）', async () => {
    const src = await source(async (z) => {
      await edit(z, 'xl/workbook.xml', (s) => s.replace('</sheets>', '<sheet name="Macro1" sheetId="3" r:id="rId4"/></sheets>'));
      await edit(z, 'xl/_rels/workbook.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId4" Type="${MS}/xlMacrosheet" Target="macrosheets/sheet1.xml"/></Relationships>`));
      z.file('xl/macrosheets/sheet1.xml', `${HEAD}<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/>`);
    });
    const issues = await findIssues('a.xlsm', src);
    expect(issues.map((i) => [i.kind, i.where, i.removable])).toEqual([['macro', ['マクロシート「Macro1」'], false]]);
    expect((await readXlsx('a.xlsm', src)).readOnlyReasons.join()).toContain('マクロシート「Macro1」');
  });

  it('ボタンの部品が欠けていれば読み取り専用', async () => {
    const src = await source((z) => void z.remove('xl/ctrlProps/ctrlProp1.xml'));
    expect((await findIssues('a.xlsm', src)).map((i) => [i.kind, i.where, i.removable])).toEqual([['control', ['シート「操作」のボタンなど'], false]]);
    expect((await readXlsx('a.xlsm', src)).readOnlyReasons).toHaveLength(1);
  });

  it('マクロの無い .xlsm は、種類だけを保って書き戻せる', async () => {
    const src = await source((z) => {
      z.remove('xl/vbaProject.bin');
      z.remove('xl/_rels/vbaProject.bin.rels');
      z.remove('xl/vbaProjectSignature.bin');
      return edit(z, 'xl/_rels/workbook.xml.rels', (s) => s.replace(/<Relationship [^>]*vbaProject\.bin"\/>/, ''));
    });
    const loaded = await readXlsx('a.xlsm', src);
    expect(loaded.readOnlyReasons).toEqual([]);
    expect(await text(await JSZip.loadAsync(await writeXlsx(loaded)), '[Content_Types].xml')).toContain(MACRO_CT);
  });
});

describe('保存で失われやすいもの', () => {
  const REL = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`;
  const relsDoc = (...items: string[]) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  const save = async (src: Uint8Array) => writeXlsx(await readXlsx('a.xlsm', src));
  const png = new Uint8Array([1, 2, 3, 4]);

  it('名前の定義は、定数・数式・マクロの名前・hidden も元のまま残る（行の挿入では参照だけずれる）', async () => {
    const names =
      '<definedName name="Dyn">OFFSET(一覧!$A$2,0,0,3,1)</definedName><definedName name="Rate" hidden="1">0.1</definedName>' +
      '<definedName name="Mac" function="1" vbProcedure="1"/><definedName name="_xlnm.Print_Area" localSheetId="1">一覧!$A$1:$B$4</definedName>';
    const src = await source((z) => edit(z, 'xl/workbook.xml', (s) => s.replace('</sheets>', `</sheets><definedNames>${names}</definedNames>`)));
    const saved = await save(src);
    const wb = await text(await JSZip.loadAsync(saved), 'xl/workbook.xml');
    expect(/<definedNames>(.*)<\/definedNames>/s.exec(wb)![1]).toBe(names);
    const moved = await save(await applyStruct(saved, { sheet: '一覧', axis: 'row', at: 1, n: 2 }));
    expect(await text(await JSZip.loadAsync(moved), 'xl/workbook.xml')).toContain('<definedName name="Dyn">OFFSET(一覧!$A$4,0,0,3,1)</definedName><definedName name="Rate" hidden="1">0.1</definedName>');
  });

  it('テーマの無いブックに、部品の無いテーマの参照を書かない', async () => {
    const zip = await JSZip.loadAsync(await save(await source()));
    expect(Object.keys(zip.files).some((n) => n.includes('theme'))).toBe(false);
    expect(await text(zip, 'xl/_rels/workbook.xml.rels')).not.toContain('theme');
    expect(await text(zip, '[Content_Types].xml')).not.toContain('theme');
  });

  it('2つのリボンや、1つの vml の2つの rId が同じ画像を指していても、どちらの rel も残る。何度保存しても画像は増えない', async () => {
    let bytes = await source(async (z) => {
      await edit(z, '_rels/.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId10" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>`));
      z.file('customUI/customUI14.xml', '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"/>');
      z.file('customUI/images/icon.png', png);
      for (const n of ['customUI', 'customUI14']) z.file(`customUI/_rels/${n}.xml.rels`, relsDoc(REL('i', 'image', 'images/icon.png')));
      z.file('xl/media/image1.png', png);
      z.file('xl/drawings/_rels/vmlDrawing1.vml.rels', relsDoc(REL('rId1', 'image', '../media/image1.png'), REL('rId2', 'image', '../media/image1.png')));
      await edit(z, '[Content_Types].xml', (s) => s.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'));
    });
    for (let i = 0; i < 3; i++) bytes = await save(bytes);
    const zip = await JSZip.loadAsync(bytes);
    for (const n of ['customUI', 'customUI14']) expect(await text(zip, `customUI/_rels/${n}.xml.rels`)).toContain('Target="images/icon.png"');
    const vmlRels = await text(zip, Object.keys(zip.files).find((n) => n.endsWith('.vml.rels'))!);
    expect(vmlRels.match(/<Relationship /g)).toHaveLength(2);
    expect(Object.keys(zip.files).filter((n) => /^xl\/media\/./.test(n))).toHaveLength(1);
  });

  it('図形の無い vml だけのシートは、行の挿入を断らない', async () => {
    const src = await source(async (z) => {
      z.file('xl/drawings/vmlDrawing1.vml', '<xml xmlns:v="urn:schemas-microsoft-com:vml"/>');
      await edit(z, 'xl/worksheets/sheet1.xml', (s) => s.replace(/<mc:AlternateContent>.*<\/mc:AlternateContent>/, ''));
    });
    await expect(applyStruct(await save(src), { sheet: '操作', axis: 'row', at: 1, n: 1 })).resolves.toBeTruthy();
  });

  it('ヘッダーの画像が残り、行の挿入も断らない', async () => {
    const src = await source(async (z) => {
      await edit(z, 'xl/worksheets/sheet2.xml', (s) => s.replace('<worksheet ', `<worksheet xmlns:r="${R}" `).replace('</worksheet>', '<headerFooter><oddHeader>&amp;L&amp;G</oddHeader></headerFooter><legacyDrawingHF r:id="rId1"/></worksheet>'));
      z.file('xl/worksheets/_rels/sheet2.xml.rels', relsDoc(REL('rId1', 'vmlDrawing', '../drawings/vmlDrawing2.vml')));
      z.file('xl/drawings/vmlDrawing2.vml', '<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="LH"><v:imagedata o:relid="rId1"/></v:shape></xml>');
      z.file('xl/drawings/_rels/vmlDrawing2.vml.rels', relsDoc(REL('rId1', 'image', '../media/image1.png')));
      z.file('xl/media/image1.png', png);
      await edit(z, '[Content_Types].xml', (s) => s.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'));
    });
    const bytes = await applyStruct(await save(src), { sheet: '一覧', axis: 'row', at: 1, n: 1 });
    const zip = await JSZip.loadAsync(await save(bytes));
    const id = /<legacyDrawingHF r:id="([^"]*)"\/>/.exec(await text(zip, 'xl/worksheets/sheet2.xml'))![1];
    const vml = new RegExp(`Id="${id}"[^>]*Target="\\.\\./([^"]*)"`).exec(await text(zip, 'xl/worksheets/_rels/sheet2.xml.rels'))![1];
    expect(await text(zip, `xl/${vml}`)).toContain('id="LH"');
    expect(await text(zip, `xl/${vml.replace('drawings/', 'drawings/_rels/')}.rels`)).toContain('image');
  });

  it.each(['my%20logo.png', 'Image1.png', '100%.png'])('ヘッダーの画像の名前が %s でも、画像を消さず、大文字小文字だけが違う名前も作らない', async (name) => {
    let bytes = await source(async (z) => {
      await edit(z, 'xl/worksheets/sheet2.xml', (s) => s.replace('<worksheet ', `<worksheet xmlns:r="${R}" `).replace('</worksheet>', '<legacyDrawingHF r:id="rId1"/></worksheet>'));
      z.file('xl/worksheets/_rels/sheet2.xml.rels', relsDoc(REL('rId1', 'vmlDrawing', '../drawings/vmlDrawing2.vml')));
      z.file('xl/drawings/vmlDrawing2.vml', '<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="LH"/></xml>');
      z.file('xl/drawings/_rels/vmlDrawing2.vml.rels', relsDoc(REL('rId1', 'image', `../media/${name}`)));
      z.file(`xl/media/${name}`, png);
      await edit(z, '[Content_Types].xml', (s) => s.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'));
    });
    for (let i = 0; i < 2; i++) bytes = await save(bytes);
    const zip = await JSZip.loadAsync(bytes);
    const media = Object.keys(zip.files).filter((n) => /^xl\/media\/./.test(n));
    expect(media).toHaveLength(1);
    expect(await text(zip, Object.keys(zip.files).find((n) => n.endsWith('.vml.rels') && n.includes('Drawing2'))!)).toContain(`Target="../media/${media[0].slice(9)}"`);
  });

  it('リボンの部品は、名前の大文字小文字が違っても残す。無ければ読み取り専用', async () => {
    const zip = await JSZip.loadAsync(await save(await source((z) => {
      z.remove('customUI/customUI.xml');
      z.file('customUI/CustomUI.xml', '<customUI/>');
    })));
    expect(await text(zip, '_rels/.rels')).toContain('Target="customUI/CustomUI.xml"');
    const lost = await readXlsx('a.xlsm', await source((z) => void z.remove('customUI/customUI.xml')));
    expect(lost.readOnlyReasons.join()).toContain('リボンの部品が欠けている');
  });

  it('ボタンが指すセルを読む', async () => {
    const { wb } = await readXlsx('a.xlsm', await source());
    expect(new Set(wb.controlRefs!.map((r) => `${r.sheet}:${r.formula}`))).toEqual(new Set(['操作:$D$1', '操作:一覧!$A$2:$A$4']));
  });
});
