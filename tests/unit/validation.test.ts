import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyCells, readXlsx, writeXlsx } from '../../src/core/xlsxio';
import {
  cleanRule,
  listItems,
  listSource,
  literalFormula,
  parseSqref,
  putRule,
  putValidations,
  readValidations,
  refFormula,
  ruleAt,
  rulesForRange,
  subtractRect,
  sqrefText,
  type Validation,
} from '../../src/core/validation';

/** Excel（COM）で作ったシートと同じ形の規則 */
const MAIN = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D2" xr:uid="{87C61090-4B28-4F19-AD46-90DB4177ADAA}"><formula1>"はい,いいえ"</formula1></dataValidation></dataValidations>';
const EXT =
  '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="2" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" xr:uid="{5A3E9067-5274-42D4-857E-EFB3BB863C81}"><x14:formula1><xm:f>マスタ!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B2:B10</xm:sqref></x14:dataValidation><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" xr:uid="{8093E71F-E03E-42D4-BC4C-0075D33EBC95}"><x14:formula1><xm:f>マスタ!$A:$A</xm:f></x14:formula1><xm:sqref>E1:E1048576</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>';
const SHEET = (body: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><sheetData/>${body}</worksheet>`;

/** ExcelJS で作ったブックの「データ」シートに、Excel と同じ形の規則を入れる */
async function excelLike(): Promise<Uint8Array> {
  const book = new ExcelJS.Workbook();
  const d = book.addWorksheet('データ');
  d.getCell('A1').value = '地域';
  const m = book.addWorksheet('マスタ');
  ['東京', '大阪', '名古屋'].forEach((v, i) => (m.getCell(i + 1, 1).value = v));
  const zip = await JSZip.loadAsync((await book.xlsx.writeBuffer()) as ArrayBuffer);
  const p = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(p)!.async('string');
  zip.file(p, xml.replace(/<pageMargins/, `${MAIN}<pageMargins`).replace('</worksheet>', `${EXT}</worksheet>`));
  return zip.generateAsync({ type: 'uint8array' });
}

describe('範囲', () => {
  it('sqref を読み書きする（1セルは A1 の形）', () => {
    expect(parseSqref('B2:B10 D2 $E$1')).toEqual([
      { r1: 2, c1: 2, r2: 10, c2: 2 },
      { r1: 2, c1: 4, r2: 2, c2: 4 },
      { r1: 1, c1: 5, r2: 1, c2: 5 },
    ]);
    expect(sqrefText(parseSqref('D2 b3:a1'))).toBe('D2 A1:B3');
  });
  it('範囲から範囲を引く', () => {
    const a = { r1: 1, c1: 1, r2: 3, c2: 3 };
    expect(subtractRect(a, { r1: 2, c1: 2, r2: 2, c2: 2 })).toEqual([
      { r1: 1, c1: 1, r2: 1, c2: 3 },
      { r1: 3, c1: 1, r2: 3, c2: 3 },
      { r1: 2, c1: 1, r2: 2, c2: 1 },
      { r1: 2, c1: 3, r2: 2, c2: 3 },
    ]);
    expect(subtractRect(a, { r1: 1, c1: 1, r2: 5, c2: 5 })).toEqual([]);
    expect(subtractRect(a, { r1: 9, c1: 9, r2: 9, c2: 9 })).toEqual([a]);
  });
});

describe('規則の当て方', () => {
  const list: Validation[] = [
    { id: 'n1', sqref: 'A1:A10', type: 'list', formula: '"a,b"' },
    { id: 'n2', sqref: 'A5', type: 'list', formula: '"c"' },
  ];
  it('重なっていたら後の規則', () => {
    expect(ruleAt(list, 5, 1)?.id).toBe('n2');
    expect(ruleAt(list, 6, 1)?.id).toBe('n1');
    expect(ruleAt(list, 1, 2)).toBeUndefined();
  });
  it('範囲に付けると、ほかの規則から範囲を引き、無くなった規則は消す', () => {
    const ch = rulesForRange(list, { r1: 4, c1: 1, r2: 6, c2: 1 }, { formula: '"x"', strict: true }, '{00000000-0000-4000-8000-000000000000}');
    expect(ch).toEqual([
      { id: 'n1', rule: { ...list[0], sqref: 'A1:A3 A7:A10' } },
      { id: 'n2', rule: null },
      { id: '{00000000-0000-4000-8000-000000000000}', rule: { id: '{00000000-0000-4000-8000-000000000000}', sqref: 'A4:A6', type: 'list', formula: '"x"', strict: true } },
    ]);
    expect(rulesForRange(list, { r1: 20, c1: 1, r2: 20, c2: 1 }, null)).toEqual([]);
  });
  it('置き換えても元の XML を引き継ぐ', () => {
    const l: Validation[] = [{ id: 'n1', sqref: 'A1', type: 'list', formula: '"a"', raw: '<x/>', rawSig: 's', ext: true }];
    putRule(l, 'n1', { id: 'n1', sqref: 'A2', type: 'list', formula: '"a"' }, 'S');
    expect(l[0]).toEqual({ id: 'n1', sqref: 'A2', type: 'list', formula: '"a"', raw: '<x/>', rawSig: 's', ext: true });
    putRule(l, 'n1', null, 'S');
    expect(l).toEqual([]);
  });
  it('記録の規則を確かめる', () => {
    expect(cleanRule({ sqref: 'a1:b2', type: 'list', formula: '"a"', strict: true, raw: '<bad/>' }, 'n1')).toEqual({ id: 'n1', sqref: 'A1:B2', type: 'list', formula: '"a"', strict: true });
    expect(cleanRule({ sqref: '', type: 'list' }, 'n1')).toBeUndefined();
    expect(cleanRule({ sqref: 'A1', type: 'evil' }, 'n1')).toBeUndefined();
    // XML に書けない文字（制御文字・対になっていないサロゲート）は弾く
    expect(cleanRule({ sqref: 'A1', type: 'list', formula: '"a\u0001"' }, 'n1')).toBeUndefined();
    expect(cleanRule({ sqref: 'A1', type: 'list', formula: '"a\uD800"' }, 'n1')).toBeUndefined();
    expect(cleanRule({ sqref: 'A1', type: 'list', formula: '"😀\t"' }, 'n1')?.formula).toBe('"😀\t"');
  });
  it('開いた後に足した規則は、届いた順によらず id の順に並ぶ', () => {
    const base = (): Validation[] => [{ id: '{F0000000-0000-4000-8000-000000000000}', sqref: 'Z1', type: 'list', formula: '"z"' }];
    const r = (id: string): Validation => ({ id, sqref: 'A1', type: 'list', formula: '"a"' });
    const a = '{A0000000-0000-4000-8000-000000000000}';
    const b = '{B0000000-0000-4000-8000-000000000000}';
    const l1 = base();
    putRule(l1, b, r(b), 'S');
    putRule(l1, a, r(a), 'S');
    const l2 = base();
    putRule(l2, a, r(a), 'S');
    putRule(l2, b, r(b), 'S');
    // ファイルにあった規則は先頭のまま、足した規則は id の順
    expect(l1.map((v) => v.id)).toEqual(['{F0000000-0000-4000-8000-000000000000}', a, b]);
    expect(l2.map((v) => v.id)).toEqual(l1.map((v) => v.id));
    expect(ruleAt(l1, 1, 1)?.id).toBe(b);
  });
  it('ファイルの規則を消してから戻すと、元の XML も戻る', () => {
    const l = readValidations(SHEET(MAIN), 'S');
    const id = l[0].id;
    const raw = l[0].raw;
    putRule(l, id, null, 'S');
    expect(l).toEqual([]);
    // 記録から届いた規則（raw は付かない）で戻す
    putRule(l, id, cleanRule({ sqref: 'D2:D3', type: 'list', formula: '"はい,いいえ"', strict: true }, id)!, 'S');
    expect(l[0].raw).toBe(raw);
    expect(putValidations(SHEET(''), l)).toContain('sqref="D2:D3" xr:uid="{87C61090-4B28-4F19-AD46-90DB4177ADAA}"><formula1>"はい,いいえ"</formula1>');
  });
});

describe('リストの項目', () => {
  const cells: Record<string, string> = { 'マスタ,1,1': '東京', 'マスタ,2,1': '', 'マスタ,3,1': '名古屋', "O'Neil,1,2": 'x' };
  const text = (s: string, r: number, c: number) => cells[`${s},${r},${c}`] ?? '';
  const size = (s: string) => (s === 'マスタ' ? { maxRow: 3, maxCol: 1 } : s === "O'Neil" ? { maxRow: 1, maxCol: 2 } : undefined);
  it('直接入力は , で分ける', () => {
    expect(listItems({ type: 'list', formula: '"はい, いいえ,""引用"""' }, 'S', text, size)).toEqual(['はい', 'いいえ', '"引用"']);
  });
  it('別シートの範囲・列全体を読み、空のセルは出さない', () => {
    expect(listItems({ type: 'list', formula: 'マスタ!$A$1:$A$3' }, 'S', text, size)).toEqual(['東京', '名古屋']);
    expect(listItems({ type: 'list', formula: 'マスタ!$A:$A' }, 'S', text, size)).toEqual(['東京', '名古屋']);
    expect(listItems({ type: 'list', formula: "'O''Neil'!$B$1" }, 'S', text, size)).toEqual(['x']);
  });
  it('項目の数に上限を付けられる', () => {
    expect(listItems({ type: 'list', formula: 'マスタ!$A:$A' }, 'S', text, size, 1)).toEqual(['東京']);
    expect(listItems({ type: 'list', formula: 'マスタ!$A:$A' }, 'S', text, size, Infinity)).toEqual(['東京', '名古屋']);
  });
  it('読めない式・無いシートは null', () => {
    expect(listItems({ type: 'list', formula: 'INDIRECT("A1")' }, 'S', text, size)).toBeNull();
    expect(listItems({ type: 'list', formula: '無い!$A$1' }, 'S', text, size)).toBeNull();
    expect(listItems({ type: 'whole', formula: '1' }, 'S', text, size)).toBeNull();
  });
  it('参照の式を作る・読む', () => {
    expect(refFormula('マスタ', { r1: 1, c1: 1, r2: 3, c2: 1 })).toBe('マスタ!$A$1:$A$3');
    expect(refFormula("O'Neil", { r1: 1, c1: 2, r2: 1, c2: 2 })).toBe("'O''Neil'!$B$1");
    expect(refFormula('A1', { r1: 1, c1: 1, r2: 1, c2: 1 })).toBe("'A1'!$A$1");
    // 全角空白・記号を含む名前は囲む
    expect(refFormula('売上　一覧', { r1: 1, c1: 1, r2: 1, c2: 1 })).toBe("'売上　一覧'!$A$1");
    expect(refFormula('売上(4月)', { r1: 1, c1: 1, r2: 1, c2: 1 })).toBe("'売上(4月)'!$A$1");
    expect(refFormula('Ｓｈｅｅｔ１', { r1: 1, c1: 1, r2: 1, c2: 1 })).toBe('Ｓｈｅｅｔ１!$A$1');
    expect(listSource('$A$1:$A$3', 'S')).toEqual({ sheet: 'S', rect: { r1: 1, c1: 1, r2: 3, c2: 1 } });
    expect(literalFormula(['a', ' b ', '', 'c,d', 'e"'])).toBe('"a,b,e"""');
  });
});

describe('XML の読み書き', () => {
  it('dataValidations と x14 を読む', () => {
    const l = readValidations(SHEET(MAIN + EXT), 'S');
    expect(l.map((v) => [v.id, v.sqref, v.formula, v.strict, !!v.ext])).toEqual([
      ['{87C61090-4B28-4F19-AD46-90DB4177ADAA}', 'D2', '"はい,いいえ"', true, false],
      ['{5A3E9067-5274-42D4-857E-EFB3BB863C81}', 'B2:B10', 'マスタ!$A$1:$A$3', true, true],
      ['{8093E71F-E03E-42D4-BC4C-0075D33EBC95}', 'E1:E1048576', 'マスタ!$A:$A', true, true],
    ]);
  });
  it('変えていない規則は元の XML のまま、範囲だけ変えた規則は範囲だけ書き換える', () => {
    const l = readValidations(SHEET(MAIN + EXT), 'S');
    l[1] = { ...l[1], sqref: 'B2:B5' };
    const out = putValidations(SHEET('<pageMargins/>'), l);
    expect(out).toContain(`<sheetData/>${MAIN}<pageMargins/>`);
    expect(out).toContain('<xm:sqref>B2:B5</xm:sqref>');
    expect(out).toContain('<xm:sqref>E1:E1048576</xm:sqref>');
    expect(readValidations(out, 'S').map((v) => v.sqref)).toEqual(['D2', 'B2:B5', 'E1:E1048576']);
  });
  it('新しい規則は、別シートの参照なら x14 に、直接入力なら dataValidations に書き、xr の名前空間を足す', () => {
    const xml = '<worksheet xmlns="m" xmlns:mc="mc" mc:Ignorable="x14ac"><sheetData/><pageMargins/><extLst><ext uri="{other}"/></extLst></worksheet>';
    const out = putValidations(xml, [
      { id: '{11111111-1111-4111-8111-111111111111}', sqref: 'A1', type: 'list', formula: 'マスタ!$A$1:$A$3', strict: true },
      { id: '{22222222-2222-4222-8222-222222222222}', sqref: 'B1', type: 'list', formula: '"a,<b>"' },
    ]);
    expect(out).toMatch(/<worksheet [^>]*xmlns:xr="http:\/\/schemas.microsoft.com\/office\/spreadsheetml\/2014\/revision"/);
    expect(out).toContain('mc:Ignorable="x14ac xr"');
    expect(out).toContain('<sheetData/><dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="0" sqref="B1"');
    expect(out).toContain('<formula1>"a,&lt;b&gt;"</formula1>');
    expect(out).toContain('<ext uri="{other}"/><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"');
    const back = readValidations(out, 'S');
    expect(back.map((v) => [v.sqref, v.formula, !!v.strict, !!v.ext])).toEqual([
      ['B1', '"a,<b>"', false, false],
      ['A1', 'マスタ!$A$1:$A$3', true, true],
    ]);
  });

  it('条件付き書式の中に extLst があっても、worksheet 直下に差し込む', () => {
    const cf = '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1</formula><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{X}</x14:id></ext></extLst></cfRule></conditionalFormatting>';
    const xml = `<worksheet xmlns="m"><sheetData/>${cf}<pageMargins/></worksheet>`;
    const out = putValidations(xml, [
      { id: '{11111111-1111-4111-8111-111111111111}', sqref: 'A1', type: 'list', formula: 'マスタ!$A$1:$A$3' },
      { id: '{22222222-2222-4222-8222-222222222222}', sqref: 'B1', type: 'list', formula: '"a"' },
    ]);
    // cfRule の中は変えず、dataValidations は cf の後・pageMargins の前、x14 は末尾の新しい extLst
    expect(out).toContain(`${cf}<dataValidations count="1">`);
    expect(out).toMatch(/<\/dataValidations><pageMargins\/><extLst><ext uri="\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}"[^]*<\/extLst><\/worksheet>$/);
    expect(readValidations(out, 'S').map((v) => v.sqref)).toEqual(['B1', 'A1']);
  });
  it('xr:uid の無い規則は、元の XML から決まる id になり、保存すると xr:uid に書く', () => {
    const noUid = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref=\'C3\'><formula1>"a,b"</formula1></dataValidation></dataValidations>';
    const a = readValidations(SHEET(noUid), 'S');
    const b = readValidations(SHEET(noUid), 'S');
    expect(a[0].id).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-8[0-9A-F]{3}-[0-9A-F]{12}\}$/);
    expect(b[0].id).toBe(a[0].id);
    // 範囲を変えて保存（単引用符の sqref も書き換える）→ 読み直しても同じ id
    a[0] = { ...a[0], sqref: 'C3:C4' };
    const out = putValidations(SHEET(''), a);
    expect(out).toContain(`<dataValidation xr:uid="${a[0].id}" type="list"`);
    expect(out).toContain('sqref="C3:C4"');
    expect(readValidations(out, 'S').map((v) => [v.id, v.sqref])).toEqual([[a[0].id, 'C3:C4']]);
  });

  it('ブックを読み書きしても、別シート参照のリストが残る', async () => {
    const loaded = await readXlsx('dv.xlsx', await excelLike());
    const sh = loaded.wb.sheet('データ')!;
    expect(sh.validations.map((v) => v.sqref)).toEqual(['D2', 'B2:B10', 'E1:E1048576']);
    // 1つを変え、1つを新しく付ける
    for (const c of rulesForRange(sh.validations, { r1: 2, c1: 2, r2: 2, c2: 2 }, { formula: '"x,y"', strict: false })) putRule(sh.validations, c.id, c.rule, 'データ');
    sh.set(1, 1, { v: '変更' });
    applyCells(loaded, [{ sheet: 'データ', row: 1, col: 1 }], () => '変更');
    const out = await writeXlsx(loaded);
    const again = await readXlsx('dv.xlsx', out);
    const l = again.wb.sheet('データ')!.validations;
    expect(l.map((v) => [v.sqref, v.formula, !!v.strict])).toEqual([
      ['D2', '"はい,いいえ"', true],
      ['B2', '"x,y"', false],
      ['B3:B10', 'マスタ!$A$1:$A$3', true],
      ['E1:E1048576', 'マスタ!$A:$A', true],
    ]);
    expect(again.wb.sheet('マスタ')!.validations).toEqual([]);
    // ExcelJS でも開ける
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(out.slice().buffer as ArrayBuffer);
    expect(book.getWorksheet('データ')!.getCell('A1').value).toBe('変更');
  });
});

describe('2回目のレビューで直した点', () => {
  it('列だけ・行だけの範囲も Excel の上限を超えたら読めない', () => {
    expect(listSource('ZZZ:ZZZ', 'S')).toBeNull();
    expect(listSource('1:2000000', 'S')).toBeNull();
    expect(listSource('XFD:XFD', 'S')?.rect).toEqual({ r1: 1, c1: 16384, r2: 1048576, c2: 16384 });
  });
  it('・゛゜を含むシート名は引用符で囲む', () => {
    expect(refFormula('売上・経費', { r1: 1, c1: 1, r2: 1, c2: 1 })).toBe("'売上・経費'!$A$1");
    expect(refFormula('カタカナー', { r1: 1, c1: 1, r2: 1, c2: 1 })).toBe('カタカナー!$A$1');
  });
  it('ファイルの規則を消して、別の人の変更で戻ったときは、ファイル内の位置に戻る', () => {
    const xml = SHEET(MAIN + EXT);
    const l = readValidations(xml, '並び');
    const ids = l.map((v) => v.id);
    const added = '{00000000-0000-4000-8000-000000000001}';
    putRule(l, added, { id: added, sqref: 'H1', type: 'list', formula: '"a"' }, '並び');
    // 真ん中の規則を消してから、範囲を変えた中身で戻す
    putRule(l, ids[1], null, '並び');
    putRule(l, ids[1], cleanRule({ sqref: 'B2:B3', type: 'list', formula: 'マスタ!$A$1:$A$3', strict: true }, ids[1])!, '並び');
    expect(l.map((v) => v.id)).toEqual([...ids, added]);
    expect(l[1].added).toBeUndefined();
    expect(l[1].raw).toContain('{5A3E9067-5274-42D4-857E-EFB3BB863C81}');
  });
  it('別のシートに同じ xr:uid の規則があっても、元の XML を取り違えない', () => {
    const one = (prompt: string) => `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" prompt="${prompt}" sqref="A1" xr:uid="{99999999-9999-4999-8999-999999999999}"><formula1>"a"</formula1></dataValidation></dataValidations>`;
    const l1 = readValidations(SHEET(one('一')), 'シート1');
    readValidations(SHEET(one('二')), 'シート2');
    const id = l1[0].id;
    putRule(l1, id, null, 'シート1');
    putRule(l1, id, cleanRule({ sqref: 'A1', type: 'list', formula: '"a"', strict: true }, id)!, 'シート1');
    expect(l1[0].raw).toContain('prompt="一"');
  });
  it('属性の値に > や sqref= があっても、本当の sqref と xr:uid だけを書き換える', () => {
    const raw = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" prompt="a>b 範囲 sqref='A1'" sqref='C3'><formula1>"a"</formula1></dataValidation></dataValidations>`;
    const l = readValidations(SHEET(raw), 'S');
    l[0] = { ...l[0], sqref: 'C3:C9' };
    const out = putValidations(SHEET(''), l);
    expect(out).toContain(`<dataValidation xr:uid="${l[0].id}" type="list" showErrorMessage="1" prompt="a>b 範囲 sqref='A1'" sqref="C3:C9"><formula1>"a"</formula1></dataValidation>`);
    expect(readValidations(out, 'S').map((v) => [v.id, v.sqref])).toEqual([[l[0].id, 'C3:C9']]);
  });
  it('長い範囲の規則から範囲を引いても、記録の確かめで弾かれない', () => {
    const cells = Array.from({ length: 2000 }, (_, i) => `A${i * 2 + 1}`).join(' ');
    expect(cells.length).toBeGreaterThan(8192);
    const l: Validation[] = [{ id: 'n1', sqref: cells, type: 'list', formula: '"a"' }];
    const [ch] = rulesForRange(l, { r1: 1, c1: 1, r2: 1, c2: 1 }, null);
    expect(cleanRule(ch.rule, 'n1')?.sqref.split(' ').length).toBe(1999);
  });
});
