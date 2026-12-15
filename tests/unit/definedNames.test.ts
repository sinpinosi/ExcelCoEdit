import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { fixDefinedNames, fixWorkbookNames } from '../../src/core/definedNames';

const wb = (names: string) =>
  `<workbook><sheets><sheet sheetId="1" name="データ" r:id="rId4"/><sheet sheetId="2" name="O&apos;Neil" r:id="rId5"/></sheets><definedNames>${names}</definedNames></workbook>`;

describe('fixDefinedNames', () => {
  it('フィルターの範囲の名前に、シートの番号と hidden を付け直す', () => {
    const out = fixDefinedNames(
      wb('<definedName name="_xlnm._FilterDatabase">&apos;データ&apos;!$A$1:$G$6</definedName><definedName name="_xlnm._FilterDatabase">&apos;O&apos;&apos;Neil&apos;!$A$1:$B$3</definedName>'),
    );
    expect(out).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">&apos;データ&apos;!$A$1:$G$6</definedName>');
    expect(out).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">&apos;O&apos;&apos;Neil&apos;!$A$1:$B$3</definedName>');
  });
  it('印刷範囲の行番号に $ を付け直し、ほかの名前は触らない', () => {
    const out = fixDefinedNames(
      wb('<definedName name="合計">データ!$D6</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">&apos;データ&apos;!$A1:$F8,&apos;データ&apos;!$H$1:$I2</definedName>'),
    );
    expect(out).toContain('<definedName name="合計">データ!$D6</definedName>');
    expect(out).toContain('&apos;データ&apos;!$A$1:$F$8,&apos;データ&apos;!$H$1:$I$2</definedName>');
  });
  it('シートが見つからなければ触らない', () => {
    const x = wb('<definedName name="_xlnm._FilterDatabase">無い!$A$1:$B$2</definedName>');
    expect(fixDefinedNames(x)).toBe(x);
  });
  it('印刷範囲で、引用符の中のシート名は触らない', () => {
    const out = fixDefinedNames(wb('<definedName name="_xlnm.Print_Area" localSheetId="0">&apos;a,$B1&apos;!$A1:$F8</definedName>'));
    expect(out).toContain("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">&apos;a,$B1&apos;!$A$1:$F$8</definedName>");
  });
  it('印刷範囲の数値の文字参照も読み戻してから書く', () => {
    const out = fixDefinedNames(wb('<definedName name="_xlnm.Print_Area" localSheetId="1">&#39;O&#x27;&#39;Neil&#39;!$A1:$B2</definedName>'));
    expect(out).toContain('&apos;O&apos;&apos;Neil&apos;!$A$1:$B$2</definedName>');
  });
  it('ExcelJS が落としたシートのフィルターの名前を足す', () => {
    const out = fixDefinedNames(wb('<definedName name="_xlnm._FilterDatabase">&apos;O&apos;&apos;Neil&apos;!$A$1:$B$3</definedName>'), new Map([[0, 'A1:G6'], [1, 'A1:B3']]));
    expect(out).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">&apos;O&apos;&apos;Neil&apos;!$A$1:$B$3</definedName>');
    expect(out).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">&apos;データ&apos;!$A$1:$G$6</definedName>');
    expect(out.match(/_FilterDatabase/g)).toHaveLength(2);
  });
  it('名前の定義が無いブックにも足す', () => {
    const x = '<workbook><sheets><sheet sheetId="1" name="A" r:id="rId1"/></sheets><calcPr/></workbook>';
    expect(fixDefinedNames(x, new Map([[0, 'B2:C4']]))).toContain("</sheets><definedNames><definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">&apos;A&apos;!$B$2:$C$4</definedName></definedNames><calcPr/>");
  });
});

describe('fixWorkbookNames', () => {
  it('フィルターのあるシートが2つあっても、読み書き後に両方の名前が残る', async () => {
    const book = new ExcelJS.Workbook();
    for (const n of ['一', '二']) {
      const s = book.addWorksheet(n);
      s.getCell('A1').value = 'h';
      s.autoFilter = 'A1:B3';
    }
    // ExcelJS で読み書きする（ここで1つにまとまる）
    const again = new ExcelJS.Workbook();
    await again.xlsx.load(await book.xlsx.writeBuffer());
    const fixed = await fixWorkbookNames(new Uint8Array((await again.xlsx.writeBuffer()) as ArrayBuffer));
    const xml = await (await JSZip.loadAsync(fixed)).file('xl/workbook.xml')!.async('string');
    expect(xml).toMatch(/localSheetId="0" hidden="1">(&apos;一&apos;|一)!\$A\$1:\$B\$3</);
    expect(xml).toMatch(/localSheetId="1" hidden="1">(&apos;二&apos;|二)!\$A\$1:\$B\$3</);
  });
});
