import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';
import {
  StructError,
  applyStruct,
  moveRelative,
  moveRuleAnchors,
  shiftCell,
  shiftChartRefs,
  shiftDrawingXml,
  digitWidth,
  lineAt,
  linePos,
  lineSizes,
  shiftFormula,
  shiftIndex,
  shiftInput,
  shiftRule,
  shiftShape,
  shiftSpan,
  shiftSqref,
  shiftTargetSheet,
  shiftWorkbook,
  type StructOp,
} from '../../src/core/structure';

const ins = (at: number, n = 1, axis: 'row' | 'col' = 'row', sheet = 'S'): StructOp => ({ sheet, axis, at, n });
const del = (at: number, n = 1, axis: 'row' | 'col' = 'row', sheet = 'S'): StructOp => ({ sheet, axis, at, n: -n });

describe('番号の付け替え', () => {
  it('挿入・削除で1本の番号がずれる', () => {
    expect(shiftIndex(2, ins(3))).toBe(2);
    expect(shiftIndex(3, ins(3, 2))).toBe(5);
    expect(shiftIndex(3, del(3, 2))).toBeNull();
    expect(shiftIndex(4, del(3, 2))).toBeNull();
    expect(shiftIndex(5, del(3, 2))).toBe(3);
    expect(shiftIndex(1048576, ins(1))).toBeNull();
  });
  it('範囲は伸び縮みし、全部消えたら null', () => {
    expect(shiftSpan(2, 5, ins(3))).toEqual([2, 6]);
    expect(shiftSpan(2, 5, ins(2))).toEqual([3, 6]);
    expect(shiftSpan(2, 5, del(3, 2))).toEqual([2, 3]);
    expect(shiftSpan(3, 4, del(3, 2))).toBeNull();
    expect(shiftSpan(4, 8, del(3, 2))).toEqual([3, 6]);
    expect(shiftSpan(1, 1048576, ins(3))).toEqual([1, 1048576]);
  });
  it('sqref', () => {
    expect(shiftSqref('A1:B2 D5', ins(2))).toBe('A1:B3 D6');
    expect(shiftSqref('A2 C5', del(2))).toBe('C4');
    expect(shiftSqref('B1:D1', del(2, 2, 'col'))).toBe('B1');
  });
});

describe('数式', () => {
  it('同じシートの参照（$ やシート名を保つ）', () => {
    expect(shiftFormula('SUM(A1:A10)+$B$5', 'S', ins(3))).toBe('SUM(A1:A11)+$B$6');
    expect(shiftFormula('A5*2', 'S', del(5))).toBe('#REF!*2');
    expect(shiftFormula('SUM(A1:A10)', 'S', del(3, 2))).toBe('SUM(A1:A8)');
    expect(shiftFormula('C1+$D2', 'S', ins(2, 1, 'col'))).toBe('D1+$E2');
  });
  it('他のシートの数式は、そのシートを指す参照だけ変える', () => {
    expect(shiftFormula('S!A5+A5', 'T', ins(1))).toBe('S!A6+A5');
    expect(shiftFormula("'S'!$A$5:$A$9", 'T', del(5))).toBe("'S'!$A$5:$A$8");
    expect(shiftFormula('S!A5', 'T', del(5))).toBe('S!#REF!');
    expect(shiftFormula('S!A5', undefined, ins(1))).toBe('S!A6');
  });
  it('行・列まるごとの参照', () => {
    expect(shiftFormula('SUM(A:A)', 'S', ins(1))).toBe('SUM(A:A)');
    expect(shiftFormula('SUM(B:C)', 'S', ins(1, 1, 'col'))).toBe('SUM(C:D)');
    expect(shiftFormula('SUM($2:$4)', 'S', ins(1))).toBe('SUM($3:$5)');
  });
  it('文字列の中は変えない', () => {
    expect(shiftFormula('"A5"&A5', 'S', ins(1))).toBe('"A5"&A6');
  });
  it('構造化参照の […] の中は変えない', () => {
    expect(shiftFormula('Table1[@Q1]*2+B2', 'S', ins(1, 1, 'col'))).toBe('Table1[@Q1]*2+C2');
  });
  it('入力の文字・セル', () => {
    expect(shiftInput(ins(1), 'S', '=A1')).toBe('=A2');
    expect(shiftInput(ins(1), 'S', 'A1')).toBe('A1');
    expect(shiftCell(ins(2), 'S', 3, 1)).toEqual({ row: 4, col: 1 });
    expect(shiftCell(ins(2), 'T', 3, 1)).toEqual({ row: 3, col: 1 });
    expect(shiftCell(del(3), 's', 3, 1)).toBeNull();
  });
});

const SHEET = (body: string) => `<worksheet>${body}</worksheet>`;

describe('シートの XML', () => {
  it('行の挿入：セル番地・結合・規則・選択', () => {
    const x = shiftTargetSheet(
      SHEET(
        '<dimension ref="A1:B3"/><sheetViews><sheetView><selection activeCell="B3" sqref="B3"/></sheetView></sheetViews>' +
          '<sheetData><row r="1" spans="1:2"><c r="A1"><v>1</v></c></row><row r="3" ht="30" customHeight="1"><c r="B3" t="s"><v>0</v></c></row></sheetData>' +
          '<mergeCells count="1"><mergeCell ref="A3:B4"/></mergeCells>' +
          '<conditionalFormatting sqref="A1:A3"><cfRule type="expression" priority="1"><formula>A1&gt;0</formula></cfRule></conditionalFormatting>' +
          '<dataValidations count="1"><dataValidation type="list" sqref="B3"><formula1>"a,b"</formula1></dataValidation></dataValidations>' +
          '<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>',
      ),
      ins(2),
    );
    expect(x).toContain('<dimension ref="A1:B4"/>');
    expect(x).toContain('<row r="1"><c r="A1">');
    expect(x).toContain('<row r="4" ht="30" customHeight="1"><c r="B4" t="s">');
    expect(x).toContain('<mergeCell ref="A4:B5"/>');
    expect(x).toContain('sqref="A1:A4"');
    expect(x).toContain('<dataValidation type="list" sqref="B4">');
    expect(x).toContain('<selection activeCell="B4" sqref="B4"/>');
    expect(x).toContain('<brk id="4"');
  });
  it('行の削除：消えた行・結合・規則は外し、数を合わせる', () => {
    const x = shiftTargetSheet(
      SHEET(
        '<sheetData><row r="1"><c r="A1"/></row><row r="2"><c r="A2"/></row><row r="3"><c r="A3"/></row></sheetData>' +
          '<mergeCells count="2"><mergeCell ref="A2:B2"/><mergeCell ref="A1:A2"/></mergeCells>' +
          '<dataValidations count="1"><dataValidation type="list" sqref="B2"><formula1>"a"</formula1></dataValidation></dataValidations>' +
          '<hyperlinks><hyperlink ref="A2" r:id="rId1"/></hyperlinks>',
      ),
      del(2),
    );
    expect(x).toContain('<sheetData><row r="1"><c r="A1"/></row><row r="2"><c r="A2"/></row></sheetData>');
    expect(x).not.toContain('mergeCell');
    expect(x).not.toContain('dataValidation');
    expect(x).not.toContain('hyperlink');
  });
  it('列の挿入・削除：列幅とオートフィルター', () => {
    const x = shiftTargetSheet(
      SHEET(
        '<cols><col min="1" max="1" width="5" customWidth="1"/><col min="2" max="3" width="20" customWidth="1"/></cols>' +
          '<sheetData><row r="1"><c r="A1"/><c r="C1"/></row></sheetData>' +
          '<autoFilter ref="A1:C5"><filterColumn colId="2"><filters><filter val="x"/></filters></filterColumn></autoFilter>',
      ),
      ins(2, 1, 'col'),
    );
    expect(x).toContain('<col min="1" max="1" width="5" customWidth="1"/><col min="3" max="4"');
    expect(x).toContain('<c r="A1"/><c r="D1"/>');
    expect(x).toContain('<autoFilter ref="A1:D5"><filterColumn colId="3">');
    const y = shiftTargetSheet(
      SHEET('<cols><col min="2" max="2" width="20" customWidth="1"/></cols><sheetData/><autoFilter ref="A1:C5"><filterColumn colId="1"/></autoFilter>'),
      del(2, 1, 'col'),
    );
    expect(y).not.toContain('<cols>');
    expect(y).toContain('<autoFilter ref="A1:B5"></autoFilter>');
  });
  it('ウィンドウ枠の固定の中で挿入・削除すると、固定する本数も増減する', () => {
    const xml = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>';
    expect(shiftTargetSheet(xml, del(1))).toContain('ySplit="1" topLeftCell="A2"');
    expect(shiftTargetSheet(xml, ins(1, 2))).toContain('ySplit="4" topLeftCell="A5"');
    // 固定の外の操作では変わらない
    expect(shiftTargetSheet(xml, del(5))).toContain('ySplit="2" topLeftCell="A3"');
    // 固定した行が全部消えても1行は残す。列の操作では行の固定は変わらない
    expect(shiftTargetSheet(xml, del(1, 2))).toContain('ySplit="1" topLeftCell="A2"');
    // 先頭3行を固定して1〜3行目を消すと、左上は固定した1行の次になる
    const x3 = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>';
    expect(shiftTargetSheet(x3, del(1, 3))).toContain('ySplit="1" topLeftCell="A2"');
    expect(shiftTargetSheet(xml, del(1, 1, 'col'))).toContain('ySplit="2"');
  });
  it('x14 の入力規則', () => {
    const x = shiftTargetSheet(
      SHEET(
        '<extLst><ext uri="u"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>M!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B2:B10</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>',
      ),
      ins(1),
    );
    expect(x).toContain('<xm:sqref>B3:B11</xm:sqref>');
    const y = shiftTargetSheet(
      SHEET(
        '<extLst><ext uri="u"><x14:dataValidations count="1"><x14:dataValidation type="list"><xm:sqref>B2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>',
      ),
      del(2),
    );
    expect(y).toBe('<worksheet></worksheet>');
  });
  it('図形の位置', () => {
    const d =
      '<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>5</xdr:rowOff></xdr:to></xdr:twoCellAnchor>';
    // 行5（0始まりの4）より上に2行
    expect(shiftDrawingXml(d, ins(3, 2))).toContain('<xdr:row>6</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from>');
    // 行5〜6を消す：上の端は行5の頭へ
    const x = shiftDrawingXml(d, del(5, 2));
    expect(x).toContain('<xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>');
    expect(x).toContain('<xdr:row>6</xdr:row><xdr:rowOff>5</xdr:rowOff></xdr:to>');
    expect(shiftDrawingXml(d, ins(1, 1, 'col'))).toContain('<xdr:col>2</xdr:col><xdr:colOff>10</xdr:colOff>');
  });
  it('列幅・行の高さの換算と、位置 ⇔ 番号', () => {
    expect(digitWidth('<fonts><font><sz val="11"/><name val="游ゴシック"/></font></fonts>')).toBe(8);
    expect(digitWidth('<fonts><font><sz val="11"/><name val="Calibri"/></font></fonts>')).toBe(7);
    // テーマのフォントは日本語用の書体で数える（ExcelJS が名前を Calibri に書き直しても）
    const theme = '<a:minorFont><a:latin typeface="Calibri"/><a:font script="Jpan" typeface="游ゴシック"/></a:minorFont>';
    expect(digitWidth('<fonts><font><sz val="11"/><name val="Calibri"/><scheme val="minor"/></font></fonts>', theme)).toBe(8);
    // 游ゴシック：既定の列は 72px、幅 14.625 は 117px（Excel が 11.25 を 90px に置くのと同じ換算）、隠した列は 0
    const cols = lineSizes('<sheetFormatPr defaultRowHeight="18.75"/><cols><col min="1" max="1" width="14.625" customWidth="1"/><col min="3" max="3" width="0" hidden="1"/></cols>', 'col', 8);
    expect(cols.def).toBe(72 * 9525);
    expect(cols.custom.get(1)).toBe(117 * 9525);
    expect(linePos(cols, 4, 5)).toBe((117 + 72) * 9525 + 5);
    expect(lineAt(cols, (117 + 72) * 9525 + 5, 16384)).toEqual({ line: 4, off: 5 });
    expect(lineAt(cols, 10, 16384)).toEqual({ line: 1, off: 10 });
    const rows = lineSizes('<sheetFormatPr defaultRowHeight="18.75"/><row r="2" ht="30" customHeight="1">', 'row', 8);
    expect(linePos(rows, 3, 0)).toBe((18.75 + 30) * 12700);
    expect(lineAt(rows, (18.75 + 30) * 12700 + 7, 1048576)).toEqual({ line: 3, off: 7 });
  });
  it('editAs="absolute" の図形は位置も大きさも変えず、"oneCell" は動かすが大きさを保つ', () => {
    const anchor = (editAs: string) =>
      `<xdr:twoCellAnchor editAs="${editAs}"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to></xdr:twoCellAnchor>';
    // 列は既定 100、操作前は列3（1始まり）が 300。列1の前に1列挿入した後は、列2 が 300（元の列1が右へ）
    const before = { def: 100, custom: new Map([[3, 300]]) };
    const after = { def: 100, custom: new Map([[4, 300]]) };
    const op = ins(1, 1, 'col');
    // absolute：左端（110）・右端（500）の位置のまま → 列2 の 10、列4（300〜600）の 200
    const a = shiftDrawingXml(anchor('absolute'), op, { before, after });
    expect(a).toContain('<xdr:from><xdr:col>1</xdr:col><xdr:colOff>10</xdr:colOff>');
    expect(a).toContain('<xdr:to><xdr:col>3</xdr:col><xdr:colOff>200</xdr:colOff>');
    // oneCell：左端は列ごと右へ（列3 の 10 = 210）、幅（390）は保つ → 600 = 列5 の頭
    const o = shiftDrawingXml(anchor('oneCell'), op, { before, after });
    expect(o).toContain('<xdr:from><xdr:col>2</xdr:col><xdr:colOff>10</xdr:colOff>');
    expect(o).toContain('<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff>');
    // 行の操作は列に触らない。editAs が無い（twoCell）図形は両端とも動く
    expect(shiftDrawingXml(anchor('absolute'), ins(1), { before, after })).toBe(anchor('absolute'));
    expect(shiftDrawingXml(anchor('twoCell'), op, { before, after })).toContain('<xdr:to><xdr:col>4</xdr:col>');
  });
  it('グラフの参照（c:f・c15:f）は、操作したシートを指す所だけずらす', () => {
    const c =
      '<c:ser><c:tx><c:strRef><c:f>S!$B$1</c:f></c:strRef></c:tx><c:val><c:numRef><c:f>S!$B$2:$B$5</c:f></c:numRef></c:val>' +
      '<c:cat><c:strRef><c:f>他!$A$2:$A$5</c:f></c:strRef></c:cat><c15:f>\'S\'!$C$2</c15:f><c:f>&lt;x&gt;</c:f></c:ser>';
    const x = shiftChartRefs(c, ins(2, 2));
    expect(x).toContain('<c:f>S!$B$1</c:f>');
    expect(x).toContain('<c:f>S!$B$4:$B$7</c:f>');
    expect(x).toContain('<c:f>他!$A$2:$A$5</c:f>');
    expect(x).toContain("<c15:f>'S'!$C$4</c15:f>");
    expect(x).toContain('<c:f>&lt;x&gt;</c:f>');
    // 開きと閉じの接頭辞が違うものは組にしない
    expect(shiftChartRefs('<c:f>S!$A$3</c15:f>', ins(2))).toBe('<c:f>S!$A$3</c15:f>');
  });
  it('属性付きの cx:f（chartex）と c15:sqref もずらす', () => {
    const x = shiftChartRefs('<cx:f dir="row">S!$A$2:$A$4</cx:f><c15:sqref>S!$B$2</c15:sqref>', ins(2, 2));
    expect(x).toContain('<cx:f dir="row">S!$A$4:$A$6</cx:f>');
    expect(x).toContain('<c15:sqref>S!$B$4</c15:sqref>');
  });
});

async function book(fn: (b: ExcelJS.Workbook) => void): Promise<Uint8Array> {
  const b = new ExcelJS.Workbook();
  fn(b);
  // 実際の使い方と同じく、一度ツールで読み書きした形にする
  const loaded = await readXlsx('t.xlsx', new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
  return writeXlsx(loaded);
}

describe('ブック全体', () => {
  it('行を挿入すると、グラフの部品の参照もずれる', async () => {
    const zip = await JSZip.loadAsync(await book((b) => void (b.addWorksheet('S').getCell('A1').value = 1)));
    zip.file('xl/charts/chart1.xml', '<c:chartSpace xmlns:c="x"><c:f>S!$A$1:$A$3</c:f></c:chartSpace>');
    const out = await applyStruct(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })), ins(2));
    expect(await (await JSZip.loadAsync(out)).file('xl/charts/chart1.xml')!.async('string')).toContain('<c:f>S!$A$1:$A$4</c:f>');
  });

  it('行を挿入すると、値・数式・他のシートの参照・名前・結合がずれ、開き直せる', async () => {
    const bytes = await book((b) => {
      const s = b.addWorksheet('S');
      s.getCell('A1').value = 1;
      s.getCell('A2').value = 2;
      s.getCell('A3').value = { formula: 'SUM(A1:A2)', result: 3 } as ExcelJS.CellFormulaValue;
      s.getRow(2).height = 40;
      s.mergeCells('B2:C2');
      const t = b.addWorksheet('T');
      t.getCell('A1').value = { formula: 'S!A3*2', result: 6 } as ExcelJS.CellFormulaValue;
      b.definedNames.add('S!$A$2', '二');
    });
    const out = await applyStruct(bytes, ins(2));
    const loaded = await readXlsx('t.xlsx', out);
    const s = loaded.wb.sheet('S')!;
    expect(s.get(1, 1)?.v).toBe(1);
    expect(s.get(2, 1)).toBeUndefined();
    expect(s.get(3, 1)?.v).toBe(2);
    expect(s.get(4, 1)?.f).toBe('SUM(A1:A3)');
    expect(loaded.wb.sheet('T')!.get(1, 1)?.f).toBe('S!A4*2');
    const ws = loaded.book.getWorksheet('S')!;
    expect(ws.getRow(3).height).toBe(40);
    expect(ws.getCell('B3').isMerged).toBe(true);
    const zip = await JSZip.loadAsync(out);
    expect(await zip.file('xl/workbook.xml')!.async('string')).toContain('S!$A$3');
  });
  it('列を削除すると、消えた列を指す参照は #REF! になる', async () => {
    const bytes = await book((b) => {
      const s = b.addWorksheet('S');
      s.getCell('A1').value = 1;
      s.getCell('B1').value = 2;
      s.getCell('C1').value = { formula: 'A1+B1', result: 3 } as ExcelJS.CellFormulaValue;
    });
    const loaded = await readXlsx('t.xlsx', await applyStruct(bytes, del(2, 1, 'col')));
    const s = loaded.wb.sheet('S')!;
    expect(s.get(1, 2)?.f).toBe('A1+#REF!');
    expect(s.get(1, 3)).toBeUndefined();
  });
  it('テーブルに交わる列の操作は断る', async () => {
    const bytes = await book((b) => {
      const s = b.addWorksheet('S');
      s.addTable({ name: 'T1', ref: 'B2', columns: [{ name: 'x' }, { name: 'y' }], rows: [[1, 2]] });
    });
    await expect(applyStruct(bytes, ins(3, 1, 'col'))).rejects.toBeInstanceOf(StructError);
    await expect(applyStruct(bytes, del(2, 1, 'row'))).rejects.toBeInstanceOf(StructError);
    // テーブルの左に入れるのはよい（範囲がずれる）
    const zip = await JSZip.loadAsync(await applyStruct(bytes, ins(1, 1, 'col')));
    const t = Object.keys(zip.files).find((n) => /tables\/table\d+\.xml$/.test(n))!;
    expect(await zip.file(t)!.async('string')).toMatch(/ref="C2:D3"/);
  });
  it('テーブルの集計行や、データ行をすべて消す削除は断る', async () => {
    const bytes = await book((b) => {
      const s = b.addWorksheet('S');
      // 見出し 2 行目、データ 3〜4 行目、集計 5 行目
      s.addTable({ name: 'T1', ref: 'B2', totalsRow: true, columns: [{ name: 'x', totalsRowFunction: 'sum' }, { name: 'y' }], rows: [[1, 2], [3, 4]] });
    });
    await expect(applyStruct(bytes, del(5))).rejects.toThrow(/集計行/);
    await expect(applyStruct(bytes, del(4, 2))).rejects.toThrow(/集計行/);
    await expect(applyStruct(bytes, del(3, 2))).rejects.toThrow(/データ行をすべて/);
    // データ行を1行だけ消すのはよい（範囲が縮む）
    const zip = await JSZip.loadAsync(await applyStruct(bytes, del(3)));
    const t = Object.keys(zip.files).find((n) => /tables\/table\d+\.xml$/.test(n))!;
    expect(await zip.file(t)!.async('string')).toMatch(/ref="B2:C4"/);
  });
  it('見出しの無いテーブルは、1行目のデータ行を消せる', async () => {
    const bytes = await book((b) => {
      const s = b.addWorksheet('S');
      s.addTable({ name: 'T1', ref: 'B2', headerRow: false, columns: [{ name: 'x' }, { name: 'y' }], rows: [[1, 2], [3, 4]] });
    });
    const zip = await JSZip.loadAsync(await applyStruct(bytes, del(2)));
    const t = Object.keys(zip.files).find((n) => /tables\/table\d+\.xml$/.test(n))!;
    expect(await zip.file(t)!.async('string')).toMatch(/ref="B2:C2"/);
  });
  it('メモのあるシートは断る', async () => {
    // ツールで読み書きするとメモは消える（ExcelJS が読まない）ので、メモの残った生の .xlsx で確かめる
    const b = new ExcelJS.Workbook();
    b.addWorksheet('S').getCell('A1').note = 'メモ';
    const bytes = new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer);
    await expect(applyStruct(bytes, ins(1))).rejects.toThrow(/メモ/);
  });
});

describe('開いたまま持っている図形・規則の付け替え', () => {
  const a = (row: number, col: number, dx = 5, dy = 7) => ({ row, col, dx, dy });
  it('図形は下・右へずれ、消した行にかかる端は消した所へ寄せる', () => {
    const s = { id: 'x', from: a(3, 2), to: a(6, 4) };
    expect(shiftShape(ins(2, 2), 'S', s)).toEqual({ id: 'x', from: a(5, 2), to: a(8, 4) });
    expect(shiftShape(del(5, 3), 'S', s)).toEqual({ id: 'x', from: a(3, 2), to: a(5, 4, 5, 0) });
    expect(shiftShape(del(2, 10), 'S', s)).toEqual({ id: 'x', from: a(2, 2, 5, 0), to: a(2, 4, 5, 0) });
    expect(shiftShape(ins(1, 1, 'col'), 'S', s)).toEqual({ id: 'x', from: a(3, 3), to: a(6, 5) });
    expect(shiftShape(ins(1), 'T', s)).toBe(s);
  });
  it('規則の範囲と式を付け替え、範囲が消えたら null', () => {
    const r = { id: 'n1', sqref: 'B2:B10 D4', type: 'list', formula: 'S!$A$1:$A$3' };
    expect(shiftRule(ins(1), 'S', r)).toEqual({ ...r, sqref: 'B3:B11 D5', formula: 'S!$A$2:$A$4' });
    expect(shiftRule(del(4, 1), 'S', r)).toEqual({ ...r, sqref: 'B2:B9' });
    expect(shiftRule(del(2, 9), 'S', { ...r, sqref: 'B2:B10' })).toBeNull();
    // 別シートの規則は範囲を変えず、このシートを指す式だけ付け替える
    expect(shiftRule(ins(1), 'T', r)).toEqual({ ...r, formula: 'S!$A$2:$A$4' });
    expect(shiftRule(ins(1), 'S', { ...r, formula: '"はい,いいえ"' })?.formula).toBe('"はい,いいえ"');
  });
  it('左上が消えた規則は、新しい左上から見た式になる（Excel と同じ）', () => {
    // A1:A10 =$B1 で1行目を消すと A1:A9 =$B1
    const r = { id: 'n2', sqref: 'A1:A10', type: 'custom', formula: '$B1' };
    expect(shiftRule(del(1), 'S', r)).toEqual({ ...r, sqref: 'A1:A9', formula: '$B1' });
    expect(moveRelative('$B1+C$1+$D$1+E1', 1, 1)).toBe('$B2+D$1+$D$1+F2');
  });
  it('操作するシートの条件付き書式は、付け替えの前に左上の移動分をずらす', () => {
    const xml = '<conditionalFormatting sqref="A1:A10"><cfRule type="expression"><formula>$B1</formula></cfRule></conditionalFormatting>';
    // 操作の前の番号で $B2（新しい左上 A2 から見た式）。この後の付け替えで $B1 になる
    expect(moveRuleAnchors(xml, del(1))).toContain('<formula>$B2</formula>');
    expect(moveRuleAnchors(xml, del(5))).toBe(xml);
  });
});

describe('手元のブックの付け替え（先に見せる結果）', () => {
  const sample = () =>
    book((b) => {
      const s = b.addWorksheet('S');
      for (let r = 1; r <= 6; r++) for (let c = 1; c <= 4; c++) s.getCell(r, c).value = r * 10 + c;
      s.getCell('E2').value = { formula: 'SUM(A2:D2)', result: 0 } as ExcelJS.CellFormulaValue;
      s.getCell('E6').value = { formula: 'B3*$C$4', result: 0 } as ExcelJS.CellFormulaValue;
      s.getCell('B4').font = { bold: true };
      s.getRow(3).height = 30;
      s.getColumn(3).width = 20;
      s.mergeCells('B5:C6');
      s.mergeCells('A3:A4');
      (s as unknown as { dataValidations: { add: (r: string, v: object) => void } }).dataValidations.add('D2:D6', { type: 'list', allowBlank: true, formulae: ['$A$1:$A$3'] });
      const t = b.addWorksheet('T');
      t.getCell('A1').value = { formula: 'S!B3+S!C2', result: 0 } as ExcelJS.CellFormulaValue;
    });
  const view = (wb: import('../../src/core/model').Workbook) =>
    wb.sheets.map((s) => ({
      cells: [...s.entries()].map(([r, c, x]) => [r, c, x.v, x.f ?? null]).sort((a, b) => (a[0] as number) - (b[0] as number) || (a[1] as number) - (b[1] as number)),
      styles: [...s.styledCells()].map(([r, c, x]) => [r, c, JSON.stringify(x)]).sort(),
      merges: [...s.merges].sort(),
      heights: [...s.rowHeights].sort(),
      widths: [...s.colWidths].sort(),
      rules: s.validations.map((v) => [v.sqref, v.formula]),
    }));
  for (const op of [ins(3), ins(1, 2), del(3), del(2, 2), ins(2, 1, 'col'), del(3, 1, 'col'), del(1, 2, 'col'), ins(1, 1, 'row', 'T')]) {
    it(`${op.axis} ${op.at} ${op.n} ${op.sheet}：.xlsx に当てて読み直したものと同じ`, async () => {
      const bytes = await sample();
      const now = await readXlsx('t.xlsx', bytes);
      const want = await readXlsx('t.xlsx', await applyStruct(bytes, op));
      const before = view(now.wb);
      const got = shiftWorkbook(now.wb, op);
      // 元のブックは変えない
      expect(view(now.wb)).toEqual(before);
      // 計算結果（v）は書き出しで変わるので、数式のセルは式だけ比べる
      const strip = (x: ReturnType<typeof view>) => x.map((s) => ({ ...s, cells: s.cells.map((c) => (c[3] ? [c[0], c[1], null, c[3]] : c)) }));
      expect(strip(view(got))).toEqual(strip(view(want.wb)));
      expect(got.sheets.map((s) => [s.maxRow, s.maxCol])).toEqual(want.wb.sheets.map((s) => [s.maxRow, s.maxCol]));
    });
  }
});
