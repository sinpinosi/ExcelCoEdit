import { mkdirSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { Engine } from '../../src/core/formula';
import { dateToSerial } from '../../src/core/format';
import { Sheet, parseInput } from '../../src/core/model';
import { applyInput, typedInput } from '../../src/core/session';
import { applyCells, applyCols, applyRows, inspect, refreshResults, readXlsx, writeXlsx, zipEntryNames } from '../../src/core/xlsxio';

const border = { style: 'thin' as const, color: { argb: 'FF000000' } };

/** 罫線・色・結合・数式（共有数式・_xlfn.）・複数シート・日付を含むテスト用のブック */
async function makeSample(): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('売上');
  ws.getColumn(1).width = 18;
  ws.getCell('A1').value = '品名';
  ws.getCell('B1').value = '数量';
  ws.getCell('C1').value = '単価';
  ws.getCell('D1').value = '金額';
  ws.getRow(1).eachCell((c) => {
    c.font = { bold: true };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    c.border = { top: border, left: border, bottom: border, right: border };
  });
  const items = [
    ['りんご', 3, 120],
    ['みかん', 10, 40],
    ['ぶどう', 1, 500],
  ] as const;
  items.forEach(([n, q, p], i) => {
    const r = i + 2;
    ws.getCell(`A${r}`).value = n;
    ws.getCell(`B${r}`).value = q;
    ws.getCell(`C${r}`).value = p;
  });
  ws.getCell('D2').value = { formula: 'B2*C2', result: 360 };
  ws.getCell('D3').value = { sharedFormula: 'D2', result: 400 } as any;
  ws.getCell('D4').value = { sharedFormula: 'D2', result: 500 } as any;
  ws.getCell('D2').value = { formula: 'B2*C2', result: 360, shareType: 'shared', ref: 'D2:D4' } as any;
  ws.getCell('D5').value = { formula: 'SUM(D2:D4)', result: 1260 };
  ws.getCell('D5').numFmt = '#,##0';
  ws.getCell('A6').value = new Date(Date.UTC(2026, 11, 13));
  ws.getCell('A6').numFmt = 'yyyy/m/d';
  ws.getCell('B6').value = { formula: '_xlfn.XLOOKUP("みかん",A2:A4,B2:B4)', result: 10 };
  ws.getCell('A8').value = '結合';
  ws.mergeCells('A8:C9');
  const ws2 = wb.addWorksheet('集計 表');
  ws2.getCell('A1').value = { formula: "'売上'!D5*2", result: 2520 };
  ws2.getCell('A2').value = { formula: 'A1&"円"', result: '2520円' };
  return new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

describe('xlsx の読み書き', () => {
  it('ファイルの判定', async () => {
    const bytes = await makeSample();
    expect(zipEntryNames(bytes)).toContain('xl/workbook.xml');
    expect(inspect('a.xlsx', bytes)).toEqual({ readOnlyReasons: [] });
    // マクロ付きも書き戻せる（書き戻せない形だけ readXlsx が読み取り専用にする）
    expect(inspect('a.xlsm', bytes)).toEqual({ readOnlyReasons: [] });
    expect(inspect('a.xls', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])).error).toMatch(/xls/);
    expect(inspect('a.xlsx', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])).error).toMatch(/パスワード/);
    expect(inspect('a.xlsx', new Uint8Array([1, 2, 3])).error).toBeTruthy();
  });

  it('読み込み：値・数式・日付・共有数式・結合・別シート', async () => {
    const { wb } = await readXlsx('sample.xlsx', await makeSample());
    const s = wb.sheet('売上')!;
    expect(wb.sheets.map((x) => x.name)).toEqual(['売上', '集計 表']);
    expect(s.get(2, 1)!.v).toBe('りんご');
    expect(s.get(3, 4)!.f).toBe('B3*C3');
    expect(s.get(4, 4)!.f).toBe('B4*C4');
    expect(s.get(5, 4)).toMatchObject({ f: 'SUM(D2:D4)', v: 1260, fmt: '#,##0' });
    expect(s.get(6, 1)).toMatchObject({ v: dateToSerial(2026, 12, 13), fmt: 'yyyy/m/d' });
    expect(s.get(6, 2)!.f).toBe('_xlfn.XLOOKUP("みかん",A2:A4,B2:B4)');
    expect(s.merges).toEqual(['A8:C9']);
    expect(s.get(9, 2)).toBeUndefined();
    expect(s.colWidths.get(1)).toBe(18);
    const eng = new Engine(wb);
    expect(eng.value(s, 6, 2).value).toBe(10);
    expect(eng.value(wb.sheet('集計 表')!, 2, 1).value).toBe('2520円');
  });

  it('編集して書き戻すと、値・数式・書式が残る', async () => {
    const loaded = await readXlsx('sample.xlsx', await makeSample());
    const { wb } = loaded;
    const s = wb.sheet('売上')!;
    const eng = new Engine(wb);
    const edits: [number, number, string][] = [
      [2, 2, '5'], // 数量を変える
      [3, 4, '=B3*C3+1'], // 共有数式だったセルを書き換える
      [2, 4, '=B2*C2'], // 共有数式の元のセル
      [7, 1, '2026/1/5'], // 日付を新しく入れる
      [7, 2, '=SUBSTITUTE(A2,"りんご","林檎")&"×"&B2'],
      [7, 3, '=TEXTJOIN("/",TRUE,A2:A4)'], // _xlfn. が要る関数
      [4, 3, ''], // 消す
    ];
    for (const [r, c, raw] of edits) {
      const p = parseInput(raw, 2026);
      const old = s.get(r, c);
      s.set(r, c, p.v === null && !p.f ? (old?.fmt ? { v: null, fmt: old.fmt } : undefined) : { v: p.v, f: p.f, fmt: old?.fmt ?? p.fmt });
    }
    eng.invalidate();
    applyCells(
      loaded,
      edits.map(([row, col]) => ({ sheet: '売上', row, col })),
      (ref) => eng.value(wb.sheet(ref.sheet)!, ref.row, ref.col).value,
    );
    refreshResults(loaded, (ref) => eng.value(wb.sheet(ref.sheet)!, ref.row, ref.col).value);
    const out = await writeXlsx(loaded);
    mkdirSync('tests/output', { recursive: true });
    writeFileSync('tests/output/往復テスト.xlsx', out);

    const back = new ExcelJS.Workbook();
    await back.xlsx.load(out.slice().buffer as ArrayBuffer);
    const ws = back.getWorksheet('売上')!;
    expect(ws.getCell('B2').value).toBe(5);
    expect(ws.getCell('D3').value).toEqual({ formula: 'B3*C3+1', result: 401 });
    expect(ws.getCell('D2').value).toEqual({ formula: 'B2*C2', result: 600 });
    expect((ws.getCell('D4').value as any).formula).toBe('B4*C4');
    // C4 を消したので 1*0。ExcelJS は結果の 0 を省くので undefined になる（Excel は開くと計算し直す）
    expect((ws.getCell('D4').value as any).result ?? 0).toBe(0);
    expect(ws.getCell('D5').value).toMatchObject({ formula: 'SUM(D2:D4)', result: 1001 });
    expect(ws.getCell('D5').numFmt).toBe('#,##0');
    expect(ws.getCell('A7').numFmt).toBe('yyyy/m/d');
    expect(ws.getCell('B7').value).toMatchObject({ result: '林檎×5' });
    expect((ws.getCell('C7').value as any).formula).toBe('_xlfn.TEXTJOIN("/",TRUE,A2:A4)');
    expect((ws.getCell('C7').value as any).result).toBe('りんご/みかん/ぶどう');
    expect(ws.getCell('C4').value).toBeNull();
    // 書式・結合・列幅・別シートが残る
    expect(ws.getCell('A1').font?.bold).toBe(true);
    expect((ws.getCell('B1').fill as any).fgColor.argb).toBe('FFFFFF00');
    expect(ws.getCell('C1').border?.bottom?.style).toBe('thin');
    expect((ws.model as any).merges).toEqual(['A8:C9']);
    expect(ws.getColumn(1).width).toBe(18);
    expect((back.getWorksheet('集計 表')!.getCell('A1').value as any).formula).toBe("'売上'!D5*2");
    // Excel で開いたときに全部計算し直させる印（ExcelJS は読み戻さないので XML を見る）
    const zip = await (await import('jszip')).default.loadAsync(out);
    expect(await zip.file('xl/workbook.xml')!.async('string')).toMatch(/fullCalcOnLoad="1"/);

    // ツールで読み直しても同じ
    const again = await readXlsx('往復テスト.xlsx', out);
    expect(again.wb.sheet('売上')!.get(7, 1)).toMatchObject({ v: dateToSerial(2026, 1, 5) });
    expect(new Engine(again.wb).value(again.wb.sheet('売上')!, 7, 2).value).toBe('林檎×5');
  });

  it('列の幅を変えて書き戻すと、幅が残り、標準に戻した列は幅の指定が外れる', async () => {
    const loaded = await readXlsx('sample.xlsx', await makeSample());
    const s = loaded.wb.sheet('売上')!;
    s.colWidths.delete(1); // 18 → 標準
    s.colWidths.set(3, 25.5);
    applyCols(loaded, [
      { sheet: '売上', col: 1 },
      { sheet: '売上', col: 3 },
    ]);
    const again = await readXlsx('往復.xlsx', await writeXlsx(loaded));
    const t = again.wb.sheet('売上')!;
    expect(t.colWidths.get(1)).toBeUndefined();
    expect(t.colWidths.get(3)).toBe(25.5);
    // 2回目の保存でも変わらない（標準に戻した列が残らない）
    const third = await readXlsx('往復.xlsx', await writeXlsx(again));
    expect(third.wb.sheet('売上')!.colWidths.get(1)).toBeUndefined();
    expect(third.wb.sheet('売上')!.get(1, 1)).toMatchObject({ v: '品名' });
  });

  it('行の高さを読み、変えて書き戻すと残り、標準に戻した行は高さの指定が外れる', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('S');
    ws.properties.defaultRowHeight = 15;
    ws.getCell('A1').value = 'a';
    ws.getRow(2).height = 30;
    ws.getRow(3).height = 15; // 標準と同じ高さは指定なしとして読む
    ws.getRow(4).height = 600; // 上限で頭打ち
    ws.getCell('A5').value = 'b';
    const loaded = await readXlsx('h.xlsx', new Uint8Array(await book.xlsx.writeBuffer()));
    const s = loaded.wb.sheet('S')!;
    expect(s.rowHeights.get(2)).toBe(30);
    expect(s.rowHeights.has(3)).toBe(false);
    expect(s.rowHeights.get(4)).toBe(409);
    expect(s.rowHeights.has(1)).toBe(false);
    s.rowHeights.delete(2);
    s.rowHeights.set(5, 40.5);
    applyRows(loaded, [
      { sheet: 'S', row: 2 },
      { sheet: 'S', row: 5 },
    ]);
    const again = await readXlsx('h.xlsx', await writeXlsx(loaded));
    const t = again.wb.sheet('S')!;
    expect(t.rowHeights.get(2)).toBeUndefined();
    expect(t.rowHeights.get(5)).toBe(40.5);
    expect(t.get(5, 1)).toMatchObject({ v: 'b' });
    const third = await readXlsx('h.xlsx', await writeXlsx(again));
    expect(third.wb.sheet('S')!.rowHeights.get(2)).toBeUndefined();
    expect(third.wb.sheet('S')!.rowHeights.get(5)).toBe(40.5);
  });
});

describe('列の書式のあるファイルへの書き戻し', () => {
  it('列に塗りのある空のセルに書いても塗りは残り、付けた太字は2回目の保存で外せる', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('S');
    ws.getColumn(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    ws.getCell('B1').value = 1;
    const loaded = await readXlsx('s.xlsx', new Uint8Array((await book.xlsx.writeBuffer()) as ArrayBuffer));
    const sh = loaded.wb.sheet('S')!;
    const save = async () => {
      applyCells(loaded, [{ sheet: 'S', row: 3, col: 1 }], () => null);
      const back = new ExcelJS.Workbook();
      await back.xlsx.load((await writeXlsx(loaded)).slice().buffer as ArrayBuffer);
      return back.getWorksheet('S')!.getCell('A3');
    };
    sh.set(3, 1, { v: 5 });
    let a3 = await save();
    expect(a3.value).toBe(5);
    expect((a3.fill as ExcelJS.FillPattern).fgColor?.argb).toBe('FFFFFF00');
    sh.setStyle(3, 1, { bold: true });
    a3 = await save();
    expect(a3.font?.bold).toBe(true);
    expect((a3.fill as ExcelJS.FillPattern).fgColor?.argb).toBe('FFFFFF00');
    sh.setStyle(3, 1, undefined);
    a3 = await save();
    expect(a3.font?.bold).toBeFalsy();
    expect((a3.fill as ExcelJS.FillPattern).fgColor?.argb).toBe('FFFFFF00');
  });
});

describe('空の行の書き戻し', () => {
  it('セルも高さも無い非表示の行（Excel が書く形）は、保存しても非表示のまま残る', async () => {
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A5').value = 'b';
    const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
    const part = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(part)!.async('string');
    // 3行目だけ、セルも高さも無い非表示の行にする
    zip.file(part, xml.replace(/(<row r="5")/, '<row r="3" hidden="1"/>$1'));
    const bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
    const loaded = await readXlsx('e.xlsx', bytes);
    const back = new ExcelJS.Workbook();
    await back.xlsx.load((await writeXlsx(loaded)).slice().buffer as ArrayBuffer);
    const bs = back.getWorksheet('S')!;
    expect(bs.getRow(3).hidden).toBe(true);
    expect(bs.getRow(2).hidden).toBe(false);
    expect(bs.getCell('A5').value).toBe('b');
  });
});

describe('空のセルの表示形式・フィルターで隠れた行・リンク', () => {
  it('文字列にした空のセル・列に 001 と打つと文字のまま入り、リンクは数値に書き換えても残る', async () => {
    const b = new ExcelJS.Workbook();
    const ws = b.addWorksheet('S');
    ws.getColumn(3).numFmt = '@';
    ws.getCell('C3').value = 5;
    ws.getCell('C3').numFmt = 'General';
    ws.getCell('A1').numFmt = '@';
    ws.getCell('B1').value = { text: '山田', hyperlink: 'https://example.com/' };
    ws.getCell('B2').value = { text: '佐藤', hyperlink: 'https://example.com/2' };
    for (let r = 3; r <= 6; r++) ws.getCell(r, 5).value = r;
    ws.autoFilter = 'E3:E5';
    ws.getRow(4).hidden = true;
    ws.getRow(6).hidden = true;
    const loaded = await readXlsx('a.xlsx', new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
    const sh = loaded.wb.sheets[0];
    expect([...sh.hiddenRows]).toEqual([4, 6]);
    expect([...sh.filteredRows]).toEqual([4]);
    const refs = [];
    for (const [row, col, text] of [[1, 1, '001'], [2, 3, '002'], [1, 2, '鈴木'], [2, 2, '5'], [3, 3, '6']] as const) {
      const t = typedInput(sh, row, col, text, undefined);
      applyInput(sh, row, col, t.input!, t.fmt);
      refs.push({ sheet: 'S', row, col });
    }
    applyCells(loaded, refs, (ref) => sh.get(ref.row, ref.col)!.v);
    const out = new ExcelJS.Workbook();
    await out.xlsx.load((await writeXlsx(loaded)).buffer as ArrayBuffer);
    const o = out.worksheets[0];
    expect([o.getCell('A1').value, o.getCell('C2').value]).toEqual(['001', '002']);
    expect(o.getCell('B1').value).toMatchObject({ text: '鈴木', hyperlink: 'https://example.com/' });
    expect(loaded.wb.sheets[0].get(2, 2)?.v).toBe(5);
    expect((await readXlsx('b.xlsx', await writeXlsx(loaded))).wb.sheets[0].get(2, 2)?.v).toBe(5);
    expect([o.getCell('C3').value, o.getCell('C3').numFmt ?? 'General']).toEqual([6, 'General']);
    expect([...sh.links.keys()]).toEqual([Sheet.key(1, 2), Sheet.key(2, 2)]);
  });
});
