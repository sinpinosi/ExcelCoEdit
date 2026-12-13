/**
 * .xlsx の読み込みと書き戻し（ExcelJS）。
 * - 読み込んだ ExcelJS のブックを持ったままにし、書き戻すときは変更したセルだけ値を差し替える
 *   （罫線・色・列幅・結合などは ExcelJS が読んだまま残る）
 * - 共有数式は読み込み時に普通の数式へ展開する（元のセルを上書きすると ExcelJS が書き出せなくなるため）
 * - ExcelJS が書き戻せない部品（グラフ・ピボット・マクロなど）を含むファイルは読み取り専用にする
 */
import ExcelJS from 'exceljs';
import { jsDateToSerial } from './format';
import { type Cell, type Value, Sheet, Workbook, addXlfn, isError } from './model';

export interface Loaded {
  wb: Workbook;
  book: ExcelJS.Workbook;
  /** 空でなければ書き戻さない（理由の一覧） */
  readOnlyReasons: string[];
}

/* ---------- ZIP の中のファイル名（中央ディレクトリだけを読む） ---------- */

export function zipEntryNames(bytes: Uint8Array): string[] {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 65535); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return [];
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const names: string[] = [];
  const dec = new TextDecoder();
  for (let n = 0; n < count && p + 46 <= bytes.length; n++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    names.push(dec.decode(bytes.subarray(p + 46, p + 46 + nameLen)));
    p += 46 + nameLen + extraLen + commentLen;
  }
  return names;
}

/** 開く前の判定。開けないときは理由の文字列、開けるときは書き戻せない理由の一覧 */
export function inspect(fileName: string, bytes: Uint8Array): { error?: string; readOnlyReasons: string[] } {
  const lower = fileName.toLowerCase();
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
    return {
      error: lower.endsWith('.xls')
        ? '古い形式（.xls）は開けません。Excel で .xlsx として保存し直してください。'
        : 'パスワード付きのファイルは開けません。パスワードを外したものを置いてください。',
      readOnlyReasons: [],
    };
  }
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) return { error: '.xlsx ではないファイルです。', readOnlyReasons: [] };
  const names = zipEntryNames(bytes);
  const has = (re: RegExp) => names.some((n) => re.test(n));
  const reasons: string[] = [];
  if (lower.endsWith('.xlsm') || has(/^xl\/vbaProject\.bin$/i)) reasons.push('マクロ付き（.xlsm）のため、書き戻すとマクロが消えるおそれがあります');
  if (has(/^xl\/charts\//i)) reasons.push('グラフがあり、書き戻すとグラフが消えます');
  if (has(/^xl\/pivotTables\//i)) reasons.push('ピボットテーブルがあり、書き戻すと壊れるおそれがあります');
  if (has(/^xl\/slicers\//i) || has(/^xl\/timelines\//i)) reasons.push('スライサーがあり、書き戻すと消えます');
  if (has(/^xl\/externalLinks\//i)) reasons.push('他のブックへのリンクがあり、書き戻すと壊れるおそれがあります');
  return { readOnlyReasons: reasons };
}

/* ---------- 読み込み ---------- */

function fromExcelValue(v: unknown): Value {
  if (v == null) return null;
  if (typeof v === 'number' || typeof v === 'string' || typeof v === 'boolean') return v;
  if (v instanceof Date) return jsDateToSerial(v);
  if (typeof v === 'object') {
    const o = v as Record<string, any>;
    if (typeof o.error === 'string') return { error: o.error };
    if (Array.isArray(o.richText)) return o.richText.map((t: { text: string }) => t.text).join('');
    if ('text' in o && 'hyperlink' in o) return fromExcelValue(o.text);
    if ('result' in o) return fromExcelValue(o.result);
  }
  return null;
}

/** 共有数式を普通の数式に展開する */
function expandSharedFormulas(ws: ExcelJS.Worksheet) {
  const fixes: { cell: ExcelJS.Cell; formula: string; result: unknown }[] = [];
  ws.eachRow({ includeEmpty: false }, (row) =>
    row.eachCell({ includeEmpty: false }, (cell) => {
      const v = cell.value as any;
      if (v && typeof v === 'object' && (v.sharedFormula || v.shareType === 'shared')) {
        fixes.push({ cell, formula: cell.formula, result: v.result });
      }
    }),
  );
  for (const f of fixes) f.cell.value = { formula: f.formula, result: f.result } as ExcelJS.CellFormulaValue;
}

/** 中身が壊れていて読めない（書き込みの途中で失敗したなど）。控えから戻せる */
export class BrokenXlsxError extends Error {
  constructor(fileName: string) {
    super(`${fileName} が壊れていて読めません`);
    this.name = 'BrokenXlsxError';
  }
}

export async function readXlsx(fileName: string, bytes: Uint8Array): Promise<Loaded> {
  // 空・zip でない：書き込みの途中で失敗したもの（.xls・パスワード付きは下の inspect で別の案内を出す）
  const ole = bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;
  if (!ole && !(bytes[0] === 0x50 && bytes[1] === 0x4b)) throw new BrokenXlsxError(fileName);
  const check = inspect(fileName, bytes);
  if (check.error) throw new Error(check.error);
  const book = new ExcelJS.Workbook();
  try {
    await book.xlsx.load(bytes.slice().buffer as ArrayBuffer);
  } catch {
    throw new BrokenXlsxError(fileName);
  }
  const wb = new Workbook();
  book.eachSheet((ws) => {
    expandSharedFormulas(ws);
    const sh = new Sheet(ws.name);
    sh.hidden = ws.state !== 'visible';
    sh.merges = [...((ws.model as any).merges ?? [])];
    ws.eachRow({ includeEmpty: false }, (row, r) =>
      row.eachCell({ includeEmpty: false }, (cell, c) => {
        if (cell.isMerged && cell.master !== cell) return;
        const raw = cell.value as any;
        const fmt = cell.numFmt && cell.numFmt !== 'General' ? cell.numFmt : undefined;
        const out: Cell = { v: fromExcelValue(raw) };
        if (raw && typeof raw === 'object' && typeof cell.formula === 'string' && cell.formula) out.f = cell.formula;
        if (fmt) out.fmt = fmt;
        if (out.v !== null || out.f || out.fmt) sh.set(r, c, out);
      }),
    );
    for (let c = 1; c <= Math.max(ws.columnCount, sh.maxCol); c++) {
      const w = ws.getColumn(c).width;
      if (w) sh.colWidths.set(c, w);
    }
    wb.sheets.push(sh);
  });
  return { wb, book, readOnlyReasons: check.readOnlyReasons };
}

/* ---------- 書き戻し ---------- */

function toExcelValue(v: Value): ExcelJS.CellValue {
  if (v === null) return null;
  if (isError(v)) return { error: v.error } as ExcelJS.CellErrorValue;
  return v;
}

export interface CellRef {
  sheet: string;
  row: number;
  col: number;
}

/**
 * 変更したセルを ExcelJS のブックに当てる。
 * result は数式の計算結果（Excel で開いたときに再計算するまでの表示用）。
 */
export function applyCells(loaded: Loaded, refs: Iterable<CellRef>, result: (ref: CellRef) => Value) {
  for (const ref of refs) {
    const sh = loaded.wb.sheet(ref.sheet);
    const ws = loaded.book.getWorksheet(sh?.name ?? ref.sheet);
    if (!sh || !ws) continue;
    const cell = sh.get(ref.row, ref.col);
    const xc = ws.getCell(ref.row, ref.col);
    if (!cell) {
      xc.value = null;
      continue;
    }
    if (cell.f) {
      xc.value = { formula: addXlfn(cell.f), result: toExcelValue(result(ref)) } as ExcelJS.CellFormulaValue;
    } else {
      xc.value = toExcelValue(cell.v);
    }
    if (cell.fmt && xc.numFmt !== cell.fmt) xc.numFmt = cell.fmt;
  }
}

/**
 * 数式セルすべての保存用の結果を、今の計算結果に揃える
 * （編集していない数式でも、参照先が変われば結果が変わるため）
 */
export function refreshResults(loaded: Loaded, result: (ref: CellRef) => Value) {
  for (const sh of loaded.wb.sheets) {
    const ws = loaded.book.getWorksheet(sh.name);
    if (!ws) continue;
    for (const [row, col, cell] of sh.entries()) {
      if (!cell.f) continue;
      const xc = ws.getCell(row, col);
      const v = xc.value as any;
      if (!v || typeof v !== 'object' || typeof v.formula !== 'string') continue;
      xc.value = { ...v, result: toExcelValue(result({ sheet: sh.name, row, col })) };
    }
  }
}

export async function writeXlsx(loaded: Loaded): Promise<Uint8Array> {
  // Excel で開いたときに全部計算し直させる
  loaded.book.calcProperties = { ...(loaded.book.calcProperties ?? {}), fullCalcOnLoad: true };
  const buf = await loaded.book.xlsx.writeBuffer();
  return new Uint8Array(buf as ArrayBuffer);
}
