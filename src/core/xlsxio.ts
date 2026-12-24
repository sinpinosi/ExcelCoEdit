/**
 * .xlsx の読み込みと書き戻し（ExcelJS）。
 * - 読み込んだ ExcelJS のブックを持ったままにし、書き戻すときは変更したセルだけ値を差し替える
 *   （罫線・色・列幅・結合などは ExcelJS が読んだまま残る）
 * - 共有数式は読み込み時に普通の数式へ展開する（元のセルを上書きすると ExcelJS が書き出せなくなるため）
 * - ExcelJS が捨てる部品（グラフ・ピボット・マクロなど）は取っておいて書き戻す。書き戻せない形を含むファイルは読み取り専用にする
 */
import ExcelJS from 'exceljs';
import { jsDateToSerial } from './format';
import { normRange } from './cellMerge';
import { fixWorkbookNames } from './definedNames';
import { readDrawings, writeDrawings } from './drawing';
import { readBookValidations, writeValidations } from './validation';
import { type KeptTables, readTables, restoreTables } from './tables';
import { type KeptComments, noteTexts, readComments, restoreComments } from './comments';
import { type KeptExternalLinks, readExternalLinks, restoreExternalLinks } from './externalLinks';
import { type KeptChartsheets, readChartsheets, restoreChartsheets } from './chartsheets';
import { PIVOT_MESSAGE, type KeptPivots, readPivots, restorePivots } from './pivots';
import { SLICER_MESSAGE, type KeptSlicers, readSlicers, restoreSlicers } from './slicers';
import { QUERY_MESSAGE, type KeptQueries, readQueries, restoreQueries } from './queries';
import { MACRO_MESSAGE, type KeptMacros, readMacros, restoreMacros } from './macros';
import { CONTROL_MESSAGE, type KeptControls, controlRefs, readControls, restoreControls } from './controls';
import { type KeptNames, finishBook, readKeptNames } from './finish';
import { type Cell, type Value, Sheet, Workbook, addXlfn, isError } from './model';
import { type CellStyle, type DefaultFont, diffStyle, readStyle, themeColors } from './style';
import { findIssues, issueText, type Issue } from './readonlyParts';
import { parseBorder } from './border';
import { readNames } from './names';
import { type KeptCondFmt, readCondFmt, restoreCondFmt } from './condFmt';

export interface Loaded {
  wb: Workbook;
  book: ExcelJS.Workbook;
  /** 空でなければ書き戻さない（理由の一覧） */
  readOnlyReasons: string[];
  /** 読み取り専用にした部品と、その場所（取り除いた別名のファイルを作るのに使う） */
  issues?: Issue[];
  /**
   * 元のファイルに無く、書き戻すときに作ったセルと、そこへ最後に書いた書式。
   * ExcelJS は新しいセルに行・列の書式を引き継ぐので、そのセルの書式は「最後に書いたもの」との差分だけを書く
   * （引き継いだ列の塗りなどを消さない。付けた太字を外したときは外す）
   */
  written?: Map<string, CellStyle | undefined>;
  /** 元のファイルのテーブルと書式が指す dxf・独自の表スタイル。ExcelJS が壊して書くので、保存のときに元の XML に差し替える */
  tables?: KeptTables;
  /** 元のファイルのメモ（コメント）の部品。ExcelJS が崩して書くので、保存のときに元の部品に差し替える */
  comments?: KeptComments;
  /** 元のファイルの他のブックへのリンクの部品。ExcelJS が捨てるので、保存のときに書き戻す */
  externalLinks?: KeptExternalLinks;
  /** 元のファイルのグラフシートの部品。ExcelJS が捨てるので、保存のときに元の位置に書き戻す */
  chartsheets?: KeptChartsheets;
  /** 元のファイルのピボットテーブルの部品。ExcelJS が捨てるので、保存のときに書き戻す */
  pivots?: KeptPivots;
  /** 元のファイルのスライサー・タイムラインの部品。ExcelJS が捨てるので、保存のときに書き戻す */
  slicers?: KeptSlicers;
  /** 元のファイルの条件付き書式。ExcelJS が一部の種類を落とすので、保存のときに元の XML を書き戻す */
  condFmt?: KeptCondFmt;
  /** 元のファイルのクエリ・接続の部品。ExcelJS が捨てるので、保存のときに書き戻す */
  queries?: KeptQueries;
  /** 元のファイルのマクロ（VBA・コード名・ブックの種類）。ExcelJS が捨てるので、保存のときに書き戻す */
  macros?: KeptMacros;
  /** 元のファイルのボタンなど（フォーム コントロール・ActiveX・埋め込みオブジェクト） */
  controls?: KeptControls;
  /** 元のファイルの名前の定義。ExcelJS がセル範囲以外を壊すので、保存のときに書き戻す */
  keptNames?: KeptNames;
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
  // シートの上のグラフは図形として部品ごと（drawing.ts）、グラフシートはシートごと（chartsheets.ts）、ピボットテーブル（pivots.ts）とスライサー・タイムライン（slicers.ts）も部品ごと書き戻す
  // 外部データの取り込み（クエリ・接続。queries.ts）・マクロ（macros.ts）・ボタン（controls.ts）も書き戻す。書き戻せない形だけ readXlsx で読み取り専用にする
  return { readOnlyReasons: [] };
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
  // グラフシートは ExcelJS に渡さない（localSheetId をワークシートだけの並びとして読むため）
  const chartsheets = await readChartsheets(bytes).catch(() => {
    throw new BrokenXlsxError(fileName);
  });
  const book = new ExcelJS.Workbook();
  try {
    await book.xlsx.load((chartsheets?.forExcelJS ?? bytes).slice().buffer as ArrayBuffer);
  } catch {
    throw new BrokenXlsxError(fileName);
  }
  const wb = new Workbook();
  const theme = themeColors(book);
  book.eachSheet((ws) => {
    expandSharedFormulas(ws);
    const sh = new Sheet(ws.name);
    sh.hidden = ws.state !== 'visible';
    sh.merges = [...((ws.model as any).merges ?? [])];
    // 入力規則は validation.ts で .xlsx から直接読み書きする（ExcelJS は別シート参照のリストを落とすため、ExcelJS には書かせない）
    (ws as any).dataValidations.model = {};
    // 条件付き書式も condFmt.ts で元の XML を書き戻す
    (ws as any).conditionalFormattings = [];
    // 書式だけの空のセルも読むため、ExcelJS の行・セルの配列を直接たどる（eachCell の includeEmpty は空のセルを作ってしまう）
    ((ws as any)._rows as (ExcelJS.Row | undefined)[]).forEach((row) => {
      if (!row) return;
      const r = row.number;
      ((row as any)._cells as (ExcelJS.Cell | undefined)[]).forEach((cell) => {
        if (!cell) return;
        const c = Number(cell.col);
        if (cell.isMerged && cell.master !== cell) return;
        const st = readCellStyle(cell, theme);
        if (st) sh.styles.set(Sheet.key(r, c), st);
        const link = (cell.value as { hyperlink?: unknown } | null)?.hyperlink;
        if (typeof link === 'string' && link) sh.links.set(Sheet.key(r, c), link);
        // 列全体に表示形式があるとき、「標準」のセルは標準と決めてあるものとして持つ
        const colFmt = (ws.getColumn(c) as { numFmt?: string }).numFmt;
        const fmt = cell.numFmt && cell.numFmt !== 'General' ? cell.numFmt : colFmt && colFmt !== 'General' ? 'General' : undefined;
        if (cell.type === ExcelJS.ValueType.Null) {
          // 空のセルの表示形式も読む（文字列にしてあるセルに 001 と打ったとき、文字のまま入れるため）
          if (fmt) sh.set(r, c, { v: null, fmt });
          return;
        }
        const raw = cell.value as any;
        const out: Cell = { v: fromExcelValue(raw) };
        if (raw && typeof raw === 'object' && typeof cell.formula === 'string' && cell.formula) out.f = cell.formula;
        if (fmt) out.fmt = fmt;
        if (out.v !== null || out.f || out.fmt) sh.set(r, c, out);
      });
    });
    // 値の無い列にも幅があることがある（ws.columns は幅などを決めた列まで）
    for (let c = 1; c <= Math.max(ws.columnCount, sh.maxCol, ws.columns?.length ?? 0); c++) {
      const w = ws.getColumn(c).width;
      if (w) sh.colWidths.set(c, w);
    }
    // 行の高さ。シートの標準の高さと同じ行は、指定なしとして扱う
    const defH = ws.properties?.defaultRowHeight;
    for (let r = 1; r <= ws.rowCount; r++) {
      const h = ws.findRow(r)?.height;
      if (h && h > 0 && h !== defH) sh.rowHeights.set(r, Math.min(h, 409));
    }
    // 非表示の行・列と、固定した行・列の数
    for (let r = 1; r <= ws.rowCount; r++) if (ws.findRow(r)?.hidden) sh.hiddenRows.add(r);
    for (let c = 1; c <= (ws.columns?.length ?? 0); c++) {
      const col = ws.getColumn(c);
      if (col.hidden) sh.hiddenCols.add(c);
      const f = (col as { numFmt?: string }).numFmt;
      if (f && f !== 'General') sh.colFmts.set(c, f);
    }
    const view = ws.views?.[0] as { state?: string; xSplit?: number; ySplit?: number } | undefined;
    if (view?.state === 'frozen') sh.freeze = { rows: Math.max(0, Math.trunc(view.ySplit ?? 0)), cols: Math.max(0, Math.trunc(view.xSplit ?? 0)) };
    wb.sheets.push(sh);
  });
  dropDefaultFont(wb);
  const drawings = await readDrawings(bytes, theme);
  for (const sh of wb.sheets) {
    const d = drawings.sheets.get(sh.name);
    if (!d) continue;
    sh.shapes = d.shapes;
    if (d.kept) sh.keptDrawing = d.kept;
  }
  const rules = await readBookValidations(bytes);
  for (const sh of wb.sheets) sh.validations = rules.get(sh.name) ?? [];
  // 読めなくても開けるようにする（名前・構造化参照を使う数式が計算できないだけ）
  Object.assign(wb, await readNames(bytes).catch(() => ({})));
  // フィルター（シートとテーブル）の範囲にある隠れた行は、フィルターで隠れたものとして扱う
  for (const sh of wb.sheets) {
    if (!sh.hiddenRows.size) continue;
    const af = book.getWorksheet(sh.name)?.autoFilter as string | { from: any; to: any } | null | undefined;
    const row = (p: any) => Number(typeof p === 'string' ? /\d+/.exec(p)?.[0] : p?.row);
    const areas = (wb.tables ?? []).filter((t) => t.sheet === sh.name).map((t) => [t.r1, t.r2]);
    if (af) areas.push(typeof af === 'string' ? (af.match(/\d+/g) ?? []).map(Number) : [row(af.from), row(af.to)]);
    for (const r of sh.hiddenRows) if (areas.some(([a, b]) => r > a && r <= (b ?? a))) sh.filteredRows.add(r);
  }
  const names = zipEntryNames(bytes);
  const tables = names.some((n) => /^xl\/tables\//i.test(n)) ? await readTables(bytes) : undefined;
  const comments = names.some((n) => /^xl\/(comments|threadedComments\/)|\.vml$/i.test(n)) ? await readComments(bytes) : undefined;
  if (comments) for (const sh of wb.sheets) sh.notes = noteTexts(comments, sh.name);
  const cond = await readCondFmt(bytes, theme);
  for (const sh of wb.sheets) sh.condRules = cond.rules.get(sh.name);
  // 部品の場所や有無ではなく workbook.xml の <externalReferences> で決める（部品が丸ごと無ければ broken）
  const externalLinks = await readExternalLinks(bytes);
  if (externalLinks) wb.externals = externalLinks.books;
  const old = [...check.readOnlyReasons, ...drawings.readOnly];
  if (externalLinks?.broken) old.push('他のブックへのリンクの部品が欠けていて、書き戻すと壊れるおそれがあります');
  if (chartsheets?.kept.broken) old.push('グラフシートの部品が欠けていて、書き戻すとグラフシートが消えます');
  if (chartsheets?.kept.unsupported) old.push(chartsheets.kept.unsupported);
  // 読めなければ読み取り専用にする（ピボットの部品が壊れ気味のファイル）
  const pivots = await readPivots(bytes).catch(() => ({ caches: [], sheets: new Map(), dxfs: new Map(), tableStyles: new Map(), ranges: new Map(), unsupported: ['ブック全体（部品が読めない）'] }) as KeptPivots);
  if (pivots?.unsupported.length) old.push(PIVOT_MESSAGE);
  for (const sh of wb.sheets) {
    const r = pivots?.ranges.get(sh.name);
    if (r?.length) sh.pivots = r;
  }
  const slicers = await readSlicers(bytes, pivots).catch(() => ({ book: [], names: [], sheets: new Map(), unsupported: ['ブック全体（部品が読めない）'], tableCols: new Map() }) as KeptSlicers);
  if (slicers?.unsupported.length) old.push(SLICER_MESSAGE);
  const queries = await readQueries(bytes).catch(() => ({ book: [], tables: new Map(), sheets: new Map(), names: [], unsupported: ['ブック全体（部品が読めない）'] }) as KeptQueries);
  // クエリの付いたテーブルを ExcelJS が読めていなければ、保存で付け先が無くなる（restoreQueries の例外）ので先に断る
  if (queries?.tables.size) {
    const loadedTables = new Set<string>();
    book.eachSheet((ws) => {
      for (const n of Object.keys((ws as unknown as { tables: Record<string, unknown> }).tables ?? {})) loadedTables.add(n);
    });
    for (const n of queries.tables.keys()) if (!loadedTables.has(n)) queries.unsupported.push(`テーブル「${n}」（読み込めない）`);
  }
  if (queries?.unsupported.length) old.push(QUERY_MESSAGE);
  const macros = await readMacros(bytes).catch(() => ({ book: [], root: [], sheets: new Map(), unsupported: ['ブック全体（部品が読めない）'] }) as KeptMacros);
  if (macros?.unsupported.length) old.push(MACRO_MESSAGE);
  const controls = await readControls(bytes).catch(() => ({ sheets: new Map(), unsupported: ['ブック全体（部品が読めない）'] }) as KeptControls);
  if (controls?.unsupported.length) old.push(CONTROL_MESSAGE);
  wb.controlRefs = controlRefs(controls, comments);
  // 理由には場所（シート名・グラフの名前など）を付ける。場所を調べられなかった理由はそのまま出す
  // 調べられなかったら（壊れ気味の部品など）、箇所なしの今までの理由だけを出す
  const issues = old.length ? await findIssues(fileName, bytes).catch(() => []) : [];
  const reasons = [...issues.map(issueText), ...old.filter((r) => !issues.some((i) => i.message === r))];
  return { wb, book, readOnlyReasons: reasons, issues, written: new Map(), tables, comments, condFmt: cond.kept, externalLinks, chartsheets: chartsheets?.kept, pivots, slicers, queries, macros, controls, keptNames: await readKeptNames(bytes) };
}

/**
 * ブックの既定のフォント（名前・大きさ）を決め、それと同じ指定は消す。
 * Excel は書式なしのセルも既定のフォントで出すが、画面では書式なしのセルは画面のフォントで出すので、
 * 既定のフォントを付けたセルだけ字体が変わって見えないようにする。大きさは既定に対する比で画面に出す（styleCss）。
 * ExcelJS は読み込んだ後に styles.xml の既定を捨てるので、セルで一番多く使われているものを既定とみなす
 */
function dropDefaultFont(wb: Workbook) {
  const names = new Map<string, number>();
  const sizes = new Map<number, number>();
  for (const sh of wb.sheets)
    for (const st of sh.styles.values()) {
      if (st.font) names.set(st.font, (names.get(st.font) ?? 0) + 1);
      if (st.size) sizes.set(st.size, (sizes.get(st.size) ?? 0) + 1);
    }
  const top = <T>(m: Map<T, number>) => [...m].sort((a, b) => b[1] - a[1])[0]?.[0];
  const name = top(names);
  wb.defaultFont = { ...(name ? { name } : {}), size: top(sizes) ?? 11 };
  for (const sh of wb.sheets)
    for (const [k, st] of sh.styles) {
      if (st.font === wb.defaultFont.name) delete st.font;
      if (st.size === wb.defaultFont.size) delete st.size;
      if (!Object.keys(st).length) sh.styles.delete(k);
    }
}

/** 結合の左上のセルなら、その結合の範囲 */
function mergeOf(xc: ExcelJS.Cell): { top: number; left: number; bottom: number; right: number } | undefined {
  return ((xc.worksheet as any)._merges?.[xc.address] as { model: { top: number; left: number; bottom: number; right: number } } | undefined)?.model;
}

const SIDE_NAMES = [
  ['bt', 'top'],
  ['bb', 'bottom'],
  ['bl', 'left'],
  ['br', 'right'],
] as const;

/**
 * セルの書式を読む。結合セルは左上のセルが外周の罫線を持つものとして、
 * 下の線は左下のセル、右の線は右上のセルから読む（Excel は外周のセルそれぞれに線を書く）
 */
function readCellStyle(xc: ExcelJS.Cell, theme: string[]): CellStyle | undefined {
  const st = readStyle(xc, theme) ?? {};
  const m = mergeOf(xc);
  if (m) {
    const ws = xc.worksheet;
    const from = (r: number, c: number, k: 'bb' | 'br') => {
      const cell = ws.findCell(r, c);
      const v = cell ? readStyle(cell, theme)?.[k] : undefined;
      if (v) st[k] = v;
      else delete st[k];
    };
    if (m.bottom > m.top) from(m.bottom, m.left, 'bb');
    if (m.right > m.left) from(m.top, m.right, 'br');
  }
  return Object.keys(st).length ? st : undefined;
}

/** 画面の書式（既定のフォントは持たない）と比べられるよう、ファイルのセルの書式を読む */
function fileStyle(xc: ExcelJS.Cell, theme: string[], def: DefaultFont): CellStyle | undefined {
  const st = readCellStyle(xc, theme);
  if (!st) return undefined;
  if (st.font === def.name) delete st.font;
  if (st.size === def.size) delete st.size;
  return st;
}

const argb = (hex: string) => ({ argb: 'FF' + hex.slice(1).toUpperCase() });

/**
 * セルの書式をファイルに書く。読んだときと違う項目だけを書き、変えていない項目（網かけの模様・テーマの色など）は残す。
 * ExcelJS は同じ書式のセルで style のオブジェクトを共有しているので、font などを直接書き換えず丸ごと差し替える
 */
function writeStyle(xc: ExcelJS.Cell, want: CellStyle | undefined, theme: string[], def: DefaultFont, base: { style: CellStyle | undefined } | null) {
  // base が無ければ元のファイルにあったセルで、今のファイルの書式と比べる。
  // あれば新しく作ったセル（行・列の書式を引き継いでいる）で、前に書いた書式と比べて変わった項目だけを書く
  const d = diffStyle(base ? base.style : fileStyle(xc, theme, def), want);
  if (!d) return;
  const style: Partial<ExcelJS.Style> = { ...xc.style };
  if (['color', 'font', 'size', 'bold', 'italic', 'underline', 'strike'].some((k) => k in d)) {
    const f: Partial<ExcelJS.Font> & Record<string, unknown> = { ...(xc.style?.font ?? {}) };
    if ('color' in d) {
      if (d.color) f.color = argb(d.color) as ExcelJS.Color;
      else delete f.color;
    }
    if ('font' in d) {
      const n = d.font ?? def.name;
      if (n) f.name = n;
      else delete f.name;
      // テーマのフォント（scheme）が残ると、Excel は名前よりテーマのフォントを使う
      delete f.scheme;
    }
    if ('size' in d) f.size = d.size ?? def.size;
    for (const k of ['bold', 'italic', 'strike'] as const)
      if (k in d) {
        if (d[k]) f[k] = true;
        else delete f[k];
      }
    if ('underline' in d) {
      if (d.underline) f.underline = d.underline;
      else delete f.underline;
    }
    style.font = f as ExcelJS.Font;
  }
  if ('fill' in d) {
    if (d.fill) style.fill = { type: 'pattern', pattern: 'solid', fgColor: argb(d.fill) as ExcelJS.Color };
    else delete style.fill;
  }
  if ('h' in d || 'v' in d || 'wrap' in d || 'indent' in d) {
    const a: Partial<ExcelJS.Alignment> = { ...(xc.style?.alignment ?? {}) };
    if ('h' in d) {
      if (d.h) a.horizontal = d.h;
      else delete a.horizontal;
    }
    if ('v' in d) {
      if (d.v) a.vertical = d.v;
      else delete a.vertical;
    }
    if ('wrap' in d) {
      if (d.wrap) a.wrapText = true;
      else delete a.wrapText;
    }
    if ('indent' in d) {
      if (d.indent) a.indent = d.indent;
      else delete a.indent;
    }
    if (Object.keys(a).length) style.alignment = a;
    else delete style.alignment;
  }
  xc.style = style as ExcelJS.Style;
  const sides = SIDE_NAMES.filter(([k]) => k in d);
  if (!sides.length) return;
  // 罫線。結合セルは外周のセルそれぞれに書く（左上のセルには、そのセルが外周に掛かる辺だけ）
  const m = mergeOf(xc);
  const r1 = Number(xc.row);
  const c1 = Number(xc.col);
  const { top, left, bottom, right } = m ?? { top: r1, left: c1, bottom: r1, right: c1 };
  const ws = xc.worksheet;
  const edge = { top: [top, top, left, right], bottom: [bottom, bottom, left, right], left: [top, bottom, left, left], right: [top, bottom, right, right] } as const;
  const touched = new Map<string, { cell: ExcelJS.Cell; border: Partial<ExcelJS.Borders> }>();
  for (const [k, side] of sides) {
    const b = parseBorder(d[k] ?? undefined);
    const [ra, rb, ca, cb] = edge[side];
    for (let r = ra; r <= rb; r++)
      for (let c = ca; c <= cb; c++) {
        const cell = ws.getCell(r, c);
        let e = touched.get(cell.address);
        if (!e) touched.set(cell.address, (e = { cell, border: { ...(cell.style?.border ?? {}) } }));
        if (b) e.border[side] = { style: b.style, color: argb(b.color) as ExcelJS.Color };
        else delete e.border[side];
      }
  }
  // ExcelJS は同じ書式のセルで style を共有しているので、丸ごと差し替える
  for (const { cell, border } of touched.values()) {
    const st: Partial<ExcelJS.Style> = { ...cell.style };
    if (Object.keys(border).length) st.border = border as ExcelJS.Borders;
    else delete st.border;
    cell.style = st as ExcelJS.Style;
  }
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
  const theme = themeColors(loaded.book);
  for (const ref of refs) {
    const sh = loaded.wb.sheet(ref.sheet);
    const ws = loaded.book.getWorksheet(sh?.name ?? ref.sheet);
    if (!sh || !ws) continue;
    const cell = sh.get(ref.row, ref.col);
    const key = `${ws.name}!${ref.row},${ref.col}`;
    const written = (loaded.written ??= new Map());
    const added = written.has(key) || !ws.findCell(ref.row, ref.col);
    const want = sh.style(ref.row, ref.col);
    const xc = ws.getCell(ref.row, ref.col);
    writeStyle(xc, want, theme, loaded.wb.defaultFont, added ? { style: written.get(key) } : null);
    if (added) written.set(key, want);
    if (!cell) {
      xc.value = null;
      sh.links.delete(Sheet.key(ref.row, ref.col));
      continue;
    }
    if (cell.f) {
      xc.value = { formula: addXlfn(cell.f), result: toExcelValue(result(ref)) } as ExcelJS.CellFormulaValue;
    } else {
      // 値が同じなら書かない（書式だけを変えたときに、文字ごとの書式やリンクを消さない）
      const old = xc.value as { formula?: unknown; sharedFormula?: unknown; hyperlink?: string } | null;
      const same = !(old && typeof old === 'object' && (old.formula || old.sharedFormula)) && fromExcelValue(old) === cell.v;
      // 文字を書き換えても、付いているリンクは残す（Excel と同じ）
      if (!same) xc.value = old && typeof old === 'object' && old.hyperlink && typeof cell.v === 'string' ? { ...(old as ExcelJS.CellHyperlinkValue), text: cell.v } : toExcelValue(cell.v);
    }
    if (!(xc.value as { hyperlink?: string } | null)?.hyperlink) sh.links.delete(Sheet.key(ref.row, ref.col));
    // numFmt の setter は共有の style を書き換えて、同じ書式の他のセルにも移るので、丸ごと差し替える
    if (cell.fmt && xc.numFmt !== cell.fmt) xc.style = { ...xc.style, numFmt: cell.fmt };
  }
}

/** 幅を変えた列を ExcelJS のブックに当てる（標準の幅に戻した列は幅の指定を外す） */
export function applyCols(loaded: Loaded, cols: Iterable<{ sheet: string; col: number }>) {
  for (const c of cols) {
    const sh = loaded.wb.sheet(c.sheet);
    const ws = loaded.book.getWorksheet(sh?.name ?? c.sheet);
    if (!sh || !ws) continue;
    ws.getColumn(c.col).width = sh.colWidths.get(c.col);
  }
}

/** 高さを変えた行を ExcelJS のブックに当てる（標準の高さに戻した行は高さの指定を外す） */
export function applyRows(loaded: Loaded, rows: Iterable<{ sheet: string; row: number }>) {
  for (const x of rows) {
    const sh = loaded.wb.sheet(x.sheet);
    const ws = loaded.book.getWorksheet(sh?.name ?? x.sheet);
    if (!sh || !ws) continue;
    const h = sh.rowHeights.get(x.row);
    if (h !== undefined) ws.getRow(x.row).height = h;
    else {
      const row = ws.findRow(x.row);
      if (row) delete (row as any).height;
    }
  }
}

/** ExcelJS のシートにある結合の範囲 */
function wsMerges(ws: ExcelJS.Worksheet): string[] {
  return Object.values(((ws as any)._merges ?? {}) as Record<string, { range: string }>).map((m) => m.range);
}

/**
 * シートの結合を手元のブックに揃える。'remove' は手元に無い結合を解除し、'add' は手元にあってファイルに無い結合を足す
 * （値を書く前に解除し、書いた後に結合する）
 */
export function applyMerges(loaded: Loaded, sheets: Iterable<string>, phase: 'remove' | 'add') {
  for (const name of sheets) {
    const sh = loaded.wb.sheet(name);
    const ws = loaded.book.getWorksheet(sh?.name ?? name);
    if (!sh || !ws) continue;
    const want = new Set(sh.merges.map(normRange).filter((r): r is string => !!r));
    const have = wsMerges(ws);
    if (phase === 'remove') {
      for (const m of have) if (!want.has(normRange(m) ?? '')) ws.unMergeCells(m);
    } else {
      const now = new Set(have.map(normRange));
      for (const m of want) if (!now.has(m)) ws.mergeCells(m);
    }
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

/**
 * ExcelJS は高さもセルも無い行を書き出さないので、非表示・アウトライン・行の書式だけが付いた空の行が消える
 * （Excel で非表示にした空の行が、保存すると表示に戻る）。そういう行にシートの標準の高さを入れて残す
 */
function keepEmptyRows(ws: ExcelJS.Worksheet) {
  const defH = ws.properties?.defaultRowHeight || 15;
  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.findRow(r);
    if (!row || (row as any).model) continue; // model が null の行だけが書き出されない
    const style = (row as unknown as { style?: object }).style;
    const styled = !!style && Object.keys(style).length > 0;
    if (row.hidden || row.outlineLevel || row.collapsed || styled) row.height = defH;
  }
}

export async function writeXlsx(loaded: Loaded): Promise<Uint8Array> {
  // Excel で開いたときに全部計算し直させる
  loaded.book.calcProperties = { ...(loaded.book.calcProperties ?? {}), fullCalcOnLoad: true };
  loaded.book.eachSheet((ws) => keepEmptyRows(ws));
  const buf = await loaded.book.xlsx.writeBuffer();
  // テーブルの見出しのセルの今の文字（テーブル名 → シート）
  const tableSheet = new Map<string, string>();
  loaded.book.eachSheet((ws) => {
    for (const name of Object.keys((ws as unknown as { tables: Record<string, unknown> }).tables ?? {})) tableSheet.set(name, ws.name);
  });
  const headerText = (table: string, row: number, col: number) => {
    const sheet = tableSheet.get(table);
    const v = sheet ? loaded.wb.sheet(sheet)?.get(row, col)?.v : null;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; // Excel の表示と同じ
    return v == null || typeof v === 'object' ? null : String(v);
  };
  // グラフシートは名前の番号（localSheetId）を直した後に戻す（fixWorkbookNames はワークシートだけの並びで番号を付ける）
  const withCharts = await restoreChartsheets(await fixWorkbookNames(new Uint8Array(buf as ArrayBuffer)), loaded.chartsheets);
  const withLinks = await restoreExternalLinks(withCharts, loaded.externalLinks);
  const withComments = await restoreComments(withLinks, loaded.comments);
  const withTables = await restoreTables(withComments, loaded.tables, headerText);
  const drawings = new Map(loaded.wb.sheets.map((sh) => [sh.name, { shapes: sh.shapes, kept: sh.keptDrawing }]));
  const withDrawings = await writeDrawings(withTables, drawings);
  const withValidations = await writeValidations(withDrawings, new Map(loaded.wb.sheets.map((sh) => [sh.name, sh.validations])));
  const withCond = await restoreCondFmt(withValidations, loaded.condFmt);
  const withQueries = await restoreQueries(await restoreSlicers(await restorePivots(withCond, loaded.pivots), loaded.slicers), loaded.queries);
  return finishBook(await restoreMacros(await restoreControls(withQueries, loaded.controls), loaded.macros), loaded.keptNames);
}
