/**
 * ブック・シート・セルの持ち方と、入力文字列の解釈。
 * 編集の記録（ops）には入力した文字列そのものを残し、当てるときにここで解釈する。
 */
import type { KeptDrawing, Shape } from './drawing';
import type { PivotRange } from './pivots';
import { dateToSerial } from './format';
import { XLFN_NAMES } from './functions';
import type { CondRule } from './condFmt';
import type { DefinedName, TableInfo } from './names';
import type { Validation } from './validation';
import { type CellStyle, type DefaultFont, type StylePatch, BASE_FONT, patchStyle } from './style';

export interface ErrorValue {
  error: string;
}
export type Value = number | string | boolean | ErrorValue | null;

export interface Cell {
  /** 値。数式のセルでは、ファイルに保存されていた計算結果（未対応の関数のときに表示する） */
  v: Value;
  /** 数式（先頭の = は付けない）。_xlfn. などの接頭辞はファイルのまま */
  f?: string;
  /** 表示形式（Excel の numFmt） */
  fmt?: string;
}

export const isError = (v: unknown): v is ErrorValue =>
  typeof v === 'object' && v !== null && typeof (v as ErrorValue).error === 'string';

// 列は 1〜16384（XFD）なので、16384 だと XFD 列と次の行の0列目が同じキーになる。1つ大きい2の累乗にする
const ROW_SHIFT = 32768;

/** セルに付いたリンク。範囲に付いたものは、範囲のセルで同じものを共有する */
export interface CellLink {
  url: string;
  /** 説明文（マウスを乗せると出る文字） */
  tip?: string;
  /** 付いているセル（Sheet.key）→ 読み込んだときの中身（空・HYPERLINK 関数・それ以外） */
  cells: Map<number, 'empty' | 'fn' | 'value'>;
}

export class Sheet {
  cells = new Map<number, Cell>();
  merges: string[] = [];
  colWidths = new Map<number, number>();
  /** 行の高さ（ポイント）。指定の無い行は入れない */
  rowHeights = new Map<number, number>();
  /** セルの書式（値の編集では変わらない。ツールバーで変える） */
  styles = new Map<number, CellStyle>();
  /** 図形（四角・吹き出しなど、画面に出して編集できるもの） */
  shapes: Shape[] = [];
  /** 編集できない図形（元の XML のまま、保存のときに書き戻す） */
  keptDrawing?: KeptDrawing;
  /** 入力規則（プルダウンなど） */
  validations: Validation[] = [];
  /** ピボットテーブルの範囲（中のセルは編集させない） */
  pivots?: PivotRange[];
  /** 条件付き書式（優先順位の順。画面に出すだけで、ツールでは変えない） */
  condRules?: CondRule[];
  /** 非表示の行・列と、固定した行・列の数（ファイルの設定。ツールでは変えない） */
  hiddenRows = new Set<number>();
  hiddenCols = new Set<number>();
  /** hiddenRows のうち、Excel のフィルターで隠れている行（まとめた操作で触らない） */
  filteredRows = new Set<number>();
  /** 列全体に付いた表示形式（値の無いセルに打ったときに使う） */
  colFmts = new Map<number, string>();
  freeze?: { rows: number; cols: number };
  /** メモの文字（Sheet.key → 文字） */
  notes?: Map<number, string>;
  /** ファイルにあるセルのリンク（HYPERLINK 関数ではないもの。Sheet.key → リンク）。外れたかどうかは links.ts の linkAlive で見る */
  links = new Map<number, CellLink>();
  maxRow = 0;
  maxCol = 0;
  hidden = false;
  constructor(public name: string) {}

  static key(row: number, col: number) {
    return row * ROW_SHIFT + col;
  }
  static at(key: number) {
    return { row: Math.floor(key / ROW_SHIFT), col: key % ROW_SHIFT };
  }
  get(row: number, col: number): Cell | undefined {
    return this.cells.get(Sheet.key(row, col));
  }
  set(row: number, col: number, cell: Cell | undefined) {
    const k = Sheet.key(row, col);
    if (!cell || (cell.v === null && !cell.f && !cell.fmt)) {
      this.cells.delete(k);
      return;
    }
    this.cells.set(k, cell);
    if (row > this.maxRow) this.maxRow = row;
    if (col > this.maxCol) this.maxCol = col;
  }
  /** セルの表示形式：セル自身 → 列全体 → 標準（undefined）。「標準」と決めてあるセルは 'General' を持つ */
  fmt(row: number, col: number): string | undefined {
    return this.get(row, col)?.fmt ?? this.colFmts.get(col);
  }
  /** 写す元として見たセル：ファイルに無いセルでも、列全体の表示形式があれば持たせる */
  source(row: number, col: number): Cell | undefined {
    const fmt = this.colFmts.get(col);
    return this.get(row, col) ?? (fmt ? { v: null, fmt } : undefined);
  }
  style(row: number, col: number): CellStyle | undefined {
    return this.styles.get(Sheet.key(row, col));
  }
  setStyle(row: number, col: number, s: CellStyle | undefined) {
    const k = Sheet.key(row, col);
    if (s && Object.keys(s).length) this.styles.set(k, s);
    else this.styles.delete(k);
  }
  /** 書式の一部を変える。既定と同じフォント名・大きさは持たない */
  patchStyle(row: number, col: number, patch: StylePatch, def: DefaultFont) {
    this.setStyle(row, col, patchStyle(this.style(row, col), patch, def));
  }
  /** 書式のあるセルの行・列 */
  *styledCells(): Generator<[number, number, CellStyle]> {
    for (const [k, s] of this.styles) yield [Math.floor(k / ROW_SHIFT), k % ROW_SHIFT, s];
  }
  *entries(): Generator<[number, number, Cell]> {
    for (const [k, c] of this.cells) yield [Math.floor(k / ROW_SHIFT), k % ROW_SHIFT, c];
  }

  /** 値か数式のあるセル（表示形式だけのセルは空とみなす。Excel の Ctrl+矢印と同じ） */
  filled(row: number, col: number): boolean {
    const c = this.get(row, col);
    return !!c && (c.v !== null || !!c.f);
  }

  /**
   * Ctrl+矢印の行き先（Excel と同じ）。
   * 今のセルと隣が両方埋まっていれば、続いているデータの端へ。
   * そうでなければ次に埋まっているセルへ。無ければシートの端へ。
   */
  jump(row: number, col: number, dRow: number, dCol: number): { row: number; col: number } {
    const inside = (r: number, c: number) => r >= 1 && c >= 1 && r <= MAX_ROW && c <= MAX_COL;
    let r = row + dRow;
    let c = col + dCol;
    if (!inside(r, c)) return { row, col };
    if (this.filled(row, col) && this.filled(r, c)) {
      while (inside(r + dRow, c + dCol) && this.filled(r + dRow, c + dCol)) {
        r += dRow;
        c += dCol;
      }
      return { row: r, col: c };
    }
    // 次に埋まっているセル。1セルずつ進むと、最終行からの Ctrl+↑ で100万回調べることになるので、
    // 埋まっているセルの中から同じ列（行）で一番近いものを探す
    let best = Infinity;
    for (const [cr, cc, cell] of this.entries()) {
      if (cell.v === null && !cell.f) continue;
      const d = dRow ? (cc === col ? (cr - row) * dRow : -1) : cr === row ? (cc - col) * dCol : -1;
      if (d > 0 && d < best) best = d;
    }
    if (best !== Infinity) return { row: row + best * dRow, col: col + best * dCol };
    return {
      row: dRow > 0 ? MAX_ROW : dRow < 0 ? 1 : row,
      col: dCol > 0 ? MAX_COL : dCol < 0 ? 1 : col,
    };
  }

  /** Ctrl+End の行き先：値か数式のある最後の行と最後の列 */
  lastUsed(): { row: number; col: number } {
    let row = 1;
    let col = 1;
    for (const [r, c, cell] of this.entries()) {
      if (cell.v === null && !cell.f) continue;
      if (r > row) row = r;
      if (c > col) col = c;
    }
    return { row, col };
  }
}

const MAX_ROW = 1048576;
const MAX_COL = 16384;

/** 他のブックのシートの値の控え（externalLink の sheetDataSet）。鍵は "行,列" */
export interface ExternalSheet {
  cells: Map<string, Value>;
  maxRow: number;
  maxCol: number;
}

export class Workbook {
  sheets: Sheet[] = [];
  /** 他のブック（数式の [1] の番号）→ シート名の小文字 → 値の控え */
  externals?: Map<number, Map<string, ExternalSheet>>;
  /** 名前の定義と、テーブルの範囲・列名（数式の計算に使う） */
  names?: DefinedName[];
  tables?: TableInfo[];
  /** ボタンなど（フォーム コントロール・ActiveX）が指すセルの式と、ボタンのあるシート */
  controlRefs?: { sheet: string; formula: string }[];
  /** ブックの既定のフォント（一番多く使われているもの） */
  defaultFont: DefaultFont = { ...BASE_FONT };
  sheet(name: string): Sheet | undefined {
    const lower = name.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === lower);
  }
}

/* ---------- 入力の解釈 ---------- */

export interface Parsed {
  v: Value;
  f?: string;
  /** 入力から推定した表示形式（セルに既存の書式が無いときだけ使う） */
  fmt?: string;
}

const NUM_RE = /^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?(?:[eE][+-]?\d+)?$/;

export function parseNumber(s: string): number | null {
  const t = s.trim();
  if (!t || !/\d/.test(t) || !NUM_RE.test(t)) return null;
  const n = Number(t.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
}

function toHalfWidth(s: string) {
  return s.replace(/[０-９．，－＋／：％]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0));
}

function validDate(y: number, m: number, d: number) {
  if (m < 1 || m > 12 || d < 1) return false;
  return d <= new Date(Date.UTC(y, m, 0)).getUTCDate();
}

/** "2026/12/13"・"2026-12-13"・"2026年12月13日"・"12/13"（今年）を日付のシリアル値にする */
export function parseDate(s: string, thisYear = new Date().getFullYear()): number | null {
  const t = toHalfWidth(s.trim());
  let m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(t) ?? /^(\d{4})年(\d{1,2})月(\d{1,2})日$/.exec(t);
  if (m) {
    const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
    return validDate(y, mo, d) ? dateToSerial(y, mo, d) : null;
  }
  m = /^(\d{1,2})\/(\d{1,2})$/.exec(t) ?? /^(\d{1,2})月(\d{1,2})日$/.exec(t);
  if (m) {
    const [mo, d] = [Number(m[1]), Number(m[2])];
    return validDate(thisYear, mo, d) ? dateToSerial(thisYear, mo, d) : null;
  }
  return null;
}

/** "9:30"・"9:30:15" を 1日 = 1 の小数にする */
export function parseTime(s: string): number | null {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(toHalfWidth(s.trim()));
  if (!m) return null;
  const [h, mi, se] = [Number(m[1]), Number(m[2]), Number(m[3] ?? 0)];
  if (mi > 59 || se > 59) return null;
  return (h * 3600 + mi * 60 + se) / 86400;
}

/** 打つとエラー値になる文字（Excel と同じ） */
const ERROR_TEXT = ['#N/A', '#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#NUM!', '#NULL!'];

/** セルに打ち込んだ文字列を、Excel と同じように数式・数値・真偽値・日付・文字列に振り分ける */
export function parseInput(raw: string, thisYear?: number): Parsed {
  if (raw === '') return { v: null };
  if (raw.startsWith('=') && raw.length > 1) return { v: null, f: raw.slice(1) };
  if (raw.startsWith("'")) return { v: raw.slice(1) };
  const t = raw.trim();
  if (/^true$/i.test(t)) return { v: true };
  if (/^false$/i.test(t)) return { v: false };
  const er = ERROR_TEXT.find((x) => x === t.toUpperCase());
  if (er) return { v: { error: er } };
  const half = toHalfWidth(t);
  const n = parseNumber(half);
  if (n !== null) return { v: n, fmt: /\d,\d{3}/.test(half) ? '#,##0' : undefined };
  const pm = /^(.+)%$/.exec(half);
  if (pm) {
    const p = parseNumber(pm[1]);
    if (p !== null) return { v: p / 100, fmt: pm[1].includes('.') ? '0.00%' : '0%' };
  }
  const ym = /^[¥￥]\s*(.+)$/.exec(t);
  if (ym) {
    const p = parseNumber(toHalfWidth(ym[1]));
    if (p !== null) return { v: p, fmt: '"¥"#,##0' };
  }
  const d = parseDate(t, thisYear);
  if (d !== null) return { v: d, fmt: /年/.test(t) ? 'yyyy"年"m"月"d"日"' : 'yyyy/m/d' };
  const tm = parseTime(t);
  if (tm !== null) return { v: tm, fmt: tm >= 1 ? '[h]:mm' : 'h:mm' };
  return { v: raw };
}

/** 数値のセルを数式バーで yyyy/m/d として出すか（日付の書式。時刻だけの書式は除く） */
export function inputAsDate(cell: Cell): boolean {
  if (typeof cell.v !== 'number' || cell.f || !cell.fmt || /^\[?h/i.test(cell.fmt)) return false;
  // "…" と [Red] のような指定、\d のような1文字の飾りは、日付の y・m・d ではない
  const bare = cell.fmt.replace(/"[^"]*"|\[[^\]]*\]|[\\_*]./g, '');
  return /[yd]/i.test(bare) || (/m/i.test(bare) && !/[hs]/i.test(bare));
}

/** 数式バー・入力欄に出す文字列（parseInput の逆） */
export function cellToInput(cell: Cell | undefined, fmtDate?: (serial: number, fmt: string) => string): string {
  if (!cell) return '';
  if (cell.f) return '=' + stripXlfn(cell.f);
  const v = cell.v;
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (isError(v)) return v.error;
  if (typeof v === 'number') {
    if (fmtDate && inputAsDate(cell)) return fmtDate(v, 'yyyy/m/d');
    if (cell.fmt && /%/.test(cell.fmt)) return String(Number((v * 100).toPrecision(15))) + '%';
    return String(Number(v.toPrecision(15)));
  }
  // 数値や日付に見える文字列と、' で始まる文字列は、' を付けて文字列のまま残す
  const p = parseInput(v);
  return typeof p.v === 'string' && !p.f && !v.startsWith("'") ? v : "'" + v;
}

/** ファイルの数式に付く _xlfn. / _xlws. を外す */
export function stripXlfn(f: string): string {
  return f.replace(/_xlfn\._xlws\.|_xlfn\.|_xlws\./gi, '');
}

/** Excel 2010 より後に入った関数は、ファイルに書くとき _xlfn. を付けないと Excel が #NAME? にする */
const XLFN = new Set([...XLFN_NAMES, 'FILTER', 'SORT']);
export function addXlfn(f: string): string {
  const stripped = stripXlfn(f);
  return mapOutsideStrings(stripped, (part) =>
    part.replace(/(^|[^A-Za-z0-9_.])([A-Za-z][A-Za-z0-9.]*)\s*\(/g, (m, pre: string, name: string) => {
      const up = name.toUpperCase();
      // JIS は画面だけの名前で、ファイルでは DBCS（JIS のまま書くと Excel で #NAME? になる）
      if (up === 'JIS') return `${pre}DBCS(`;
      if (!XLFN.has(up)) return m;
      const prefix = up === 'FILTER' || up === 'SORT' ? '_xlfn._xlws.' : '_xlfn.';
      return `${pre}${prefix}${up}(`;
    }),
  );
}

/** 数式の "..." と '...' と [...]（構造化参照の列名・他のブックの番号）の外側だけに置換をかける */
export function mapOutsideStrings(f: string, fn: (part: string) => string): string {
  let out = '';
  let buf = '';
  let i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '[') {
      out += fn(buf);
      buf = '';
      let depth = 0;
      let j = i;
      for (; j < f.length; j++) {
        if (f[j] === "'") j++;
        else if (f[j] === '[') depth++;
        else if (f[j] === ']' && --depth === 0) break;
      }
      out += f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === '"' || ch === "'") {
      out += fn(buf);
      buf = '';
      let j = i + 1;
      while (j < f.length) {
        if (f[j] === ch) {
          if (f[j + 1] === ch) {
            j += 2;
            continue;
          }
          break;
        }
        j++;
      }
      out += f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    buf += ch;
    i++;
  }
  return out + fn(buf);
}

/** 数式で使われている関数名（大文字・重複なし・_xlfn. なし） */
export function functionNames(f: string): string[] {
  const names = new Set<string>();
  mapOutsideStrings(stripXlfn(f), (part) => {
    for (const m of part.matchAll(/(?:^|[^A-Za-z0-9_.!$])([A-Za-z][A-Za-z0-9.]*)\s*\(/g)) names.add(m[1].toUpperCase());
    return part;
  });
  return [...names];
}
