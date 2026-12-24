/**
 * 共同編集の仕組み。共有フォルダを掲示板として使う。
 *
 * <ファイル名>.coedit/
 *   ops/<参加ID>.jsonl      自分の編集だけを1行ずつ追記（書き込みがぶつからない）
 *   presence/<参加ID>.json  名前・色・選択中のセル・編集中のセル（生存の判定はファイルの更新時刻）
 *   backup/                 書き戻す前の控え
 *   save.lock               書き戻し中の印
 *   state.json              最後に書き戻したときの .xlsx の更新時刻と、どこまでの編集を含めたか
 *   struct.json             行・列の挿入・削除の履歴（state.json の ep 件目までが .xlsx に当たっている）
 *
 * 時刻は PC ごとにずれるので、ファイルの更新時刻（ファイルサーバの時計）に合わせて補正する。
 */
import { Engine } from './formula';
import type { Dir, FileInfo } from './fs';
import { toBytes, toText } from './fs';
import { type Value, Sheet, Workbook, parseInput, stripXlfn } from './model';
import { normRange, putMerge, resolveMerges } from './cellMerge';
import { type Shape, cleanShape, shapeForOp } from './drawing';
import { type RuleData, type Validation, cleanRule, isRuleId, putRule, ruleForOp } from './validation';
import { type StructOp, StructError, applyStruct, isStructOp, parseRange, rangeText, shiftCell, shiftInput, shiftLine, shiftRect, shiftRule, shiftShape, shiftWorkbook } from './structure';
import { contentHash } from './merge';
import { type StylePatch, cleanPatch } from './style';
import { type Loaded, applyCells, applyCols, applyMerges, applyRows, readXlsx, refreshResults, writeXlsx } from './xlsxio';
import { type Issue, findIssues, issueText, removeIssues, removedName } from './readonlyParts';
import { pivotEditMessage, pivotOverlap } from './pivots';

export interface CellPos {
  sheet: string;
  row: number;
  col: number;
}

export interface Op extends CellPos {
  /** 補正した時刻（ミリ秒） */
  ts: number;
  user: string;
  seq: number;
  /** 打ち込んだ文字列そのもの（"" は消去）。書式だけを変えるときは無い */
  input?: string;
  /** 表示形式を変えるとき（input が無ければ値には触らない）。'General' は標準に戻す。無ければセルの表示形式を残す */
  fmt?: string;
  /** 書式を変える項目（項目ごとに後勝ち） */
  style?: StylePatch;
}

/** 列の幅を変える記録（row を持たないので、列幅を知らない古い版は読み飛ばす） */
export interface ColOp {
  sheet: string;
  col: number;
  ts: number;
  user: string;
  seq: number;
  /** 幅（Excel の文字数の単位）。null は標準の幅に戻す */
  width: number | null;
}

/** 列の幅を変えるときの1列分。width が undefined なら標準の幅に戻す */
export interface ColWidth {
  sheet: string;
  col: number;
  width: number | undefined;
}

/** Excel で設定できる列の幅の上限 */
export const MAX_COL_WIDTH = 255;

/** 行の高さを変える記録（col を持たないので、行の高さを知らない古い版は読み飛ばす） */
export interface RowOp {
  sheet: string;
  row: number;
  ts: number;
  user: string;
  seq: number;
  /** 高さ（ポイント）。null は標準の高さに戻す */
  height: number | null;
}

/** 行の高さを変えるときの1行分。height が undefined なら標準の高さに戻す */
export interface RowHeight {
  sheet: string;
  row: number;
  height: number | undefined;
}

/** Excel で設定できる行の高さの上限（ポイント） */
export const MAX_ROW_HEIGHT = 409;

/** セルの結合・解除の記録（row・col を持たないので、結合を知らない古い版は読み飛ばす） */
export interface MergeOp {
  sheet: string;
  /** "A1:B2"（大文字・左上:右下） */
  range: string;
  /** true は結合、false は解除 */
  on: boolean;
  ts: number;
  user: string;
  seq: number;
}

/** 結合・解除の1範囲分 */
export interface MergeChange {
  sheet: string;
  range: string;
  on: boolean;
}

/** 図形を足す・変える・消す記録（row・col・range を持たないので、図形を知らない古い版は読み飛ばす） */
export interface ShapeOp {
  sheet: string;
  id: string;
  /** 図形の中身（元の XML は含めない）。null は消す */
  shape: Omit<Shape, 'raw' | 'rawSig'> | null;
  ts: number;
  user: string;
  seq: number;
}

/** 入力規則を足す・変える・消す記録（id・row・col・range を持たないので、規則を知らない古い版は読み飛ばす） */
export interface ValidationOp {
  sheet: string;
  vid: string;
  /** 規則の中身（元の XML は含めない）。null は消す */
  rule: RuleData | null;
  ts: number;
  user: string;
  seq: number;
}

/** 入力規則の変更の1つ分。rule が null なら消す */
export interface RuleChange {
  sheet: string;
  vid: string;
  rule: Validation | null;
}

/** 図形の変更の1つ分。shape が null なら消す */
export interface ShapeChange {
  sheet: string;
  id: string;
  shape: Shape | null;
}

/** まとめて書くときの1セル分。input が無ければ値はそのまま */
export interface CellInput {
  pos: CellPos;
  input?: string;
  fmt?: string;
  style?: StylePatch;
}

export interface Presence {
  id: string;
  name: string;
  color: string;
  sel: CellPos | null;
  editing: (CellPos & { since: number }) | null;
}

export interface PeerPresence extends Presence {
  lastSeen: number;
}

interface SaveState {
  /** 書き戻した直後の .xlsx の更新時刻 */
  xlsxModified: number;
  /** 書き戻した人の手元のブックが、どの更新時刻の .xlsx から作られていたか */
  base: number;
  /** 書き戻しに含めた ops の位置（参加ID → バイト数） */
  offsets: Record<string, number>;
  savedBy: string;
  savedAt: number;
  /** 書き戻した直後の .xlsx の中身の指紋（古い版の記録には無い） */
  xlsxHash?: string;
  /** base の .xlsx の中身の指紋（古い版の記録には無い） */
  baseHash?: string;
  /** struct.json の何件目までが .xlsx に当たっているか（無ければ 0） */
  ep?: number;
}

const epOf = (o: any): number => (Number.isInteger(o?.ep) && o.ep >= 0 ? o.ep : 0);

/** struct.json の1件。before・after は当てる前と後の .xlsx の指紋（save 方式が、手元の .xlsx に何件目まで当たっているかを知るのに使う） */
export type StructRec = StructOp & { before?: string; after?: string };

/** 操作だけを取り出す（画面に渡す形） */
export const plainOp = (s: StructOp): StructOp => ({ sheet: s.sheet, axis: s.axis, at: s.at, n: s.n });

/** struct.json を読む（壊れた項目があれば、その手前まで） */
export function parseStructs(bytes: Uint8Array | undefined): StructRec[] {
  if (!bytes) return [];
  try {
    const j = JSON.parse(toText(bytes));
    if (!Array.isArray(j)) return [];
    const out: StructRec[] = [];
    for (const it of j) {
      if (!isStructOp(it)) break;
      out.push({
        ...plainOp(it),
        ...(typeof (it as any).before === 'string' ? { before: (it as any).before } : {}),
        ...(typeof (it as any).after === 'string' ? { after: (it as any).after } : {}),
      });
    }
    return out;
  } catch {
    return [];
  }
}

/** 行・列の挿入・削除を待つ間の編集の種類 */
type DeferKind = 'cells' | 'cols' | 'rows' | 'merges' | 'shapes' | 'rules';

/** 書き込みを待っている行・列の挿入・削除（画面には先に当てて見せている）と、その間の編集 */
export interface StructQueue {
  /** 1件目を積んだときの ep と履歴（画面の位置はこの並びに items を順に当てたもの） */
  viewEp: number;
  viewStructs: StructRec[];
  /** 積んだ操作。ok は書けたか（未定なら undefined） */
  items: { op: StructOp; ok?: boolean }[];
  /** 待つ間の編集。k は積んだときの items の件数（items[0..k-1] を当てた位置で書かれている） */
  deferred: { k: number; kind: DeferKind; items: any[] }[];
  /** 最後に積んだ操作の後片付けまで */
  tail: Promise<unknown>;
}

/** 前に積んだ行・列の操作ができなかったので、続けて積んだ操作もやめた */
export const STRUCT_CHAINED: SaveResult = {
  ok: false,
  reason: 'cancelled',
  detail: '先に行った行・列の挿入・削除ができなかったため、続けて行った挿入・削除もやめました',
};

/** 行・列の操作を選んだ後で、他の人の行・列の操作を取り込んだ */
export const STRUCT_MOVED: SaveResult = {
  ok: false,
  reason: 'cancelled',
  detail: '他の人が行・列を挿入・削除したため、位置が変わりました。画面を確かめて、もう一度選んでください',
};

/**
 * save.lock を書いてから、取られていないか確かめるまで待つ時間。
 * 同時に取ろうとした人の書き込みが届くのを待てばよいので、自分の読み書きにかかった時間の3倍（最短 0.5 秒）にし、
 * confirmMs（既定 1.5 秒）を超えない。サーバが速ければ早く確かめられる（倍率・最短は推測で決めた値）。
 * 相手の書き込みがこれより遅れて届いたときは、.xlsx を書く直前の checkLock で止める
 */
export function lockWaitMs(took: number, confirmMs: number): number {
  return Math.min(confirmMs, Math.max(500, took * 3));
}

/** 書く直前に save.lock が他の人の印に替わっていた */
export const LOCK_LOST = '他の人も同時に保存を始めたため、書き込みをやめました。少し待ってから、もう一度行ってください';

const sameName = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

/** 古い ep の記録を、今の行・列の位置へ付け替える。消えた行・列の記録は null */
export function shiftRecord(op: any, list: StructOp[]): any | null {
  let o = op;
  for (const s of list) {
    if (typeof o.vid === 'string') {
      if (o.rule) {
        const r = shiftRule(s, o.sheet, o.rule);
        o = { ...o, rule: r };
      }
    } else if (typeof o.id === 'string' && 'shape' in o) {
      if (o.shape) o = { ...o, shape: shiftShape(s, o.sheet, o.shape) };
    } else if (typeof o.range === 'string') {
      if (!sameName(o.sheet, s.sheet)) continue;
      const r = parseRange(o.range);
      const n = r && shiftRect(r, s);
      if (!n) return null;
      o = { ...o, range: rangeText(n) };
    } else if (o.row === undefined && Number.isInteger(o.col)) {
      // 列幅は列の操作だけで動く（行の操作で消えたと見なさない）
      const c = shiftLine(s, o.sheet, 'col', o.col);
      if (c === null) return null;
      o = { ...o, col: c };
    } else if (o.col === undefined && Number.isInteger(o.row)) {
      const r = shiftLine(s, o.sheet, 'row', o.row);
      if (r === null) return null;
      o = { ...o, row: r };
    } else {
      const p = shiftCell(s, o.sheet, o.row, o.col);
      if (!p) return null;
      o = { ...o, row: p.row, col: p.col, ...(typeof o.input === 'string' ? { input: shiftInput(s, o.sheet, o.input) } : {}) };
    }
  }
  return o;
}

/**
 * 同じ .xlsx かを比べる。両方に指紋があれば中身で、どちらかが古い版の記録で指紋が無ければ更新時刻で比べる
 * （更新時刻だけだと、ファイルサーバの時刻の粒度の中で書かれた変更や、更新時刻を保ったままの差し替えを見落とす）
 */
const same = (hashA: string | undefined, modA: number, hashB: string | undefined, modB: number) =>
  hashA && hashB ? hashA === hashB : modA === modB;
const sameXlsx = (s: SaveState, modified: number, hash: string) => same(s.xlsxHash, s.xlsxModified, hash, modified);

export type LockResult = { ok: true; token: string } | { ok: false; busy: SaveResult };

export type SaveResult =
  /** backup: 作った控えの名前（自動保存で控えを作らなかったときは空） */
  /** lost: シートが無くなっていて保存できなかったセルの数（save 方式） */
  | { ok: true; backup: string; pulled?: number; lost?: number }
  /** cancelled: ぶつかったセルの選択を取り消した（save 方式） */
  | { ok: false; reason: 'readonly' | 'busy' | 'conflict' | 'nothing' | 'cancelled'; detail?: string; pulled?: number; lost?: number };

export interface SessionOptions {
  dir: Dir;
  fileName: string;
  id: string;
  name: string;
  color?: string;
  /** 時計（テストで差し替える） */
  now?: () => number;
  sleep?: (ms: number) => Promise<void>;
  /** 確認を待つ時間（セルの編集の開始）。save.lock の確認はこれを上限に、読み書きが速ければ縮める（lockWaitMs） */
  confirmMs?: number;
  /** これより古い presence の人は居ないものとする（省くと presenceMs の3倍＋1秒） */
  aliveMs?: number;
  /** 読み書き・保存の間隔（省いたものは既定値） */
  timing?: Partial<Timing>;
}

export interface Timing {
  /** 他の人の編集・選択を読む間隔（realtime のみ） */
  pollMs: number;
  /** 自分の presence を書き直す間隔（realtime のみ） */
  presenceMs: number;
  /** 未保存の変更があれば保存する間隔。0 なら自動保存しない */
  autosaveMs: number;
  /** 自動保存で控えを作る間隔 */
  backupGapMs: number;
  /** 残す控えの数 */
  keepBackups: number;
}

export const COLORS = ['#e6194b', '#3cb44b', '#4363d8', '#f58231', '#911eb4', '#008080', '#f032e6', '#9a6324', '#800000', '#000075'];

export function colorFor(id: string): string {
  let h = 0;
  for (const ch of id) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return COLORS[h % COLORS.length];
}

export const samePos = (a: CellPos | null | undefined, b: CellPos | null | undefined) =>
  !!a && !!b && a.row === b.row && a.col === b.col && a.sheet.toLowerCase() === b.sheet.toLowerCase();

/** 表示形式の記録のキー（セルのキーに足す） */
const fmtKey = (k: string) => k + '\u0000#fmt';
const posKey = (p: CellPos) => `${p.sheet.toLowerCase()}\u0000${p.row}\u0000${p.col}`;
/** 列の幅の記録のキー（セルのキーと重ならないよう、行の代わりに c を入れる） */
const colKey = (p: { sheet: string; col: number }) => `${p.sheet.toLowerCase()}\u0000c\u0000${p.col}`;
/** 行の高さの記録のキー */
const rowKey = (p: { sheet: string; row: number }) => `${p.sheet.toLowerCase()}\u0000r\u0000${p.row}`;

/** 結合の記録のキー（範囲ごと） */
const mergeKey = (sheet: string, range: string) => `${sheet.toLowerCase()}\u0000m\u0000${range}`;

/** 図形の記録のキー（図形ごと） */
const shapeKey = (sheet: string, id: string) => `${sheet.toLowerCase()}\u0000s\u0000${id}`;
const ruleKey = (sheet: string, id: string) => `${sheet.toLowerCase()}\u0000v\u0000${id}`;
const isShapeId = (id: unknown): id is string => typeof id === 'string' && /^[\w-]{1,40}$/.test(id);

/** 後勝ちの順番（時刻 → 参加ID → 連番） */
function later(a: Pick<Op, 'ts' | 'user' | 'seq'>, b: Pick<Op, 'ts' | 'user' | 'seq'>): boolean {
  if (a.ts !== b.ts) return a.ts > b.ts;
  if (a.user !== b.user) return a.user > b.user;
  return a.seq > b.seq;
}

/**
 * 図形の一覧の id の図形を置き換える（無ければ末尾に足す、shape が null なら消す）。
 * 置き換えるときは元の XML を引き継ぐ（中身が元に戻ったら元の XML のまま書ける）
 */
export function putShape(list: Shape[], id: string, shape: Shape | null) {
  const i = list.findIndex((x) => x.id === id);
  if (!shape) {
    if (i >= 0) list.splice(i, 1);
    return;
  }
  const old = list[i];
  const next: Shape = { ...shape, id };
  delete next.raw;
  delete next.rawSig;
  if (old?.raw !== undefined) {
    next.raw = old.raw;
    next.rawSig = old.rawSig;
  }
  if (i >= 0) list[i] = next;
  else list.push(next);
}

/**
 * 入力した文字列をセルに当てる。表示形式はセルに既にあればそれを残す。
 * newFmt を渡したらその表示形式にする（'General' は標準。ファイルへ書き戻すときに前の表示形式を消すため、そのまま持つ）
 */
export function applyInput(sheet: Sheet, row: number, col: number, input: string, newFmt?: string) {
  const old = sheet.get(row, col);
  const p = parseInput(input);
  const keep = newFmt !== undefined ? (newFmt === 'General' && !sheet.fmt(row, col) ? undefined : newFmt) : old?.fmt;
  if (p.v === null && !p.f) {
    sheet.set(row, col, keep ? { v: null, fmt: keep } : undefined);
    return;
  }
  const fmt = newFmt !== undefined ? keep : (old?.fmt ?? p.fmt);
  // 数式が同じなら、前の結果を持ち越す（計算できない関数は、ファイルにあった結果を見せるため）
  const v = p.f && old?.f && p.f === stripXlfn(old.f) ? old.v : p.v;
  sheet.set(row, col, { v, ...(p.f ? { f: p.f } : {}), ...(fmt ? { fmt } : {}) });
}

/** 表示形式だけを変える（値はそのまま） */
export function applyFmt(sheet: Sheet, row: number, col: number, fmt: string) {
  const old = sheet.get(row, col);
  const keep = fmt === 'General' && !sheet.fmt(row, col) ? undefined : fmt;
  if (!old && !keep) return;
  const { fmt: _drop, ...rest } = old ?? { v: null };
  sheet.set(row, col, { ...rest, ...(keep ? { fmt: keep } : {}) });
}

/**
 * 文字列の表示形式（@）のセルに打った物は、数や日付に直さず文字のまま入れる（Excel と同じ。001 など）。
 * 打った時点で決めて記録に書く（記録を読む順番で結果が変わらないように）
 */
export function typedInput(sheet: Sheet | undefined, row: number, col: number, input: string | undefined, fmt: string | undefined): { input?: string; fmt?: string } {
  if (input && fmt === undefined && sheet) {
    const own = sheet.get(row, col)?.fmt;
    const now = sheet.fmt(row, col);
    if (now === '@') return { input: input.startsWith("'") ? input : "'" + input, fmt: '@' };
    // 日付や % のように、打った文字から決まる表示形式も記録に書く（同じころの古い「標準」に負けて消えないように）
    const auto = now && now !== 'General' ? (own ? undefined : now) : parseInput(input).fmt;
    if (auto) return { input, fmt: auto };
  }
  return { ...(input !== undefined ? { input } : {}), ...(fmt !== undefined ? { fmt } : {}) };
}

const MAX_ROW = 1048576;
const MAX_COL = 16384;
const isInt = (n: unknown, lo: number, hi: number): n is number => Number.isInteger(n) && (n as number) >= lo && (n as number) <= hi;

/** 他の人が書いたファイルの中身は信用しない（壊れた行・細工した行を捨てる） */
export function validPos(p: any): p is CellPos {
  return !!p && typeof p.sheet === 'string' && isInt(p.row, 1, MAX_ROW) && isInt(p.col, 1, MAX_COL);
}
const DAY = 24 * 60 * 60 * 1000;
/** now はファイルサーバの時計。ts が極端に先の行は、以後のすべての編集に勝ってしまうので捨てる */
function validOp(o: any, now: number): o is Op {
  const x = o as any;
  // 書式が読めない行（新しい版が書いた項目など）でも、値は受け付ける。書式だけを捨てる
  if (x && typeof x === 'object' && x.style !== undefined) {
    const st = cleanPatch(x.style);
    if (st) x.style = st;
    else delete x.style;
  }
  return (
    validPos(o) &&
    Number.isFinite(x.ts) &&
    // 過去の行は、保存されずに何日も残った編集かもしれないので通す
    x.ts > 0 &&
    x.ts <= now + DAY &&
    typeof x.user === 'string' &&
    isInt(x.seq, 0, Number.MAX_SAFE_INTEGER) &&
    (x.input === undefined || typeof x.input === 'string') &&
    (x.fmt === undefined || (typeof x.fmt === 'string' && x.fmt.length <= 255)) &&
    (x.input !== undefined || x.fmt !== undefined || x.style !== undefined)
  );
}
function validColOp(o: any, now: number): o is ColOp {
  return (
    !!o &&
    typeof o === 'object' &&
    o.row === undefined &&
    typeof o.sheet === 'string' &&
    isInt(o.col, 1, MAX_COL) &&
    Number.isFinite(o.ts) &&
    o.ts > 0 &&
    o.ts <= now + DAY &&
    typeof o.user === 'string' &&
    isInt(o.seq, 0, Number.MAX_SAFE_INTEGER) &&
    (o.width === null || (typeof o.width === 'number' && o.width > 0 && o.width <= MAX_COL_WIDTH))
  );
}
function validRowOp(o: any, now: number): o is RowOp {
  return (
    !!o &&
    typeof o === 'object' &&
    o.col === undefined &&
    typeof o.sheet === 'string' &&
    isInt(o.row, 1, MAX_ROW) &&
    Number.isFinite(o.ts) &&
    o.ts > 0 &&
    o.ts <= now + DAY &&
    typeof o.user === 'string' &&
    isInt(o.seq, 0, Number.MAX_SAFE_INTEGER) &&
    (o.height === null || (typeof o.height === 'number' && o.height > 0 && o.height <= MAX_ROW_HEIGHT))
  );
}
function validShapeOp(o: any, now: number): o is ShapeOp {
  if (
    !(
      !!o &&
      typeof o === 'object' &&
      o.row === undefined &&
      o.col === undefined &&
      o.range === undefined &&
      typeof o.sheet === 'string' &&
      isShapeId(o.id) &&
      Number.isFinite(o.ts) &&
      o.ts > 0 &&
      o.ts <= now + DAY &&
      typeof o.user === 'string' &&
      isInt(o.seq, 0, Number.MAX_SAFE_INTEGER)
    )
  )
    return false;
  if (o.shape === null) return true;
  const sh = cleanShape(o.shape, o.id);
  if (!sh) return false;
  o.shape = sh;
  return true;
}
function validRuleOp(o: any, now: number): o is ValidationOp {
  if (
    !(
      !!o &&
      typeof o === 'object' &&
      o.id === undefined &&
      o.row === undefined &&
      o.col === undefined &&
      o.range === undefined &&
      typeof o.sheet === 'string' &&
      isRuleId(o.vid) &&
      Number.isFinite(o.ts) &&
      o.ts > 0 &&
      o.ts <= now + DAY &&
      typeof o.user === 'string' &&
      isInt(o.seq, 0, Number.MAX_SAFE_INTEGER)
    )
  )
    return false;
  if (o.rule === null) return true;
  const r = cleanRule(o.rule, o.vid);
  if (!r) return false;
  o.rule = ruleForOp(r);
  return true;
}
function validMergeOp(o: any, now: number): o is MergeOp {
  return (
    !!o &&
    typeof o === 'object' &&
    o.row === undefined &&
    o.col === undefined &&
    typeof o.sheet === 'string' &&
    typeof o.range === 'string' &&
    normRange(o.range) === o.range &&
    typeof o.on === 'boolean' &&
    Number.isFinite(o.ts) &&
    o.ts > 0 &&
    o.ts <= now + DAY &&
    typeof o.user === 'string' &&
    isInt(o.seq, 0, Number.MAX_SAFE_INTEGER)
  );
}
function cleanPresence(p: any, id: string): Presence | null {
  if (!p || typeof p !== 'object') return null;
  const editing = p.editing && validPos(p.editing) && Number.isFinite(p.editing.since) ? { sheet: p.editing.sheet, row: p.editing.row, col: p.editing.col, since: p.editing.since } : null;
  return {
    id,
    name: typeof p.name === 'string' ? p.name.slice(0, 40) : '?',
    // 色は画面の style に入れるので、#rrggbb だけを通す
    color: typeof p.color === 'string' && /^#[0-9a-f]{6}$/i.test(p.color) ? p.color : colorFor(id),
    sel: validPos(p.sel) ? { sheet: p.sel.sheet, row: p.sel.row, col: p.sel.col } : null,
    editing,
  };
}

function concat(a: Uint8Array, b: Uint8Array) {
  const r = new Uint8Array(a.length + b.length);
  r.set(a);
  r.set(b, a.length);
  return r;
}

/** 間隔の既定値（設定ファイルが無いとき）。.xlsx を丸ごと書く自動保存は数分おきにする */
export const DEFAULT_TIMING: Timing = {
  pollMs: 1000,
  presenceMs: 3000,
  autosaveMs: 5 * 60 * 1000,
  backupGapMs: 30 * 60 * 1000,
  /** 30分おきなら約10時間分 */
  keepBackups: 20,
};

/** name が「base_YYYYMMDD-HHMMSS.ext」（stamp で作った控えの名前）か */
function isBackupOf(name: string, base: string, ext: string) {
  if (!name.startsWith(base + '_') || !name.endsWith(ext)) return false;
  return /^\d{8}-\d{6}$/.test(name.slice(base.length + 1, name.length - ext.length));
}

function stamp(d = new Date()) {
  const z = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${z(d.getMonth() + 1)}${z(d.getDate())}-${z(d.getHours())}${z(d.getMinutes())}${z(d.getSeconds())}`;
}

/* ---------- 壊れた .xlsx を控えから戻す ---------- */

async function backupDirOf(dir: Dir, fileName: string): Promise<Dir | null> {
  try {
    return await (await dir.getDir(fileName + '.coedit', false)).getDir('backup', false);
  } catch (e) {
    if (e instanceof DOMException && (e.name === 'NotFoundError' || e.name === 'TypeMismatchError')) return null;
    throw e;
  }
}

/**
 * 読める控えのうち、いちばん新しいもの（無ければ null）。
 * 壊れたファイルの控えが作られていることもあるので、新しい順に読んで確かめる
 */
export async function findGoodBackup(
  dir: Dir,
  fileName: string,
): Promise<{ name: string; lastModified: number; brokenHash: string } | null> {
  const bdir = await backupDirOf(dir, fileName);
  if (!bdir) return null;
  // 戻すかを聞いている間に誰かが直したら戻さないよう、今の .xlsx の指紋を控えておく
  const cur = await dir.read(fileName);
  const brokenHash = cur ? contentHash(cur.bytes) : '';
  const base = fileName.replace(/\.[^.]+$/, '');
  const ext = fileName.slice(base.length);
  const names = (await bdir.list())
    .filter((e) => e.kind === 'file' && isBackupOf(e.name, base, ext))
    .map((e) => e.name)
    .sort()
    .reverse();
  for (const name of names) {
    const f = await bdir.read(name);
    if (!f) continue;
    try {
      await readXlsx(fileName, f.bytes);
      return { name, lastModified: f.lastModified, brokenHash };
    } catch {
      // この控えも読めない：1つ前を見る
    }
  }
  return null;
}

/**
 * .xlsx を控えの中身で置き換える。今の .xlsx は「<名前>_壊れた_<日時>」として控えのフォルダに残す
 * （このツールで読めないだけの正しいファイルだったときに、取り戻せるように）。残した名前を返す。
 * 今の .xlsx が brokenHash（戻すかを聞いたときの指紋）と違えば、誰かが書き直したので戻さない
 */
export async function restoreBackup(
  dir: Dir,
  fileName: string,
  backupName: string,
  brokenHash: string,
  now = new Date(),
): Promise<string> {
  const bdir = await backupDirOf(dir, fileName);
  const good = bdir && (await bdir.read(backupName));
  if (!bdir || !good) throw new Error(`控え ${backupName} が見つかりません`);
  const base = fileName.replace(/\.[^.]+$/, '');
  const ext = fileName.slice(base.length);
  let kept = '';
  const cur = await dir.read(fileName);
  if ((cur ? contentHash(cur.bytes) : '') !== brokenHash) throw new Error(`${fileName} が他で書き直されたので、戻しませんでした。開き直してください`);
  if (cur) {
    // 同じ秒に2人が戻しても重ならないよう、乱数を足す
    kept = `${base}_壊れた_${stamp(now)}-${Math.random().toString(36).slice(2, 6)}${ext}`;
    await bdir.write(kept, cur.bytes);
  }
  await dir.write(fileName, good.bytes);
  return kept;
}

export class Session {
  readonly id: string;
  name: string;
  readonly color: string;
  loaded!: Loaded;
  engine!: Engine;
  /** 開いたときに .xlsx が外（Excel）で変更されていた／保存しようとしたら変更されていた */
  externalChange = false;

  /** 変更があったセル（画面の再描画用）。呼ぶたびに空にする */
  onCells: (cells: CellPos[]) => void = () => {};
  onPresence: () => void = () => {};
  /** 列の幅が変わった（画面は列の位置を取り直す） */
  onCols: () => void = () => {};
  /** 行の高さが変わった（画面は行の位置を取り直す） */
  onRows: () => void = () => {};
  /** セルの結合が変わった（画面は結合を取り直す） */
  onMerges: () => void = () => {};
  /** 図形が変わった（画面は図形を描き直す） */
  onShapes: () => void = () => {};
  /** 入力規則が変わった（画面は ▼ を描き直す） */
  onRules: () => void = () => {};
  /** 変更を断った（ピボットテーブルの中など。画面は文を出す） */
  onBlocked: (msg: string) => void = () => {};

  /** 範囲がピボットテーブルに重なるなら断りの文（ピボットの中は Excel でしか変えられない） */
  pivotBlock(sheet: string, r: { r1: number; c1: number; r2: number; c2: number }, wb: Workbook = this.loaded.wb): string | undefined {
    const p = pivotOverlap(wb.sheet(sheet)?.pivots, r);
    return p ? pivotEditMessage(p.name) : undefined;
  }

  /** セルがピボットテーブルの中なら断りの文 */
  pivotBlockAt(pos: CellPos, wb: Workbook = this.loaded.wb): string | undefined {
    return this.pivotBlock(pos.sheet, { r1: pos.row, c1: pos.col, r2: pos.row, c2: pos.col }, wb);
  }
  /** 行・列の挿入・削除でブックが替わった（画面は描き直す）。ops は、今の画面の位置を新しいブックの位置へ移す操作（順に）。
   * null なら付け替えられない（履歴が作り直された等。画面は編集・元に戻すの履歴を捨てる）。
   * others は他の人の操作を含むか（false なら、自分のできなかった操作を戻すだけ） */
  onStruct: (ops: StructOp[] | null, others: boolean) => void = () => {};
  /** 行・列の挿入・削除の結果を、書き終わる前に見せ始めた（画面は workbook・viewEngine を読み直す） */
  onPreview: () => void = () => {};

  /** 書き終わる前に見せている挿入・削除の結果（手元のブックは変えない。待っている間の編集もここに当てる） */
  private preview: { wb: Workbook; engine: Engine } | null = null;
  /** 書き込みを待っている行・列の挿入・削除と、その間の編集（無ければ null） */
  protected structQ: StructQueue | null = null;

  /** 'save' 方式（MergeSession）は他の人の位置・鍵を扱わない */
  readonly mode: 'realtime' | 'save' = 'realtime';

  protected dir: Dir;
  readonly fileName: string;
  protected now: () => number;
  protected sleep: (ms: number) => Promise<void>;
  protected confirmMs: number;
  /** 取ったロックの中から保存を呼ぶ間だけ、そのロックの印を置く（takeLock がそれを返す） */
  protected heldLock: string | null = null;
  private aliveMs: number;
  readonly timing: Timing;

  protected work!: Dir;
  private opsDir!: Dir;
  private presenceDir!: Dir;
  protected backupDir!: Dir;

  /** 自分の時計とファイルサーバの時計の差 */
  protected skew = 0;
  private seq = 0;
  private readOffsets = new Map<string, number>();
  private partial = new Map<string, Uint8Array>();
  private stamps = new Map<string, Pick<Op, 'ts' | 'user' | 'seq'>>();
  /** 開いてから変更があったセル（書き戻しの対象） */
  private touched = new Map<string, CellPos>();
  /** 開いてから幅が変わった列（書き戻しの対象） */
  private touchedCols = new Map<string, { sheet: string; col: number }>();
  /** 開いてから高さが変わった行（書き戻しの対象） */
  private touchedRows = new Map<string, { sheet: string; row: number }>();
  /** 開いたときの結合（シート名の小文字 → 範囲）。記録を当てるたびに、ここから求め直す */
  private mergeBase = new Map<string, string[]>();
  /** 範囲ごとの最新の結合・解除の記録（シート名の小文字 → 範囲 → 記録） */
  private mergeRecs = new Map<string, Map<string, Pick<MergeOp, 'on' | 'ts' | 'user' | 'seq'>>>();
  /** 開いてから結合が変わったシート（書き戻しの対象） */
  private touchedMerges = new Set<string>();
  private peers = new Map<string, PeerPresence>();
  private me: Presence;
  private lastPresenceWrite = 0;
  private presenceDirty = true;
  /** 手元のブックがどの更新時刻の .xlsx から作られているか（自分や同じ基準の人が保存したら進める） */
  private baseModified = 0;
  /** 手元のブックの元になった .xlsx の中身の指紋 */
  private baseHash = '';
  /** 取り消した編集（開始時刻） */
  private abandoned = new Set<number>();
  /** 確認を待っている編集（開始時刻） */
  private pending = new Set<number>();
  /** ops の読み書きを1本に並べる（並行すると追記が消えたり位置がずれたりする） */
  private opsQueue: Promise<unknown> = Promise.resolve();
  private stateRaw = '';
  /** 手元のブックに当たっている行・列の操作の件数（struct.json の先頭から） */
  protected ep = 0;
  /** struct.json の先頭 ep 件 */
  protected structs: StructRec[] = [];
  /** ep の新しい記録を読んだ（読み直しが要る） */
  private needReload = false;
  protected timer: ReturnType<typeof setInterval> | null = null;
  protected autosaveTimer: ReturnType<typeof setInterval> | null = null;
  private ticking = false;

  constructor(o: SessionOptions) {
    this.dir = o.dir;
    this.fileName = o.fileName;
    this.id = o.id;
    this.name = o.name;
    this.color = o.color ?? colorFor(o.id);
    this.now = o.now ?? (() => Date.now());
    this.sleep = o.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
    this.confirmMs = o.confirmMs ?? 1500;
    this.timing = { ...DEFAULT_TIMING, ...o.timing };
    // presence は読み書きの回（pollMs ごと）で presenceMs たっていれば書くので、間隔は2つの長い方。
    // 2回書き損ねても消えない長さにする（既定 3秒 → 10秒）
    this.aliveMs = o.aliveMs ?? Math.max(this.timing.presenceMs, this.timing.pollMs) * 3 + 1000;
    this.me = { id: this.id, name: this.name, color: this.color, sel: null, editing: null };
  }

  /** 画面に出すブック（挿入・削除の結果を先に見せている間はそちら） */
  get workbook(): Workbook {
    return this.preview?.wb ?? this.loaded.wb;
  }
  /** 画面に出す値の計算（workbook と対になる） */
  get viewEngine(): Engine {
    return this.preview?.engine ?? this.engine;
  }

  /** 先に見せていた結果をやめる。見せていたら true（画面は手元のブックを読み直す） */
  endPreview(): boolean {
    const had = !!this.preview;
    this.preview = null;
    return had;
  }
  get readOnlyReasons(): string[] {
    return this.loaded.readOnlyReasons;
  }
  /** マクロ（VBA）の入ったブックか */
  get hasMacros(): boolean {
    return !!this.loaded.macros?.book.some((r) => r.type.endsWith('/vbaProject'));
  }
  /** 読み取り専用にした部品と場所 */
  get readOnlyIssues(): Issue[] {
    return this.loaded.issues ?? [];
  }
  /**
   * 読み取り専用にした部品を取り除いた別名のファイルを、同じフォルダに作る（元のファイルは変えない）。作ったファイルの名前を返す
   */
  async writeRemovedCopy(): Promise<string> {
    const file = await this.dir.read(this.fileName);
    if (!file) throw new Error(`${this.fileName} が見つかりません`);
    const issues = await findIssues(this.fileName, file.bytes);
    const bytes = await removeIssues(this.fileName, file.bytes);
    // 作ったファイルがまた読み取り専用になるなら作らない（同じボタンで除去版が増え続けないように）
    const left = await findIssues(this.fileName, bytes);
    if (left.length) throw new Error(`取り除けない部分が残ります（${left.map(issueText).join('、')}）`);
    const used = new Set((await this.dir.list()).map((e) => e.name.toLowerCase()));
    const name = removedName(this.fileName, issues, (n) => used.has(n.toLowerCase()));
    // 調べてから書くまでに、他の人が同じ名前で作っていたら上書きしない
    if (await this.dir.read(name)) throw new Error(`${name} が他の人に作られました。もう一度押してください`);
    await this.dir.write(name, bytes);
    return name;
  }
  /** 補正した今の時刻（ファイルサーバの時計） */
  serverNow() {
    return this.now() + this.skew;
  }

  /* ---------- 開く ---------- */

  async open() {
    this.work = await this.dir.getDir(this.fileName + '.coedit');
    this.opsDir = await this.work.getDir('ops');
    this.presenceDir = await this.work.getDir('presence');
    this.backupDir = await this.work.getDir('backup');
    await this.loadBase();
    await this.writePresence(true);
    await this.pullOps();
    await this.pullPresence();
  }

  /**
   * .xlsx と state.json の組を読み、手元のブックと記録の読み位置をそこへ合わせる（開くとき・行や列の操作の後の読み直し）。
   * 当てた記録の印・保存待ちの印は捨てる（ops を state の位置から読み直して当て直す）
   */
  private async loadBase() {
    // state → .xlsx → state の順に読み、間に誰かが保存していたら読み直す（.xlsx と offsets の組がずれないように）
    let file: FileInfo | null = null;
    let state: SaveState | null = null;
    let raw = '';
    const readRaw = async () => {
      const f = await this.work.read('state.json');
      return f ? toText(f.bytes) : null;
    };
    for (let i = 0; ; i++) {
      const last = i >= 4;
      state = null;
      const before = await readRaw();
      file = await this.dir.read(this.fileName);
      if (!file) throw new Error(`${this.fileName} が見つかりません`);
      let after = await readRaw();
      if (before !== after && !last) {
        await this.sleep(200);
        continue;
      }
      if (after === null) {
        // まだ誰も保存していない：今の .xlsx を基準として残す（後で Excel で変更されたら分かるように）
        const h = contentHash(file.bytes);
        const init = JSON.stringify({ xlsxModified: file.lastModified, base: file.lastModified, offsets: {}, savedBy: '', savedAt: 0, xlsxHash: h, baseHash: h } satisfies SaveState);
        await this.work.write('state.json', toBytes(init));
        // 書く直前に他の人が最初の保存をしていたら、それを消してしまったので読み直す
        after = await readRaw();
        if (after !== init && !last) {
          await this.sleep(200);
          continue;
        }
      }
      raw = after ?? '';
      try {
        const s = JSON.parse(raw);
        if (s && typeof s === 'object' && Number.isFinite(s.xlsxModified)) state = s as SaveState;
      } catch {
        // 書き込み途中
      }
      // 読めない、または .xlsx と記録が合わない（保存の途中かもしれない）ときは少し待って読み直す
      if ((!state || !sameXlsx(state, file.lastModified, contentHash(file.bytes))) && !last) {
        await this.sleep(200);
        continue;
      }
      break;
    }
    if (!state) {
      // 記録が読めない：Excel での変更を古い編集で上書きしないよう、外の変更として扱う
      state = { xlsxModified: 0, base: 0, offsets: {}, savedBy: '', savedAt: 0 };
    }
    const ep = epOf(state);
    const structs = ep ? parseStructs((await this.work.read('struct.json'))?.bytes).slice(0, ep) : [];
    if (structs.length < ep) throw new Error('行・列の操作の履歴（struct.json）が読めません');
    this.loaded = await readXlsx(this.fileName, file.bytes);
    this.engine = new Engine(this.loaded.wb);
    this.ep = ep;
    this.structs = structs;
    this.needReload = false;
    this.mergeBase.clear();
    this.mergeRecs.clear();
    for (const sh of this.loaded.wb.sheets) this.mergeBase.set(sh.name.toLowerCase(), [...sh.merges]);
    this.stamps.clear();
    this.touched.clear();
    this.touchedCols.clear();
    this.touchedRows.clear();
    this.touchedMerges.clear();
    this.partial.clear();
    this.readOffsets.clear();
    this.baseModified = file.lastModified;
    this.baseHash = contentHash(file.bytes);
    this.stateRaw = raw;
    for (const [id, off] of Object.entries(state.offsets ?? {})) if (Number.isInteger(off) && off >= 0) this.readOffsets.set(id, off);
    // 最後に保存した後で Excel などで変更されている。残っている編集を当てて保存すると、その変更とぶつかる
    this.externalChange = !sameXlsx(state, file.lastModified, this.baseHash);
  }

  /**
   * 他の人（または自分）が行・列を挿入・削除した：.xlsx を読み直し、まだ書き戻されていない記録を付け替えて当て直す。
   * 呼び出し側に、当たった操作を知らせる
   */
  private async reload() {
    // 前の読み直しが並んでいたら、それが終わった後の並びから数える（同じ操作を2回知らせない）
    let from = 0;
    let before: StructRec[] = [];
    await this.serial(async () => {
      from = this.ep;
      before = this.structs;
      await this.loadBase();
      await this.pullOpsNow(true);
    });
    // 履歴が手元の続きなら、増えた分だけを渡す（切り詰められていたら位置を付け替えられないので空）
    const same = before.every((x, i) => JSON.stringify(x) === JSON.stringify(this.structs[i]));
    this.structChanged(same && this.ep >= from ? this.structs.slice(from).map(plainOp) : null);
  }

  /**
   * ブックの行・列の並びが替わったことを画面に知らせる。
   * 挿入・削除を待っている間は知らせない（終わったときに、待つ間の分もまとめて知らせる）
   */
  protected structChanged(ops: StructOp[] | null) {
    if (this.structQ) return;
    // 挿入・削除の結果を先に見せていたら、読み直した手元のブックに替えてから知らせる
    this.endPreview();
    this.onStruct(ops, true);
  }

  /** pollMs ごとの読み書きと、autosaveMs ごとの自動保存を始める */
  start() {
    this.stop();
    this.timer = setInterval(() => void this.tick(), this.timing.pollMs);
    this.startAutosave();
  }

  protected startAutosave() {
    if (this.timing.autosaveMs > 0)
      this.autosaveTimer = setInterval(() => void this.autoSave().catch(() => {}), this.timing.autosaveMs);
  }

  /** 自動保存の結果（画面の表示用） */
  onAutoSaved: (r: SaveResult) => void = () => {};

  /** 自動保存。書き戻していない変更があるときだけ保存する */
  async autoSave(): Promise<SaveResult | null> {
    // 外で変更されているときは、利用者が上書きを選ぶまで試さない（毎回ロックを書いて失敗するだけになる）
    // 行・列の挿入・削除を待っている間は、その後片付け（待つ間の編集を当てる）が済んでから
    if (this.readOnlyReasons.length || this.externalChange || this.structQ) return null;
    if (!(await this.hasUnsaved())) return null;
    const r = await this.save(false, true);
    this.onAutoSaved(r);
    return r;
  }
  stop() {
    if (this.timer) clearInterval(this.timer);
    if (this.autosaveTimer) clearInterval(this.autosaveTimer);
    this.timer = this.autosaveTimer = null;
  }
  /** ページを閉じるとき */
  async leave() {
    this.stop();
    await this.presenceDir.remove(this.id + '.json');
  }

  /** 1回分の読み書き */
  async tick() {
    if (this.ticking) return;
    this.ticking = true;
    try {
      await this.writePresence(false);
      await this.pullOps();
      await this.pullPresence();
      await this.pullState();
    } finally {
      this.ticking = false;
    }
  }

  /* ---------- 編集の記録 ---------- */

  private applyOp(op: Op, changed: CellPos[]) {
    const k = posKey(op);
    const sh = this.loaded.wb.sheet(op.sheet);
    if (!sh) return;
    let hit = false;
    // 値・表示形式・書式の項目は、それぞれ後勝ちで当てる（値を書いた人と、表示形式や色を変えた人がぶつからない）
    const stamp = { ts: op.ts, user: op.user, seq: op.seq };
    const fk = fmtKey(k);
    const curF = this.stamps.get(fk);
    const fmtWins = !curF || later(op, curF);
    const cur = this.stamps.get(k);
    if (op.input !== undefined && (!cur || later(op, cur))) {
      this.stamps.set(k, stamp);
      // 後から表示形式だけを変えた記録が先に届いていたら、その表示形式を残す
      applyInput(sh, op.row, op.col, op.input, fmtWins ? op.fmt : (sh.get(op.row, op.col)?.fmt ?? 'General'));
      hit = true;
    } else if (op.fmt !== undefined && fmtWins) {
      applyFmt(sh, op.row, op.col, op.fmt);
      hit = true;
    }
    if (op.fmt !== undefined && fmtWins) this.stamps.set(fk, stamp);
    const style = op.style && cleanPatch(op.style);
    if (style) {
      const patch: Record<string, unknown> = {};
      for (const [name, v] of Object.entries(style)) {
        const sk = k + '\u0000' + name;
        const cur = this.stamps.get(sk);
        if (cur && !later(op, cur)) continue;
        this.stamps.set(sk, { ts: op.ts, user: op.user, seq: op.seq });
        patch[name] = v;
      }
      if (Object.keys(patch).length) {
        sh.patchStyle(op.row, op.col, patch as StylePatch, this.loaded.wb.defaultFont);
        hit = true;
      }
    }
    if (!hit) return;
    const pos = { sheet: sh.name, row: op.row, col: op.col };
    this.touched.set(k, pos);
    changed.push(pos);
  }

  /** 列の幅の記録を当てる（列ごとに後勝ち）。当てたら true */
  private applyColOp(op: ColOp): boolean {
    const sh = this.loaded.wb.sheet(op.sheet);
    if (!sh) return false;
    const k = colKey(op);
    const cur = this.stamps.get(k);
    if (cur && !later(op, cur)) return false;
    this.stamps.set(k, { ts: op.ts, user: op.user, seq: op.seq });
    if (op.width === null) sh.colWidths.delete(op.col);
    else sh.colWidths.set(op.col, op.width);
    this.touchedCols.set(k, { sheet: sh.name, col: op.col });
    return true;
  }

  /** 列の幅を変える（列見出しの境目のドラッグ・ダブルクリック、元に戻す） */
  protected async setColWidthsNow(items: ColWidth[]) {
    const ok = items.filter((it) => typeof it.sheet === 'string' && isInt(it.col, 1, MAX_COL) && (it.width === undefined || (it.width > 0 && it.width <= MAX_COL_WIDTH)));
    if (!ok.length) return;
    let hit = false;
    const mv = this.since();
    await this.serial(async () => {
      const now = this.serverNow();
      let text = '';
      for (const it0 of ok) {
        const it = mv(it0);
        if (!it) continue;
        const cur = this.stamps.get(colKey(it));
        const op: ColOp = { sheet: it.sheet, col: it.col, ts: Math.max(now, cur ? cur.ts + 1 : 0), user: this.id, seq: ++this.seq, width: it.width ?? null };
        if (this.applyColOp(op)) hit = true;
        text += this.opLine(op);
      }
      await this.appendOps(text);
    });
    if (hit) this.onCols();
  }

  /** 行の高さの記録を当てる（行ごとに後勝ち）。当てたら true */
  private applyRowOp(op: RowOp): boolean {
    const sh = this.loaded.wb.sheet(op.sheet);
    if (!sh) return false;
    const k = rowKey(op);
    const cur = this.stamps.get(k);
    if (cur && !later(op, cur)) return false;
    this.stamps.set(k, { ts: op.ts, user: op.user, seq: op.seq });
    if (op.height === null) sh.rowHeights.delete(op.row);
    else sh.rowHeights.set(op.row, op.height);
    this.touchedRows.set(k, { sheet: sh.name, row: op.row });
    return true;
  }

  /** 行の高さを変える（行見出しの境目のドラッグ・ダブルクリック、元に戻す） */
  protected async setRowHeightsNow(items: RowHeight[]) {
    const ok = items.filter((it) => typeof it.sheet === 'string' && isInt(it.row, 1, MAX_ROW) && (it.height === undefined || (it.height > 0 && it.height <= MAX_ROW_HEIGHT)));
    if (!ok.length) return;
    let hit = false;
    const mv = this.since();
    await this.serial(async () => {
      const now = this.serverNow();
      let text = '';
      for (const it0 of ok) {
        const it = mv(it0);
        if (!it) continue;
        const cur = this.stamps.get(rowKey(it));
        const op: RowOp = { sheet: it.sheet, row: it.row, ts: Math.max(now, cur ? cur.ts + 1 : 0), user: this.id, seq: ++this.seq, height: it.height ?? null };
        if (this.applyRowOp(op)) hit = true;
        text += this.opLine(op);
      }
      await this.appendOps(text);
    });
    if (hit) this.onRows();
  }

  /** 結合・解除の記録を当てる（範囲ごとに後勝ち）。当てたら true */
  private applyMergeOp(op: MergeOp): boolean {
    const sh = this.loaded.wb.sheet(op.sheet);
    if (!sh) return false;
    const sk = sh.name.toLowerCase();
    let recs = this.mergeRecs.get(sk);
    if (!recs) this.mergeRecs.set(sk, (recs = new Map()));
    const cur = recs.get(op.range);
    if (cur && !later(op, cur)) return false;
    recs.set(op.range, { on: op.on, ts: op.ts, user: op.user, seq: op.seq });
    this.stamps.set(mergeKey(sh.name, op.range), { ts: op.ts, user: op.user, seq: op.seq });
    // 新しい記録から順に当てる（重なる結合は後に書いた方を残す）
    const changes = [...recs].sort((a, b) => (later(a[1], b[1]) ? -1 : later(b[1], a[1]) ? 1 : 0)).map(([range, r]) => ({ range, on: r.on }));
    sh.merges = resolveMerges(this.mergeBase.get(sk) ?? [], changes);
    this.touchedMerges.add(sh.name);
    return true;
  }

  /** セルを結合・解除する（ツールバーの結合ボタン、元に戻す）。結合するときは、重なる結合を解除する記録も渡す */
  protected async setMergesNow(items: MergeChange[]) {
    let blocked: string | undefined;
    const ok = items.flatMap((it) => {
      const range = typeof it.sheet === 'string' ? normRange(it.range) : null;
      return range ? [{ sheet: it.sheet, range, on: !!it.on }] : [];
    });
    if (!ok.length) return;
    let hit = false;
    const mv = this.since();
    await this.serial(async () => {
      const now = this.serverNow();
      let text = '';
      // 解除を先に書く（同じ時刻でも、後に書いた結合が残るように連番で並ぶ）
      for (const it0 of [...ok.filter((x) => !x.on), ...ok.filter((x) => x.on)]) {
        const it = mv(it0);
        if (!it) continue;
        // ピボットとの重なりは、ほかの人の行・列の操作で付け替えた後の位置で見る
        const rect = parseRange(it.range);
        const ng = rect ? this.pivotBlock(it.sheet, rect) : undefined;
        if (ng) {
          blocked ??= ng;
          continue;
        }
        const cur = this.stamps.get(mergeKey(it.sheet, it.range));
        const op: MergeOp = { ...it, ts: Math.max(now, cur ? cur.ts + 1 : 0), user: this.id, seq: ++this.seq };
        if (this.applyMergeOp(op)) hit = true;
        text += this.opLine(op);
      }
      if (text) await this.appendOps(text);
    });
    if (blocked) this.onBlocked(blocked);
    if (hit) this.onMerges();
  }

  /** 図形の記録を当てる（図形ごとに後勝ち）。当てたら true */
  private applyShapeOp(op: ShapeOp): boolean {
    const sh = this.loaded.wb.sheet(op.sheet);
    if (!sh) return false;
    const k = shapeKey(sh.name, op.id);
    const cur = this.stamps.get(k);
    if (cur && !later(op, cur)) return false;
    this.stamps.set(k, { ts: op.ts, user: op.user, seq: op.seq });
    putShape(sh.shapes, op.id, op.shape ? ({ ...op.shape, id: op.id } as Shape) : null);
    return true;
  }

  /** 図形を足す・変える・消す（移動・大きさ・文字・色・削除、元に戻す） */
  protected async setShapesNow(items: ShapeChange[]) {
    const ok = items.flatMap((it) => {
      if (typeof it.sheet !== 'string' || !isShapeId(it.id)) return [];
      const shape = it.shape ? cleanShape(it.shape, it.id) : null;
      if (it.shape && !shape) return [];
      return [{ sheet: it.sheet, id: it.id, shape }];
    });
    if (!ok.length) return;
    let hit = false;
    const mv = this.since();
    await this.serial(async () => {
      const now = this.serverNow();
      let text = '';
      for (const it0 of ok) {
        const it = mv(it0);
        if (!it) continue;
        const cur = this.stamps.get(shapeKey(it.sheet, it.id));
        const op: ShapeOp = { sheet: it.sheet, id: it.id, shape: it.shape ? shapeForOp(it.shape) : null, ts: Math.max(now, cur ? cur.ts + 1 : 0), user: this.id, seq: ++this.seq };
        if (this.applyShapeOp(op)) hit = true;
        text += this.opLine(op);
      }
      await this.appendOps(text);
    });
    if (hit) this.onShapes();
  }

  /** 入力規則の記録を当てる（規則ごとに後勝ち）。当てたら true */
  private applyRuleOp(op: ValidationOp): boolean {
    const sh = this.loaded.wb.sheet(op.sheet);
    if (!sh) return false;
    const k = ruleKey(sh.name, op.vid);
    const cur = this.stamps.get(k);
    if (cur && !later(op, cur)) return false;
    this.stamps.set(k, { ts: op.ts, user: op.user, seq: op.seq });
    putRule(sh.validations, op.vid, op.rule ? { ...op.rule, id: op.vid } : null, sh.name);
    return true;
  }

  /** 入力規則を足す・変える・消す（作成ダイアログ・解除・元に戻す） */
  protected async setValidationsNow(items: RuleChange[]) {
    const ok = items.flatMap((it) => {
      if (typeof it.sheet !== 'string' || !isRuleId(it.vid)) return [];
      const rule = it.rule ? cleanRule(it.rule, it.vid) : null;
      if (it.rule && !rule) return [];
      return [{ sheet: it.sheet, vid: it.vid, rule }];
    });
    if (!ok.length) return;
    let hit = false;
    const mv = this.since();
    await this.serial(async () => {
      const now = this.serverNow();
      let text = '';
      for (const it0 of ok) {
        const it = mv(it0);
        if (!it) continue;
        const cur = this.stamps.get(ruleKey(it.sheet, it.vid));
        const op: ValidationOp = { sheet: it.sheet, vid: it.vid, rule: it.rule ? ruleForOp(it.rule) : null, ts: Math.max(now, cur ? cur.ts + 1 : 0), user: this.id, seq: ++this.seq };
        if (this.applyRuleOp(op)) hit = true;
        text += this.opLine(op);
      }
      await this.appendOps(text);
    });
    if (hit) this.onRules();
  }

  /** 自分の記録ファイルに行を足す */
  private async appendOps(text: string) {
    const name = this.id + '.jsonl';
    // 自分のファイルを読み直さないよう位置を進める（読んでいない分が残っていれば、そのままにして後で読む）
    const before = (await this.opsDir.size(name)) ?? 0;
    // 前の追記が行の途中で途切れていたら（書き込み中に切断など）、改行を足して自分の行を別の行にする
    const tail = before > 0 ? (await this.opsDir.readFrom(name, before - 1))?.bytes : undefined;
    const lead = tail?.length && tail[tail.length - 1] !== 0x0a ? '\n' : '';
    await this.opsDir.append(name, toBytes(lead + text));
    if ((this.readOffsets.get(this.id) ?? 0) === before) this.readOffsets.set(this.id, (await this.opsDir.size(name)) ?? 0);
  }

  /** このセルの今の記録より後になる時刻（自分の時計が遅れていても、自分の操作が前の操作に負けないように） */
  private nextTs(now: number, pos: CellPos, input: string | undefined, style: StylePatch | undefined, fmt?: string) {
    const k = posKey(pos);
    let ts = now;
    const after = (key: string) => {
      const cur = this.stamps.get(key);
      if (cur) ts = Math.max(ts, cur.ts + 1);
    };
    if (input !== undefined) after(k);
    if (fmt !== undefined) after(fmtKey(k));
    for (const name of Object.keys(style ?? {})) after(k + '\u0000' + name);
    return ts;
  }

  private serial<T>(fn: () => Promise<T>): Promise<T> {
    const run = this.opsQueue.then(fn, fn);
    this.opsQueue = run.catch(() => {});
    return run;
  }

  /** 自分の入力を確定する（中身） */
  protected async commitNow(pos: CellPos, input: string) {
    if (!validPos(pos)) return;
    const changed: CellPos[] = [];
    const mv = this.since();
    let blocked: string | undefined;
    await this.serial(async () => {
      const at = mv({ sheet: pos.sheet, row: pos.row, col: pos.col, input });
      if (!at) return;
      const p = { sheet: at.sheet, row: at.row, col: at.col };
      blocked = this.pivotBlockAt(p);
      if (blocked) return;
      const typed = typedInput(this.loaded.wb.sheet(p.sheet), p.row, p.col, at.input, undefined);
      const ts = this.nextTs(this.serverNow(), p, typed.input, undefined, typed.fmt);
      const op: Op = { ...p, ts, user: this.id, seq: ++this.seq, ...typed };
      this.applyOp(op, changed);
      this.engine.invalidate();
      await this.appendOps(this.opLine(op));
    });
    if (blocked) this.onBlocked(blocked);
    this.onCells(changed);
  }

  /** 入力を確定した後：鍵の印がすぐ消えるよう、次の回を待たずに presence も書く */
  protected async afterCommit(pos: CellPos, since?: number) {
    // 書いている間に同じセルの編集を始め直していたら（Enter の後すぐ戻ったなど）、その編集は残す
    if (samePos(this.me.editing, pos) && (since === undefined || this.me.editing?.since === since)) {
      this.endEdit();
      await this.writePresence(true);
    }
  }

  /** 複数のセルをまとめて確定する（範囲の Delete・貼り付け）。記録ファイルへは1回で書く */
  protected async commitManyNow(items: CellInput[]) {
    const ok = items.filter((it) => validPos(it.pos) && (it.input !== undefined || it.fmt !== undefined || (it.style && cleanPatch(it.style))));
    if (!ok.length) return;
    const changed: CellPos[] = [];
    const mv = this.since();
    let blocked: string | undefined;
    await this.serial(async () => {
      const now = this.serverNow();
      let text = '';
      for (const it of ok) {
        const at = mv({ sheet: it.pos.sheet, row: it.pos.row, col: it.pos.col, input: it.input });
        if (!at) continue;
        const { style } = it;
        const pos = { sheet: at.sheet, row: at.row, col: at.col };
        const typed = typedInput(this.loaded.wb.sheet(pos.sheet), pos.row, pos.col, at.input, it.fmt);
        const ng = this.pivotBlockAt(pos);
        if (ng) {
          blocked ??= ng;
          continue;
        }
        const ts = this.nextTs(now, pos, typed.input, style, typed.fmt);
        const op: Op = {
          sheet: pos.sheet,
          row: pos.row,
          col: pos.col,
          ts,
          user: this.id,
          seq: ++this.seq,
          ...typed,
          ...(style ? { style } : {}),
        };
        this.applyOp(op, changed);
        text += this.opLine(op);
      }
      this.engine.invalidate();
      await this.appendOps(text);
    });
    if (blocked) this.onBlocked(blocked);
    this.onCells(changed);
  }

  private async pullOps() {
    await this.serial(() => this.pullOpsNow());
    // 行・列の操作の後に書かれた記録があった：ブックを読み直してから当てる
    if (this.needReload) await this.reload();
  }

  /** reloading: 読み直しの中（新しい ep の記録があっても、もう読み直さずに捨てる）。知らせは読み直しの側でまとめて出す */
  private async pullOpsNow(reloading = false) {
    const changed: CellPos[] = [];
    let cols = false;
    let rows = false;
    let merges = false;
    let shapes = false;
    let rules = false;
    const nowS = this.serverNow();
    for (const ent of await this.opsDir.list()) {
      if (ent.kind !== 'file' || !ent.name.endsWith('.jsonl')) continue;
      const id = ent.name.slice(0, -'.jsonl'.length);
      let off = this.readOffsets.get(id) ?? 0;
      let res = await this.opsDir.readFrom(ent.name, off);
      if (!res) continue;
      // ファイルが作り直された（片付けの後に同じ人が書いた）
      if (res.size < off) {
        off = 0;
        this.partial.delete(id);
        res = await this.opsDir.readFrom(ent.name, 0);
        if (!res) continue;
      }
      if (!res.bytes.length) continue;
      // バイトのまま改行で切る（文字の途中で切れた UTF-8 を文字列にすると化ける）
      const prev = this.partial.get(id);
      const buf = prev?.length ? concat(prev, res.bytes) : res.bytes;
      const lastNl = buf.lastIndexOf(0x0a);
      this.partial.set(id, buf.slice(lastNl + 1));
      this.readOffsets.set(id, off + res.bytes.length);
      if (lastNl < 0) continue;
      for (const line of toText(buf.subarray(0, lastNl)).split('\n')) {
        if (!line.trim()) continue;
        try {
          let op = JSON.parse(line);
          if (!op || typeof op !== 'object') continue;
          const oep = epOf(op);
          if (oep > this.ep) {
            if (!reloading) this.needReload = true;
            continue;
          }
          if (oep < this.ep) {
            op = shiftRecord(op, this.structs.slice(oep));
            if (!op) continue;
          }
          if (validColOp(op, nowS)) {
            if (op.user === this.id && op.seq > this.seq) this.seq = op.seq;
            if (this.applyColOp(op)) cols = true;
            continue;
          }
          if (validRowOp(op, nowS)) {
            if (op.user === this.id && op.seq > this.seq) this.seq = op.seq;
            if (this.applyRowOp(op)) rows = true;
            continue;
          }
          if (validShapeOp(op, nowS)) {
            if (op.user === this.id && op.seq > this.seq) this.seq = op.seq;
            if (this.applyShapeOp(op)) shapes = true;
            continue;
          }
          if (validMergeOp(op, nowS)) {
            if (op.user === this.id && op.seq > this.seq) this.seq = op.seq;
            if (this.applyMergeOp(op)) merges = true;
            continue;
          }
          if (validRuleOp(op, nowS)) {
            if (op.user === this.id && op.seq > this.seq) this.seq = op.seq;
            if (this.applyRuleOp(op)) rules = true;
            continue;
          }
          if (!validOp(op, nowS)) continue;
          if (op.user === this.id && op.seq > this.seq) this.seq = op.seq;
          this.applyOp(op, changed);
        } catch {
          // 壊れた行は飛ばす
        }
      }
    }
    if (changed.length) this.engine.invalidate();
    if (reloading) return;
    if (changed.length) this.onCells(changed);
    if (cols) this.onCols();
    if (rows) this.onRows();
    if (merges) this.onMerges();
    if (shapes) this.onShapes();
    if (rules) this.onRules();
  }

  /**
   * 画面が位置を出した時点の行・列の並びを控え、後で今の並びへ記録を付け替える関数を返す
   * （読み直しの最中に確定した操作が、古い位置のまま新しい並びに当たらないように）。消えた位置・付け替えられないときは null
   */
  protected since(): <T>(o: T) => T | null {
    const ep = this.ep;
    const list = this.structs;
    return <T>(o: T): T | null => {
      if (this.ep === ep && this.structs === list) return o;
      const cont = this.ep >= ep && list.every((x, i) => !!this.structs[i] && JSON.stringify(plainOp(x)) === JSON.stringify(plainOp(this.structs[i])));
      return cont ? (shiftRecord(o, this.structs.slice(ep, this.ep)) as T | null) : null;
    };
  }

  /** 記録の1行（行・列の操作の後なら、どの時点の位置かを ep で残す） */
  private opLine(op: object) {
    return JSON.stringify(this.ep ? { ...op, ep: this.ep } : op) + '\n';
  }

  /** 書き戻されていない編集があるか */
  async hasUnsaved(): Promise<boolean> {
    const state = await this.readState();
    for (const ent of await this.opsDir.list()) {
      if (ent.kind !== 'file' || !ent.name.endsWith('.jsonl')) continue;
      const id = ent.name.slice(0, -'.jsonl'.length);
      const size = (await this.opsDir.size(ent.name)) ?? 0;
      if (size > (state?.offsets?.[id] ?? 0)) return true;
    }
    return false;
  }

  /* ---------- 参加者・ロック ---------- */

  private async writePresence(force: boolean) {
    const due = this.now() - this.lastPresenceWrite >= this.timing.presenceMs;
    if (!force && !this.presenceDirty && !due) return;
    const before = this.now();
    const me = this.structQ ? { ...this.me, sel: this.toBase(this.me.sel), editing: this.toBase(this.me.editing) } : this.me;
    await this.presenceDir.write(this.id + '.json', toBytes(JSON.stringify(me)));
    this.lastPresenceWrite = this.now();
    this.presenceDirty = false;
    const lm = await this.presenceDir.lastModified(this.id + '.json');
    if (lm !== null) this.skew = lm - Math.round((before + this.lastPresenceWrite) / 2);
  }

  private async pullPresence() {
    const seen = new Set<string>();
    const nowS = this.serverNow();
    let changed = false;
    for (const ent of await this.presenceDir.list()) {
      if (ent.kind !== 'file' || !ent.name.endsWith('.json')) continue;
      const id = ent.name.slice(0, -'.json'.length);
      if (id === this.id) continue;
      const f = await this.presenceDir.read(ent.name);
      if (!f || nowS - f.lastModified > this.aliveMs) continue;
      try {
        const p = cleanPresence(JSON.parse(toText(f.bytes)), id);
        if (!p) throw new Error('bad presence');
        const prev = this.peers.get(id);
        const next: PeerPresence = { ...p, lastSeen: f.lastModified };
        if (!prev || JSON.stringify({ ...prev, lastSeen: 0 }) !== JSON.stringify({ ...next, lastSeen: 0 })) changed = true;
        this.peers.set(id, next);
        seen.add(id);
      } catch {
        // 書き込み途中のファイルは次回読む
        if (this.peers.has(id)) seen.add(id);
      }
    }
    for (const id of [...this.peers.keys()])
      if (!seen.has(id)) {
        this.peers.delete(id);
        changed = true;
      }
    if (changed) this.onPresence();
  }

  /** 生きている他の参加者 */
  others(): PeerPresence[] {
    const all = [...this.peers.values()];
    // 行・列の挿入・削除を待つ間は、画面（先見せ）の位置に直す
    return this.structQ ? all.map((p) => ({ ...p, sel: this.toView(p.sel), editing: this.toView(p.editing) })) : all;
  }

  setName(name: string) {
    this.name = name;
    this.me.name = name;
    this.presenceDirty = true;
  }

  setSelection(sel: CellPos | null) {
    if (samePos(this.me.sel, sel) || (!sel && !this.me.sel)) return;
    this.me.sel = sel;
    this.presenceDirty = true;
  }

  /** そのセルを編集中の他の人 */
  lockedBy(pos: CellPos): PeerPresence | undefined {
    return this.others().find((p) => samePos(p.editing, pos));
  }

  /**
   * 編集を始める。他の人が編集中なら false。
   * 自分の presence に「編集中」を書き、確認の時間を待ってから他の人の presence を読み直し、
   * 同じセルを先に（時刻が早い・同じなら ID 順）取った人がいれば引き下がる。
   */
  async beginEdit(pos: CellPos): Promise<boolean> {
    if (this.lockedBy(pos)) return false;
    const since = this.serverNow();
    this.me.editing = { ...pos, since };
    this.me.sel = { ...pos };
    // 最初の await より前に登録する（始めてすぐ Esc を押されても取り消しを拾う）
    this.pending.add(since);
    await this.writePresence(true);
    try {
      await this.sleep(this.confirmMs);
      // 取り消したときだけ諦める（入力を確定して次のセルへ移っただけなら、このセルの確認を続ける）
      if (this.abandoned.has(since)) return false;
      await this.pullPresence();
      if (this.earlierEditor(pos, since)) {
        if (this.me.editing?.since === since) {
          this.me.editing = null;
          await this.writePresence(true);
        }
        return false;
      }
      return true;
    } finally {
      this.pending.delete(since);
      this.abandoned.delete(since);
    }
  }

  /** 自分（since に編集を始めた）より先に、そのセルの編集を始めた人 */
  earlierEditor(pos: CellPos, since: number): PeerPresence | undefined {
    return this.others().find(
      (p) => samePos(p.editing, pos) && (p.editing!.since < since || (p.editing!.since === since && p.id < this.id)),
    );
  }

  /** 編集を終える（確定・取り消し） */
  endEdit(cancel = false) {
    if (!this.me.editing) return;
    // 確認を待っている編集だけ印を付ける（確認が済んだものは beginEdit が消せないので残り続ける）
    if (cancel && this.pending.has(this.me.editing.since)) this.abandoned.add(this.me.editing.since);
    this.me.editing = null;
    this.presenceDirty = true;
  }

  get editing(): Presence['editing'] {
    return this.me.editing;
  }

  /* ---------- 書き戻し ---------- */

  private async readState(): Promise<SaveState | null> {
    const f = await this.work.read('state.json');
    if (!f) return null;
    // stateRaw は pullState だけが進める（ここで進めると他の人の保存を取りこぼす）
    try {
      return JSON.parse(toText(f.bytes)) as SaveState;
    } catch {
      return null;
    }
  }

  /** 他の人が書き戻したら、それを新しい基準にする */
  private async pullState() {
    const f = await this.work.read('state.json');
    if (!f) return;
    const raw = toText(f.bytes);
    if (raw === this.stateRaw) return;
    this.stateRaw = raw;
    let s: SaveState;
    try {
      s = JSON.parse(raw) as SaveState;
    } catch {
      return; // 書き込み途中
    }
    // 行・列が挿入・削除された：手元のブックの行・列の位置が古いので、読み直す
    if (epOf(s) !== this.ep) {
      try {
        await this.reload();
      } catch (e) {
        // 読み直せなかった：次の回にもう一度気付けるよう、読んだ印を戻す
        this.stateRaw = '';
        throw e;
      }
      return;
    }
    try {
      if (s.savedBy === this.id) return;
      if (same(s.baseHash, s.base, this.baseHash, this.baseModified)) {
        // 同じ .xlsx から作ったブックに同じ編集を当てたもの → 手元と同じ内容なので基準を進める
        this.baseModified = s.xlsxModified;
        // 古い版の記録で指紋が無いときは、次の保存は更新時刻で比べる
        this.baseHash = s.xlsxHash ?? '';
        this.externalChange = false;
      } else if (sameXlsx(s, this.baseModified, this.baseHash)) {
        // 保存の途中に開いて、新しい .xlsx と古い記録を読んだ場合など：記録が手元に追いついた
        this.externalChange = false;
      } else {
        // 手元のブックが古い（Excel での変更を含まない）。このまま保存すると消えるので止める
        this.externalChange = true;
      }
    } catch {
      // 書き込み途中
    }
  }

  /**
   * .xlsx に書き戻す。save.lock を取れた1人だけが行う。
   * force: .xlsx が外で変更されていても上書きする（利用者が確かめたとき）
   * auto: 自動保存から呼ぶとき。控えは前の控えから backupGapMs たったときだけ作る
   */
  async save(force = false, auto = false): Promise<SaveResult> {
    if (this.readOnlyReasons.length) return { ok: false, reason: 'readonly', detail: this.readOnlyReasons.join('\n') };
    await this.structSettled();
    await this.pullOps();
    if (!force && !(await this.hasUnsaved())) return { ok: false, reason: 'nothing' };

    const lock = await this.takeLock();
    if (!lock.ok) return lock.busy;
    try {
      const r = await this.prepareSave(force);
      if (!r.ok) return r.result;
      const backup = await this.backupIfDue(r.cur, auto && !force);
      const lm = await this.writeBook(lock.token, this.touched.values(), this.touchedCols.values(), this.touchedRows.values(), this.touchedMerges);
      await this.writeState(lm, contentHash(this.lastWritten!), r.offsets, this.ep);
      return { ok: true, backup };
    } finally {
      await this.releaseLock(lock.token);
    }
  }

  /** ロックを取った後の確かめ：他の人の保存を取り込み、.xlsx が外で変わっていないかを見て、書き戻しに含める記録の位置を返す */
  private async prepareSave(force: boolean): Promise<{ ok: true; cur: Uint8Array; offsets: Record<string, number> } | { ok: false; result: SaveResult }> {
    // ロックを待つ間に他の人が保存していたら、その基準を取り込んでから比べる
    await this.pullState();
    const cur = await this.dir.read(this.fileName);
    if (!cur) return { ok: false, result: { ok: false, reason: 'conflict', detail: `${this.fileName} が見つかりません` } };
    if (!force && (this.externalChange || !same(this.baseHash, this.baseModified, contentHash(cur.bytes), cur.lastModified))) {
      this.externalChange = true;
      return { ok: false, result: { ok: false, reason: 'conflict', detail: `${this.fileName} がこのツールの外で変更されています` } };
    }
    // 読み込みの最後の位置を、書き戻しに含めた位置として記録する
    await this.pullOps();
    // 行の途中まで読んだ分は含めない（後から開いた人がその行を頭から読めるように）
    const offsets = Object.fromEntries([...this.readOffsets].map(([id, off]) => [id, off - (this.partial.get(id)?.length ?? 0)]));
    return { ok: true, cur: cur.bytes, offsets };
  }

  /** 書き戻した .xlsx の記録を state.json に書き、手元の基準を進める */
  private async writeState(lm: number, written: string, offsets: Record<string, number>, ep: number) {
    // 上書き（force）でも、書いた中身は手元のブック＝ baseModified から作ったもの
    const state: SaveState = {
      xlsxModified: lm,
      base: this.baseModified,
      offsets,
      savedBy: this.id,
      savedAt: this.serverNow(),
      xlsxHash: written,
      baseHash: this.baseHash,
      ...(ep ? { ep } : {}),
    };
    this.baseModified = lm;
    this.baseHash = written;
    this.externalChange = false;
    this.stateRaw = JSON.stringify(state);
    await this.work.write('state.json', toBytes(this.stateRaw));
  }

  /* ---------- 編集（行・列の挿入・削除を待つ間は、先に見せているブックに当てて後で書く） ---------- */

  /** 自分の入力を確定する */
  async commit(pos: CellPos, input: string, since?: number) {
    if (!this.deferEdit('cells', [{ pos, input }])) await this.commitNow(pos, input);
    await this.afterCommit(pos, since);
  }
  /** 複数のセルをまとめて確定する（範囲の Delete・貼り付け） */
  async commitMany(items: CellInput[]) {
    if (!this.deferEdit('cells', items)) await this.commitManyNow(items);
  }
  /** 列の幅を変える */
  async setColWidths(items: ColWidth[]) {
    if (!this.deferEdit('cols', items)) await this.setColWidthsNow(items);
  }
  /** 行の高さを変える */
  async setRowHeights(items: RowHeight[]) {
    if (!this.deferEdit('rows', items)) await this.setRowHeightsNow(items);
  }
  /** セルを結合・解除する */
  async setMerges(items: MergeChange[]) {
    if (!this.deferEdit('merges', items)) await this.setMergesNow(items);
  }
  /** 図形を足す・変える・消す */
  async setShapes(items: ShapeChange[]) {
    if (!this.deferEdit('shapes', items)) await this.setShapesNow(items);
  }
  /** 入力規則を足す・変える・消す */
  async setValidations(items: RuleChange[]) {
    if (!this.deferEdit('rules', items)) await this.setValidationsNow(items);
  }

  /**
   * 行・列の挿入・削除を待っている間の編集：先に見せているブックに当てて、記録は待ち行列に積む（後片付けで今の位置へ付け替えて書く）。
   * 待っていなければ何もせず false
   */
  private deferEdit(kind: DeferKind, items: any[]): boolean {
    const q = this.structQ;
    const pv = this.preview;
    if (!q || !pv) return false;
    const wb = pv.wb;
    const recs: any[] = [];
    let blocked: string | undefined;
    const changed: CellPos[] = [];
    switch (kind) {
      case 'cells':
        for (const it of items as CellInput[]) {
          const style = it.style ? cleanPatch(it.style) : undefined;
          if (!validPos(it.pos) || (it.input === undefined && it.fmt === undefined && !style)) continue;
          const sh = wb.sheet(it.pos.sheet);
          if (!sh) continue;
          const ng = this.pivotBlockAt(it.pos, wb);
          if (ng) {
            blocked ??= ng;
            continue;
          }
          const { row, col } = it.pos;
          const typed = typedInput(sh, row, col, it.input, it.fmt);
          if (typed.input !== undefined) applyInput(sh, row, col, typed.input, typed.fmt);
          else if (typed.fmt !== undefined) applyFmt(sh, row, col, typed.fmt);
          if (style) sh.patchStyle(row, col, style, wb.defaultFont);
          changed.push({ sheet: sh.name, row, col });
          recs.push({
            sheet: sh.name,
            row,
            col,
            ...typed,
            ...(style ? { style: it.style } : {}),
          });
        }
        break;
      case 'cols':
        for (const it of items as ColWidth[]) {
          const sh = typeof it.sheet === 'string' ? wb.sheet(it.sheet) : undefined;
          if (!sh || !isInt(it.col, 1, MAX_COL) || !(it.width === undefined || (it.width > 0 && it.width <= MAX_COL_WIDTH))) continue;
          if (it.width === undefined) sh.colWidths.delete(it.col);
          else sh.colWidths.set(it.col, it.width);
          recs.push({ sheet: sh.name, col: it.col, ...(it.width !== undefined ? { width: it.width } : {}) });
        }
        break;
      case 'rows':
        for (const it of items as RowHeight[]) {
          const sh = typeof it.sheet === 'string' ? wb.sheet(it.sheet) : undefined;
          if (!sh || !isInt(it.row, 1, MAX_ROW) || !(it.height === undefined || (it.height > 0 && it.height <= MAX_ROW_HEIGHT))) continue;
          if (it.height === undefined) sh.rowHeights.delete(it.row);
          else sh.rowHeights.set(it.row, it.height);
          recs.push({ sheet: sh.name, row: it.row, ...(it.height !== undefined ? { height: it.height } : {}) });
        }
        break;
      case 'merges': {
        const ok = (items as MergeChange[]).flatMap((it) => {
          const range = typeof it.sheet === 'string' ? normRange(it.range) : null;
          return range ? [{ sheet: it.sheet, range, on: !!it.on }] : [];
        });
        // 解除を先に当てる（setMergesNow と同じ順）
        for (const it of [...ok.filter((x) => !x.on), ...ok.filter((x) => x.on)]) {
          const sh = wb.sheet(it.sheet);
          const rect = parseRange(it.range);
          if (!sh || !rect) continue;
          const ng = this.pivotBlock(it.sheet, rect, wb);
          if (ng) {
            blocked ??= ng;
            continue;
          }
          sh.merges = putMerge(sh.merges, it.range, it.on);
          recs.push({ sheet: sh.name, range: it.range, on: it.on });
        }
        break;
      }
      case 'shapes':
        for (const it of items as ShapeChange[]) {
          const sh = typeof it.sheet === 'string' && isShapeId(it.id) ? wb.sheet(it.sheet) : undefined;
          if (!sh) continue;
          const shape = it.shape ? cleanShape(it.shape, it.id) : null;
          if (it.shape && !shape) continue;
          putShape(sh.shapes, it.id, shape ? ({ ...shape, id: it.id } as Shape) : null);
          recs.push({ sheet: sh.name, id: it.id, shape });
        }
        break;
      case 'rules':
        for (const it of items as RuleChange[]) {
          const sh = typeof it.sheet === 'string' && isRuleId(it.vid) ? wb.sheet(it.sheet) : undefined;
          if (!sh) continue;
          const rule = it.rule ? cleanRule(it.rule, it.vid) : null;
          if (it.rule && !rule) continue;
          putRule(sh.validations, it.vid, rule ? { ...rule, id: it.vid } : null, sh.name);
          recs.push({ sheet: sh.name, vid: it.vid, rule });
        }
        break;
    }
    if (recs.length) {
      pv.engine.invalidate();
      q.deferred.push({ k: q.items.length, kind, items: recs });
    }
    if (blocked) this.onBlocked(blocked);
    if (!recs.length) return true;
    if (kind === 'cells') this.onCells(changed);
    else if (kind === 'cols') this.onCols();
    else if (kind === 'rows') this.onRows();
    else if (kind === 'merges') this.onMerges();
    else if (kind === 'shapes') this.onShapes();
    else this.onRules();
    return true;
  }

  /** 待つ間の編集を、付け替えた位置で書く */
  private async applyDeferred(kind: DeferKind, recs: any[]) {
    switch (kind) {
      case 'cells':
        return this.commitManyNow(
          recs.map((r) => ({
            pos: { sheet: r.sheet, row: r.row, col: r.col },
            ...(r.input !== undefined ? { input: r.input } : {}),
            ...(r.fmt !== undefined ? { fmt: r.fmt } : {}),
            ...(r.style ? { style: r.style } : {}),
          })),
        );
      case 'cols':
        return this.setColWidthsNow(recs);
      case 'rows':
        return this.setRowHeightsNow(recs);
      case 'merges':
        return this.setMergesNow(recs);
      case 'shapes':
        return this.setShapesNow(recs);
      case 'rules':
        return this.setValidationsNow(recs);
    }
  }

  /* ---------- 行・列の挿入・削除 ---------- */

  /**
   * 行・列を挿入・削除する。結果はすぐ画面に見せ（onPreview）、書き込みは前に積んだ操作の後に順に行う。
   * 書き込みを待たずに次の操作・編集ができる（編集は終わった後で今の位置へ付け替えて書く）。
   * できないとき（メモのあるシート・テーブルに交わる列など）は StructError の文言を detail で返し、画面は元に戻る
   */
  async structure(op: StructOp): Promise<SaveResult> {
    if (this.readOnlyReasons.length) return { ok: false, reason: 'readonly', detail: this.readOnlyReasons.join('\n') };
    const sheet = isStructOp(op) ? this.workbook.sheet(op.sheet) : undefined;
    if (!sheet) return { ok: false, reason: 'nothing' };
    const sop: StructOp = { sheet: sheet.name, axis: op.axis, at: op.at, n: op.n };
    // 先見せを先に作る。作れなければ積まずに断る（画面の位置と積んだ操作がずれないように）
    let preview: { wb: Workbook; engine: Engine };
    try {
      const wb = shiftWorkbook(this.workbook, sop);
      preview = { wb, engine: new Engine(wb) };
    } catch (e) {
      console.error(e);
      return { ok: false, reason: 'conflict', detail: `行・列を挿入・削除できませんでした：${String((e as Error)?.message ?? e)}` };
    }
    const q = (this.structQ ??= { viewEp: this.ep, viewStructs: this.structs, items: [], deferred: [], tail: Promise.resolve() });
    const i = q.items.push({ op: sop }) - 1;
    const run = q.tail.then(() => this.runStructItem(q, i));
    q.tail = run.catch(() => {});
    this.preview = preview;
    try {
      this.onPreview();
    } catch (e) {
      console.error(e);
    }
    return run;
  }

  /** 積んだ挿入・削除の数（structure が積んだか断ったかを、呼んだ直後に見分ける） */
  get structCount(): number {
    return this.structQ?.items.length ?? 0;
  }

  /**
   * 待つ間の位置の付け替え。画面は手元のブックにまだ書けていない操作を当てた位置で、他の人の presence は手元のブックの位置。
   * toView は手元 → 画面、toBase は画面 → 手元。消えた（足した）所は null
   */
  private viewOps(): StructOp[] {
    return this.structQ ? this.structQ.items.filter((x) => x.ok !== true).map((x) => x.op) : [];
  }
  private toView<T extends CellPos>(p: T | null): T | null {
    let x = p;
    for (const op of this.viewOps()) {
      if (!x) return null;
      const r = shiftCell(op, x.sheet, x.row, x.col);
      x = r ? { ...x, row: r.row, col: r.col } : null;
    }
    return x;
  }
  private toBase<T extends CellPos>(p: T | null): T | null {
    let x = p;
    for (const op of this.viewOps().reverse()) {
      if (!x) return null;
      const r = shiftCell({ ...op, n: -op.n }, x.sheet, x.row, x.col);
      x = r ? { ...x, row: r.row, col: r.col } : null;
    }
    return x;
  }

  /** 積んだ操作が済むまで待つ（保存の前など） */
  async structSettled() {
    while (this.structQ) await this.structQ.tail;
  }

  /** 行・列の挿入・削除を待っているか（画面の表示用） */
  get structPending(): boolean {
    return !!this.structQ;
  }

  private async runStructItem(q: StructQueue, i: number): Promise<SaveResult> {
    const it = q.items[i];
    try {
      // 前の操作ができなかったら、その後の位置で選んだ操作も行わない
      if (q.items.slice(0, i).some((x) => !x.ok)) {
        it.ok = false;
        return STRUCT_CHAINED;
      }
      it.ok = false;
      const r = await this.structBody(it.op, q.viewEp + i);
      it.ok = r.ok;
      return r;
    } finally {
      // 最後に積んだ操作が済んだら、待つ間の編集を書いて画面を手元のブックへ戻す
      if (q.items.length === i + 1) await this.drainStruct(q);
    }
  }

  /**
   * 積んだ操作が全部済んだ後の片付け：待つ間の編集を今の位置へ付け替えて書き、先に見せていたブックをやめて画面に知らせる。
   * 片付けの間に次の操作が積まれたら、その操作の片付けに任せる
   */
  private async drainStruct(q: StructQueue) {
    const n = q.items.length;
    const sameRec = (a: StructRec | undefined, b: StructRec | undefined) => !!a && !!b && JSON.stringify(plainOp(a)) === JSON.stringify(plainOp(b));
    // 画面の位置（viewStructs に items[0..k-1] を当てた並び）から、今の手元のブックの位置へ移す操作。付け替えられなければ null
    let s = 0;
    const mapOps = (k: number): StructOp[] | null => {
      s = 0;
      while (s < n && q.items[s].ok) s++;
      const cont = this.ep >= q.viewEp + s && q.viewStructs.every((x, j) => sameRec(x, this.structs[j]));
      if (!cont) return null;
      const m = Math.min(k, s);
      // できなかった操作は、後ろから逆の操作で戻す
      const back = q.items
        .slice(m, k)
        .reverse()
        .map((x) => ({ ...plainOp(x.op), n: -x.op.n }));
      return [...back, ...this.structs.slice(q.viewEp + m).map(plainOp)];
    };
    try {
      if (this.needReload) await this.reload().catch(() => {});
      for (;;) {
        if (this.structQ !== q || q.items.length !== n) return;
        if (!q.deferred.length) break;
        const list = q.deferred.splice(0);
        let lost = 0;
        for (const d of list) {
          const ops = mapOps(d.k);
          // 入力規則は消えた範囲でも rule: null の記録になるので、元は規則があったものは捨てて数える
          const recs = d.items
            .map((x) => {
              const y = ops ? shiftRecord(x, ops) : null;
              return y && typeof y.vid === 'string' && x.rule && !y.rule ? null : y;
            })
            .filter((x) => x);
          lost += d.items.length - recs.length;
          if (recs.length)
            await this.applyDeferred(d.kind, recs).catch(() => {
              lost += recs.length;
            });
        }
        if (lost) this.onBlocked(`行・列の挿入・削除で場所が無くなったため、その間に行った変更のうち ${lost} 件を書けませんでした`);
      }
    } catch {
      // 片付けが止まっても、待ち行列は外す（画面が先見せのまま止まらないように）
    }
    if (this.structQ !== q || q.items.length !== n) return;
    this.structQ = null;
    const ops = mapOps(n);
    // 先頭の n - s 件は自分のできなかった操作を戻す分。それより多ければ他の人の操作がある
    this.structDone(ops, !ops || ops.length > n - s);
  }

  /** 積んだ操作が全部済んだ：先に見せていたブックをやめて、画面に位置の移し方を知らせる（null なら付け替えられない） */
  protected structDone(ops: StructOp[] | null, others: boolean) {
    this.endPreview();
    this.onStruct(ops, others);
  }

  /**
   * 行・列を挿入・削除する本体（realtime）。ロックを取り、手元の変更を含めたブックに当てて書き戻し、全員が読み直す。
   * ep0 は操作を選んだ時点の位置（その後で他の人が行・列を動かしていたら断る）
   */
  protected async structBody(op: StructOp, ep0: number): Promise<SaveResult> {
    const lock = await this.takeLock();
    if (!lock.ok) return lock.busy;
    let done: StructOp | null = null;
    try {
      const r = await this.prepareSave(false);
      if (!r.ok) return r.result;
      // 選んだ後で他の人が行・列を動かしていたら、選んだ位置が別の行・列を指すので断る
      if (this.ep !== ep0) return STRUCT_MOVED;
      const sheet = this.loaded.wb.sheet(op.sheet);
      if (!sheet) return { ok: false, reason: 'nothing' };
      const sop: StructOp = { sheet: sheet.name, axis: op.axis, at: op.at, n: op.n };
      // 手元の変更を含めた中身に当てる（applyStruct は writeXlsx が書いた形を前提にするので、変更が無くても書き出し直す）
      const src = await this.buildBook(this.touched.values(), this.touchedCols.values(), this.touchedRows.values(), this.touchedMerges);
      let next: Uint8Array;
      try {
        next = await applyStruct(src, sop);
      } catch (e) {
        if (e instanceof StructError) return { ok: false, reason: 'cancelled', detail: e.message };
        throw e;
      }
      // 控え → 履歴 → .xlsx → state の順に書く（途中で切れても、state の ep までの履歴は必ずある）
      const backup = await this.backupIfDue(r.cur, false);
      const structs: StructRec[] = [...this.structs, { ...sop, before: contentHash(r.cur), after: contentHash(next) }];
      await this.checkLock(lock.token);
      await this.work.write('struct.json', toBytes(JSON.stringify(structs)));
      // 履歴を書く間に替わっていないかも確かめる（履歴だけ先に書いて止まっても、state の ep より後ろなので当たらない）
      await this.checkLock(lock.token);
      await this.dir.write(this.fileName, next);
      this.lastWritten = next;
      const lm = (await this.dir.lastModified(this.fileName)) ?? 0;
      await this.writeState(lm, contentHash(next), r.offsets, structs.length);
      done = sop;
      return { ok: true, backup };
    } finally {
      await this.releaseLock(lock.token);
      // 自分も、書いた .xlsx を読み直す（まだ書き戻されていない他の人の記録は付け替えて当て直す）
      // 読み直しに失敗しても .xlsx は書き換わっているので、成功として返す（次の回に読み直す）
      // 先に見せていた結果は、読み直して onStruct を呼ぶ直前に手元のブックへ替える（reload の中）。
      // 読み直しに失敗したら先見せが残るので、画面（runStruct の後片付け）が手元のブックに戻す
      if (done) await this.reload().catch(() => {
        this.needReload = true;
      });
    }
  }

  private async readLock() {
    const f = await this.work.read('save.lock');
    if (!f) return null;
    try {
      const j = JSON.parse(toText(f.bytes));
      return { name: String(j?.name ?? ''), token: String(j?.token ?? ''), lastModified: f.lastModified };
    } catch {
      return { name: '', token: '', lastModified: f.lastModified };
    }
  }

  /**
   * save.lock を取る（1分より古い印は無視する）。書いてから lockWaitMs 待ち、自分の印のままなら取れた。
   * heldLock があれば（取ったロックの中から保存を呼ぶとき）それを返す。裏で片付け中のロックがあれば先に待つ
   */
  protected async takeLock(): Promise<LockResult> {
    if (this.heldLock) {
      // 預かった印がまだ save.lock にあるときだけ使い回す（時間切れで他の人が取り直していたら書かない）
      if ((await this.readLock())?.token === this.heldLock) return { ok: true, token: this.heldLock };
      return { ok: false, busy: { ok: false, reason: 'busy' } };
    }
    const start = this.now();
    const lock = await this.readLock();
    if (lock && this.serverNow() - lock.lastModified < 60000) return { ok: false, busy: { ok: false, reason: 'busy', detail: lock.name || undefined } };
    const token = `${this.id}:${this.serverNow()}:${Math.random().toString(36).slice(2)}`;
    const before = this.now();
    await this.work.write('save.lock', toBytes(JSON.stringify({ id: this.id, name: this.name, token })));
    const written = await this.work.lastModified('save.lock');
    // ファイルサーバの時計との差を測り直す（save 方式は presence を書かないので、ここでしか測れない）
    if (written !== null) this.skew = written - Math.round((before + this.now()) / 2);
    await this.sleep(lockWaitMs(this.now() - start, this.confirmMs));
    if ((await this.readLock())?.token !== token) return { ok: false, busy: { ok: false, reason: 'busy' } };
    return { ok: true, token };
  }

  /** 自分のロックのときだけ消す（時間切れで他の人が取り直していたら残す） */
  protected async releaseLock(token: string) {
    if (token === this.heldLock) return;
    if ((await this.readLock())?.token === token) await this.work.remove('save.lock');
  }

  /**
   * .xlsx を書く直前に、save.lock がまだ自分の印か確かめる。違えば書かずに止める
   * （同時に取ろうとした人の書き込みが、確認の待ちより遅れて届いたとき。時間切れで取り直されたとき）。
   * token は呼び出しごとに自分が取った印（同じ画面の自動保存と挿入・削除が並んだときに、互いの印で通さない）
   */
  protected async checkLock(token: string) {
    if ((await this.readLock())?.token !== token) throw new Error(LOCK_LOST);
  }

  /**
   * 書き戻す前の .xlsx を控えに残す。作った控えの名前を返す（作らなかったら空）。
   * gap: 前の控えから backupGapMs たっていなければ作らない（自動保存）。手で保存したときは必ず作る
   */
  protected async backupIfDue(bytes: Uint8Array, gap: boolean): Promise<string> {
    const base = this.fileName.replace(/\.[^.]+$/, '');
    const ext = this.fileName.slice(base.length);
    if (gap && this.serverNow() - (await this.lastBackupAt(base, ext)) < this.timing.backupGapMs) return '';
    const backup = `${base}_${stamp(new Date(this.serverNow()))}${ext}`;
    await this.backupDir.write(backup, bytes);
    await this.pruneBackups(base, ext, this.timing.keepBackups);
    return backup;
  }

  /** 最後に .xlsx へ書いた中身 */
  protected lastWritten: Uint8Array | null = null;

  /** 変更したセルを .xlsx に書き戻し、書いた後の更新時刻を返す */
  protected async writeBook(
    token: string,
    cells: Iterable<CellPos>,
    cols: Iterable<{ sheet: string; col: number }> = [],
    rows: Iterable<{ sheet: string; row: number }> = [],
    merges: Iterable<string> = [],
  ): Promise<number> {
    const bytes = await this.buildBook(cells, cols, rows, merges);
    await this.checkLock(token);
    await this.dir.write(this.fileName, bytes);
    this.lastWritten = bytes;
    return (await this.dir.lastModified(this.fileName)) ?? 0;
  }

  /** buildBook を1本に並べる（手元のブックに書き込んでから書き出すので、先見せ用と保存用が重なると混ざる） */
  private bookQueue: Promise<unknown> = Promise.resolve();

  /** 変更したセルを当てた .xlsx の中身（書き込みはしない） */
  protected buildBook(
    cells: Iterable<CellPos>,
    cols: Iterable<{ sheet: string; col: number }> = [],
    rows: Iterable<{ sheet: string; row: number }> = [],
    merges: Iterable<string> = [],
  ): Promise<Uint8Array> {
    const run = this.bookQueue.then(() => this.buildBookNow([...cells], [...cols], [...rows], [...merges]));
    this.bookQueue = run.catch(() => {});
    return run;
  }

  private async buildBookNow(
    cells: CellPos[],
    cols: { sheet: string; col: number }[],
    rows: { sheet: string; row: number }[],
    merges: string[],
  ): Promise<Uint8Array> {
    const value = (p: CellPos): Value => {
      const sh = this.loaded.wb.sheet(p.sheet);
      return sh ? this.engine.value(sh, p.row, p.col).value : null;
    };
    const mergeSheets = [...merges];
    // 解除してから値を書き、最後に結合する（ExcelJS は結合の中のセルに書くと左上のセルに書いてしまう）
    applyMerges(this.loaded, mergeSheets, 'remove');
    applyCells(this.loaded, cells, value);
    applyMerges(this.loaded, mergeSheets, 'add');
    applyCols(this.loaded, cols);
    applyRows(this.loaded, rows);
    refreshResults(this.loaded, value);
    return writeXlsx(this.loaded);
  }

  /** このファイルの控えの名前（古い順）。「売上_メモ.xlsx」や「売上_2024.xlsx」の控えは含めない */
  private async backupNames(base: string, ext: string): Promise<string[]> {
    return (await this.backupDir.list())
      .filter((e) => e.kind === 'file' && isBackupOf(e.name, base, ext))
      .map((e) => e.name)
      .sort();
  }

  /** いちばん新しい控えの更新時刻（無ければ 0） */
  private async lastBackupAt(base: string, ext: string): Promise<number> {
    let max = 0;
    for (const n of await this.backupNames(base, ext)) max = Math.max(max, (await this.backupDir.lastModified(n)) ?? 0);
    return max;
  }

  private async pruneBackups(base: string, ext: string, keep: number) {
    const names = await this.backupNames(base, ext);
    for (const n of names.slice(0, Math.max(0, names.length - keep))) await this.backupDir.remove(n);
  }
}
