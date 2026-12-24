/**
 * 編集画面：ツールバー・数式バー・表（仮想スクロール）・シートのタブ・参加者一覧。
 * 表は見えている範囲のセルだけを DOM に置き、スクロールのたびに作り直す。
 */
import { colToName, toAddr } from '../core/addr';
import { type Rect, overlaps, parseRange, rangeText } from '../core/cellMerge';
import {
  type ColCond,
  type ColorTarget,
  type FilterState,
  type Look,
  type RuleOp,
  type SortKey,
  cloneCond,
  columnColors,
  columnValues,
  currentRegion,
  extendBottom,
  hiddenRows,
  isNumberColumn,
  sortOrder,
} from '../core/filter';
import { type Shape, type ShapeAnchor, type ShapeKind, EMU_PER_PX, cleanShape, newShapeId, shapeForOp, shapeSig } from '../core/drawing';
import { type BorderKind, type Side, BORDER_KINDS, borderCss, borderPatches, splitMergeBorders } from '../core/border';
import { formatNumber } from '../core/format';
import { shapePath } from './shapeSvg';
import { displayText, unsupportedIn } from '../core/formula';
import { type FillOut, copyCell, fillCopy, fillSeries } from '../core/fill';
import { type Cell, type CellLink, Sheet, cellToInput, isError, parseInput } from '../core/model';
import { type CondLook, CondView } from '../core/condFmt';
import { linkAlive, sheetContent } from '../core/links';
import { MergeSession } from '../core/mergeSession';
import { type CellInput, type CellPos, type PeerPresence, type SaveResult, MAX_COL_WIDTH, MAX_ROW_HEIGHT, STRUCT_CHAINED, Session } from '../core/session';
import { type FormulaRef, type PointedRef, REF_COLORS, findRefs, pointSpan, refColors } from '../core/refs';
import { parseTsv, toTsv } from '../core/tsv';
import { type CellStyle, type StylePatch, STYLE_KEYS, diffStyle, patchStyle, resolveColor, sameStyle, styleCss } from '../core/style';
import { chooseConflicts } from './mergeDialog';
import { editRule } from './validationDialog';
import { type FindActions, FindPanel, type FindRequest, type FindRow } from './findDialog';
import { type FindHit, type Matcher, compileFind, findAll, inputText, isShapeHit, nextHit, replaceInput, sameHit } from '../core/find';
import { type StructOp, shiftCell, shiftFrozen, shiftLine } from '../core/structure';
import { type Validation, listItems, ruleAt, ruleFullSig, ruleIn, rulesForRange } from '../core/validation';
import { canRemoveAll } from '../core/readonlyParts';
import { moveRefs, splitText, sumRange, uniqueRows } from '../core/cellTools';
import { FUNC_HELP, callAt, wordAt } from '../core/funcHelp';
import { fileTableRefs } from '../core/names';
import { FMT_PRESETS, stepDecimals } from '../core/numfmt';
import { cycleAbs } from '../core/refs';
import { askDuplicates, askFormat, askLink, askSplit } from './dialogs';

const ROW_H = 22;
const HEAD_H = 22;
const HEAD_W = 46;
const DEFAULT_W = 72;
const MAX_ROW = 1048576;
const MAX_COL = 16384;
/** 1つの値を範囲に貼るとき、これより多いセルには貼らない（列全体などを選んだまま貼ったとき） */
const FILL_LIMIT = 10000;

/** 罫線の種類のアイコン（14×14） */
function borderIcon(kind: BorderKind): string {
  const L = 2, R = 14, T = 2, B = 14, M = 8;
  const seg = (x1: number, y1: number, x2: number, y2: number, w = 1.4) => `<path d="M${x1} ${y1}H${x2}V${y2}" stroke="currentColor" stroke-width="${w}" fill="none"/>`;
  const h = (y: number, w?: number) => seg(L, y, R, y, w);
  const v = (x: number, w?: number) => `<path d="M${x} ${T}V${B}" stroke="currentColor" stroke-width="${w ?? 1.4}"/>`;
  const grid = `<path d="M${L} ${T}H${R}V${B}H${L}zM${M} ${T}V${B}M${L} ${M}H${R}" fill="none" stroke="#aaa" stroke-width="1" stroke-dasharray="1 1"/>`;
  const box = (w: number) => `<rect x="${L}" y="${T}" width="${R - L}" height="${B - T}" fill="none" stroke="currentColor" stroke-width="${w}"/>`;
  const body = {
    bottom: h(B),
    top: h(T),
    left: v(L),
    right: v(R),
    none: '',
    all: box(1.4) + v(M) + h(M),
    outside: box(1.4),
    thickOutside: box(2.6),
    doubleBottom: h(B - 2.5, 1) + h(B, 1),
    thickBottom: h(B - 0.5, 2.6),
  }[kind];
  return `<svg viewBox="0 0 16 16" width="14" height="14">${grid}${body}</svg>`;
}
/** 元に戻せる操作の数 */
const UNDO_LIMIT = 100;
/** セルの中身を書き戻せる形で取ったもの（入力・表示形式・書式） */
interface Snap {
  input: string;
  fmt?: string;
  style?: CellStyle;
}
/** 値と表示形式を比べるための文字列（表示形式の 'General' は無しと同じ） */
const valueKey = (s: Snap) => s.input + '\u0000' + (s.fmt && s.fmt !== 'General' ? s.fmt : '');
/** 書式も含めて比べるための文字列 */
const snapKey = (s: Snap) => valueKey(s) + '\u0000' + STYLE_KEYS.map((k) => s.style?.[k] ?? '').join('\u0001');

/** フォントの一覧（ブックの既定とセルのフォントは、無ければ足す） */
const FONTS = ['游ゴシック', '游明朝', 'MS Pゴシック', 'MS ゴシック', 'MS P明朝', 'MS 明朝', 'メイリオ', 'Meiryo UI', 'BIZ UDPゴシック', 'BIZ UDゴシック', 'Calibri', 'Arial', 'Times New Roman'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
/** パレットのテーマの色（Office の既定のテーマ）と、列ごとの明るさの段階（Excel の色の選択と同じ並び） */
const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
const THEME_NAMES = ['白', '黒', '灰色', '青灰色', '青', 'オレンジ', '灰色', 'ゴールド', '青', '緑'];
const TINTS = (i: number) =>
  i === 0 ? [-0.05, -0.15, -0.25, -0.35, -0.5] : i === 1 ? [0.5, 0.35, 0.25, 0.15, 0.05] : i === 2 ? [-0.1, -0.25, -0.5, -0.75, -0.9] : [0.8, 0.6, 0.4, -0.25, -0.5];
const STANDARD: [string, string][] = [
  ['#c00000', '濃い赤'],
  ['#ff0000', '赤'],
  ['#ffc000', 'オレンジ'],
  ['#ffff00', '黄'],
  ['#92d050', '薄い緑'],
  ['#00b050', '緑'],
  ['#00b0f0', '薄い青'],
  ['#0070c0', '青'],
  ['#002060', '濃い青'],
  ['#7030a0', '紫'],
];
/** line は図形の枠線（図形を選んでいるときだけ出す） */
type ColorKind = 'color' | 'fill' | 'line';
type ToggleKey = 'bold' | 'italic' | 'underline' | 'strike' | 'wrap';
/** 1つのセルの変更（元に戻す・やり直すの記録） */
interface Change {
  pos: CellPos;
  before: Snap;
  after: Snap;
}
/** 列の幅の変更1回分（元に戻す・やり直すの記録）。幅が undefined は標準の幅 */
interface ColStep {
  cols: { sheet: string; col: number; before: number | undefined; after: number | undefined }[];
}
/** 行の高さの変更1回分。高さ（ポイント）が undefined は標準の高さ */
interface RowStep {
  rows: { sheet: string; row: number; before: number | undefined; after: number | undefined }[];
}
/** 結合を解除したときに配り直した罫線（merged は結合していたときの辺、split は解除後の辺）。結合した側は書式を変えないので持たない */
interface MergeDist {
  pos: CellPos;
  merged: StylePatch;
  split: StylePatch;
}
/** セルの結合・解除1回分。on は結合した範囲、off は解除した範囲、cells は結合で消した値、dist は解除で配り直した罫線 */
interface MergeStep {
  merge: string;
  on: string[];
  off: string[];
  cells: Change[];
  dist?: MergeDist[];
}
/** フィルターの変更1回分（自分の画面だけ）。null はフィルター無し */
interface FilterStep {
  fltSheet: string;
  before: FilterState | null;
  after: FilterState | null;
}
/** 図形の変更1回分（追加・移動・大きさ・文字・色・削除）。null は図形が無い */
interface ShapeStep {
  shapeSheet: string;
  shapes: { id: string; before: Shape | null; after: Shape | null }[];
}
/** 入力規則の変更1回分。null は規則が無い */
interface RuleStep {
  ruleSheet: string;
  rules: { id: string; before: Validation | null; after: Validation | null }[];
}
/** いくつかの変更を1回の操作として戻す（すべて置換でセルと図形をまとめて変えたときなど）。group は行った順 */
interface GroupStep {
  group: Step[];
}
/** 削除する前の中身（元に戻すときに書き戻す）。位置は削除する前のもの */
interface StructSaved {
  cells: CellInput[];
  sizes: { line: number; size: number | undefined }[];
  merges: string[];
  rules: Validation[];
  /** 削除する前の #REF! を含む数式の数 */
  refs?: number;
}
/** 行・列の挿入・削除1回分。saved は削除したときの中身 */
interface StructStep {
  struct: StructOp;
  saved?: StructSaved;
  /** 消した行・列のうち、自分の画面で隠していたもの */
  hid?: number[];
}
/** 元に戻す・やり直すの1回分 */
/** セルの変更。whole は、一部だけ戻すと中身が失われる操作（移動・重複の削除） */
type CellStep = Change[] & { whole?: boolean };
type Step = CellStep | ColStep | RowStep | MergeStep | FilterStep | ShapeStep | RuleStep | GroupStep | StructStep;
const cloneRule = (v: Validation | null | undefined): Validation | null => (v ? { ...v } : null);
/** 図形の中身を比べるための文字列（無い図形は空） */
const shapeKeyOf = (s: Shape | null | undefined) => (s ? shapeSig(s) : '');
/** 図形の写し（記録が後の変更で書き換わらないように） */
const cloneShape = (s: Shape | null | undefined): Shape | null => (s ? (JSON.parse(JSON.stringify(s)) as Shape) : null);
/** 挿入できる図形（ツールバーの一覧の順） */
const SHAPE_MENU: [ShapeKind, string][] = [
  ['rect', '四角形'],
  ['roundRect', '角丸四角形'],
  ['wedgeRectCallout', '吹き出し: 四角形'],
  ['wedgeRoundRectCallout', '吹き出し: 角を丸めた四角形'],
];
/** クリックだけで図形を置いたときの大きさ（ピクセル） */
const SHAPE_DEFAULT_PX = 96;
/** 図形をドラッグで小さくできる限度（ピクセル） */
const SHAPE_MIN_PX = 2;
/** Ctrl+D で複製するとき・図形を選んで貼るときのずれ（12pt = 16px。12/16 に Excel で測った） */
const SHAPE_DUP_PX = 16;
/** Ctrl+ドラッグで複製している途中の図形の仮の id */
const DUP_DRAFT_ID = '__dup';
/** 図形をコピーしたときのクリップボードの独自の形式（同じブラウザの別のタブへも貼れる） */
const SHAPE_MIME = 'application/x-coedit-shape';
/** クリップボードに入れる図形（位置と大きさは見出しを除いたピクセル） */
interface ShapeClipData {
  shape: Omit<Shape, 'id' | 'raw' | 'rawSig'>;
  rect: { x: number; y: number; w: number; h: number };
}
/** フィルターの状態を写す（記録が後の変更で書き換わらないように） */
const cloneFilter = (st: FilterState | null | undefined): FilterState | null =>
  st ? { ...st, conds: new Map([...st.conds].map(([c, v]) => [c, cloneCond(v)])), hidden: new Set(st.hidden) } : null;
/** 列の幅の境目をつかめる幅（境目から左右にこのピクセル） */
const GRIP = 4;
/** ドラッグで狭められる最小の列の幅（ピクセル） */
const MIN_COL_PX = 12;
/** 画面のピクセルを Excel の列の幅（文字数の単位、1/256 刻み）にする。layoutCols の逆 */
const pxToWidth = (px: number) => Math.round(((px - 5) / 7) * 256) / 256;
const MAX_COL_PX = Math.round(MAX_COL_WIDTH * 7 + 5);
/** 行の高さ（ポイント）と画面のピクセル（96dpi で 1px = 0.75pt） */
const ptToPx = (pt: number) => Math.max(1, Math.round((pt * 4) / 3));
const pxToPt = (px: number) => Math.round(px * 0.75 * 100) / 100;
/** ドラッグで低くできる最小の行の高さ（ピクセル） */
const MIN_ROW_PX = 4;
const MAX_ROW_PX = ptToPx(MAX_ROW_HEIGHT);
/** このツールでコピーした範囲（同じ文字列を貼るときは、数式をずらし表示形式も付けて貼る） */
interface ClipData {
  text: string;
  r1: number;
  c1: number;
  cells: (Cell | undefined)[][];
  styles: (CellStyle | undefined)[][];
  /** 計算した後の値（値だけの貼り付け用） */
  vals: Cell['v'][][];
  rows?: number[];
  /** コピー元の場所（点線の枠・切り取りの元）。行・列が動いたら消す */
  from?: Merge & { sheet: string };
  cut?: boolean;
}
type PasteMode = 'all' | 'values' | 'formulas' | 'formats' | 'transpose';
/** 右クリックのメニューの1行（null は区切り線） */
type MenuItem = { label: string; key?: string; id: string; off?: boolean; run: () => unknown } | null;

/** シートの見せ方（隠す行・列と、固定する行・列の数） */
interface SheetView {
  rows: Set<number>;
  cols: Set<number>;
  freeze: { rows: number; cols: number };
}

/** 条件付き書式のデータバー・アイコンの CSS */
function lookCss(k: CondLook): string {
  if (k.bar) {
    const [a, b] = [k.bar.from * 100, k.bar.to * 100].map((x) => x.toFixed(1));
    return `background-image:linear-gradient(90deg,transparent ${a}%,${k.bar.color}99 ${a}%,${k.bar.color}99 ${b}%,transparent ${b}%);`;
  }
  if (!k.icon) return '';
  const { shape, color, turn } = k.icon;
  const body = {
    arrow: `<path d="M6 1l4 5H7.5v5h-3V6H2z" transform="rotate(${turn} 6 6)"/>`,
    dot: '<circle cx="6" cy="6" r="5"/>',
    flag: '<path d="M2 1h1v10H2zM3 1l7 3-7 3z"/>',
    bars: `<path d="M1 8h2v3H1z"/><path d="M4.5 5h2v6h-2z" opacity="${turn < 150 ? 1 : 0.25}"/><path d="M8 2h2v9H8z" opacity="${turn < 60 ? 1 : 0.25}"/>`,
  }[shape];
  const svg = encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 12 12" fill="${color}">${body}</svg>`).replace(/'/g, '%27').replace(/\(/g, '%28').replace(/\)/g, '%29');
  return `background-image:url("data:image/svg+xml,${svg}");background-repeat:no-repeat;background-size:12px 12px;background-position:3px center;`;
}

/** ■で埋める向き */
type FillDir = 'down' | 'up' | 'right' | 'left';

/** 表に置く要素1つ分（セル・見出し・選択枠）。key が同じなら同じ要素を使い回す */
interface GridItem {
  key: string;
  cls: string;
  style: string;
  /** NODE_ATTRS のうち付けるもの（無いものは外す） */
  attrs?: Record<string, string>;
  text?: string;
  html?: string;
}
const NODE_ATTRS = ['data-addr', 'data-locked-by', 'data-peer', 'data-col', 'data-shape', 'title'];

const cellKey = (p: CellPos) => `${p.sheet}!${p.row},${p.col}`;
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

type Merge = Rect;
const HIDDEN_FILL = '範囲にフィルターで隠れた行があるため、埋めませんでした（フィルターを解除してから行ってください）';
const readMerges = (sh: Sheet) => sh.merges.map(parseRange).filter((m): m is Merge => !!m);

export class Editor {
  private sheet: Sheet;
  /** アクティブセル（入力する先） */
  private sel = { row: 1, col: 1 };
  /** 選んでいる範囲の角。anchor が起点、ext が Shift+矢印・ドラッグで動かす側。1セルだけなら両方 sel と同じ */
  private anchor = { row: 1, col: 1 };
  private ext = { row: 1, col: 1 };
  /** 選んでいる図形の id（Excel と同じく、図形を選んでいる間はセルへの入力を受けない） */
  private selShape: string | null = null;
  /** ドラッグで動かしている・大きさを変えている・描いている途中の図形（rect は見出しを除いた位置のピクセル） */
  private shapeDrag: { id: string; rect: { x: number; y: number; w: number; h: number }; draft?: Shape } | null = null;
  /** コピー（切り取り）した図形と、そのときクリップボードに入れた文字（他のアプリでコピーし直したかを見分ける） */
  private shapeClip: { text: string; data: ShapeClipData } | null = null;
  /**
   * 図形を選んだまま続けて貼った回数と、ずらして貼る相手（コピー元とそこから貼った図形）。
   * Excel はこれらを選んで貼ると、コピー元から 12pt × 回数だけ右下へずらす（12/16 に Excel で測った）
   */
  private pasteRun: { sig: string; n: number; ids: Set<string> } | null = null;
  /** 文字を入力している図形と、その入力欄 */
  private shapeEdit: { id: string; sheet: string; el: HTMLElement; box: HTMLElement } | null = null;
  /** 挿入する図形を選んで、表の上で描く位置を待っている */
  private inserting: ShapeKind | null = null;
  private nRows = 0;
  private nCols = 0;
  private colX: number[] = [];
  /** rowY[r] は r 行目の下端（見出しを除いた位置）。rowY[0] = 0 */
  private rowY: number[] = [];
  private merges: Merge[] = [];
  /** フィルター（自分の画面だけ）。キーはシート名の小文字 */
  private filters = new Map<string, FilterState>();
  /** 自分の画面だけで変えた、隠す行・列と固定（キーはシート名の小文字）。無ければファイルの設定のまま */
  private views = new Map<string, SheetView>();
  private cond: { sheet: Sheet; gen: number; view: CondView } | null = null;
  /** 固定した行・列を描く入れ物（l：列だけ固定、t：行だけ固定、c：両方） */
  private panes = new Map<string, { el: HTMLElement; inner: HTMLElement; nodes: Map<string, HTMLElement> }>();

  private el: HTMLElement;
  private wrap!: HTMLElement;
  private spacer!: HTMLElement;
  private layer!: HTMLElement;
  /** 表に出しているセル・見出し・選択枠の要素（キーはセルの位置など）。描き直しで使い回す */
  private nodes = new Map<string, HTMLElement>();
  /** 中に HTML を入れる要素（他の人の選択枠）の、前回入れた HTML */
  private nodeHtml = new WeakMap<HTMLElement, string>();
  private input!: HTMLTextAreaElement;
  private bar!: HTMLTextAreaElement;
  /** 入力欄・数式バーに重ねて、数式の参照を色付きで見せる層 */
  private inputHl!: HTMLElement;
  private barHl!: HTMLElement;
  /** 入力中の数式の参照（入力の文字が変わったときだけ取り直す） */
  private hlCache: { text: string; refs: FormulaRef[]; colors: number[] } | null = null;
  /** 日本語入力の変換中（重ねた文字では変換中の下線が見えないので、その間は色分けを止める） */
  private composing = false;
  /** 表に描いている参照の枠の中身（同じなら、打つたびに表を描き直さない） */
  private boxSig = '';
  private addrBox!: HTMLElement;
  private tabs!: HTMLElement;
  private people!: HTMLElement;
  private status!: HTMLElement;
  private banner!: HTMLElement;
  private toastEl!: HTMLElement;
  private saveBtn!: HTMLButtonElement;

  /** 編集中のセルと、ロックの確認の結果 */
  private edit: { pos: CellPos; confirmed: Promise<boolean>; since: number; via: 'cell' | 'bar'; typed?: boolean } | null = null;
  /** 数式の入力中にクリックで入れた番地（続けてクリック・ドラッグしたら置き換える）と、その起点のセル */
  private pointed: PointedRef | null = null;
  private pointFrom: { row: number; col: number } | null = null;
  /** 確認を待って書き込む途中の確定（セルごと） */
  private finishing = new Map<string, Promise<void>>();
  private undoStack: Step[] = [];
  private redoStack: Step[] = [];
  /** 書いている途中の Delete・貼り付け（元に戻す前に、記録が済むのを待つ） */
  private writes = new Set<Promise<unknown>>();
  /** 元に戻す・やり直すを1つずつ順に行う（続けて押しても順番が入れ替わらない） */
  private undoChain: Promise<void> = Promise.resolve();
  /** 新しい操作を記録するたびに増やす（元に戻している途中に新しい操作が入ったかを見る） */
  private recordGen = 0;
  /** 自分の挿入・削除（元に戻す・やり直すを含む）を始めるたびに増やす */
  private structSeq = 0;
  /** 他の人の挿入・削除で位置が動いた回数（afterStruct で others のときに増やす） */
  private structOthers = 0;
  /** できなかった元に戻す・やり直すの挿入・削除。afterStruct が履歴を捨てた後に戻し入れる */
  private structKeep: { redo: boolean; step: StructStep }[] = [];
  private clip: ClipData | null = null;
  /** 切り取って貼り終えた文字（クリップボードに残っていても、もう一度は貼らない） */
  private movedText: string | null = null;
  /** 次の貼り付けの形（Ctrl+Shift+V で値だけ） */
  private pasteMode: PasteMode = 'all';
  /** 関数の候補・引数の説明 */
  private fnTip!: HTMLElement;
  private fnList: { items: { name: string; call: boolean; desc: string }[]; at: number; start: number } | null = null;
  /** Esc で候補を閉じたときの入力（文字が変わるまで出し直さない） */
  private fnClosed = '';
  private sums!: HTMLElement;
  private sumKey = '';
  private sumTimer: ReturnType<typeof setTimeout> | undefined;
  /** セルの中身が変わるたびに増やす（合計の計算し直し） */
  private cellGen = 0;
  /** 書式のコピーで取った書式（sticky はダブルクリックで続けて貼るとき） */
  private painter: { cells: (CellStyle | undefined)[][]; sticky: boolean } | null = null;
  /** 色のボタンの本体を押したときに使う色（最後に選んだ色） */
  private lastColor: Record<ColorKind, string | null> = { color: '#ff0000', fill: '#ffff00', line: '#000000' };
  private fmtBar!: HTMLElement;
  /** 書式バーの幅の監視（dispose で外す） */
  private fmtRO?: ResizeObserver;
  private fmtFrame = 0;
  private palette!: HTMLElement;
  /** 挿入する図形の一覧 */
  private shapeMenu!: HTMLElement;
  private borderMenu!: HTMLElement;
  /** 罫線のボタンの主ボタンで引く種類（最後に一覧から選んだもの） */
  private lastBorder: BorderKind = 'bottom';
  /** フィルターの値の一覧 */
  private fltMenu!: HTMLElement;
  /** 入力規則のプルダウンの一覧 */
  private dvMenu!: HTMLElement;
  /** 行・列見出しの右クリックで出す、挿入・削除のメニュー */
  private headMenu!: HTMLElement;
  private findPanel!: FindPanel;
  /** ■をドラッグしている間の、埋める先の範囲（点線で見せる） */
  private fillPreview: Merge | null = null;
  /** 確定したが、まだ書いていない入力（realtime で他の人と重なっていないかの確認を待つ間、先に表に出す） */
  private optimistic = new Map<string, { value: string; n: number }>();
  private unsaved = false;
  private saving = false;
  private timers: ReturnType<typeof setInterval>[] = [];

  private onResize = () => this.render();

  constructor(
    root: HTMLElement,
    readonly session: Session,
    /** 別のファイル（読み取り専用の部品を除いたもの）を開く */
    private openOther?: (fileName: string) => void,
  ) {
    this.el = root;
    this.sheet = session.workbook.sheets.find((s) => !s.hidden) ?? session.workbook.sheets[0];
    this.build();
    this.useSheet(this.sheet);
    session.onCells = (cells) => {
      // save 方式は手元の数だけで決まる（変更を元に戻したら未保存でなくなる）
      if (session instanceof MergeSession) this.unsaved = session.unsavedCount > 0;
      else this.unsaved = true;
      this.growFilter();
      this.cellGen++;
      this.render();
      if (cells.some((c) => c.sheet.toLowerCase() === this.sheet.name.toLowerCase() && c.row === this.sel.row && c.col === this.sel.col))
        this.refreshBar();
      this.refreshStatus();
    };
    session.onPresence = () => {
      this.render();
      this.renderPeople();
    };
    session.onCols = () => {
      if (session instanceof MergeSession) this.unsaved = session.unsavedCount > 0;
      else this.unsaved = true;
      this.layoutCols();
      this.render();
      this.refreshStatus();
    };
    session.onRows = () => {
      if (session instanceof MergeSession) this.unsaved = session.unsavedCount > 0;
      else this.unsaved = true;
      this.layoutRows();
      this.render();
      this.refreshStatus();
    };
    session.onBlocked = (msg) => this.toast(msg, 4000);
    session.onMerges = () => {
      if (session instanceof MergeSession) this.unsaved = session.unsavedCount > 0;
      else this.unsaved = true;
      this.merges = readMerges(this.sheet);
      // アクティブセルが結合の途中になったら、結合の左上へ移る
      const m = this.mergeAt(this.sel.row, this.sel.col);
      if (m && !this.edit && (m.r1 !== this.sel.row || m.c1 !== this.sel.col)) this.select(m.r1, m.c1);
      this.render();
      this.refreshTools();
      if (!this.edit) this.refreshBar();
      this.refreshStatus();
    };
    session.onShapes = () => {
      if (session instanceof MergeSession) this.unsaved = session.unsavedCount > 0;
      else this.unsaved = true;
      // 文字を入力している図形を他の人が消したら、入力をやめる
      if (this.shapeEdit && !this.findShape(this.shapeEdit.id, this.shapeEdit.sheet)) this.closeShapeText(false);
      if (this.selShape && !this.findShape(this.selShape)) this.selectShape(null);
      else this.render();
      this.refreshStatus();
    };
    session.onRules = () => {
      if (session instanceof MergeSession) this.unsaved = session.unsavedCount > 0;
      else this.unsaved = true;
      this.dvMenu.hidden = true;
      this.render();
      this.refreshTools();
      this.refreshStatus();
    };
    if (session instanceof MergeSession) {
      session.resolveConflicts = (c) => chooseConflicts(c);
      session.confirmBroken = async (detail) =>
        confirm(`${detail}\n他の人の保存が途中で失敗したおそれがあります。この画面の内容で上書きしますか？\n（壊れたファイルは控えに残します。この画面で読み込んだ後の他の人の変更は入りません）`);
      session.onReload = () => this.reloadBook();
    }
    session.onStruct = (ops, others) => this.afterStruct(ops, others);
    // 行・列の挿入・削除の結果を、書き終わる前に見せる（書き終わるのを待たずに次の操作ができる）
    // フィルターの範囲は先見せの並びで伸ばさない（できなかったときに戻せないため）
    session.onPreview = () => this.reloadBook(false);
    session.onAutoSaved = (r) => {
      if (r.ok || r.reason === 'nothing') this.unsaved = this.stillUnsaved();
      this.toastPulled(r);
      this.refreshStatus();
    };
    this.renderPeople();
    this.refreshStatus();
    void this.checkUnsaved();
    this.timers.push(setInterval(() => void this.checkUnsaved(), 5000));
    document.addEventListener('keydown', this.onCtrlS, true);
    document.addEventListener('keydown', this.onCtrlPlusMinus, true);
  }

  /** 別のファイルを開く前に、この画面のタイマーとページ全体のイベントを外す */
  dispose() {
    for (const t of this.timers) clearInterval(t);
    this.timers = [];
    document.removeEventListener('keydown', this.onCtrlS, true);
    document.removeEventListener('keydown', this.onCtrlPlusMinus, true);
    window.removeEventListener('resize', this.onResize);
    document.removeEventListener('mousedown', this.onDocDown, true);
    this.fmtRO?.disconnect();
    cancelAnimationFrame(this.fmtFrame);
    clearTimeout(this.sumTimer);
  }

  /** 色の一覧の外を押したら閉じる */
  private onDocDown = (e: MouseEvent) => {
    const t = e.target as HTMLElement;
    if (this.fltMenu && !this.fltMenu.hidden && !this.fltMenu.contains(t) && !t.classList?.contains('flt-btn')) this.fltMenu.hidden = true;
    if (this.dvMenu && !this.dvMenu.hidden && !this.dvMenu.contains(t) && !t.classList?.contains('dv-btn')) this.dvMenu.hidden = true;
    if (this.headMenu && !this.headMenu.hidden && !this.headMenu.contains(t)) this.headMenu.hidden = true;
    if (this.shapeMenu && !this.shapeMenu.hidden && !this.shapeMenu.contains(t) && !t.closest?.('.shape-insert')) this.shapeMenu.hidden = true;
    if (this.borderMenu && !this.borderMenu.hidden && !this.borderMenu.contains(t) && !t.closest?.('.border-split .drop')) this.borderMenu.hidden = true;
    // 「…」の一覧は、その中・「…」・そこから開いたメニューの外を押したら閉じる
    const pop = this.fmtBar?.querySelector<HTMLElement>('.fmt-more-pop');
    if (pop && !pop.hidden && !t.closest?.('.fmt-more-pop, .fmt-more, .palette, .shape-menu, .border-menu')) {
      pop.hidden = true;
      this.fmtBar.querySelector('.fmt-more')?.classList.remove('on');
    }
    if (!this.palette || this.palette.hidden) return;
    if (this.palette.contains(t) || t.closest?.('.split .drop')) return;
    this.palette.hidden = true;
  };

  /** Ctrl+S：ブラウザの「ページを保存」を止めて、このファイルを保存する（編集中なら確定してから） */
  private onCtrlS = (e: KeyboardEvent) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.key.toLowerCase() !== 's') return;
    // 選ぶ画面を開いている間も、ブラウザの「ページを保存」は出さない
    e.preventDefault();
    if (document.querySelector('.merge-back')) return;
    void this.save(false);
  };

  /** Ctrl + ＋ / −：行（列）をまるごと選んでいれば挿入・削除する。ページ全体で受ける（ブラウザの拡大・縮小より先に） */
  private onCtrlPlusMinus = (e: KeyboardEvent) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
    if (e.key !== '+' && e.key !== '-') return;
    if (this.edit || document.querySelector('.merge-back')) return;
    // 数式バーなどの入力欄では、ブラウザの動きのまま
    const t = e.target as HTMLElement | null;
    if (t && t !== this.wrap && t.closest('input, textarea, select, [contenteditable]')) return;
    if (this.structByKey(e.key === '+')) {
      e.preventDefault();
      e.stopPropagation();
    }
  };

  /** save 方式で .xlsx を読み直した：同じ名前のシートを選び直し、選択とスクロールはそのまま */
  private reloadBook(grow = true) {
    this.cellGen++;
    const wb = this.session.workbook;
    const sh = wb.sheet(this.sheet.name);
    if (!sh || sh.hidden) {
      this.useSheet(wb.sheets.find((s) => !s.hidden) ?? wb.sheets[0]);
      return;
    }
    this.sheet = sh;
    if (this.shapeEdit && !this.findShape(this.shapeEdit.id, this.shapeEdit.sheet)) this.closeShapeText(false);
    this.merges = readMerges(sh);
    this.nRows = Math.max(sh.maxRow + 100, this.nRows);
    this.nCols = Math.max(sh.maxCol + 10, this.nCols);
    if (grow) this.growFilter();
    this.layoutCols();
    this.layoutRows();
    this.renderTabs();
    this.refreshStatus();
    this.refreshBar();
    this.render();
  }

  private toastPulled(r: SaveResult) {
    if (r.lost) this.toast(`シートが無くなっていたため、${r.lost} 個のセルの変更は保存できませんでした`, 6000);
    else if (r.pulled) this.toast(`他の人の変更 ${r.pulled} 個を画面に反映しました`, 4000);
  }

  /** 保存し終えた後も未保存が残っているか（save 方式で、保存中に入力したセル） */
  private stillUnsaved() {
    return this.session instanceof MergeSession && this.session.unsavedCount > 0;
  }

  /** セルを入力している途中か（閉じる前の確認に使う） */
  get isEditing() {
    return !!this.edit;
  }

  /* ---------- 組み立て ---------- */

  private build() {
    const s = this.session;
    this.el.innerHTML = `
      <div class="editor">
        <div class="toolbar">
          <span class="file">${esc(s.fileName)}</span>
          <button class="save" data-test="save">保存</button>
          <span class="status" data-test="status"></span>
          <span class="spacer-flex"></span>
          <span class="people" data-test="people"></span>
        </div>
        <div class="fmtbar" data-test="fmtbar">
          <span class="grp">
            <select class="font" data-test="fmt-font" title="フォント"></select>
            <select class="size" data-test="fmt-size" title="フォント サイズ"></select>
          </span>
          <span class="grp"><span class="sep"></span>
            <button class="tb" data-k="bold" data-test="fmt-bold" title="太字 (Ctrl+B)"><b>B</b></button>
            <button class="tb" data-k="italic" data-test="fmt-italic" title="斜体 (Ctrl+I)"><i>I</i></button>
            <button class="tb" data-k="underline" data-test="fmt-underline" title="下線 (Ctrl+U)"><u>U</u></button>
            <button class="tb" data-k="strike" data-test="fmt-strike" title="取り消し線 (Ctrl+5)"><s>S</s></button>
          </span>
          <span class="grp"><span class="sep"></span>
            <span class="split" data-kind="fill"><button class="tb main" data-test="fmt-fill" title="塗りつぶしの色"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M3 7l5-5 5 5-5 5z" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M13.5 9.5c0 1 .7 1.6.7 2.3a.7.7 0 0 1-1.4 0c0-.7.7-1.3.7-2.3z" fill="currentColor"/></svg><span class="swatch"></span></button><button class="tb drop" data-test="fmt-fill-menu" title="塗りつぶしの色を選ぶ">▾</button></span>
            <span class="split" data-kind="color"><button class="tb main" data-test="fmt-color" title="フォントの色"><span class="glyph">A</span><span class="swatch"></span></button><button class="tb drop" data-test="fmt-color-menu" title="フォントの色を選ぶ">▾</button></span>
            <span class="split" data-kind="line" hidden><button class="tb main" data-test="fmt-line" title="図形の枠線の色"><svg viewBox="0 0 16 16" width="14" height="14"><rect x="2.5" y="2.5" width="11" height="9" fill="none" stroke="currentColor" stroke-width="1.6"/></svg><span class="swatch"></span></button><button class="tb drop" data-test="fmt-line-menu" title="図形の枠線の色を選ぶ">▾</button></span>
            <span class="border-split"><button class="tb main" data-test="fmt-border" title="罫線"></button><button class="tb drop" data-test="fmt-border-menu" title="罫線の種類を選ぶ">▾</button></span>
          </span>
          <span class="grp"><span class="sep"></span>
            <button class="tb" data-h="left" data-test="fmt-left" title="左揃え"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M2 3h12M2 6.5h8M2 10h12M2 13.5h8" stroke="currentColor" stroke-width="1.4"/></svg></button>
            <button class="tb" data-h="center" data-test="fmt-center" title="中央揃え"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M2 3h12M4 6.5h8M2 10h12M4 13.5h8" stroke="currentColor" stroke-width="1.4"/></svg></button>
            <button class="tb" data-h="right" data-test="fmt-right" title="右揃え"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M2 3h12M6 6.5h8M2 10h12M6 13.5h8" stroke="currentColor" stroke-width="1.4"/></svg></button>
            <button class="tb" data-v="top" data-test="fmt-top" title="上揃え"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M2 2.5h12M4 5.5h8M4 8.5h8" stroke="currentColor" stroke-width="1.4"/></svg></button>
            <button class="tb" data-v="middle" data-test="fmt-middle" title="上下中央揃え"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M2 8h12M4 5h8M4 11h8" stroke="currentColor" stroke-width="1.4"/></svg></button>
            <button class="tb" data-k="wrap" data-test="fmt-wrap" title="折り返して全体を表示する：セルの幅に合わせて文字を折り返す"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M2 3h12M2 7.5h10a2 2 0 0 1 0 4H8.5M10 10l-1.6 1.5L10 13M2 12h4" fill="none" stroke="currentColor" stroke-width="1.4"/></svg></button>
          </span>
          <span class="grp" data-fold="1"><span class="sep"></span>
            <select class="numfmt" data-test="fmt-num" title="表示形式（詳しくは Ctrl+1）"></select>
            <button class="tb" data-n="0%" data-test="fmt-percent" title="パーセント (Ctrl+Shift+5)">%</button>
            <button class="tb" data-n="#,##0" data-test="fmt-comma" title="桁区切り (Ctrl+Shift+1)">,</button>
            <button class="tb dec" data-d="1" data-test="fmt-dec-up" title="小数点以下の桁を増やす">.0<sup>+</sup></button>
            <button class="tb dec" data-d="-1" data-test="fmt-dec-down" title="小数点以下の桁を減らす">.0<sup>−</sup></button>
            <button class="tb autosum" data-test="fmt-sum" title="オートSUM (Alt+=)：上か左に続く数値の合計を入れる">Σ</button>
          </span>
          <span class="grp"><span class="sep"></span>
            <button class="tb merge" data-test="fmt-merge" title="セルの結合：選んだ範囲を1つのセルにする（結合したセルを選んで押すと解除）"><svg viewBox="0 0 16 16" width="14" height="14"><rect x="1.5" y="2.5" width="13" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M3.5 8h9M3.5 8l2-2M3.5 8l2 2M12.5 8l-2-2M12.5 8l-2 2" fill="none" stroke="currentColor" stroke-width="1.2"/></svg></button>
            <button class="tb filter" data-test="fmt-filter" title="フィルター (Ctrl+Shift+L)：見出しの ▼ で、表示する行を絞り込む（自分の画面だけ。ファイルと他の人の画面は変わらない）"><svg viewBox="0 0 16 16" width="14" height="14"><path d="M2 3h12l-4.5 5.5V13l-3 1.5v-6z" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"/></svg></button>
            <button class="tb freeze" data-test="fmt-freeze" title="枠の固定（自分の画面だけ）：選んでいるセルの上の行と左の列を固定する。もう一度押すと解除"><svg viewBox="0 0 16 16" width="14" height="14"><rect x="1.5" y="1.5" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M1.5 5.5h13M5.5 1.5v13" stroke="currentColor" stroke-width="2"/></svg></button>
            <button class="tb dv" data-test="fmt-valid" title="入力規則（プルダウン）：選んだ範囲のセルに、一覧から選んで入力できる ▼ を付ける（別シートのマスタの範囲か、直接入力した項目）"><svg viewBox="0 0 16 16" width="14" height="14"><rect x="1.5" y="3" width="13" height="10" rx="1" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M10 3v10" stroke="currentColor" stroke-width="1.2"/><path d="M11 7l1.3 1.6L13.6 7" fill="none" stroke="currentColor" stroke-width="1.2"/></svg></button>
            <button class="tb painter" data-test="fmt-painter" title="書式のコピー/貼り付け：押してから、書式を貼るセルを選ぶ（ダブルクリックすると続けて貼れる。Esc でやめる）"><svg viewBox="0 0 16 16" width="14" height="14"><rect x="2" y="1.5" width="10" height="4" rx="1" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M12 3.5h2v4H7.5v2" fill="none" stroke="currentColor" stroke-width="1.4"/><rect x="6.2" y="9.5" width="2.6" height="5" rx=".8" fill="currentColor"/></svg></button>
          </span>
          <span class="grp"><span class="sep"></span>
            <button class="tb shape-insert" data-test="fmt-shape" title="図形の挿入：一覧から選んで、表の上をドラッグして描く（クリックだけなら標準の大きさ。Esc でやめる）"><svg viewBox="0 0 16 16" width="14" height="14"><rect x="1.5" y="1.5" width="8" height="7" fill="none" stroke="currentColor" stroke-width="1.3"/><circle cx="10.5" cy="10.5" r="4" fill="none" stroke="currentColor" stroke-width="1.3"/></svg>図形 ▾</button>
          </span>
          <span class="grp"><span class="sep"></span>
            <button class="tb find" data-test="fmt-find" title="検索と置換 (Ctrl+F・Ctrl+H)：セルと図形の文字を探す・置き換える"><svg viewBox="0 0 16 16" width="14" height="14"><circle cx="6.5" cy="6.5" r="4.5" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M10 10l4.5 4.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg></button>
          </span>
          <button class="tb fmt-more" data-test="fmt-more" title="その他のボタン" hidden>…</button>
          <div class="fmt-more-pop" data-test="fmt-more-pop" hidden></div>
        </div>
        <div class="palette" data-test="palette" hidden></div>
        <div class="shape-menu" data-test="shape-menu" hidden></div>
        <div class="border-menu" data-test="border-menu" hidden></div>
        <div class="flt-menu" data-test="flt-menu" hidden></div>
        <div class="dv-menu" data-test="dv-menu" tabindex="-1" hidden></div>
        <div class="dv-menu head-menu" data-test="head-menu" tabindex="-1" hidden></div>
        <div class="banner" data-test="banner" hidden></div>
        <div class="formula-bar">
          <span class="addr" data-test="addr" title="クリックで、番地や名前を入れて移動 (Ctrl+G)"></span>
          <input class="addr-in" data-test="addr-input" spellcheck="false" autocomplete="off" hidden />
          <span class="fx">fx</span>
          <textarea class="bar" data-test="formula-bar" rows="1" spellcheck="false" autocomplete="off"></textarea>
          <div class="ref-hl" data-test="bar-hl" hidden><span></span></div>
          <button class="bar-more" data-test="bar-more" title="数式バーを広げる・戻す">▾</button>
        </div>
        <div class="grid-wrap" tabindex="0" data-test="grid">
          <div class="grid-spacer"></div>
          <div class="grid-layer"></div>
          <textarea class="cell-input" data-test="cell-input" rows="1" spellcheck="false" autocomplete="off" hidden></textarea>
          <div class="ref-hl" data-test="cell-hl" hidden><span></span></div>
        </div>
        <div class="foot"><div class="tabs" data-test="tabs"></div><div class="sums" data-test="sums"></div></div>
        <div class="fn-tip" data-test="fn-tip" hidden></div>
        <div class="toast" data-test="toast" hidden></div>
      </div>`;
    const q = <T extends HTMLElement>(sel: string) => this.el.querySelector(sel) as T;
    this.wrap = q('.grid-wrap');
    this.spacer = q('.grid-spacer');
    this.layer = q('.grid-layer');
    this.input = q('.cell-input');
    this.bar = q('.bar');
    this.addrBox = q('.addr');
    this.tabs = q('.tabs');
    this.people = q('.people');
    this.status = q('.status');
    this.banner = q('.banner');
    this.toastEl = q('.toast');
    this.saveBtn = q('.save');
    this.fmtBar = q('.fmtbar');
    this.palette = q('.palette');
    this.shapeMenu = q('.shape-menu');
    this.borderMenu = q('.border-menu');
    this.fltMenu = q('.flt-menu');
    this.dvMenu = q('.dv-menu:not(.head-menu)');
    this.headMenu = q('.head-menu');
    this.sums = q('.sums');
    this.fnTip = q('.fn-tip');
    this.buildAddr(q('.addr-in'));
    q('.bar-more').addEventListener('click', () => {
      const open = q('.formula-bar').classList.toggle('open');
      this.bar.rows = open ? 5 : 1;
      this.render();
    });
    this.buildFmtBar();
    this.findPanel = new FindPanel(this.findActions());
    q('.editor').append(this.findPanel.el);
    q('[data-test="fmt-find"]').addEventListener('click', () => this.findPanel.open('find'));

    this.wrap.addEventListener('scroll', () => this.render());
    window.addEventListener('resize', this.onResize);
    this.layer.addEventListener('mousedown', (e) => this.onMouseDown(e));
    this.layer.addEventListener('contextmenu', (e) => this.onHeadMenu(e));
    // 列見出しの境目の上では、幅を変えられる形のカーソルにする
    this.layer.addEventListener('mousemove', (e) => {
      if (e.buttons) return;
      const cur = this.colBorderAt(e) ? 'col-resize' : this.rowBorderAt(e) ? 'row-resize' : '';
      if (this.layer.style.cursor !== cur) this.layer.style.cursor = cur;
    });
    this.wrap.addEventListener('keydown', (e) => this.onGridKey(e));
    this.wrap.addEventListener('paste', (e) => void this.onPaste(e));
    this.wrap.addEventListener('copy', (e) => this.onCopy(e));
    this.wrap.addEventListener('cut', (e) => this.onCut(e));
    this.input.addEventListener('keydown', (e) => this.onEditKey(e, 'cell'));
    this.inputHl = q('.ref-hl[data-test="cell-hl"]');
    this.barHl = q('.ref-hl[data-test="bar-hl"]');
    this.input.addEventListener('input', () => {
      this.pointed = null; // 打ったら、次のクリックは前の番地を置き換えない
      this.bar.value = this.input.value;
      this.onEditInput();
    });
    this.bar.addEventListener('focus', () => {
      if (!this.edit) void this.startEdit(this.bar.value, 'bar');
    });
    this.bar.addEventListener('input', () => {
      this.pointed = null;
      this.input.value = this.bar.value;
      this.onEditInput();
    });
    this.bar.addEventListener('keydown', (e) => this.onEditKey(e, 'bar'));
    // 入力欄の横スクロール（カーソル移動・クリック・選択）に、重ねた色付きの文字を合わせる
    for (const inp of [this.input, this.bar]) {
      for (const ev of ['scroll', 'keyup', 'mouseup', 'select']) inp.addEventListener(ev, () => this.paintHl());
      for (const ev of ['keyup', 'mouseup']) inp.addEventListener(ev, () => this.updateTip());
      // 入力欄の中をクリックしたら、矢印キーは文字のカーソルを動かす
      inp.addEventListener('mousedown', () => this.edit && (this.edit.typed = false));
      // ドラッグで文字を選んでいる間だけ（ただのマウスの移動では描き直さない）
      inp.addEventListener('mousemove', (e) => {
        if (e.buttons & 1) this.paintHl();
      });
      inp.addEventListener('keydown', () => requestAnimationFrame(() => this.paintHl()));
      inp.addEventListener('compositionstart', () => {
        this.composing = true;
        this.paintHl();
      });
      inp.addEventListener('compositionend', () => {
        this.composing = false;
        this.updateTip();
        this.render();
      });
    }
    this.saveBtn.addEventListener('click', () => void this.save(false));
  }

  private fileName() {
    return this.session.fileName;
  }

  private useSheet(sh: Sheet) {
    this.cancelEdit();
    if (this.shapeEdit) this.closeShapeText(true);
    this.selShape = null;
    this.setInserting(null);
    if (this.fltMenu) this.fltMenu.hidden = true;
    if (this.dvMenu) this.dvMenu.hidden = true;
    this.sheet = sh;
    this.merges = readMerges(sh);
    this.nRows = Math.max(sh.maxRow + 100, 200);
    this.nCols = Math.max(sh.maxCol + 10, 26);
    this.layoutCols();
    this.layoutRows();
    this.sel = { row: 1, col: 1 };
    this.wrap.scrollTo(0, 0);
    this.renderTabs();
    this.select(1, 1);
  }

  private layoutCols() {
    this.colX = [0];
    const hide = this.view().cols;
    for (let c = 1; c <= this.nCols; c++) {
      const w = this.sheet.colWidths.get(c);
      this.colX[c] = this.colX[c - 1] + (hide.has(c) ? 0 : w ? Math.round(w * 7 + 5) : DEFAULT_W);
    }
    this.spacer.style.width = HEAD_W + this.colX[this.nCols] + 'px';
  }

  private layoutRows() {
    this.rowY = [0];
    const hs = this.sheet.rowHeights;
    // フィルターで隠した行は高さ 0 にする
    const hidden = this.flt()?.hidden;
    const hide = this.view().rows;
    for (let r = 1; r <= this.nRows; r++) {
      const h = hs.get(r);
      this.rowY[r] = this.rowY[r - 1] + (hidden?.has(r) || hide.has(r) ? 0 : h ? ptToPx(h) : ROW_H);
    }
    this.spacer.style.height = HEAD_H + this.rowY[this.nRows] + 'px';
  }

  /** r 行目の上端（見出しを除いた位置）。表に出している行より下は標準の高さで数える */
  private yOf(r: number) {
    const k = r - 1;
    return k <= this.nRows ? this.rowY[k] : this.rowY[this.nRows] + (k - this.nRows) * ROW_H;
  }

  /** c 列目の左端（見出しを除いた位置）。表に出している列より右は標準の幅で数える */
  private xOf(c: number) {
    const k = c - 1;
    return k <= this.nCols ? this.colX[k] : this.colX[this.nCols] + (k - this.nCols) * DEFAULT_W;
  }

  /** 高さ y（見出しを除いた位置）にある行 */
  private rowAt(y: number) {
    let lo = 1;
    let hi = this.nRows;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.rowY[mid - 1] <= y) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  private ensureSize(row: number, col: number) {
    if (row > this.nRows - 20 && this.nRows < 1048576) {
      this.nRows = Math.min(1048576, row + 100);
      this.layoutRows();
    }
    if (col > this.nCols - 3 && this.nCols < 16384) {
      this.nCols = Math.min(16384, col + 10);
      this.layoutCols();
    }
  }

  /* ---------- 描画 ---------- */

  private colAt(x: number) {
    // x は列見出しを除いた位置
    let lo = 1;
    let hi = this.nCols;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.colX[mid - 1] <= x) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  /** セルの辺の罫線（結合セルは左上のセルが外周の線を持つ。結合の中の辺は線なし） */
  private sideBorder(row: number, col: number, side: Side): string | undefined {
    if (row < 1 || col < 1) return undefined;
    const m = this.mergeAt(row, col);
    if (!m) return this.sheet.style(row, col)?.[side];
    const edge = side === 'bt' ? row === m.r1 : side === 'bb' ? row === m.r2 : side === 'bl' ? col === m.c1 : col === m.c2;
    return edge ? this.sheet.style(m.r1, m.c1)?.[side] : undefined;
  }

  /**
   * セルの罫線の CSS。下と右は、自分の線が無ければ隣のセルの上・左の線を引く（セルの枠線の位置に描く）。
   * 上と左は、表の端（1行目・A列）だけ自分で描く（ほかは上・左のセルの下・右として描かれる）
   */
  private borderStyle(row: number, col: number, m: Merge | undefined, own: CellStyle | undefined): string {
    const rb = m ? m.r2 : row;
    const cr = m ? m.c2 : col;
    let css = '';
    const bottom = borderCss(own?.bb ?? this.sideBorder(rb + 1, col, 'bt'));
    if (bottom) css += `border-bottom:${bottom.css};`;
    const right = borderCss(own?.br ?? this.sideBorder(row, cr + 1, 'bl'));
    if (right) css += `border-right:${right.css};`;
    const shadows: string[] = [];
    const top = row === 1 ? borderCss(own?.bt) : undefined;
    if (top) shadows.push(`inset 0 ${top.w}px 0 ${top.color}`);
    const left = col === 1 ? borderCss(own?.bl) : undefined;
    if (left) shadows.push(`inset ${left.w}px 0 0 ${left.color}`);
    if (shadows.length) css += `box-shadow:${shadows.join(',')};`;
    return css;
  }

  private mergeAt(row: number, col: number): Merge | undefined {
    return this.merges.find((m) => row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2);
  }

  private peersHere(): PeerPresence[] {
    const name = this.sheet.name.toLowerCase();
    return this.session.others().filter((p) => p.sel?.sheet.toLowerCase() === name || p.editing?.sheet.toLowerCase() === name);
  }

  render() {
    const top = this.wrap.scrollTop;
    const left = this.wrap.scrollLeft;
    const h = this.wrap.clientHeight || 600;
    const w = this.wrap.clientWidth || 1000;
    const fz = this.froz();
    const br1 = this.rowAt(top + fz.h);
    const br2 = Math.min(this.nRows, this.rowAt(top + h) + 1);
    const bc1 = this.colAt(left + fz.w);
    const bc2 = Math.min(this.nCols, this.colAt(left + w) + 1);
    const g = this.range();
    const hl = this.refsNow();
    this.boxSig = hl ? hl.refs.map((r, i) => r.key + '#' + hl.colors[i]).join('|') : '';
    if (this.selShape && !this.sheet.shapes.some((s) => s.id === this.selShape)) this.selShape = null;
    const flt = this.flt();
    const main: GridItem[] = [];
    // 固定した所は、同じ物を別の入れ物に描いて上に重ねる（left・top は、その入れ物に見えているシートの中の位置）
    const draw = (parts: GridItem[], r1: number, r2: number, c1: number, c2: number, left: number, top: number, w: number, h: number) => {
    const engine = this.session.viewEngine;
    const sh = this.sheet;
    const peers = this.peersHere();
    const lockAt = new Map<string, PeerPresence>();
    for (const p of peers) if (p.editing && p.editing.sheet.toLowerCase() === sh.name.toLowerCase()) lockAt.set(`${p.editing.row},${p.editing.col}`, p);

    const cellHtml = (row: number, col: number, m?: Merge) => {
      const x = HEAD_W + this.colX[col - 1];
      const y = HEAD_H + this.yOf(row);
      const wpx = (m ? this.colX[m.c2] : this.colX[col]) - this.colX[col - 1];
      const hpx = this.yOf((m ? m.r2 : row) + 1) - this.yOf(row);
      const cell = sh.get(row, col);
      let text = '';
      let cls = 'c';
      let title = '';
      // 確定したが、まだ書いていない入力。式は計算するまで値が分からないので、元の表示のまま印だけ付ける
      const typed = this.optimistic.get(cellKey({ sheet: sh.name, row, col }))?.value;
      const typedVal = typed !== undefined && !typed.startsWith('=') ? (sh.fmt(row, col) === '@' ? { v: typed.replace(/^'/, ''), fmt: '@' } : parseInput(typed)) : undefined;
      if (typedVal) {
        text = displayText(typedVal.v, sh.fmt(row, col) ?? typedVal.fmt);
        if (typeof typedVal.v === 'number') cls += ' num';
        else if (typeof typedVal.v === 'boolean') cls += ' mid';
      } else if (cell) {
        const ev = engine.value(sh, row, col);
        text = displayText(ev.value, cell.fmt);
        if (typeof ev.value === 'number') cls += ' num';
        else if (typeof ev.value === 'boolean' || isError(ev.value)) cls += ' mid';
        if (isError(ev.value)) cls += ' err';
        if (ev.unsupported?.length) {
          cls += ' unsup';
          title = `未対応の関数（${ev.unsupported.join('、')}）のため、ファイルに保存されていた値を表示しています`;
        }
        if (ev.circular) {
          cls += ' err';
          title = '循環参照です';
        }
        const link = ev.link ? { url: ev.link, tip: undefined } : this.linkAt(row, col);
        if (link) title = `${link.tip ?? link.url}（Ctrl+クリックで開く）`;
      }
      const note = sh.notes?.get(Sheet.key(row, col));
      if (note !== undefined) {
        cls += ' note';
        title ||= note || '（メモ）';
      }
      const lock = lockAt.get(`${row},${col}`);
      const cond = this.condLook(row, col);
      let own = sh.style(row, col);
      if (cond) {
        own = { ...own, ...cond.style };
        for (const k of cond.off) delete own[k];
        if (cond.hideValue) text = '';
      }
      let style = `left:${x}px;top:${y}px;width:${wpx}px;height:${hpx}px;` + styleCss(own, !!m, this.session.workbook.defaultFont) + this.borderStyle(row, col, m, own) + (cond ? lookCss(cond) : '');
      const attrs: Record<string, string> = { 'data-addr': toAddr(row, col) };
      if (lock) {
        cls += ' locked';
        style += `--peer:${lock.color};`;
        title = `${lock.name} さんが編集中`;
        attrs['data-locked-by'] = lock.name;
      }
      if (typed !== undefined) cls += ' typed';
      if (title) attrs.title = title;
      if (m) cls += ' merged';
      parts.push({ key: `c${row},${col}`, cls, style, attrs, text });
    };

    const seenMerge = new Set<Merge>();
    for (let r = r1; r <= r2; r++) {
      const gone = this.goneR(r);
      for (let c = c1; c <= c2; c++) {
        const m = this.mergeAt(r, c);
        if ((gone || this.goneC(c)) && !m) continue;
        if (m) {
          if (!seenMerge.has(m)) {
            seenMerge.add(m);
            cellHtml(m.r1, m.c1, m);
          }
          continue;
        }
        cellHtml(r, c);
      }
    }

    // 図形（Excel と同じく、セル・選択枠より上に浮かせる。見えている範囲に掛かるものだけ）
    const drawn: Shape[] = [...sh.shapes];
    // 描いている途中の新しい図形
    if (this.shapeDrag?.draft) drawn.push(this.shapeDrag.draft);
    for (const s of drawn) {
      // ドラッグで動かしている途中の図形は、マウスの位置で描く
      const d = this.shapeDrag?.id === s.id ? this.shapeDrag.rect : this.shapeRect(s);
      const { x, y, w: sw, h: shh } = d;
      if (x > left + w || y > top + h || x + sw < left - 200 || y + shh < top - 200) continue;
      const stroke = s.line ? `stroke="${s.line}" stroke-width="1"` : 'stroke="none"';
      const fill = s.fill ?? 'none';
      const svg = `<svg class="shape-svg" width="${sw}" height="${shh}"><path d="${shapePath(s.kind, sw, shh, s.adj)}" fill="${fill}" ${stroke}/></svg>`;
      const ta = s.align === 'ctr' ? 'center' : s.align === 'r' ? 'right' : 'left';
      const va = s.vAlign === 'ctr' ? 'center' : s.vAlign === 'b' ? 'flex-end' : 'flex-start';
      const text = `<div class="shape-text" style="text-align:${ta};justify-content:${va};color:${s.textColor ?? '#000000'};font-size:${ptToPx(s.textSize ?? 11)}px">${esc(s.text)}</div>`;
      const on = s.id === this.selShape;
      const handles = on
        ? '<div class="shape-frame"></div>' +
          ['0,0', '50,0', '100,0', '0,50', '100,50', '0,100', '50,100', '100,100']
            .map((xy) => xy.split(','))
            .map(([hx, hy]) => `<div class="shape-handle h${hx}-${hy}" data-hx="${hx}" data-hy="${hy}" style="left:${hx}%;top:${hy}%"></div>`)
            .join('')
        : '';
      parts.push({
        key: `s${s.id}`,
        cls: 'shape' + (on ? ' on' : '') + (this.shapeEdit?.id === s.id ? ' editing' : ''),
        style: `left:${HEAD_W + x}px;top:${HEAD_H + y}px;width:${sw}px;height:${shh}px`,
        attrs: { 'data-shape': s.id },
        html: svg + text + handles,
      });
    }

    // 他の人の選択枠と名前札
    for (const p of peers) {
      if (!p.sel || p.sel.sheet.toLowerCase() !== sh.name.toLowerCase()) continue;
      const m = this.mergeAt(p.sel.row, p.sel.col);
      const row = m?.r1 ?? p.sel.row;
      const col = m?.c1 ?? p.sel.col;
      const x = HEAD_W + this.colX[col - 1];
      const y = HEAD_H + this.yOf(row);
      const wpx = (m ? this.colX[m.c2] : this.colX[col]) - this.colX[col - 1];
      const hpx = this.yOf((m ? m.r2 : row) + 1) - this.yOf(row);
      parts.push({
        key: `p${p.id}`,
        cls: 'peer-sel',
        style: `left:${x}px;top:${y}px;width:${wpx}px;height:${hpx}px;--peer:${p.color}`,
        attrs: { 'data-peer': p.name },
        html: `<span class="peer-tag">${esc(p.name)}${p.editing ? ' ✎' : ''}</span>`,
      });
    }

    // 自分の選んでいる範囲（見えている部分だけ描く。枠線は範囲の本当の端にだけ付ける）
    if (this.isMulti()) {
      const rr1 = Math.max(g.r1, r1);
      const rr2 = Math.min(g.r2, r2);
      const cc1 = Math.max(g.c1, c1);
      const cc2 = Math.min(g.c2, c2);
      if (rr1 <= rr2 && cc1 <= cc2) {
        const b = (on: boolean) => (on ? '2px' : '0');
        parts.push({
          key: 'range',
          cls: 'my-range',
          style:
            `left:${HEAD_W + this.colX[cc1 - 1]}px;top:${HEAD_H + this.yOf(rr1)}px;` +
            `width:${this.colX[cc2] - this.colX[cc1 - 1]}px;height:${this.yOf(rr2 + 1) - this.yOf(rr1)}px;` +
            `border-width:${b(rr1 === g.r1)} ${b(cc2 === g.c2)} ${b(rr2 === g.r2)} ${b(cc1 === g.c1)}`,
        });
      }
    }

    // コピー・切り取りの元（点線の枠）
    const cf = this.clip?.from;
    if (cf && cf.sheet.toLowerCase() === sh.name.toLowerCase()) {
      const [a1, a2, b1, b2] = [Math.max(cf.r1, r1), Math.min(cf.r2, r2), Math.max(cf.c1, c1), Math.min(cf.c2, c2)];
      const b = (on: boolean) => (on ? '2px' : '0');
      if (a1 <= a2 && b1 <= b2)
        parts.push({
          key: 'clip',
          cls: 'clip-box' + (this.clip!.cut ? ' cut' : ''),
          style:
            `left:${HEAD_W + this.colX[b1 - 1]}px;top:${HEAD_H + this.yOf(a1)}px;` +
            `width:${this.colX[b2] - this.colX[b1 - 1]}px;height:${this.yOf(a2 + 1) - this.yOf(a1)}px;` +
            `border-width:${b(a1 === cf.r1)} ${b(b2 === cf.c2)} ${b(a2 === cf.r2)} ${b(b1 === cf.c1)}`,
        });
    }

    // ■をドラッグ中の埋める先
    if (this.fillPreview) {
      const f = this.fillPreview;
      parts.push({
        key: 'fillpv',
        cls: 'fill-preview',
        style:
          `left:${HEAD_W + this.colX[f.c1 - 1]}px;top:${HEAD_H + this.yOf(f.r1)}px;` +
          `width:${this.colX[f.c2] - this.colX[f.c1 - 1]}px;height:${this.yOf(f.r2 + 1) - this.yOf(f.r1)}px`,
      });
    }
    // 入力中の数式の参照を、色の枠で囲む（このシートを指すものだけ。見えている部分だけ描く）
    hl?.refs.forEach((rf, i) => {
      if (rf.sheet !== undefined && rf.sheet.toLowerCase() !== sh.name.toLowerCase()) return;
      let { r1: a1, c1: b1, r2: a2, c2: b2 } = rf;
      // 結合セルの左上だけを指していれば、結合の全体を囲む
      const m = a1 === a2 && b1 === b2 ? this.mergeAt(a1, b1) : undefined;
      if (m) [a1, b1, a2, b2] = [m.r1, m.c1, m.r2, m.c2];
      const rr1 = Math.max(a1, r1);
      const rr2 = Math.min(a2, r2);
      const cc1 = Math.max(b1, c1);
      const cc2 = Math.min(b2, c2);
      if (rr1 > rr2 || cc1 > cc2) return;
      const b = (on: boolean) => (on ? '2px' : '0');
      parts.push({
        key: `ref${i}`,
        cls: 'ref-box',
        style:
          `left:${HEAD_W + this.colX[cc1 - 1]}px;top:${HEAD_H + this.yOf(rr1)}px;` +
          `width:${this.colX[cc2] - this.colX[cc1 - 1]}px;height:${this.yOf(rr2 + 1) - this.yOf(rr1)}px;` +
          `border-width:${b(rr1 === a1)} ${b(cc2 === b2)} ${b(rr2 === a2)} ${b(cc1 === b1)};--ref:${REF_COLORS[hl.colors[i]]}`,
      });
    });
    // 範囲の右下の■（オートフィル）。見えているときだけ
    if (!this.edit && g.r2 < MAX_ROW && g.c2 < MAX_COL && g.r2 >= r1 - 1 && g.r2 <= r2 && g.c2 >= c1 && g.c2 <= c2) {
      parts.push({
        key: 'fill',
        cls: 'fill-handle',
        style: `left:${HEAD_W + this.colX[g.c2] - 4}px;top:${HEAD_H + this.yOf(g.r2 + 1) - 4}px`,
        attrs: { title: 'ドラッグで連続データを入力（ダブルクリックで、隣の列のデータがある所まで下へ）' },
      });
    }

    // 自分の選択枠
    {
      const m = this.mergeAt(this.sel.row, this.sel.col);
      const row = m?.r1 ?? this.sel.row;
      const col = m?.c1 ?? this.sel.col;
      const x = HEAD_W + this.colX[col - 1];
      const y = HEAD_H + this.yOf(row);
      const wpx = (m ? this.colX[m.c2] : this.colX[col]) - this.colX[col - 1];
      const hpx = this.yOf((m ? m.r2 : row) + 1) - this.yOf(row);
      parts.push({ key: 'me', cls: 'my-sel', style: `left:${x}px;top:${y}px;width:${wpx}px;height:${hpx}px` });
      // 入力規則のリストのセルなら、右に ▼ を出す（Excel と同じく、選んでいるセルだけ）
      if (!this.edit && !this.selShape && this.listRule()) {
        parts.push({
          key: 'dv',
          cls: 'dv-btn',
          style: `left:${x + wpx + 1}px;top:${y + Math.max(0, hpx - 17)}px`,
          attrs: { title: '一覧から選ぶ (Alt+↓)' },
          text: '▼',
        });
      }
      if (parts === main && this.edit && !this.input.hidden) this.placeInput(HEAD_W + this.layerX(x - HEAD_W), HEAD_H + this.layerY(y - HEAD_H), wpx, hpx);
    }

    // フィルターのボタン（見出しの行の右端）。絞り込んでいる列は印を変える
    if (flt && flt.header >= r1 && flt.header <= r2) {
      const y = HEAD_H + this.yOf(flt.header);
      const rh = this.yOf(flt.header + 1) - this.yOf(flt.header);
      for (let c = Math.max(c1, flt.c1); c <= Math.min(c2, flt.c2); c++) {
        if (this.goneC(c)) continue;
        const on = flt.conds.has(c);
        parts.push({
          key: `f${c}`,
          cls: 'flt-btn' + (on ? ' on' : ''),
          style: `left:${HEAD_W + this.colX[c] - 17}px;top:${y + Math.max(0, rh - 16) / 2}px`,
          attrs: { 'data-col': String(c), title: on ? `${colToName(c)} 列で絞り込んでいます` : `${colToName(c)} 列で絞り込む` },
          text: on ? '▼•' : '▼',
        });
      }
    }
    };
    draw(main, br1, br2, bc1, bc2, left, top, w, h);
    this.placeShapeText();
    const pane = (key: string, on: boolean, x: number, y: number, w: number, h: number, r1: number, r2: number, c1: number, c2: number, sx: number, sy: number) => {
      let p = this.panes.get(key);
      if (!on) {
        if (p) {
          p.el.remove();
          this.panes.delete(key);
        }
        return;
      }
      if (!p) {
        const el = document.createElement('div');
        const inner = document.createElement('div');
        inner.className = 'pane-in';
        el.append(inner);
        this.layer.append(el);
        p = { el, inner, nodes: new Map() };
        this.panes.set(key, p);
      }
      p.el.className = `pane pane-${key}`;
      p.el.style.cssText = `left:${left + HEAD_W + x}px;top:${top + HEAD_H + y}px;width:${w}px;height:${h}px`;
      p.inner.style.transform = `translate(${-(HEAD_W + sx)}px,${-(HEAD_H + sy)}px)`;
      const list: GridItem[] = [];
      draw(list, r1, r2, c1, c2, sx, sy, w, h);
      this.patch(list, p.nodes, p.inner);
    };
    const [vw, vh] = [Math.max(0, w - HEAD_W - fz.w), Math.max(0, h - HEAD_H - fz.h)];
    pane('l', fz.cols > 0, 0, fz.h, fz.w, vh, br1, br2, 1, fz.cols, 0, top + fz.h);
    pane('t', fz.rows > 0, fz.w, 0, vw, fz.h, 1, fz.rows, bc1, bc2, left + fz.w, 0);
    pane('c', fz.rows > 0 && fz.cols > 0, 0, 0, fz.w, fz.h, 1, fz.rows, 1, fz.cols, 0, 0);

    const parts = main;
    const { rows: hideR, cols: hideC } = this.view();
    const span = (n: number, a: number, b: number) => [...Array.from({ length: n }, (_, i) => i + 1), ...Array.from({ length: Math.max(0, b - Math.max(a, n + 1) + 1) }, (_, i) => Math.max(a, n + 1) + i)];
    // 見出し（スクロールに合わせて端に貼り付ける）。隠した行・列の隣には印を付ける
    for (const c of span(fz.cols, bc1, bc2)) {
      if (hideC.has(c)) continue;
      const x = HEAD_W + this.colX[c - 1] + (c <= fz.cols ? left : 0);
      const on = (c >= g.c1 && c <= g.c2 ? ' on' : '') + (c <= fz.cols ? ' fz' : '') + (hideC.has(c - 1) ? ' gap' : '');
      parts.push({ key: `h${c}`, cls: 'ch' + on, style: `left:${x}px;top:${top}px;width:${this.colX[c] - this.colX[c - 1]}px`, text: colToName(c) });
    }
    for (const r of span(fz.rows, br1, br2)) {
      if (flt?.hidden.has(r) || hideR.has(r)) continue;
      // 絞り込んでいる表の行の番号は色を変える（Excel と同じ）
      const fr = flt && flt.conds.size && r > flt.header && r <= flt.r2 ? ' flt' : '';
      const on = (r >= g.r1 && r <= g.r2 ? ' on' : '') + fr + (r <= fz.rows ? ' fz' : '') + (hideR.has(r - 1) ? ' gap' : '');
      parts.push({ key: `r${r}`, cls: 'rh' + on, style: `left:${left}px;top:${HEAD_H + this.yOf(r) + (r <= fz.rows ? top : 0)}px;height:${this.yOf(r + 1) - this.yOf(r)}px`, text: String(r) });
    }
    parts.push({ key: 'corner', cls: 'corner', style: `left:${left}px;top:${top}px` });
    this.patch(parts);
    this.paintHl();
    this.refreshSums();
  }

  /** 入力の文字が変わったとき。表の枠が変わるときだけ表を描き直し、それ以外は重ねた文字だけ直す */
  private onEditInput() {
    const hl = this.refsNow();
    const sig = hl ? hl.refs.map((r, i) => r.key + '#' + hl.colors[i]).join('|') : '';
    if (sig !== this.boxSig) this.render();
    else {
      if (this.edit && !this.input.hidden) this.placeInput();
      this.paintHl();
    }
    this.updateTip();
    // 打った後の、入力欄の横スクロールが済んでから合わせ直す
    requestAnimationFrame(() => this.paintHl());
  }

  /** 入力中の数式の参照と色（数式を入力していなければ null） */
  private refsNow() {
    if (!this.edit) return null;
    const text = (this.edit.via === 'bar' ? this.bar : this.input).value;
    if (!text.startsWith('=')) return null;
    if (this.hlCache?.text !== text) {
      const refs = findRefs(text);
      this.hlCache = { text, refs, colors: refColors(refs) };
    }
    return this.hlCache.refs.length ? this.hlCache : null;
  }

  /** 入力欄・数式バーの上に、参照の部分を色付きにした同じ文字を重ねる（入力欄の文字は透明にする） */
  private paintHl() {
    const hl = this.composing ? null : this.refsNow();
    for (const [inp, ov] of [
      [this.input, this.inputHl],
      [this.bar, this.barHl],
    ] as const) {
      const on = !!hl && !inp.hidden;
      inp.classList.toggle('hl', on);
      if (ov.hidden !== !on) ov.hidden = !on;
      if (!hl || !on) continue;
      const cs = getComputedStyle(inp);
      Object.assign(ov.style, {
        left: inp.offsetLeft + 'px',
        top: inp.offsetTop + 'px',
        width: inp.offsetWidth + 'px',
        height: inp.offsetHeight + 'px',
        padding: cs.padding,
        borderWidth: cs.borderWidth,
      });
      const span = ov.firstElementChild as HTMLElement;
      if (span.dataset.text !== hl.text) {
        let html = '';
        let at = 0;
        hl.refs.forEach((rf, i) => {
          html += esc(hl.text.slice(at, rf.start));
          html += `<span style="color:${REF_COLORS[hl.colors[i]]}">${esc(hl.text.slice(rf.start, rf.end))}</span>`;
          at = rf.end;
        });
        span.innerHTML = html + esc(hl.text.slice(at));
        span.dataset.text = hl.text;
      }
      span.style.transform = `translate(${-inp.scrollLeft}px,${-inp.scrollTop}px)`;
    }
  }

  /**
   * 要素を作り直さず、変わったところだけ書き換える。
   * innerHTML で毎回作り直すと、Windows の Chrome ではアクセシビリティ通知が要素の数だけ出て、
   * 矢印キー1回に数百ミリ秒かかる（Chrome のトレースで、ブラウザ側の NotifyWinEvent が大半だった）。
   */
  private patch(parts: GridItem[], nodes = this.nodes, layer = this.layer) {
    const keep = new Set<string>();
    for (const p of parts) {
      keep.add(p.key);
      let el = nodes.get(p.key);
      if (!el) {
        el = document.createElement('div');
        nodes.set(p.key, el);
        layer.appendChild(el);
      }
      if (el.className !== p.cls) el.className = p.cls;
      if (el.getAttribute('style') !== p.style) el.setAttribute('style', p.style);
      const attrs = p.attrs ?? {};
      for (const name of NODE_ATTRS) {
        const v = attrs[name];
        if (v === undefined) {
          if (el.hasAttribute(name)) el.removeAttribute(name);
        } else if (el.getAttribute(name) !== v) el.setAttribute(name, v);
      }
      if (p.html !== undefined) {
        if (this.nodeHtml.get(el) !== p.html) {
          el.innerHTML = p.html;
          this.nodeHtml.set(el, p.html);
        }
      } else if (el.textContent !== (p.text ?? '')) el.textContent = p.text ?? '';
    }
    for (const [key, el] of nodes) {
      if (keep.has(key)) continue;
      el.remove();
      nodes.delete(key);
    }
  }

  private renderTabs() {
    this.tabs.innerHTML = '';
    for (const sh of this.session.workbook.sheets) {
      if (sh.hidden) continue;
      const b = document.createElement('button');
      b.textContent = sh.name;
      b.className = sh === this.sheet ? 'tab on' : 'tab';
      b.addEventListener('click', () => {
        if (sh !== this.sheet) this.useSheet(sh);
      });
      this.tabs.append(b);
    }
  }

  private renderPeople() {
    // save 方式は他の人の位置を読まない
    if (this.session.mode === 'save') {
      this.people.hidden = true;
      return;
    }
    const me = `<span class="person me" style="--peer:${this.session.color}" title="自分">${esc(this.session.name)}（自分）</span>`;
    this.people.innerHTML =
      me +
      this.session
        .others()
        .map((p) => {
          const where = p.sel ? `${p.sel.sheet}!${toAddr(p.sel.row, p.sel.col)}` : '';
          return `<span class="person" style="--peer:${p.color}" title="${esc(where)}" data-test="peer">${esc(p.name)}</span>`;
        })
        .join('');
  }

  /** マクロ付きのファイルの知らせを閉じたか（開くたびに1回出す） */
  private macroNoteSeen = false;

  private refreshStatus() {
    const s = this.session;
    const msgs: string[] = [];
    if (s.readOnlyReasons.length) {
      const note = s.mode === 'save' ? '（編集はこの画面の中だけで、.xlsx には保存されません）' : '（編集は他の人の画面には届きますが、.xlsx には保存されません）';
      const issues = s.readOnlyIssues;
      let remove = '';
      if (canRemoveAll(issues) && this.openOther) {
        remove = this.removing
          ? `<br><button class="remove-parts" data-test="remove-parts" disabled>作っています…</button>`
          : `<br><button class="remove-parts" data-test="remove-parts">この部分を除いた別名のファイルを作って開く</button>`;
      } else {
        const ng = issues.find((i) => !i.removable);
        if (ng) remove = `<br>（${esc(ng.why ?? '')}、この部分を除いたファイルは作れません）`;
      }
      msgs.push(`<b>読み取り専用</b>：このファイルは書き戻せません。<br>${s.readOnlyReasons.map(esc).join('<br>')}<br>${note}${remove}`);
    }
    if (s instanceof MergeSession && s.blockedReason) {
      msgs.push(
        `<b>保存できません</b>：${esc(s.blockedReason).replace(/\n/g, '<br>')}<br>（変更はこの画面に残っています）`,
      );
    }
    if (s instanceof MergeSession && s.needsMerge) {
      msgs.push(`<b>自動保存を止めています</b>：他の人と同じセルを変えています。「保存」（Ctrl+S）を押して、残す値を選んでください。`);
    }
    if (s.externalChange) {
      msgs.push(
        `<b>注意</b>：${esc(this.fileName())} がこのツールの外（Excel など）で変更されています。そのまま保存すると、その変更は消えます。<button class="force" data-test="force-save">確かめたので上書きして保存</button>`,
      );
    }
    if (s.hasMacros && !s.readOnlyReasons.length && !this.macroNoteSeen) {
      msgs.push(
        `<b>マクロ付きのファイル</b>：このツールで保存しても、マクロとボタンは残ります。ただし、次に Excel で開いたときに<b>マクロが止められる</b>ことがあります（ブラウザが保存したファイルには「インターネットから来た」という印が付くため）。` +
          `<br>マクロを使う人がいるときは、このフォルダを Excel の「信頼できる場所」に入れてもらってから保存してください。ボタンはこの画面には表示されません。<button class="force" data-test="macro-note-ok">分かりました</button>`,
      );
    }
    this.banner.hidden = msgs.length === 0;
    this.banner.innerHTML = msgs.join('<hr>');
    this.banner.querySelector('.remove-parts')?.addEventListener('click', () => void this.removeParts());
    this.banner.querySelector('[data-test=macro-note-ok]')?.addEventListener('click', () => {
      this.macroNoteSeen = true;
      this.refreshStatus();
    });
    this.banner.querySelector('[data-test=force-save]')?.addEventListener('click', () => {
      if (confirm(`外で変更された内容を消して、${this.fileName()} を上書きします。よろしいですか？（上書き前の控えは残ります）`)) void this.save(true);
    });
    this.saveBtn.disabled = this.saving || s.readOnlyReasons.length > 0;
    const dirty = s instanceof MergeSession ? `未保存の変更 ${s.unsavedCount} 個` : '未保存の変更あり';
    this.status.textContent = s.structPending ? '行・列を挿入・削除しています…' : this.saving ? '保存中…' : this.unsaved ? dirty : '保存済み';
    this.status.className = 'status' + (this.unsaved ? ' dirty' : '');
  }

  /** 読み取り専用にした部品を除いた別名のファイルを作り、それを開く（元のファイルはそのまま） */
  /** 除いたファイルを作っている間（帯は5秒ごとに作り直すので、ボタンの状態はここで持つ） */
  private removing = false;

  private async removeParts() {
    if (this.removing) return;
    const issues = this.session.readOnlyIssues;
    const lines = issues.map((i) => `・${i.effect}\n　${i.where.join('、')}`).join('\n');
    const msg = `次の部分を除いた別名のファイルを同じフォルダに作って開きます。元の ${this.fileName()} は変わりません。\n\n${lines}\n\nこの画面で入力した内容は、新しいファイルには入りません。よろしいですか？`;
    if (!confirm(msg)) return;
    this.removing = true;
    this.refreshStatus();
    try {
      const name = await this.session.writeRemovedCopy();
      this.openOther?.(name);
    } catch (e) {
      this.removing = false;
      alert(`作れませんでした：${String((e as Error).message ?? e)}`);
      this.refreshStatus();
    }
  }

  private async checkUnsaved() {
    try {
      this.unsaved = await this.session.hasUnsaved();
    } catch {
      // 読めないときは前の表示のまま
    }
    this.refreshStatus();
  }

  toast(msg: string, ms = 3000) {
    this.toastEl.textContent = msg;
    this.toastEl.hidden = false;
    clearTimeout((this.toastEl as any)._t);
    (this.toastEl as any)._t = setTimeout(() => (this.toastEl.hidden = true), ms);
  }

  /* ---------- 選択 ---------- */

  private pos(row = this.sel.row, col = this.sel.col): CellPos {
    return { sheet: this.sheet.name, row, col };
  }

  /** 今のシートの見せ方。自分で変えていなければファイルの設定 */
  private view(sh = this.sheet): SheetView {
    const own = this.views.get(sh.name.toLowerCase());
    return own ?? { rows: sh.hiddenRows, cols: sh.hiddenCols, freeze: sh.freeze ?? { rows: 0, cols: 0 } };
  }

  /** 見せ方を自分の画面だけ変える */
  private setView(change: (v: SheetView) => void) {
    const v = this.view();
    const next = { rows: new Set(v.rows), cols: new Set(v.cols), freeze: { ...v.freeze } };
    change(next);
    this.views.set(this.sheet.name.toLowerCase(), next);
    this.layoutCols();
    this.layoutRows();
    this.refreshTools();
    this.render();
  }

  /** 固定している行・列の数と大きさ。画面に収まらないときは固定しない（残りが見られなくなるため） */
  private froz() {
    const { rows, cols } = this.view().freeze;
    const h = rows ? this.yOf(Math.min(rows, this.nRows) + 1) : 0;
    const w = cols ? this.colX[Math.min(cols, this.nCols)] : 0;
    const okR = rows > 0 && h < this.wrap.clientHeight - HEAD_H - 40;
    const okC = cols > 0 && w < this.wrap.clientWidth - HEAD_W - 60;
    return { rows: okR ? rows : 0, cols: okC ? cols : 0, h: okR ? h : 0, w: okC ? w : 0 };
  }
  /** 画面の位置（表の左上・見出しを除く）→ シートの中の位置。固定した所はスクロールしない */
  private toX(sx: number) {
    return sx < this.froz().w ? sx : sx + this.wrap.scrollLeft;
  }
  private toY(sy: number) {
    return sy < this.froz().h ? sy : sy + this.wrap.scrollTop;
  }
  /** シートの中の位置 → 層の中の位置 */
  private layerX(x: number) {
    return x < this.froz().w ? x + this.wrap.scrollLeft : x;
  }
  private layerY(y: number) {
    return y < this.froz().h ? y + this.wrap.scrollTop : y;
  }

  /** 画面に出していない行・列か（フィルターと非表示） */
  private goneR(r: number) {
    return this.hid(r) || this.view().rows.has(r);
  }
  private goneC(c: number) {
    return this.view().cols.has(c);
  }

  /** 枠の固定・解除（自分の画面だけ） */
  private toggleFreeze() {
    const f = this.view().freeze;
    if (f.rows || f.cols) return this.setView((v) => (v.freeze = { rows: 0, cols: 0 }));
    const m = this.mergeAt(this.sel.row, this.sel.col);
    const at = { rows: (m?.r1 ?? this.sel.row) - 1, cols: (m?.c1 ?? this.sel.col) - 1 };
    // A1 を選んでいれば、先頭の行を固定する
    if (!at.rows && !at.cols) at.rows = 1;
    this.setView((v) => (v.freeze = at));
    const z = this.froz();
    if (z.rows !== at.rows || z.cols !== at.cols) {
      this.setView((v) => (v.freeze = { rows: 0, cols: 0 }));
      this.toast('固定する範囲が画面より広いため、固定しませんでした（もっと上・左のセルを選んでください）', 5000);
    }
  }

  /** 条件付き書式の見え方 */
  private condLook(row: number, col: number): CondLook | undefined {
    const sh = this.sheet;
    if (!sh.condRules?.length) return undefined;
    if (this.cond?.sheet !== sh || this.cond.gen !== this.cellGen) {
      const engine = this.session.viewEngine;
      this.cond = { sheet: sh, gen: this.cellGen, view: new CondView(this.session.workbook, sh, (s, r, c) => engine.value(s, r, c).value, (s, r, c, f) => engine.evaluate(s, r, c, f).value) };
    }
    return this.cond.view.look(row, col);
  }

  private linkState?: { sheet: Sheet; gen: number; alive: Map<CellLink, boolean> };
  /** リンクがまだ付いているか（範囲のリンクは調べるセルが多いので、セルが変わるまで覚えておく） */
  private alive(sh: Sheet, link: CellLink): boolean {
    if (this.linkState?.sheet !== sh || this.linkState.gen !== this.cellGen) this.linkState = { sheet: sh, gen: this.cellGen, alive: new Map() };
    let ok = this.linkState.alive.get(link);
    if (ok === undefined) this.linkState.alive.set(link, (ok = linkAlive(link, sheetContent(sh))));
    return ok;
  }
  /** 中身のあるセルに付いたリンク */
  private linkAt(r: number, c: number): CellLink | undefined {
    const link = this.sheet.links.get(Sheet.key(r, c));
    return link && sheetContent(this.sheet)(r, c) && this.alive(this.sheet, link) ? link : undefined;
  }
  /** 範囲にリンクがあるか（リンクは動かせないので、中身を別のセルへ移す操作は断る） */
  private hasLink(sh: Sheet, g: Merge) {
    for (const [k, link] of sh.links) {
      const { row, col } = Sheet.at(k);
      if (row >= g.r1 && row <= g.r2 && col >= g.c1 && col <= g.c2 && this.alive(sh, link)) return true;
    }
    return false;
  }

  /** フィルターで隠している行か（この画面のフィルターと、Excel で絞り込んだまま保存されたもの） */
  private hid(r: number, sh = this.sheet) {
    return !!this.filters.get(sh.name.toLowerCase())?.hidden.has(r) || (sh.filteredRows.has(r) && this.view(sh).rows.has(r));
  }

  /** a..b 行に隠している行があるか */
  private anyHidden(a: number, b: number) {
    for (const h of [this.flt()?.hidden, this.sheet.filteredRows]) for (const r of h ?? []) if (r >= a && r <= b && this.hid(r)) return true;
    return false;
  }

  /** row が隠れていれば、from から動いた向きの先の見えている行（無ければ逆の向き） */
  private visibleRow(row: number, from: number) {
    if (!this.goneR(row)) return row;
    const d = row < from ? -1 : 1;
    for (const dir of [d, -d]) {
      for (let r = row + dir; r >= 1 && r <= MAX_ROW; r += dir) if (!this.goneR(r)) return r;
    }
    return row;
  }
  private visibleCol(col: number, from: number) {
    if (!this.goneC(col)) return col;
    const d = col < from ? -1 : 1;
    for (const dir of [d, -d]) {
      for (let c = col + dir; c >= 1 && c <= MAX_COL; c += dir) if (!this.goneC(c)) return c;
    }
    return col;
  }

  /** 1つのセルを選ぶ（範囲は解く） */
  select(row: number, col: number) {
    // Excel の上限（1048576 行・XFD 列）を超えない
    row = Math.min(MAX_ROW, Math.max(1, row));
    col = Math.min(MAX_COL, Math.max(1, col));
    row = this.visibleRow(row, this.sel.row);
    col = this.visibleCol(col, this.sel.col);
    const m = this.mergeAt(row, col);
    if (m) {
      row = m.r1;
      col = m.c1;
    }
    this.anchor = { row, col };
    this.ext = { row, col };
    this.setActive(row, col);
  }

  /** アクティブセルだけを動かす（範囲はそのまま） */
  private setActive(row: number, col: number, scroll = true) {
    this.sel = { row, col };
    this.session.setSelection(this.pos());
    if (scroll) {
      this.ensureSize(row, col);
      this.scrollIntoView(row, col);
    }
    this.refreshBar();
    this.render();
  }

  /** 範囲の動かす側の角を移す（Shift+矢印・Shift+クリック・ドラッグ） */
  private extendTo(row: number, col: number, scroll = true) {
    row = Math.min(MAX_ROW, Math.max(1, row));
    col = Math.min(MAX_COL, Math.max(1, col));
    // 列・行をまるごと選ぶときの端は動かさない
    if (row !== MAX_ROW) row = this.visibleRow(row, this.ext.row);
    if (col !== MAX_COL) col = this.visibleCol(col, this.ext.col);
    this.ext = { row, col };
    if (scroll) {
      this.ensureSize(row, col);
      this.scrollIntoView(row, col);
    }
    this.render();
  }

  /** 範囲をまとめて選ぶ（見出し・角のクリック）。列・行をまるごと選んだときのアクティブセルは、画面に見えている行・列にする */
  private selectBlock(anchor: { row: number; col: number }, ext: { row: number; col: number }) {
    this.anchor = anchor;
    this.ext = ext;
    const f = this.froz();
    const top = this.rowAt(this.wrap.scrollTop + f.h);
    const left = this.colAt(this.wrap.scrollLeft + f.w);
    const row = anchor.row === 1 && ext.row === MAX_ROW ? top : anchor.row;
    const col = anchor.col === 1 && ext.col === MAX_COL ? left : anchor.col;
    this.setActive(row, col, false);
  }

  /** 選んでいる範囲。端に結合セルがかかっていれば、その分だけ広げる */
  private range(): Merge {
    const g = {
      r1: Math.min(this.anchor.row, this.ext.row),
      r2: Math.max(this.anchor.row, this.ext.row),
      c1: Math.min(this.anchor.col, this.ext.col),
      c2: Math.max(this.anchor.col, this.ext.col),
    };
    for (let grown = true; grown; ) {
      grown = false;
      for (const m of this.merges) {
        if (m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2) continue;
        if (m.r1 < g.r1 || m.r2 > g.r2 || m.c1 < g.c1 || m.c2 > g.c2) {
          g.r1 = Math.min(g.r1, m.r1);
          g.r2 = Math.max(g.r2, m.r2);
          g.c1 = Math.min(g.c1, m.c1);
          g.c2 = Math.max(g.c2, m.c2);
          grown = true;
        }
      }
    }
    return g;
  }

  /** 2つ以上のセルを選んでいるか（結合セル1つだけなら1つとみなす） */
  private isMulti() {
    const g = this.range();
    const m = this.mergeAt(this.sel.row, this.sel.col) ?? { r1: this.sel.row, r2: this.sel.row, c1: this.sel.col, c2: this.sel.col };
    return g.r1 !== m.r1 || g.r2 !== m.r2 || g.c1 !== m.c1 || g.c2 !== m.c2;
  }

  /** Enter・Tab で、範囲の中だけを順に動く（端まで来たら次の列・行の頭へ） */
  private moveInRange(down: boolean, back: boolean) {
    const g = this.range();
    let { row, col } = this.sel;
    const d = back ? -1 : 1;
    // 結合セルの途中のセルは飛ばす
    for (let i = 0; i < 1e6; i++) {
      if (down) {
        row += d;
        if (row > g.r2) [row, col] = [g.r1, col + 1 > g.c2 ? g.c1 : col + 1];
        else if (row < g.r1) [row, col] = [g.r2, col - 1 < g.c1 ? g.c2 : col - 1];
      } else {
        col += d;
        if (col > g.c2) [row, col] = [row + 1 > g.r2 ? g.r1 : row + 1, g.c1];
        else if (col < g.c1) [row, col] = [row - 1 < g.r1 ? g.r2 : row - 1, g.c2];
      }
      if (this.goneR(row) || this.goneC(col)) continue;
      const m = this.mergeAt(row, col);
      if (!m || (m.r1 === row && m.c1 === col)) break;
    }
    this.setActive(row, col);
  }

  private refreshBar() {
    this.addrBox.textContent = toAddr(this.sel.row, this.sel.col);
    this.refreshTools();
    if (this.edit) return;
    const cell = this.sheet.get(this.sel.row, this.sel.col);
    this.bar.value = cellToInput(cell, (v, f) => formatNumber(v, f));
    const f = cell?.f ? unsupportedIn(cell.f) : [];
    this.bar.title = f.length ? `未対応の関数：${f.join('、')}` : '';
  }

  private scrollIntoView(row: number, col: number) {
    const y = this.yOf(row);
    const y2 = this.yOf(row + 1);
    const x = this.colX[col - 1];
    const w = this.wrap;
    const vh = w.clientHeight - HEAD_H;
    const vw = w.clientWidth - HEAD_W;
    // 固定した所はいつも見えている。ほかは、固定した所の下・右に隠れないようにする
    const f = this.froz();
    if (row > f.rows) {
      if (y < w.scrollTop + f.h) w.scrollTop = y - f.h;
      else if (y2 > w.scrollTop + vh) w.scrollTop = Math.min(y - f.h, y2 - vh);
    }
    if (col <= f.cols) return;
    if (x < w.scrollLeft + f.w) w.scrollLeft = x - f.w;
    else if (this.colX[col] > w.scrollLeft + vw) w.scrollLeft = this.colX[col] - vw;
  }

  private hit(e: MouseEvent): { row: number; col: number } | null {
    const rect = this.wrap.getBoundingClientRect();
    const x = this.toX(e.clientX - rect.left - HEAD_W);
    const y = this.toY(e.clientY - rect.top - HEAD_H);
    if (x < 0 || y < 0) return null;
    // 見出しの上（貼り付いているので画面上の位置で判定）
    if (e.clientX - rect.left < HEAD_W || e.clientY - rect.top < HEAD_H) return null;
    return { row: this.rowAt(y), col: this.colAt(x) };
  }

  /** 表の外に出ても、いちばん近いセルを返す（ドラッグで範囲を広げるとき） */
  private hitNear(e: MouseEvent): { row: number; col: number } {
    const rect = this.wrap.getBoundingClientRect();
    const x = Math.max(0, this.toX(e.clientX - rect.left - HEAD_W));
    const y = Math.max(0, this.toY(e.clientY - rect.top - HEAD_H));
    return { row: this.rowAt(y), col: this.colAt(x) };
  }

  /** 見出し・角のクリック。行・列をまるごと選ぶ */
  private onHeadDown(e: MouseEvent): boolean {
    const rect = this.wrap.getBoundingClientRect();
    const onRow = e.clientX - rect.left < HEAD_W;
    const onCol = e.clientY - rect.top < HEAD_H;
    if (!onRow && !onCol) return false;
    e.preventDefault();
    this.wrap.focus();
    if (this.edit) void this.finishEdit(true);
    // 列見出しの境目：ドラッグで幅を変え、ダブルクリックで中身に合わせる（選択は変えない）
    const border = this.colBorderAt(e);
    if (border) {
      if (e.detail === 2) void this.autoFitCols(border);
      else this.startResize(border, e);
      return true;
    }
    // 行見出しの境目：ドラッグで高さを変え、ダブルクリックで中身に合わせる
    const rowBorder = this.rowBorderAt(e);
    if (rowBorder) {
      if (e.detail === 2) void this.autoFitRows(rowBorder);
      else this.startResizeRow(rowBorder, e);
      return true;
    }
    if (onRow && onCol) {
      this.selectBlock({ row: 1, col: 1 }, { row: MAX_ROW, col: MAX_COL });
      return true;
    }
    const p = this.hitNear(e);
    const mode = onCol ? 'col' : 'row';
    const ext = mode === 'col' ? { row: MAX_ROW, col: p.col } : { row: p.row, col: MAX_COL };
    if (e.shiftKey) {
      // 今の起点の列（行）から、クリックした列（行）まで
      this.anchor = mode === 'col' ? { row: 1, col: this.anchor.col } : { row: this.anchor.row, col: 1 };
      this.extendTo(ext.row, ext.col, false);
    } else this.selectBlock(mode === 'col' ? { row: 1, col: p.col } : { row: p.row, col: 1 }, ext);
    this.startDrag(mode);
    return true;
  }

  /** ボタンを押したまま動かすと範囲を広げる */
  private startDrag(mode: 'cell' | 'row' | 'col') {
    const move = (ev: MouseEvent) => {
      if (!(ev.buttons & 1)) return up();
      const p = this.hitNear(ev);
      if (mode === 'col') {
        if (p.col !== this.ext.col) this.extendTo(MAX_ROW, p.col, false);
      } else if (mode === 'row') {
        if (p.row !== this.ext.row) this.extendTo(p.row, MAX_COL, false);
      } else if (p.row !== this.ext.row || p.col !== this.ext.col) this.extendTo(p.row, p.col);
    };
    const up = () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      // 書式のコピー中なら、選び終えた範囲に書式を貼る
      if (this.painter) void this.paint();
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  /* ---------- 行・列の挿入・削除 ---------- */

  /** 行・列見出しの右クリック：挿入・削除のメニューを出す（Excel と同じく、選んでいる行・列の数だけ） */
  private onHeadMenu(e: MouseEvent) {
    const rect = this.wrap.getBoundingClientRect();
    const onRow = e.clientX - rect.left < HEAD_W;
    const onCol = e.clientY - rect.top < HEAD_H;
    if (!onRow && !onCol) return this.onCellMenu(e);
    // 左上の角は、ブラウザのメニューのまま
    if (onRow === onCol) return;
    e.preventDefault();
    if (this.inserting) return;
    if (this.edit) void this.finishEdit(true);
    if (this.shapeEdit) this.closeShapeText(true);
    if (this.selShape) this.selectShape(null);
    this.wrap.focus();
    const axis: 'row' | 'col' = onRow ? 'row' : 'col';
    const p = this.hitNear(e);
    const i = axis === 'row' ? p.row : p.col;
    const g = this.range();
    const allCols = g.c1 === 1 && g.c2 === MAX_COL;
    const allRows = g.r1 === 1 && g.r2 === MAX_ROW;
    // 行（列）をまるごと選んでいて、押した行（列）がその中なら、選んでいる分。そうでなければ押した1本を選び直す
    const whole = axis === 'row' ? allCols && !allRows : allRows && !allCols;
    let a = axis === 'row' ? g.r1 : g.c1;
    let b = axis === 'row' ? g.r2 : g.c2;
    if (!whole || i < a || i > b) {
      if (axis === 'row') this.selectBlock({ row: i, col: 1 }, { row: i, col: MAX_COL });
      else this.selectBlock({ row: 1, col: i }, { row: MAX_ROW, col: i });
      a = b = i;
    }
    const n = b - a + 1;
    const name = (k: number) => (axis === 'row' ? String(k) : colToName(k));
    const span = n === 1 ? name(a) : `${name(a)}〜${name(b)}`;
    const unit = axis === 'row' ? '行' : '列';
    const items: { label: string; op?: StructOp; ask?: string; run?: () => void }[] = [
      { label: `${axis === 'row' ? '上' : '左'}に ${n} ${unit}挿入`, op: { sheet: this.sheet.name, axis, at: a, n } },
      {
        label: `${unit} ${span} を削除`,
        op: { sheet: this.sheet.name, axis, at: a, n: -n },
        ask: `${unit} ${span} を削除します。よろしいですか？\n（他の人の画面にも反映されます）`,
      },
    ];
    const hide = (v: SheetView) => (axis === 'row' ? v.rows : v.cols);
    items.push({ label: `${unit} ${span} を隠す（自分の画面だけ）`, run: () => this.setView((v) => void Array.from({ length: Math.min(n, 100000) }, (_, k) => hide(v).add(a + k))) });
    // 選んだ所と、その両隣に続く隠れた行・列
    const gone = [...hide(this.view())].filter((k) => k >= a && k <= b);
    for (let k = a - 1; hide(this.view()).has(k); k--) gone.push(k);
    for (let k = b + 1; hide(this.view()).has(k); k++) gone.push(k);
    if (gone.length) items.push({ label: `隠れた${unit}を表示（自分の画面だけ）`, run: () => this.setView((v) => gone.forEach((k) => hide(v).delete(k))) });
    const locked = this.session.readOnlyReasons.length > 0;
    const m = this.headMenu;
    m.innerHTML = items
      .map((it, k) => ({ ...it, k, ro: locked && !!it.op }))
      .map(({ label, k, ro }) => `<div class="dv-item${ro ? ' off' : ''}" data-k="${k}" data-test="head-item"${ro ? ' title="読み取り専用のため変更できません"' : ''}>${esc(label)}</div>`)
      .join('');
    const close = () => {
      m.hidden = true;
      this.wrap.focus();
    };
    m.onmousedown = (ev) => ev.preventDefault();
    m.onclick = (ev) => {
      const d = (ev.target as HTMLElement).closest<HTMLElement>('.dv-item');
      if (!d) return;
      close();
      const it = items[Number(d.dataset.k)];
      if (!it) return;
      if (it.run) return it.run();
      if (locked || (it.ask && !confirm(it.ask))) return;
      void this.runStruct(it.op!);
    };
    m.onkeydown = (ev) => {
      ev.stopPropagation();
      if (ev.key === 'Escape' || ev.key === 'Tab') {
        ev.preventDefault();
        close();
      }
    };
    const host = (m.parentElement ?? this.el).getBoundingClientRect();
    m.style.minWidth = '160px';
    m.hidden = false;
    m.style.left = `${Math.max(4, Math.min(e.clientX - host.left, host.width - m.offsetWidth - 4))}px`;
    m.style.top = `${e.clientY - host.top + 2}px`;
    m.focus();
  }

  /** 行（列）をまるごと選んでいれば、その分を挿入・削除する（Ctrl + ＋ / −）。選んでいなければ false */
  private structByKey(insert: boolean): boolean {
    const g = this.range();
    const allCols = g.c1 === 1 && g.c2 === MAX_COL;
    const allRows = g.r1 === 1 && g.r2 === MAX_ROW;
    if (allCols === allRows) return false;
    if (this.inserting) return true;
    const axis: 'row' | 'col' = allCols ? 'row' : 'col';
    const a = axis === 'row' ? g.r1 : g.c1;
    const n = (axis === 'row' ? g.r2 : g.c2) - a + 1;
    const unit = axis === 'row' ? '行' : '列';
    if (this.session.readOnlyReasons.length) {
      this.toast('読み取り専用のため変更できません', 3000);
      return true;
    }
    // 保存中は runStruct が何もせず戻るので、削除を確かめる前に知らせる
    if (this.saving) {
      this.toast('保存中です。終わってから、もう一度押してください', 3000);
      return true;
    }
    // 右クリックのメニューと同じく、図形の選択は外す
    if (this.selShape) this.selectShape(null);
    if (!insert) {
      const name = (k: number) => (axis === 'row' ? String(k) : colToName(k));
      const span = n === 1 ? name(a) : `${name(a)}〜${name(a + n - 1)}`;
      if (!confirm(`${unit} ${span} を削除します。よろしいですか？\n（他の人の画面にも反映されます）`)) return true;
    }
    void this.runStruct({ sheet: this.sheet.name, axis, at: a, n: insert ? n : -n });
    return true;
  }

  /**
   * 行・列を挿入・削除する。結果はすぐ画面に出し、書き終わるのを待たずに次の操作ができる。
   * 削除は先に中身を控え、元に戻す（Ctrl+Z）で書き戻せるようにする。できなかったときは画面が元に戻る（onStruct）
   */
  private async runStruct(op: StructOp) {
    if (this.saving) {
      this.toast('保存中です。保存が終わってからもう一度行ってください', 4000);
      return;
    }
    if (this.edit) await this.finishEdit(true);
    if (this.shapeEdit) {
      this.closeShapeText(true);
      await this.settled();
    }
    // 元に戻すを待っている操作があれば、それを先に済ませる（履歴の順を崩さない）
    await this.undoChain;
    const step: StructStep = { struct: op, ...(op.n < 0 ? { saved: this.saveLines(op), hid: this.hidIn(op) } : {}) };
    const before = { sheet: this.sheet.name, sel: { ...this.sel }, anchor: { ...this.anchor }, ext: { ...this.ext } };
    const seq = ++this.structSeq;
    const count = this.session.structCount;
    const p = this.session.structure(op);
    if (this.session.structCount === count) {
      // 断られた（読み取り専用など）：画面も履歴もそのまま
      await this.structSettle(op, p);
      return;
    }
    this.recordStep(step);
    this.dropCut();
    this.shiftViews([op]);
    if (op.n < 0) this.moveSel([op]);
    const others = this.structOthers;
    const moved = { sel: { ...this.sel }, anchor: { ...this.anchor }, ext: { ...this.ext } };
    this.refreshBar();
    this.render();
    const r = await this.structSettle(op, p);
    // 自分の削除ができず、その後に挿入・削除・選択の移動・他の人の挿入・削除が無ければ、削除の前の選択に戻す
    const same = (a: { row: number; col: number }, b: { row: number; col: number }) => a.row === b.row && a.col === b.col;
    if (
      r && !r.ok && op.n < 0 && seq === this.structSeq && others === this.structOthers && this.sheet.name === before.sheet &&
      same(this.sel, moved.sel) && same(this.anchor, moved.anchor) && same(this.ext, moved.ext)
    ) {
      this.sel = before.sel;
      this.anchor = before.anchor;
      this.ext = before.ext;
      this.refreshBar();
      this.render();
    }
  }

  /** 消す行・列のうち、自分の画面だけの見せ方で隠しているもの */
  private hidIn(op: StructOp): number[] {
    const v = op.n < 0 ? this.views.get(op.sheet.toLowerCase()) : undefined;
    return [...((op.axis === 'row' ? v?.rows : v?.cols) ?? [])].filter((i) => i >= op.at && i < op.at - op.n);
  }

  /** 自分の画面だけで隠した行・列を、行・列の挿入・削除に合わせてずらす */
  private shiftViews(ops: StructOp[]) {
    for (const op of ops) {
      const v = this.views.get(op.sheet.toLowerCase());
      if (!v) continue;
      const move = (set: Set<number>, axis: 'row' | 'col') => new Set([...set].flatMap((i) => shiftLine(op, op.sheet, axis, i) ?? []));
      v.rows = move(v.rows, 'row');
      v.cols = move(v.cols, 'col');
      const key = op.axis === 'row' ? 'rows' : 'cols';
      v.freeze = { ...v.freeze, [key]: shiftFrozen(v.freeze[key], op) };
    }
    this.layoutCols();
    this.layoutRows();
  }

  /** 位置が動いたので、切り取りの元と点線の枠を捨てる（コピーした中身は残す） */
  private dropCut() {
    if (this.clip) this.clip = { ...this.clip, from: undefined, cut: false };
  }

  /** 挿入・削除の書き込みを待って結果を知らせる（例外も知らせる） */
  private async structSettle(op: StructOp, p: Promise<SaveResult>): Promise<SaveResult | null> {
    try {
      const r = await p;
      this.structResult(op, r);
      return r;
    } catch (e) {
      this.toast(`できませんでした：${String((e as Error)?.message ?? e)}`, 6000);
      this.refreshStatus();
      return null;
    }
  }

  /** 挿入・削除の結果を知らせる */
  private structResult(op: StructOp, r: SaveResult) {
    const what = `${op.axis === 'row' ? '行' : '列'}を${op.n > 0 ? '挿入' : '削除'}`;
    if (r.ok) this.toast(r.backup ? `${what}しました（控え：${r.backup}）` : `${what}しました`, 3000);
    else if (r.reason === 'busy')
      this.toast(r.detail ? `${r.detail}。少し待ってからもう一度行ってください` : '他の人が保存中です。少し待ってからもう一度行ってください', 5000);
    else if (r === STRUCT_CHAINED) this.toast(`前の挿入・削除ができなかったため、続けて行った${what}もやめました`, 6000);
    else if (r.reason !== 'nothing') this.toast(r.detail ?? `${what}できませんでした`, 6000);
    if (this.session instanceof MergeSession) this.unsaved = this.session.unsavedCount > 0;
    else if (r.ok) {
      // realtime：書けたかどうかはファイルを見て決める（読めなければ前の表示のまま）
      void this.session
        .hasUnsaved()
        .catch(() => this.unsaved)
        .then((u) => {
          this.unsaved = u;
          this.refreshStatus();
        });
    }
    this.refreshStatus();
  }

  /** 削除する行・列の中身（値・数式・書式・高さ／幅・結合・入力規則）を控える */
  private saveLines(op: StructOp): StructSaved {
    const sh = this.session.workbook.sheet(op.sheet);
    const lo = op.at;
    const hi = op.at - op.n - 1;
    const refs = this.countRefs();
    const row = op.axis === 'row';
    const inSpan = (r: number, c: number) => {
      const i = row ? r : c;
      return i >= lo && i <= hi;
    };
    const span: Rect = row ? { r1: lo, r2: hi, c1: 1, c2: MAX_COL } : { r1: 1, r2: MAX_ROW, c1: lo, c2: hi };
    const hits = (sqref: string) => sqref.split(/\s+/).some((t) => {
      const m = parseRange(t);
      return !!m && overlaps(m, span);
    });
    const out: StructSaved = { cells: [], sizes: [], merges: [], rules: [], refs };
    if (!sh) return out;
    const cells = new Map<number, CellInput>();
    const at = (r: number, c: number) => {
      const k = r * (MAX_COL + 1) + c;
      let x = cells.get(k);
      if (!x) cells.set(k, (x = { pos: { sheet: sh.name, row: r, col: c } }));
      return x;
    };
    for (const [r, c, cell] of sh.entries()) {
      if (!inSpan(r, c)) continue;
      const x = at(r, c);
      x.input = cellToInput(cell);
      x.fmt = cell.fmt ?? 'General';
    }
    for (const [r, c, st] of sh.styledCells()) {
      if (!inSpan(r, c)) continue;
      const style: StylePatch = {};
      for (const k of STYLE_KEYS) (style as Record<string, unknown>)[k] = st[k] ?? null;
      at(r, c).style = style;
    }
    out.cells = [...cells.values()];
    for (const [i, size] of row ? sh.rowHeights : sh.colWidths) if (i >= lo && i <= hi) out.sizes.push({ line: i, size });
    out.merges = sh.merges.filter((m) => hits(m));
    out.rules = sh.validations.filter((v) => hits(v.sqref)).map((v) => cloneRule(v)!);
    return out;
  }

  /** #REF! を含む数式の数（削除を戻したときに、戻らなかった参照があるかを見分ける） */
  private countRefs(): number {
    let n = 0;
    for (const sh of this.session.workbook.sheets) for (const [, , c] of sh.entries()) if (c.f?.includes('#REF!')) n++;
    return n;
  }

  /** 控えた中身を、挿入し直した行・列へ書き戻す */
  private async restoreLines(op: StructOp, saved: StructSaved) {
    const sh = this.session.workbook.sheet(op.sheet);
    if (!sh) return;
    const sheet = sh.name;
    if (op.axis === 'row') {
      if (saved.sizes.length) await this.session.setRowHeights(saved.sizes.map((x) => ({ sheet, row: x.line, height: x.size })));
    } else if (saved.sizes.length) await this.session.setColWidths(saved.sizes.map((x) => ({ sheet, col: x.line, width: x.size })));
    if (saved.merges.length) {
      // 削除で縮んだ結合を外してから、元の結合を付け直す
      const want = saved.merges.map(parseRange).filter((m): m is Merge => !!m);
      const off = sh.merges.filter((m) => {
        const r = parseRange(m);
        return !!r && want.some((w) => overlaps(r, w));
      });
      await this.session.setMerges([...off.map((range) => ({ sheet, range, on: false })), ...saved.merges.map((range) => ({ sheet, range, on: true }))]);
    }
    if (saved.cells.length) await this.session.commitMany(saved.cells);
    const rules = saved.rules.filter((v) => ruleFullSig(sh.validations.find((x) => x.id === v.id) ?? null) !== ruleFullSig(v));
    if (rules.length) await this.session.setValidations(rules.map((v) => ({ sheet, vid: v.id, rule: cloneRule(v) })));
  }

  /** 行・列の挿入・削除に合わせて選択を移す（消えた所にあった選択は、消した所の始まりへ寄せる） */
  private moveSel(ops: StructOp[]) {
    const sheet = this.sheet.name;
    for (const op of ops) {
      const key = op.axis;
      const max = key === 'row' ? MAX_ROW : MAX_COL;
      const move = (q: { row: number; col: number }) => shiftCell(op, sheet, q.row, q.col) ?? { ...q, [key]: Math.min(op.at, max) };
      this.sel = move(this.sel);
      // 行（列）をまるごと選んでいるときの端（1・最大）は動かさない
      const lo = Math.min(this.anchor[key], this.ext[key]);
      const hi = Math.max(this.anchor[key], this.ext[key]);
      if (!(lo === 1 && hi === max)) {
        this.anchor = move(this.anchor);
        this.ext = move(this.ext);
      }
    }
  }

  /**
   * 行・列の挿入・削除が書き終わった、または他の人の挿入・削除を読み込んだ。
   * ops は今の画面の位置を新しいブックの位置へ移す操作。自分の操作だけが書けたときは空（画面は先に見せた位置のまま）。
   * 位置が動いたときは、入力中の内容と元に戻す履歴を捨て、選択を移す（null なら位置は分からないのでそのまま）
   */
  private afterStruct(ops: StructOp[] | null, others: boolean) {
    if (ops && !ops.length) {
      this.reloadBook();
      this.refreshTools();
      return;
    }
    const hadEdit = !!this.edit || !!this.shapeEdit;
    this.cancelEdit();
    if (this.shapeEdit) this.closeShapeText(false);
    this.undoStack = [];
    this.redoStack = [];
    this.dropCut();
    if (ops) this.shiftViews(ops);
    else this.views.clear();
    this.dvMenu.hidden = true;
    this.headMenu.hidden = true;
    if (this.fltMenu) this.fltMenu.hidden = true;
    if (others) {
      this.structOthers++;
      this.structKeep = [];
    } else this.keepStruct();
    if (ops) this.moveSel(ops);
    this.reloadBook();
    this.refreshTools();
    if (others) this.toast(hadEdit ? '他の人が行・列を挿入・削除したため、入力中の内容を取り消しました' : '他の人が行・列を挿入・削除しました', hadEdit ? 6000 : 4000);
    else if (hadEdit) this.toast('行・列の挿入・削除ができなかったため、入力中の内容を取り消しました', 6000);
  }

  /** できなかった元に戻す・やり直すの挿入・削除を、履歴へ戻し入れる（もう一度押せば戻せるように） */
  private keepStruct() {
    for (const k of this.structKeep.splice(0)) (k.redo ? this.redoStack : this.undoStack).push(k.step);
  }

  /* ---------- 列の幅 ---------- */

  /** 列見出しの境目の上なら、その境目の左の列の番号（境目でなければ 0） */
  private colBorderAt(e: MouseEvent): number {
    const rect = this.wrap.getBoundingClientRect();
    const sx = e.clientX - rect.left;
    const sy = e.clientY - rect.top;
    if (sy < 0 || sy >= HEAD_H || sx < HEAD_W) return 0;
    const x = this.toX(sx - HEAD_W);
    const k = this.colAt(x);
    let prev = k - 1;
    while (prev >= 1 && this.goneC(prev)) prev--;
    if (prev >= 1 && x - this.colX[k - 1] <= GRIP) return prev;
    if (Math.abs(this.colX[k] - x) <= GRIP) return k;
    return 0;
  }

  /** 幅を変える列：列をまるごと選んでいて、その中の境目なら選んだ列すべて。それ以外はその列だけ */
  private colTargets(col: number): number[] {
    const g = this.range();
    if (g.r1 !== 1 || g.r2 !== MAX_ROW || col < g.c1 || col > g.c2) return [col];
    // シート全体を選んだときは、表に出している列まで（16384 列すべてには書かない）
    const c2 = Math.min(g.c2, Math.max(this.nCols, this.sheet.maxCol));
    const out: number[] = [];
    for (let c = g.c1; c <= c2; c++) out.push(c);
    return out;
  }

  /** 境目のドラッグ。動かしている間は線を出し、離したら幅を決める */
  private startResize(col: number, e: MouseEvent) {
    const x0 = e.clientX;
    const w0 = this.colX[col] - this.colX[col - 1];
    let px = w0;
    const guide = document.createElement('div');
    guide.className = 'col-guide';
    const tip = document.createElement('div');
    tip.className = 'col-tip';
    this.wrap.append(guide, tip);
    document.body.classList.add('col-resizing');
    const place = () => {
      const left = HEAD_W + this.layerX(this.colX[col - 1]) + px;
      guide.style.cssText = `left:${left}px;top:${this.wrap.scrollTop}px;height:${this.wrap.clientHeight}px`;
      tip.style.cssText = `left:${left + 6}px;top:${this.wrap.scrollTop + HEAD_H + 4}px`;
      tip.textContent = `幅: ${Math.round(pxToWidth(px) * 100) / 100}（${px} ピクセル）`;
    };
    place();
    let ended = false;
    const move = (ev: MouseEvent) => {
      if (!(ev.buttons & 1)) return up();
      px = Math.max(MIN_COL_PX, Math.min(MAX_COL_PX, Math.round(w0 + ev.clientX - x0)));
      place();
    };
    const up = () => {
      if (ended) return;
      ended = true;
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      guide.remove();
      tip.remove();
      document.body.classList.remove('col-resizing');
      if (px === w0) return;
      const width = pxToWidth(px);
      void this.setCols(this.colTargets(col).map((c) => ({ col: c, width })));
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  /** 境目のダブルクリック。列の中身がちょうど入る幅にする（中身が無い列は標準の幅に戻す） */
  private async autoFitCols(col: number) {
    const cols = this.colTargets(col);
    const sh = this.sheet;
    const engine = this.session.viewEngine;
    const def = this.session.workbook.defaultFont;
    // 測る文字を列ごとに集める（2列以上にまたがる結合セルは測らない。Excel と同じ）
    const box = document.createElement('div');
    box.style.cssText = 'left:0;top:0;visibility:hidden;pointer-events:none';
    const items: { col: number; el: HTMLElement }[] = [];
    for (let r = 1; r <= sh.maxRow; r++) {
      for (const c of cols) {
        const cell = sh.get(r, c);
        if (!cell) continue;
        const m = this.mergeAt(r, c);
        if (m && m.c1 !== m.c2) continue;
        const text = displayText(engine.value(sh, r, c).value, cell.fmt);
        if (!text) continue;
        const el = document.createElement('div');
        el.className = 'c';
        el.style.cssText = 'display:block;width:max-content;white-space:nowrap;' + styleCss(sh.style(r, c), false, def);
        el.textContent = text;
        box.appendChild(el);
        items.push({ col: c, el });
      }
    }
    const widest = new Map<number, number>();
    if (items.length) {
      this.layer.appendChild(box);
      // まとめて置いてから測る（1つずつ測ると、そのたびに配置を計算し直して遅い）
      for (const it of items) widest.set(it.col, Math.max(widest.get(it.col) ?? 0, Math.ceil(it.el.getBoundingClientRect().width)));
      box.remove();
    }
    await this.setCols(
      cols.map((c) => {
        const w = widest.get(c);
        return { col: c, width: w ? pxToWidth(Math.max(MIN_COL_PX, Math.min(MAX_COL_PX, w + 1))) : undefined };
      }),
    );
  }

  /** 今のシートの列の幅を変えて、元に戻せるよう記録する */
  private async setCols(items: { col: number; width: number | undefined }[]) {
    const sh = this.sheet;
    const cols = items.map((it) => ({ sheet: sh.name, col: it.col, before: sh.colWidths.get(it.col), after: it.width })).filter((x) => x.before !== x.after);
    if (!cols.length) return;
    try {
      await this.track(async () => {
        await this.session.setColWidths(cols.map((x) => ({ sheet: x.sheet, col: x.col, width: x.after })));
        this.recordStep({ cols });
      });
    } catch (e) {
      this.toast(`列の幅を変えられませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
    }
  }

  /* ---------- 行の高さ ---------- */

  /** 行見出しの境目の上なら、その境目の上の行の番号（境目でなければ 0） */
  private rowBorderAt(e: MouseEvent): number {
    const rect = this.wrap.getBoundingClientRect();
    const sx = e.clientX - rect.left;
    const sy = e.clientY - rect.top;
    if (sx < 0 || sx >= HEAD_W || sy < HEAD_H) return 0;
    const y = this.toY(sy - HEAD_H);
    const k = this.rowAt(y);
    // 低い行でもつかめるよう、つかめる幅は行の高さの3分の1まで
    const grip = (r: number) => Math.min(GRIP, Math.max(1, (this.yOf(r + 1) - this.yOf(r)) / 3));
    let up = k - 1;
    while (up >= 1 && this.goneR(up)) up--;
    if (up >= 1 && y - this.yOf(k) <= grip(up)) return up;
    if (Math.abs(this.yOf(k + 1) - y) <= grip(k)) return k;
    return 0;
  }

  /** 高さを変える行：行をまるごと選んでいて、その中の境目なら選んだ行すべて。それ以外はその行だけ */
  private rowTargets(row: number): number[] {
    const g = this.range();
    if (g.c1 !== 1 || g.c2 !== MAX_COL || row < g.r1 || row > g.r2) return [row];
    // シート全体を選んだときは、表に出している行まで
    const r2 = Math.min(g.r2, Math.max(this.nRows, this.sheet.maxRow));
    const out: number[] = [];
    for (let r = g.r1; r <= r2; r++) if (!this.goneR(r)) out.push(r);
    return out;
  }

  /** 境目のドラッグ。動かしている間は線を出し、離したら高さを決める */
  private startResizeRow(row: number, e: MouseEvent) {
    const y0 = e.clientY;
    const h0 = this.yOf(row + 1) - this.yOf(row);
    let px = h0;
    const guide = document.createElement('div');
    guide.className = 'row-guide';
    const tip = document.createElement('div');
    tip.className = 'col-tip';
    this.wrap.append(guide, tip);
    document.body.classList.add('row-resizing');
    const place = () => {
      const top = HEAD_H + this.layerY(this.yOf(row)) + px;
      guide.style.cssText = `top:${top}px;left:${this.wrap.scrollLeft}px;width:${this.wrap.clientWidth}px`;
      tip.style.cssText = `top:${top + 6}px;left:${this.wrap.scrollLeft + HEAD_W + 4}px`;
      tip.textContent = `高さ: ${pxToPt(px)}（${px} ピクセル）`;
    };
    place();
    let ended = false;
    const move = (ev: MouseEvent) => {
      if (!(ev.buttons & 1)) return up();
      px = Math.max(MIN_ROW_PX, Math.min(MAX_ROW_PX, Math.round(h0 + ev.clientY - y0)));
      place();
    };
    const up = () => {
      if (ended) return;
      ended = true;
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      guide.remove();
      tip.remove();
      document.body.classList.remove('row-resizing');
      if (px === h0) return;
      const height = Math.min(MAX_ROW_HEIGHT, pxToPt(px));
      void this.setRows(this.rowTargets(row).map((r) => ({ row: r, height })));
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  /** 境目のダブルクリック。行の中身がちょうど入る高さにする（標準の高さで入る行・中身が無い行は標準の高さに戻す） */
  private async autoFitRows(row: number) {
    const rows = this.rowTargets(row);
    const want = new Set(rows);
    const sh = this.sheet;
    const engine = this.session.viewEngine;
    const def = this.session.workbook.defaultFont;
    // 2行以上にまたがる結合セルは測らない（Excel と同じ）。折り返すセルは列の幅のままで高さを測る
    const box = document.createElement('div');
    box.style.cssText = 'left:0;top:0;visibility:hidden;pointer-events:none';
    const items: { row: number; el: HTMLElement }[] = [];
    for (const [r, c, cell] of sh.entries()) {
      if (!want.has(r)) continue;
      const m = this.mergeAt(r, c);
      if (m && m.r1 !== m.r2) continue;
      if (m && (m.r1 !== r || m.c1 !== c)) continue;
      const text = displayText(engine.value(sh, r, c).value, cell.fmt);
      if (!text) continue;
      const st = sh.style(r, c);
      const el = document.createElement('div');
      el.className = 'c';
      const w = (m ? this.colX[m.c2] : this.colX[c]) - this.colX[c - 1];
      el.style.cssText = `display:block;width:${st?.wrap ? w + 'px' : 'max-content'};` + styleCss(st, false, def);
      el.textContent = text;
      box.appendChild(el);
      items.push({ row: r, el });
    }
    const tallest = new Map<number, number>();
    if (items.length) {
      this.layer.appendChild(box);
      for (const it of items) tallest.set(it.row, Math.max(tallest.get(it.row) ?? 0, Math.ceil(it.el.getBoundingClientRect().height)));
      box.remove();
    }
    await this.setRows(
      rows.map((r) => {
        const h = tallest.get(r);
        return { row: r, height: h && h > ROW_H ? Math.min(MAX_ROW_HEIGHT, pxToPt(Math.min(MAX_ROW_PX, h))) : undefined };
      }),
    );
  }

  /** 今のシートの行の高さを変えて、元に戻せるよう記録する */
  private async setRows(items: { row: number; height: number | undefined }[]) {
    const sh = this.sheet;
    const rows = items.map((it) => ({ sheet: sh.name, row: it.row, before: sh.rowHeights.get(it.row), after: it.height })).filter((x) => x.before !== x.after);
    if (!rows.length) return;
    try {
      await this.track(async () => {
        await this.session.setRowHeights(rows.map((x) => ({ sheet: x.sheet, row: x.row, height: x.after })));
        this.recordStep({ rows });
      });
    } catch (e) {
      this.toast(`行の高さを変えられませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
    }
  }

  private onMouseDown(e: MouseEvent) {
    if (e.button !== 0) return;
    const fb = e.target as HTMLElement;
    // 図形の文字の入力欄の中は、文字のカーソルを動かすだけ
    if (fb.closest?.('.shape-edit')) return;
    if (fb.classList?.contains('flt-btn')) {
      e.preventDefault();
      if (this.edit) void this.finishEdit(true);
      this.openFilterMenu(Number(fb.dataset.col), fb);
      return;
    }
    if (fb.classList?.contains('dv-btn')) {
      e.preventDefault();
      this.openListMenu();
      return;
    }
    // 挿入する図形を選んでいたら、押した所から図形を描く（見出しの上でも、表の左上の角から描く）
    if (this.inserting) {
      e.preventDefault();
      if (this.edit) void this.finishEdit(true);
      this.wrap.focus();
      this.startDrawShape(this.inserting, e);
      return;
    }
    if (this.onHeadDown(e)) return;
    // 図形の持ち手を押したら、大きさを変える
    if (fb.classList?.contains('shape-handle')) {
      const id = (fb.closest('.shape') as HTMLElement | null)?.dataset.shape;
      if (id) {
        e.preventDefault();
        this.startShapeDrag(id, e, Number(fb.dataset.hx), Number(fb.dataset.hy));
        return;
      }
    }
    // 図形をクリックしたら、下のセルではなく図形を選ぶ（塗りの無い図形は、枠線の上だけが図形）。そのままドラッグすれば動かす
    const shapeEl = fb.closest?.('.shape') as HTMLElement | null;
    if (shapeEl?.dataset.shape) {
      e.preventDefault();
      if (this.edit) void this.finishEdit(true);
      const id = shapeEl.dataset.shape;
      this.wrap.focus();
      this.selectShape(id);
      if (e.detail === 2) this.openShapeText(null);
      else this.startShapeDrag(id, e);
      return;
    }
    if (this.selShape) this.selectShape(null);
    if ((e.target as HTMLElement).classList?.contains('fill-handle')) {
      e.preventDefault();
      this.wrap.focus();
      if (e.detail === 2) void this.fillToNeighbor();
      else this.startFill();
      return;
    }
    const p = this.hit(e);
    if (!p) return;
    const target = e.target as HTMLElement;
    if ((e.ctrlKey || e.metaKey) && target.title.includes('Ctrl+クリック')) {
      // 行き先はセルから取る（title には説明文が出ていることがある）
      const m = this.mergeAt(p.row, p.col);
      const [row, col] = m ? [m.r1, m.c1] : [p.row, p.col];
      // javascript: などは開かない
      const url = (this.session.viewEngine.value(this.sheet, row, col).link ?? this.linkAt(row, col)?.url ?? '').trim();
      if (/^(https?|mailto):/i.test(url)) window.open(url, '_blank', 'noopener');
      // file: は手元のファイルを開くので、行き先を見せて確かめてから
      else if (/^file:/i.test(url)) {
        if (confirm(`次のファイルを開きます。よろしいですか？\n${url}`)) window.open(url, '_blank', 'noopener');
      } else if (url.startsWith('#') && this.goTo(url.slice(1))) this.wrap.focus();
      else this.toast('この形式のリンクは開けません');
      return;
    }
    // 数式の入力中は、確定せずにクリックしたセルの番地を数式に入れる
    if (this.edit && this.pointRef(e, p)) return;
    // 1回目のクリックで入力欄が出るなどして要素が変わると dblclick が届かないことがあるので、クリック回数で判定する
    if (e.detail === 2 && this.edit?.via === 'cell' && this.edit.pos.row === p.row && this.edit.pos.col === p.col) return;
    if (this.edit) void this.finishEdit(true);
    e.preventDefault();
    this.wrap.focus();
    if (e.shiftKey) {
      this.extendTo(p.row, p.col);
      this.startDrag('cell');
      return;
    }
    this.select(p.row, p.col);
    if (e.detail === 2) void this.startEdit(undefined, 'cell');
    else this.startDrag('cell');
  }

  /**
   * 数式の入力中のクリック。カーソルが番地を入れられる位置なら、クリックしたセルの番地を入れて true を返す。
   * Shift+クリック・ドラッグは、前に入れた番地からの範囲（A1:B3）にする
   */
  private pointRef(e: MouseEvent, p: { row: number; col: number }): boolean {
    const ed = this.edit!;
    // 他のシートを見ているときは入れない（シート名付きの参照は扱わない）
    // 変換中（未確定の文字がある間）は書き換えない
    if (ed.pos.sheet !== this.pos().sheet || this.composing) return false;
    const inp = ed.via === 'bar' ? this.bar : this.input;
    const s = inp.selectionStart;
    const t = inp.selectionEnd;
    if (s === null || t === null) return false;
    const span = pointSpan(inp.value, s, t, this.pointed);
    if (!span) return false;
    e.preventDefault(); // 入力欄からフォーカスを外さない
    const top = (q: { row: number; col: number }) => {
      const m = this.mergeAt(q.row, q.col);
      return m ? { row: m.r1, col: m.c1 } : q;
    };
    const extend = e.shiftKey && this.pointed && span.start === this.pointed.start && this.pointFrom;
    const from = extend ? this.pointFrom! : top(p);
    this.pointFrom = from;
    let at = span;
    const put = (to: { row: number; col: number }) => {
      // 結合セルを含む範囲は、結合セルまるごとを含むように広げる
      let r1 = Math.min(from.row, to.row);
      let c1 = Math.min(from.col, to.col);
      let r2 = Math.max(from.row, to.row);
      let c2 = Math.max(from.col, to.col);
      // 広げた先で別の結合セルに触れることがあるので、変わらなくなるまで繰り返す
      for (let grew = true; grew; ) {
        grew = false;
        for (const m of this.merges) {
          if (m.r1 <= r2 && m.r2 >= r1 && m.c1 <= c2 && m.c2 >= c1 && (m.r1 < r1 || m.c1 < c1 || m.r2 > r2 || m.c2 > c2)) {
            [r1, c1, r2, c2] = [Math.min(r1, m.r1), Math.min(c1, m.c1), Math.max(r2, m.r2), Math.max(c2, m.c2)];
            grew = true;
          }
        }
      }
      const one = this.mergeAt(r1, c1);
      const single = (r1 === r2 && c1 === c2) || (one && one.r1 === r1 && one.c1 === c1 && one.r2 === r2 && one.c2 === c2);
      const ref = single ? toAddr(r1, c1) : `${toAddr(r1, c1)}:${toAddr(r2, c2)}`;
      const v = inp.value.slice(0, at.start) + ref + inp.value.slice(at.end);
      this.input.value = v;
      this.bar.value = v;
      at = { start: at.start, end: at.start + ref.length };
      this.pointed = { ...at, text: ref };
      inp.setSelectionRange(at.end, at.end);
      this.onEditInput();
    };
    let last = top(p);
    put(last);
    const move = (ev: MouseEvent) => {
      if (!(ev.buttons & 1) || this.edit !== ed) return up();
      const q = top(this.hitNear(ev));
      if (q.row === last.row && q.col === last.col) return;
      last = q;
      put(q);
    };
    const up = () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    return true;
  }

  /* ---------- 入力 ---------- */

  private onGridKey(e: KeyboardEvent) {
    if (this.edit) return;
    // 図形を選んでいる間は、セルへの入力・移動をしない（Esc で選択を外す。元に戻す・やり直しは通す）
    if (this.inserting && e.key === 'Escape') {
      e.preventDefault();
      this.setInserting(null);
      return;
    }
    if (this.selShape) {
      if (this.onShapeKey(e)) return;
    }
    if (this.onToolKey(e)) return;
    const { row, col } = this.sel;
    const span = this.mergeAt(row, col);
    const down = span ? span.r2 + 1 : row + 1;
    const right = span ? span.c2 + 1 : col + 1;
    const ctrl = e.ctrlKey || e.metaKey;
    const shift = e.shiftKey;
    // 1画面に入る行の数（行の高さがまちまちでも、今見えている行の数）
    const page = Math.max(1, this.rowAt(this.wrap.scrollTop + this.wrap.clientHeight - HEAD_H) - this.rowAt(this.wrap.scrollTop + this.froz().h) - 1);
    // Shift を押していれば範囲の動かす側の角を、押していなければアクティブセルを動かす
    const to = (r: number, c: number) => (shift ? this.extendTo(r, c) : this.select(r, c));
    const arrow = (dRow: number, dCol: number) => {
      const from = shift ? this.ext : this.sel;
      if (ctrl) {
        const t = this.sheet.jump(from.row, from.col, dRow, dCol);
        to(t.row, t.col);
      } else if (shift) {
        // 動かす側の角が結合セルの中なら、結合セルの外へ出す
        const m = this.mergeAt(from.row, from.col);
        const r = !m || !dRow ? from.row + dRow : dRow > 0 ? m.r2 + 1 : m.r1 - 1;
        const c = !m || !dCol ? from.col + dCol : dCol > 0 ? m.c2 + 1 : m.c1 - 1;
        to(r, c);
      }
      else this.select(dRow > 0 ? down : row + dRow, dCol > 0 ? right : col + dCol);
    };
    switch (e.key) {
      case 'ArrowUp':
        arrow(-1, 0);
        break;
      case 'ArrowDown':
        // Alt+↓：入力規則のリストを開く
        if (e.altKey && !ctrl) {
          this.openListMenu();
          break;
        }
        arrow(1, 0);
        break;
      case 'ArrowLeft':
        arrow(0, -1);
        break;
      case 'ArrowRight':
        arrow(0, 1);
        break;
      case 'Enter':
        if (this.isMulti()) this.moveInRange(true, shift);
        else this.select(shift ? row - 1 : down, col);
        break;
      case 'Tab':
        if (this.isMulti()) this.moveInRange(false, shift);
        else this.select(row, shift ? col - 1 : right);
        break;
      case 'End':
        if (!ctrl) return;
        {
          const t = this.sheet.lastUsed();
          to(t.row, t.col);
        }
        break;
      case 'PageDown':
        to((shift ? this.ext.row : row) + page, shift ? this.ext.col : col);
        break;
      case 'PageUp':
        to((shift ? this.ext.row : row) - page, shift ? this.ext.col : col);
        break;
      case 'Home':
        to(ctrl ? 1 : shift ? this.ext.row : row, 1);
        break;
      case 'a':
      case 'A':
        if (!ctrl || e.altKey) return this.typeKey(e);
        this.selectBlock({ row: 1, col: 1 }, { row: MAX_ROW, col: MAX_COL });
        break;
      case 'z':
      case 'Z':
        if (!ctrl || e.altKey) return this.typeKey(e);
        this.undo(shift);
        break;
      case 'y':
      case 'Y':
        if (!ctrl || e.altKey) return this.typeKey(e);
        this.undo(true);
        break;
      case 'd':
      case 'D':
      case 'r':
      case 'R':
        if (!ctrl || e.altKey || shift) return this.typeKey(e);
        void this.fillCopyKey(e.key.toLowerCase() === 'd');
        break;
      case 'b':
      case 'B':
      case 'i':
      case 'I':
      case 'u':
      case 'U':
      case '5':
        if (!ctrl || e.altKey || shift) return this.typeKey(e);
        void this.toggleStyle(({ b: 'bold', i: 'italic', u: 'underline', '5': 'strike' } as const)[e.key.toLowerCase() as 'b' | 'i' | 'u' | '5']);
        break;
      case 'l':
      case 'L':
        if (!ctrl || !shift || e.altKey) return this.typeKey(e);
        void this.toggleFilter();
        break;
      case 'f':
      case 'F':
      case 'h':
      case 'H':
        if (!ctrl || e.altKey || shift) return this.typeKey(e);
        this.findPanel.open(e.key.toLowerCase() === 'h' ? 'replace' : 'find');
        break;
      case 'Escape':
        if (this.clip?.from) {
          this.clip = { ...this.clip, from: undefined, cut: false };
          this.render();
        }
        if (!this.painter && this.palette.hidden && this.fltMenu.hidden && this.borderMenu.hidden && this.dvMenu.hidden) return;
        this.dvMenu.hidden = true;
        this.palette.hidden = true;
        this.borderMenu.hidden = true;
        this.fltMenu.hidden = true;
        this.setPainter(null);
        break;
      case 'F2':
        void this.startEdit(undefined, 'cell');
        break;
      case 'Delete':
      case 'Backspace':
        if (e.key === 'Backspace') {
          void this.startEdit('', 'cell');
          break;
        }
        void this.clearRange();
        break;
      default:
        return this.typeKey(e);
    }
    e.preventDefault();
  }

  /** 文字のキーで入力を始める */
  private typeKey(e: KeyboardEvent) {
    if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      void this.startEdit(e.key, 'cell');
      e.preventDefault();
      return;
    }
    // 日本語入力の開始（keydown では文字が取れない）
    if (e.key === 'Process' || e.isComposing) void this.startEdit('', 'cell');
  }

  /** 編集を始める。ロックの確認（約1.5秒）を待たずに入力欄を出し、取れなければ閉じる */
  async startEdit(initial: string | undefined, via: 'cell' | 'bar') {
    if (this.edit) return;
    const pos = this.pos();
    const pivot = this.session.pivotBlockAt(pos);
    if (pivot) {
      this.toast(pivot, 4000);
      if (via === 'bar') this.bar.blur();
      this.wrap.focus();
      return;
    }
    const holder = this.session.lockedBy(pos);
    if (holder) {
      this.toast(`${holder.name} さんが編集中です`);
      if (via === 'bar') this.bar.blur();
      this.wrap.focus();
      return;
    }
    const cell = this.sheet.get(pos.row, pos.col);
    const text = initial ?? cellToInput(cell, (v, f) => formatNumber(v, f));
    const confirmed = this.session.beginEdit(pos);
    // beginEdit は最初の await までに自分の「編集中」を記録している
    const since = this.session.editing?.since ?? 0;
    this.edit = { pos, confirmed, since, via, typed: initial !== undefined && via === 'cell' };
    this.fnClosed = '';
    this.pointed = null;
    this.pointFrom = null;
    this.composing = false; // 前の入力で変換の終わりが届かなかったときに、色分けが止まったままにならないように
    this.input.value = text;
    this.bar.value = text;
    this.input.classList.add('pending');
    if (via === 'cell') {
      this.input.hidden = false;
      this.render();
      this.input.focus();
      const end = this.input.value.length;
      this.input.setSelectionRange(end, end);
      this.paintHl(); // 末尾へ横スクロールした分を合わせる
      this.updateTip();
    } else {
      this.render();
    }
    const ok = await confirmed;
    if (this.edit?.confirmed !== confirmed) return;
    if (!ok) {
      const who = this.session.lockedBy(pos);
      this.closeEditor();
      this.toast(`${who?.name ?? '他の人'} さんが先に編集を始めたため、入力できません`);
      return;
    }
    this.input.classList.remove('pending');
  }

  private onEditKey(e: KeyboardEvent, _via: 'cell' | 'bar') {
    if (!this.edit || e.isComposing) return;
    // 入力欄は表の中にあるので、表のキー操作（Enter で下へ移動など）へ届かないようにする
    e.stopPropagation();
    if (this.onTipKey(e)) return;
    const inp = _via === 'bar' ? this.bar : this.input;
    const arrow = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
    if (e.key === 'F2') {
      e.preventDefault();
      this.edit.typed = false;
    } else if (arrow && this.edit.typed && !e.shiftKey && !e.ctrlKey && !e.altKey && !e.metaKey && !inp.value.startsWith('=')) {
      // 打ち始めた入力は、矢印キーで確定して隣へ移る（F2 で開いたときは文字のカーソルを動かす。Excel と同じ）
      e.preventDefault();
      void this.finishEdit(true, arrow[0], arrow[1]);
    } else if (e.key === 'F4') {
      e.preventDefault();
      const r = cycleAbs(inp.value, inp.selectionStart);
      if (r) this.setEditText(inp, r.text, r.end);
    } else if (e.key === 'Enter' && e.altKey) {
      // セルの中の改行
      e.preventDefault();
      const [a, b] = [inp.selectionStart, inp.selectionEnd];
      this.setEditText(inp, inp.value.slice(0, a) + '\n' + inp.value.slice(b), a + 1);
    } else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      void this.finishToRange();
    } else if (e.key === 'Enter') {
      e.preventDefault();
      void this.finishEdit(true, e.shiftKey ? -1 : 1, 0);
    } else if (e.key === 'Tab') {
      e.preventDefault();
      void this.finishEdit(true, 0, e.shiftKey ? -1 : 1);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      this.cancelEdit();
    } else if ((e.ctrlKey || e.metaKey) && !e.altKey && /^[driub]$/i.test(e.key)) {
      // 入力中の Ctrl+D・R・I・U・B はブラウザのブックマーク・再読み込み・ページ情報・ソース表示などになるので止める（書式は入力を確定してから変える）
      e.preventDefault();
    }
  }

  /** 確定する（ロックの確認が済むのを待ってから書く） */
  async finishEdit(commit: boolean, dRow = 0, dCol = 0) {
    const ed = this.edit;
    if (!ed) return;
    let value = (ed.via === 'bar' ? this.bar : this.input).value;
    const lf = (t: string) => t.replace(/\r\n?/g, '\n');
    // 一覧に無い値を止める規則なら、書かずに入力に戻す（Enter・Tab のとき。ほかの操作で確定したときは入力を取り消す）
    // 今の値のまま確定するときは判定しない（規則を付ける前の値が入っているセルでも、Enter で抜けられるように）
    const unchanged = () => value === lf(cellToInput(this.session.workbook.sheet(ed.pos.sheet)?.get(ed.pos.row, ed.pos.col), (v, f) => formatNumber(v, f)));
    if (commit && !this.listAllows(ed.pos, value) && !unchanged()) {
      this.toast('入力した値は、このセルの一覧にありません（入力規則）。▼ か Alt+↓ で一覧から選べます', 5000);
      if (dRow || dCol) return;
      this.cancelEdit();
      return;
    }
    // [@数量] などは、ファイルに書ける形にする
    if (commit) value = fileTableRefs(this.session.workbook, value, ed.pos.sheet, ed.pos.row, ed.pos.col);
    this.closeEditor();
    if (dRow || dCol) {
      // 範囲を選んだまま入力したときは、範囲の中を回る
      if (this.isMulti() && this.sel.row === ed.pos.row && this.sel.col === ed.pos.col) this.moveInRange(dRow !== 0, dRow < 0 || dCol < 0);
      else this.select(ed.pos.row + dRow, ed.pos.col + dCol);
    }
    // 確認を待つ間に次のセルの編集を始めていたら、そちらの「編集中」は消さない
    const endMine = (cancel = false) => {
      if (this.session.editing?.since === ed.since) this.session.endEdit(cancel);
    };
    if (!commit) {
      endMine(true);
      return;
    }
    // 確認が済むまでの間に同じセルで Delete・貼り付けをしたら、この確定の後に書く（先の入力で後の操作を上書きしない）
    const key = cellKey(ed.pos);
    // 同じセルを続けて確定したら、後の入力を出し、全部の書き込みが済むまで残す
    this.optimistic.set(key, { value, n: (this.optimistic.get(key)?.n ?? 0) + 1 });
    this.render();
    const done = (async () => {
      const addr = toAddr(ed.pos.row, ed.pos.col);
      const lost = (who?: string) => this.toast(`${who ?? '他の人'} さんが先に ${addr} を編集していたため、入力した「${value.slice(0, 30)}」は書き込みませんでした`);
      const ok = await ed.confirmed;
      if (!ok) {
        lost(this.session.lockedBy(ed.pos)?.name);
        return;
      }
      // 確認の後で、先に始めた人が見つかったときも書かない（後から始めた人は、相手の側で引き下がる）
      const rival = this.session.earlierEditor(ed.pos, ed.since);
      if (rival) {
        endMine();
        lost(rival.name);
        return;
      }
      const before = lf(cellToInput(this.session.workbook.sheet(ed.pos.sheet)?.get(ed.pos.row, ed.pos.col), (v, f) => formatNumber(v, f)));
      if (value === before) {
        endMine();
        return;
      }
      const was = this.snap(ed.pos);
      await this.session.commit(ed.pos, value, ed.since);
      // 改行を入れたら、折り返して表示する（Excel と同じ）
      const lines = value.includes('\n') && !value.startsWith('=');
      if (lines && !was.style?.wrap) await this.session.commitMany([{ pos: ed.pos, style: { wrap: true } }]);
      this.record([{ pos: ed.pos, before: was, after: this.snap(ed.pos) }]);
      this.refreshBar();
      if (lines) await this.growRow(ed.pos);
    })();
    this.finishing.set(key, done);
    try {
      await done;
    } finally {
      if (this.finishing.get(key) === done) this.finishing.delete(key);
      const o = this.optimistic.get(key);
      if (o && --o.n <= 0) this.optimistic.delete(key);
      this.render();
    }
  }

  cancelEdit() {
    const ed = this.edit;
    if (!ed) return;
    this.closeEditor();
    if (this.session.editing?.since === ed.since) this.session.endEdit(true);
    this.refreshBar();
  }

  private closeEditor() {
    this.edit = null;
    // 入力欄を隠すとフォーカスが外れる（body に移る）ので、隠す前に確かめる。
    // 表に戻さないと、次の Enter・矢印キーがセル移動にならず、ページのスクロールになる
    const hadFocus = document.activeElement === this.bar || document.activeElement === this.input;
    this.input.hidden = true;
    this.fnTip.hidden = true;
    this.fnList = null;
    this.input.classList.remove('pending');
    if (hadFocus) this.wrap.focus();
    this.render();
  }

  /** ロックの確認を待たずに書く（Delete・貼り付け）。他の人が編集中のセルは飛ばす */
  private async quickSet(pos: CellPos, value: string): Promise<boolean> {
    await this.undoChain; // 元に戻している途中なら、終わってから書く（記録の前後がずれないように）
    await this.finishing.get(cellKey(pos))?.catch(() => {});
    const holder = this.session.lockedBy(pos);
    if (holder) {
      this.toast(`${holder.name} さんが編集中のため、${toAddr(pos.row, pos.col)} は変更しませんでした`);
      return false;
    }
    const was = this.snap(pos);
    await this.track(async () => {
      await this.session.commit(pos, value);
      this.record([{ pos, before: was, after: this.snap(pos) }]);
    });
    if (pos.row === this.sel.row && pos.col === this.sel.col) this.refreshBar();
    return true;
  }

  /** まとめて書く（範囲の Delete・貼り付け）。他の人が編集中のセルは飛ばし、飛ばした数を返す。whole なら、1つでも書けないとき何も書かない */
  private async quickSetMany(items: CellInput[], whole = false): Promise<number> {
    await this.undoChain;
    await Promise.all(items.map((it) => this.finishing.get(cellKey(it.pos))?.catch(() => {})));
    const ok = items.filter((it) => !this.session.lockedBy(it.pos));
    if (whole && ok.length < items.length) return items.length - ok.length;
    if (ok.length) {
      const was = ok.map((it) => this.snap(it.pos));
      await this.track(async () => {
        await this.session.commitMany(ok);
        this.record(ok.map((it, i) => ({ pos: it.pos, before: was[i], after: this.snap(it.pos) })), whole);
      });
    }
    this.refreshBar();
    return items.length - ok.length;
  }

  /* ---------- 元に戻す・やり直す（自分の操作だけ） ---------- */

  /** セルの今の中身を、書き戻せる入力の形で取る（日付は数のまま。表示形式も一緒に戻す） */
  private snap(pos: CellPos): Snap {
    const sh = this.session.workbook.sheet(pos.sheet);
    const c = sh?.get(pos.row, pos.col);
    const style = sh?.style(pos.row, pos.col);
    const fmt = sh?.fmt(pos.row, pos.col);
    return { input: cellToInput(c), ...(fmt ? { fmt } : {}), ...(style ? { style } : {}) };
  }

  /** 自分の1回の操作を記録する。新しい操作をしたら、やり直しの記録は捨てる */
  private record(changes: Change[], whole = false) {
    const c: CellStep = changes.filter((x) => snapKey(x.before) !== snapKey(x.after));
    if (whole) c.whole = true;
    if (c.length) this.recordStep(c);
  }

  private recordStep(s: Step) {
    this.recordGen++;
    this.undoStack.push(s);
    if (this.undoStack.length > UNDO_LIMIT) this.undoStack.shift();
    this.redoStack = [];
  }

  /** 書いて記録するまでを、元に戻すが待てるように登録する */
  private async track(fn: () => Promise<void>) {
    const p = fn();
    this.writes.add(p);
    try {
      return await p;
    } finally {
      this.writes.delete(p);
    }
  }

  private undo(redo: boolean) {
    if (this.edit) return;
    this.undoChain = this.undoChain.then(() => this.undoNow(redo)).catch(() => {});
  }

  /** 元に戻す途中の操作も含めて、書き終わるのを待つ（今の中身を読んで書き直す操作の前に） */
  private async idle() {
    await this.undoChain;
    await this.settled();
  }

  /** 確定の確認を待っている入力と、書いている途中の操作が終わるのを待つ */
  private async settled() {
    await Promise.all([...this.finishing.values(), ...this.writes].map((d) => d.catch(() => {})));
  }

  /** Ctrl+Z・Ctrl+Y。自分の後に他の人が書き換えたセルと、他の人が編集中のセルは戻さない */
  private async undoNow(redo: boolean) {
    // 確定の確認を待っている入力や書いている途中の操作があれば、それが記録されてから戻す（Enter 直後の Ctrl+Z でその入力を戻す）
    await this.settled();
    const from = redo ? this.redoStack : this.undoStack;
    const to = redo ? this.undoStack : this.redoStack;
    const c = from.pop();
    if (!c) {
      this.toast(redo ? 'やり直す操作はありません' : '元に戻す操作はありません', 2000);
      return;
    }
    await this.undoStep(c, redo, from, to);
  }

  /**
   * まとめた操作を戻す（戻すときは後ろから、やり直すときは前から）。
   * 戻せた分だけを1つにまとめて反対側へ積む。戻せなかった分（失敗・他の人の変更）は捨てる
   */
  private async undoGroup(step: GroupStep, redo: boolean, from: Step[], to: Step[]) {
    const gen = this.recordGen;
    const tmpFrom: Step[] = [];
    const tmpTo: Step[] = [];
    for (const s of redo ? step.group : [...step.group].reverse()) await this.undoStep(s, redo, tmpFrom, tmpTo);
    if (tmpTo.length && (redo || gen === this.recordGen)) to.push({ group: redo ? tmpTo : tmpTo.reverse() });
    // 書けなかった分（通信の失敗など）は、もう一度戻せるように元の側へ戻す
    if (tmpFrom.length) from.push({ group: redo ? tmpFrom : tmpFrom.reverse() });
  }

  /** 1回分の操作を戻す・やり直す。戻せた分を to に積み、書けなかったら from に戻す */
  private async undoStep(c: Step, redo: boolean, from: Step[], to: Step[]) {
    if ('struct' in c) return this.undoStruct(c, redo, from, to);
    if ('group' in c) return this.undoGroup(c, redo, from, to);
    if ('fltSheet' in c) return this.undoFilter(c, redo, to);
    if ('shapeSheet' in c) return this.undoShapes(c, redo, from, to);
    if ('ruleSheet' in c) return this.undoRules(c, redo, from, to);
    if ('merge' in c) return this.undoMerge(c, redo, from, to);
    if ('cols' in c) return this.undoCols(c, redo, from, to);
    if ('rows' in c) return this.undoRows(c, redo, from, to);
    if (c.whole) {
      // 一部だけ戻すと、動かした中身がどこにも残らなくなる
      const busy = c.find((x) => this.session.lockedBy(x.pos));
      const moved = c.find((x) => snapKey(this.snap(x.pos)) !== snapKey(redo ? x.before : x.after));
      if (busy || moved) {
        const at = (busy ?? moved)!.pos;
        // 編集中なら後で戻せる。中身が変わっていたら、もう戻せないので履歴から外す
        if (busy) from.push(c);
        this.toast(`${toAddr(at.row, at.col)} を${busy ? '他の人が編集中の' : '後から変更した'}ため、${redo ? 'やり直し' : '元に戻し'}ませんでした（一部だけ戻すと中身が失われるため）`, 6000);
        return;
      }
    }
    const done: CellStep = [];
    if (c.whole) done.whole = true;
    const writes: CellInput[] = [];
    let changed = 0;
    let locked = 0;
    for (const x of c) {
      const exp = redo ? x.before : x.after;
      const tgt = redo ? x.after : x.before;
      const cur = this.snap(x.pos);
      // 値と書式の項目ごとに確かめる。この操作で変えた部分のうち、今も操作の後のままの部分だけを戻す
      // （相手が後から太字にしただけなら、自分の入力は戻せる。相手の太字は残る）
      let conflict = false;
      let value = false;
      let fmt = false;
      const fmtOf = (s: Snap) => s.fmt ?? 'General';
      if (exp.input === tgt.input && fmtOf(exp) !== fmtOf(tgt)) {
        // 表示形式だけを変えた操作は、表示形式だけを戻す（相手が後から打った値は残す）
        if (fmtOf(cur) === fmtOf(exp)) fmt = true;
        else conflict = true;
      } else if (valueKey(exp) !== valueKey(tgt)) {
        if (valueKey(cur) === valueKey(exp)) value = true;
        else conflict = true;
      }
      const style: StylePatch = {};
      for (const k of STYLE_KEYS) {
        const e = exp.style?.[k];
        const t = tgt.style?.[k];
        if (e === t) continue;
        if (cur.style?.[k] === e) (style as Record<string, unknown>)[k] = t ?? null;
        else conflict = true;
      }
      const hasStyle = Object.keys(style).length > 0;
      if (!value && !fmt && !hasStyle) {
        if (conflict) changed++;
        else if (snapKey(cur) === snapKey(exp)) done.push(x);
        else changed++;
        continue;
      }
      if (this.session.lockedBy(x.pos)) {
        locked++;
        continue;
      }
      if (conflict) changed++;
      done.push(x);
      writes.push({ pos: x.pos, ...(value ? { input: tgt.input, fmt: tgt.fmt ?? 'General' } : fmt ? { fmt: fmtOf(tgt) } : {}), ...(hasStyle ? { style } : {}) });
    }
    if (done.length) {
      const gen = this.recordGen;
      try {
        if (writes.length) await this.session.commitMany(writes);
      } catch (e) {
        from.push(c);
        this.toast(`${redo ? 'やり直せ' : '元に戻せ'}ませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
        return;
      }
      // 戻している間に新しい操作をしていたら、やり直しの記録は残さない
      if (redo || gen === this.recordGen) to.push(done);
      // 戻したセルを選んで見せる（今のシートの分だけ。入力を始めていたら選択は動かさない）
      const here = done.filter((x) => x.pos.sheet === this.sheet.name);
      if (here.length && !this.edit) {
        const r1 = Math.min(...here.map((x) => x.pos.row));
        const c1 = Math.min(...here.map((x) => x.pos.col));
        this.select(r1, c1);
        if (here.length > 1) this.extendTo(Math.max(...here.map((x) => x.pos.row)), Math.max(...here.map((x) => x.pos.col)), false);
      }
    }
    if (!this.edit) this.refreshBar();
    this.render();
    const msg: string[] = [];
    if (changed) msg.push(`他の人が後から変更した部分（${changed} セル）`);
    if (locked) msg.push(`他の人が編集中のセル ${locked} 個`);
    if (msg.length) this.toast(`${msg.join('と、')}は${redo ? 'やり直し' : '元に戻し'}ませんでした`, 5000);
    else if (!done.length) this.toast(`${redo ? 'やり直せる' : '元に戻せる'}セルはありませんでした`, 3000);
  }

  /**
   * 行・列の挿入・削除を元に戻す・やり直す。戻すときは逆の操作をして、削除なら控えた中身を書き戻す。
   * 書き込みは待たない（できなかったときは onStruct が画面を戻し、履歴を捨てる）
   */
  private async undoStruct(step: StructStep, redo: boolean, from: Step[], to: Step[]) {
    const op: StructOp = redo ? step.struct : { ...step.struct, n: -step.struct.n };
    if (this.saving) {
      from.push(step);
      this.toast('保存中です。保存が終わってからもう一度行ってください', 4000);
      return;
    }
    const saved = op.n < 0 ? this.saveLines(op) : undefined;
    const hid = this.hidIn(op);
    // 挿入を戻す（削除になる）とき、その行・列に値があれば確かめる（他の人が入れた値かもしれない）
    if (!redo && saved?.cells.some((c) => c.input !== undefined && c.input !== '')) {
      const what = op.axis === 'row' ? '行' : '列';
      if (!confirm(`挿入した${what}に入力された値があります。元に戻すと、その値も消えます。続けますか？`)) {
        from.push(step);
        return;
      }
    }
    const gen = this.recordGen;
    this.structSeq++;
    const count = this.session.structCount;
    const p = this.session.structure(op);
    if (this.session.structCount === count) {
      from.push(step);
      await this.structSettle(op, p);
      return;
    }
    if (redo) to.push({ struct: step.struct, ...(saved ? { saved, hid } : {}) });
    else if (gen === this.recordGen) to.push(step);
    this.dropCut();
    this.shiftViews([op]);
    // 削除を戻したら、消す前に隠していた行・列をまた隠す
    const v = !redo && step.hid?.length ? this.views.get(op.sheet.toLowerCase()) : undefined;
    if (v) {
      for (const k of step.hid!) (op.axis === 'row' ? v.rows : v.cols).add(k);
      this.layoutCols();
      this.layoutRows();
    }
    if (op.n < 0) this.moveSel([op]);
    let refs = false;
    if (!redo && step.saved) {
      await this.restoreLines(op, step.saved);
      // 消した所を指していた他のセルの数式（#REF! になったもの）は戻らない
      refs = this.countRefs() > (step.saved.refs ?? 0);
      const a = op.at;
      const b = op.at + op.n - 1;
      if (op.axis === 'row') this.selectBlock({ row: a, col: 1 }, { row: b, col: MAX_COL });
      else this.selectBlock({ row: 1, col: a }, { row: MAX_ROW, col: b });
    }
    this.refreshBar();
    this.render();
    // できなかったら、もう一度押せば戻せるように履歴へ戻し入れる（afterStruct が履歴を捨てた後に）
    const keep = () => {
      this.structKeep.push({ redo, step });
      if (!this.session.structPending) {
        // 片付けが先に済んでいた：他の人の操作が入っていなければ、すぐ戻し入れる
        if (others === this.structOthers) this.keepStruct();
        else this.structKeep = [];
      }
    };
    const others = this.structOthers;
    void p.then(
      (r) => {
        if (!r.ok) {
          keep();
          this.structResult(op, r);
        } else if (refs) this.toast('元に戻しました。消したセルを指していた数式（#REF!）は戻りません', 6000);
        else this.refreshStatus();
      },
      (e) => {
        keep();
        this.toast(`できませんでした：${String((e as Error)?.message ?? e)}`, 6000);
        this.refreshStatus();
      },
    );
  }

  /**
   * 結合・解除を元に戻す・やり直す。自分の後に他の人が結合を変えていたら戻さない。
   * 戻すときは「解除 → 消した値を戻す → 解除していた結合を戻す」、やり直すときは「値を消す → 結合」の順。
   * 罫線は、解除したときに配った分だけを、結合し直す前に左上へ戻す・解除し直した後に配り直す
   */
  private async undoMerge(step: MergeStep, redo: boolean, from: Step[], to: Step[]) {
    const sh = this.session.workbook.sheet(step.merge);
    const has = (range: string) => !!sh?.merges.some((m) => {
      const r = parseRange(m);
      return !!r && rangeText(r) === range;
    });
    const what = redo ? 'やり直し' : '元に戻し';
    // 今の結合が、この操作の後（やり直すなら前）のままか
    if (!sh || step.on.some((r) => has(r) === redo) || step.off.some((r) => has(r) !== redo)) {
      this.toast(`他の人が後から結合を変えたため、${what}ませんでした`, 5000);
      return;
    }
    const writes: CellInput[] = [];
    const done: Change[] = [];
    let skipped = 0;
    for (const x of step.cells) {
      const exp = redo ? x.before : x.after;
      const tgt = redo ? x.after : x.before;
      if (valueKey(this.snap(x.pos)) !== valueKey(exp) || this.session.lockedBy(x.pos)) {
        skipped++;
        continue;
      }
      done.push(x);
      writes.push({ pos: x.pos, input: tgt.input, fmt: tgt.fmt ?? 'General' });
    }
    const sheet = sh.name;
    const gen = this.recordGen;
    let dist = step.dist;
    try {
      if (redo) {
        if (writes.length) await this.session.commitMany(writes);
        if (step.off.length) dist = this.borderDist(sheet, step.off);
        await this.session.setMerges([...step.off.map((range) => ({ sheet, range, on: false })), ...step.on.map((range) => ({ sheet, range, on: true }))]);
        if (step.off.length && dist) await this.writeDist(dist, true);
      } else {
        // 結合では書式を変えていないので、結合を戻すときは解除するだけで元の罫線になる
        if (step.on.length) await this.session.setMerges(step.on.map((range) => ({ sheet, range, on: false })));
        if (writes.length) await this.session.commitMany(writes);
        if (step.off.length) {
          if (dist) await this.writeDist(dist, false);
          await this.session.setMerges(step.off.map((range) => ({ sheet, range, on: true })));
        }
      }
    } catch (e) {
      from.push(step);
      this.toast(`${redo ? 'やり直せ' : '元に戻せ'}ませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
      return;
    }
    if (redo || gen === this.recordGen) to.push({ ...step, cells: done, dist });
    if (!this.edit) this.refreshBar();
    this.render();
    if (skipped) this.toast(`他の人が後から変更したセル・編集中のセル（${skipped} 個）の値は${what}ませんでした`, 5000);
  }

  /** 結合を解除する前に、左上のセルが持つ外周の罫線を外周の各セルへ配る予定を立てる */
  private borderDist(sheet: string, ranges: string[]): MergeDist[] {
    const sh = this.session.workbook.sheet(sheet);
    if (!sh) return [];
    return ranges.flatMap((text) => {
      const m = parseRange(text);
      if (!m) return [];
      return splitMergeBorders(m, (r, c) => sh.style(r, c)).map((p) => {
        const cur = sh.style(p.row, p.col);
        const merged: StylePatch = {};
        for (const k of Object.keys(p.patch) as Side[]) merged[k] = cur?.[k] ?? null;
        return { pos: { sheet: sh.name, row: p.row, col: p.col }, merged, split: p.patch };
      });
    });
  }

  /**
   * 配る予定の罫線を書く（toSplit なら解除後の形、そうでなければ結合していたときの形）。今の値が予定どおりの辺だけ書く。
   * 結合の変更と履歴を食い違わせないため、書けなくても例外にせず知らせるだけにする
   */
  private async writeDist(dist: MergeDist[], toSplit: boolean) {
    const items: CellInput[] = [];
    for (const d of dist) {
      const [from, to] = toSplit ? [d.merged, d.split] : [d.split, d.merged];
      const cur = this.session.workbook.sheet(d.pos.sheet)?.style(d.pos.row, d.pos.col);
      const style: StylePatch = {};
      for (const k of Object.keys(to) as Side[]) if ((cur?.[k] ?? null) === (from[k] ?? null)) style[k] = to[k];
      if (Object.keys(style).length && !this.session.lockedBy(d.pos)) items.push({ pos: d.pos, style });
    }
    if (!items.length) return;
    try {
      await this.session.commitMany(items);
    } catch (e) {
      this.toast(`結合の罫線を配り直せませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
    }
  }

  /** ツールバーの結合ボタン。選んだ範囲が結合に触れていれば解除し、触れていなければ結合する */
  private async toggleMerge() {
    if (this.edit) await this.finishEdit(true);
    await this.undoChain;
    await this.settled();
    const g = this.range();
    const sheet = this.sheet.name;
    const touching = this.merges.filter((m) => overlaps(m, g));
    if (touching.length) {
      const off = touching.map(rangeText);
      await this.track(async () => {
        const dist = this.borderDist(sheet, off);
        await this.session.setMerges(off.map((range) => ({ sheet, range, on: false })));
        await this.writeDist(dist, true);
        this.recordStep({ merge: sheet, on: [], off, cells: [], dist });
      });
      this.refreshTools();
      return;
    }
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      this.toast('結合する範囲（2つ以上のセル）を選んでから押してください', 3000);
      return;
    }
    if ((g.r1 === 1 && g.r2 === MAX_ROW) || (g.c1 === 1 && g.c2 === MAX_COL) || (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > FILL_LIMIT) {
      this.toast(`選んでいる範囲が広すぎるため結合しませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    // ピボットに重なるなら、値を消す前に断る（後の結合だけ断られて値が消えるのを避ける）
    const pivot = this.session.pivotBlock(sheet, g);
    if (pivot) {
      this.toast(pivot, 4000);
      return;
    }
    const inside = (p: CellPos) => p.sheet.toLowerCase() === sheet.toLowerCase() && p.row >= g.r1 && p.row <= g.r2 && p.col >= g.c1 && p.col <= g.c2;
    const busy = this.session.others().find((p) => p.editing && inside(p.editing));
    if (busy) {
      this.toast(`${busy.name} さんが範囲の中のセルを編集中のため、結合しませんでした`, 5000);
      return;
    }
    // 左上以外の値は消える（Excel と同じ）
    const tails: CellInput[] = [];
    for (const [r, c, cell] of this.sheet.entries()) {
      if (r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2 || (r === g.r1 && c === g.c1) || (cell.v === null && !cell.f)) continue;
      tails.push({ pos: this.pos(r, c), input: '' });
    }
    if (tails.length && !confirm('結合すると、左上のセルの値だけが残り、ほかのセルの値は消えます。結合しますか？')) return;
    const range = rangeText(g);
    try {
      await this.track(async () => {
        const was = tails.map((it) => this.snap(it.pos));
        if (tails.length) await this.session.commitMany(tails);
        await this.session.setMerges([{ sheet, range, on: true }]);
        this.recordStep({ merge: sheet, on: [range], off: [], cells: tails.map((it, i) => ({ pos: it.pos, before: was[i], after: this.snap(it.pos) })) });
      });
    } catch (e) {
      this.toast(`結合できませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
      return;
    }
    this.select(g.r1, g.c1);
    this.refreshTools();
  }

  /** 列の幅を元に戻す・やり直す。自分の後に他の人が幅を変えた列は戻さない */
  private async undoCols(step: ColStep, redo: boolean, from: Step[], to: Step[]) {
    const done: ColStep['cols'] = [];
    let changed = 0;
    for (const x of step.cols) {
      const exp = redo ? x.before : x.after;
      const cur = this.session.workbook.sheet(x.sheet)?.colWidths.get(x.col);
      if (cur === exp) done.push(x);
      else changed++;
    }
    if (done.length) {
      const gen = this.recordGen;
      try {
        await this.session.setColWidths(done.map((x) => ({ sheet: x.sheet, col: x.col, width: redo ? x.after : x.before })));
      } catch (e) {
        from.push(step);
        this.toast(`${redo ? 'やり直せ' : '元に戻せ'}ませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
        return;
      }
      if (redo || gen === this.recordGen) to.push({ cols: done });
    }
    if (changed) this.toast(`他の人が後から幅を変えた列（${changed} 列）は${redo ? 'やり直し' : '元に戻し'}ませんでした`, 5000);
    else if (!done.length) this.toast(`${redo ? 'やり直せる' : '元に戻せる'}列はありませんでした`, 3000);
  }

  /** フィルターを元に戻す・やり直す。自分の画面だけの状態なので、そのまま前（やり直すなら後）の状態にする */
  private undoFilter(step: FilterStep, redo: boolean, to: Step[]) {
    const sh = this.session.workbook.sheets.find((x) => x.name.toLowerCase() === step.fltSheet);
    if (!sh) {
      this.toast(`シートが無くなったため、フィルターを${redo ? 'やり直し' : '元に戻し'}ませんでした`, 4000);
      return;
    }
    const tgt = cloneFilter(redo ? step.after : step.before);
    if (tgt) this.filters.set(step.fltSheet, tgt);
    else this.filters.delete(step.fltSheet);
    to.push(step);
    this.fltMenu.hidden = true;
    if (sh !== this.sheet) this.useSheet(sh);
    this.applyFilter(false);
  }

  /** 行の高さを元に戻す・やり直す。自分の後に他の人が高さを変えた行は戻さない */
  private async undoRows(step: RowStep, redo: boolean, from: Step[], to: Step[]) {
    const done: RowStep['rows'] = [];
    let changed = 0;
    for (const x of step.rows) {
      const exp = redo ? x.before : x.after;
      const cur = this.session.workbook.sheet(x.sheet)?.rowHeights.get(x.row);
      if (cur === exp) done.push(x);
      else changed++;
    }
    if (done.length) {
      const gen = this.recordGen;
      try {
        await this.session.setRowHeights(done.map((x) => ({ sheet: x.sheet, row: x.row, height: redo ? x.after : x.before })));
      } catch (e) {
        from.push(step);
        this.toast(`${redo ? 'やり直せ' : '元に戻せ'}ませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
        return;
      }
      if (redo || gen === this.recordGen) to.push({ rows: done });
    }
    if (changed) this.toast(`他の人が後から高さを変えた行（${changed} 行）は${redo ? 'やり直し' : '元に戻し'}ませんでした`, 5000);
    else if (!done.length) this.toast(`${redo ? 'やり直せる' : '元に戻せる'}行はありませんでした`, 3000);
  }

  /* ---------- 検索・置換 ---------- */

  private findActions(): FindActions {
    return {
      next: async (r, back) => (await this.findSettle()) ?? this.findNext(r, back),
      all: async (r) => {
        const busy = await this.findSettle();
        return busy ? { rows: [], msg: busy } : this.findList(r);
      },
      replaceOne: (r) => this.replaceOne(r),
      replaceAll: (r) => this.replaceAll(r),
      jump: (h) => this.jumpTo(h),
      closed: () => this.wrap.focus(),
    };
  }

  /**
   * 確定を待っている入力（衝突の確認に 1.5 秒ほどかかる）と元に戻すのが済むまで待つ。
   * 待たないと、画面に出ているだけでまだ書いていない値が探せない。入力中なら探さず、その旨を返す
   */
  private async findSettle(): Promise<string | undefined> {
    if (this.edit) return 'セルの入力を確定してから探してください';
    // 入力中の図形の文字は確定してから探す
    if (this.shapeEdit) this.closeShapeText(true);
    await this.undoChain;
    await this.settled();
    return undefined;
  }

  /** 探すシート（隠しシートは探さない）と、一致する所 */
  private findHits(r: FindRequest): { m: Matcher; hits: FindHit[] } | null {
    const m = compileFind(r);
    if (!m) return null;
    const sheets = r.scope === 'sheet' ? [this.sheet] : this.session.workbook.sheets.filter((s) => !s.hidden);
    const hits = findAll(m, {
      sheets,
      lookIn: r.lookIn,
      shapes: r.shapes,
      shown: (sh, row, col, cell) => displayText(this.session.viewEngine.value(sh, row, col).value, cell.fmt),
      // フィルターで隠している行は探さない（Excel と同じ）
      skipRow: (sh, row) => this.hid(row, sh),
    });
    return { m, hits };
  }

  /** 今いる所（選んでいる図形か、アクティブセル） */
  private findAt(): FindHit {
    return this.selShape ? { sheet: this.sheet.name, shape: this.selShape } : { sheet: this.sheet.name, row: this.sel.row, col: this.sel.col };
  }

  private static readonly NOT_FOUND = '一致するものは見つかりませんでした';
  private static readonly EMPTY = '検索する文字列を入れてください';

  private findNext(r: FindRequest, back: boolean): string {
    if (this.edit) return 'セルの入力を確定してから探してください';
    const f = this.findHits(r);
    if (!f) return Editor.EMPTY;
    const h = nextHit(this.session.workbook, f.hits, this.findAt(), back);
    if (!h) return Editor.NOT_FOUND;
    this.jumpTo(h);
    return `${f.hits.findIndex((x) => sameHit(x, h)) + 1} / ${f.hits.length} 件目`;
  }

  private findList(r: FindRequest): { rows: FindRow[]; msg: string } {
    const f = this.findHits(r);
    if (!f) return { rows: [], msg: Editor.EMPTY };
    const wb = this.session.workbook;
    const rows = f.hits.map((h): FindRow => {
      const sh = wb.sheet(h.sheet)!;
      if (isShapeHit(h)) return { hit: h, sheet: sh.name, where: '図形', text: this.findShape(h.shape, sh.name)?.text ?? '' };
      const cell = sh.get(h.row, h.col);
      const text = r.lookIn === 'values' && cell ? displayText(this.session.viewEngine.value(sh, h.row, h.col).value, cell.fmt) : inputText(cell);
      return { hit: h, sheet: sh.name, where: toAddr(h.row, h.col), text };
    });
    return { rows, msg: rows.length ? `${rows.length} 件見つかりました` : Editor.NOT_FOUND };
  }

  /** 見つかった所へ移る（別のシートなら切り替える） */
  private jumpTo(h: FindHit) {
    if (this.edit) return;
    const sh = this.session.workbook.sheet(h.sheet);
    if (!sh || sh.hidden) return;
    if (sh !== this.sheet) this.useSheet(sh);
    if (isShapeHit(h)) {
      const s = this.findShape(h.shape);
      if (!s) return;
      this.ensureSize(s.to.row, s.to.col);
      const r = this.shapeRect(s);
      const w = this.wrap;
      const vh = w.clientHeight - HEAD_H;
      const vw = w.clientWidth - HEAD_W;
      if (r.y < w.scrollTop || r.y + Math.min(r.h, vh) > w.scrollTop + vh) w.scrollTop = Math.max(0, r.y - 16);
      if (r.x < w.scrollLeft || r.x + Math.min(r.w, vw) > w.scrollLeft + vw) w.scrollLeft = Math.max(0, r.x - 16);
      this.selectShape(h.shape);
      return;
    }
    if (this.selShape) this.selectShape(null);
    this.select(h.row, h.col);
  }

  /** 置換：今いる所が一致していれば置き換えてから次へ。一致していなければ次を探すだけ（Excel と同じ） */
  private async replaceOne(r: FindRequest): Promise<string> {
    if (this.edit || (await this.findSettle())) return 'セルの入力を確定してから置換してください';
    const f = this.findHits(r);
    if (!f) return Editor.EMPTY;
    const at = this.findAt();
    if (!f.hits.some((h) => sameHit(h, at))) return this.findNext(r, false);
    const res = await this.applyReplace(f.m, [at], r.replaceWith);
    if (res.error) return `置換できませんでした: ${res.error}`;
    if (res.locked) return 'このセルは他の人が編集中のため、置換しませんでした';
    if (res.skipped) return 'このセルは時刻を含む日付のため、置換しませんでした（置き換えると時刻が消えます）';
    if (!res.cells && !res.shapes) return '置換したものはありません';
    const again = this.findHits(r)!;
    const h = nextHit(this.session.workbook, again.hits, at);
    if (h) this.jumpTo(h);
    return h ? `1 件を置換しました（残り ${again.hits.length} 件）` : '1 件を置換しました（残りはありません）';
  }

  private async replaceAll(r: FindRequest): Promise<string> {
    if (this.edit || (await this.findSettle())) return 'セルの入力を確定してから置換してください';
    const f = this.findHits(r);
    if (!f) return Editor.EMPTY;
    if (!f.hits.length) return Editor.NOT_FOUND;
    const res = await this.applyReplace(f.m, f.hits, r.replaceWith);
    this.render();
    const n = res.cells + res.shapes;
    let msg = n ? `${n} 件を置換しました` : '置換したものはありません';
    if (res.locked) msg += `（他の人が編集中のセル ${res.locked} 個は置換しませんでした）`;
    if (res.skipped) msg += `（時刻を含む日付のセル ${res.skipped} 個は、置き換えると時刻が消えるので置換しませんでした）`;
    return res.error ? `途中で止まりました: ${res.error}。${msg}` : msg;
  }

  /**
   * 一致した所を置き換えて、セルと図形を1回の Ctrl+Z で戻せるように記録する。
   * セルは数式バーの文字（数式なら =…）を置き換えて入力し直す。他の人が編集中のセルは飛ばす
   */
  private async applyReplace(m: Matcher, hits: FindHit[], to: string) {
    await this.undoChain;
    const wb = this.session.workbook;
    const cellHits = hits.filter((h): h is { sheet: string; row: number; col: number } => !isShapeHit(h));
    const poss = cellHits.map((h) => ({ sheet: wb.sheet(h.sheet)!.name, row: h.row, col: h.col }));
    await Promise.all(poss.map((p) => this.finishing.get(cellKey(p))?.catch(() => {})));
    const items: CellInput[] = [];
    let locked = 0;
    let skipped = 0;
    for (const pos of poss) {
      const next = replaceInput(wb.sheet(pos.sheet)?.get(pos.row, pos.col), m, to);
      if (next === undefined) continue;
      if (next === 'skip') {
        skipped++;
        continue;
      }
      if (this.session.lockedBy(pos)) {
        locked++;
        continue;
      }
      items.push({ pos, input: next });
    }
    // 図形はシートごとにまとめる
    const shapeBySheet = new Map<string, { before: Shape; after: Shape }[]>();
    for (const h of hits) {
      if (!isShapeHit(h)) continue;
      const sheet = wb.sheet(h.sheet)!.name;
      const s = this.findShape(h.shape, sheet);
      if (!s) continue;
      const text = m.replace(s.text, to);
      if (text === s.text) continue;
      if (this.shapeEdit?.id === s.id) this.closeShapeText(false);
      shapeBySheet.set(sheet, [...(shapeBySheet.get(sheet) ?? []), { before: cloneShape(s)!, after: { ...cloneShape(s)!, text } }]);
    }
    const steps: Step[] = [];
    let cells = 0;
    let shapes = 0;
    let error: string | undefined;
    try {
      await this.track(async () => {
        if (items.length) {
          const was = items.map((it) => this.snap(it.pos));
          await this.session.commitMany(items);
          const ch = items.map((it, i) => ({ pos: it.pos, before: was[i], after: this.snap(it.pos) })).filter((x) => snapKey(x.before) !== snapKey(x.after));
          if (ch.length) steps.push(ch);
          cells = ch.length;
        }
        for (const [sheet, list] of shapeBySheet) {
          await this.session.setShapes(list.map((x) => ({ sheet, id: x.after.id, shape: cloneShape(x.after) })));
          steps.push({ shapeSheet: sheet, shapes: list.map((x) => ({ id: x.after.id, before: x.before, after: cloneShape(x.after) })) });
          shapes += list.length;
        }
      });
    } catch (e) {
      error = e instanceof Error ? e.message : String(e);
    } finally {
      // 途中で失敗しても、書けた分は元に戻せるようにする
      if (steps.length === 1) this.recordStep(steps[0]);
      else if (steps.length > 1) this.recordStep({ group: steps });
      this.refreshBar();
    }
    return { cells, shapes, locked, skipped, error };
  }

  /* ---------- 図形（追加・選択・移動・大きさ・文字・書式・削除） ---------- */

  /** id の図形。sheet を省けば今のシート */
  private findShape(id: string, sheet?: string): Shape | undefined {
    const sh = sheet ? this.session.workbook.sheet(sheet) : this.sheet;
    return sh?.shapes.find((s) => s.id === id);
  }

  /** アンカーの位置（見出しを除いた位置のピクセル）。ずれはセルの大きさまでにする（隠した行・狭い列でも外へはみ出さない） */
  private anchorPx(a: ShapeAnchor) {
    const x0 = this.xOf(a.col);
    const y0 = this.yOf(a.row);
    return {
      x: x0 + Math.min(a.dx / EMU_PER_PX, this.xOf(a.col + 1) - x0),
      y: y0 + Math.min(a.dy / EMU_PER_PX, this.yOf(a.row + 1) - y0),
    };
  }

  /** 図形の位置と大きさ（見出しを除いた位置のピクセル） */
  private shapeRect(s: Shape) {
    const a = this.anchorPx(s.from);
    const b = this.anchorPx(s.to);
    return { x: Math.round(a.x), y: Math.round(a.y), w: Math.max(1, Math.round(b.x - a.x)), h: Math.max(1, Math.round(b.y - a.y)) };
  }

  /** ピクセルの位置（見出しを除いた位置）を、セルとそこからのずれにする。shapeRect の逆 */
  private toAnchor(x: number, y: number): ShapeAnchor {
    x = Math.max(0, Math.round(x));
    y = Math.max(0, Math.round(y));
    const endX = this.colX[this.nCols];
    const endY = this.rowY[this.nRows];
    const col = x >= endX ? Math.min(MAX_COL, this.nCols + 1 + Math.floor((x - endX) / DEFAULT_W)) : this.colAt(x);
    const row = y >= endY ? Math.min(MAX_ROW, this.nRows + 1 + Math.floor((y - endY) / ROW_H)) : this.rowAt(y);
    return { row, col, dx: Math.max(0, (x - this.xOf(col)) * EMU_PER_PX), dy: Math.max(0, (y - this.yOf(row)) * EMU_PER_PX) };
  }

  /** マウスの位置（見出しを除いた表の上の位置。表の左上より外は 0） */
  private gridPoint(e: MouseEvent) {
    const rect = this.wrap.getBoundingClientRect();
    return {
      x: Math.max(0, Math.round(this.toX(e.clientX - rect.left - HEAD_W))),
      y: Math.max(0, Math.round(this.toY(e.clientY - rect.top - HEAD_H))),
    };
  }

  /** 図形を選ぶ（null で外す）。選んでいる間はツールバーが図形の書式を変える */
  private selectShape(id: string | null) {
    if (this.shapeEdit && this.shapeEdit.id !== id) this.closeShapeText(true);
    this.selShape = id;
    this.render();
    this.refreshTools();
  }

  /** 挿入する図形を選ぶ（null でやめる）。選んでいる間は、表の上を押した所から描く */
  private setInserting(kind: ShapeKind | null) {
    this.inserting = kind;
    if (!this.fmtBar) return;
    this.wrap.classList.toggle('inserting', !!kind);
    this.fmtBar.querySelector('.shape-insert')?.classList.toggle('on', !!kind);
    this.shapeMenu.hidden = true;
  }

  /** 図形を変えて、元に戻せるように記録する（before が null は追加、after が null は削除） */
  private async changeShapes(items: { before: Shape | null; after: Shape | null }[], sheet = this.sheet.name) {
    const ch = items.filter((i) => shapeKeyOf(i.before) !== shapeKeyOf(i.after));
    if (!ch.length) return;
    try {
      await this.track(async () => {
        await this.session.setShapes(ch.map((i) => ({ sheet, id: (i.after ?? i.before)!.id, shape: cloneShape(i.after) })));
        this.recordStep({ shapeSheet: sheet, shapes: ch.map((i) => ({ id: (i.after ?? i.before)!.id, before: cloneShape(i.before), after: cloneShape(i.after) })) });
      });
    } catch (e) {
      this.toast(`図形を変えられませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
    }
  }

  /** 図形の移動（hx・hy が無いとき）と、持ち手での大きさの変更。離したときに1回だけ書く */
  private startShapeDrag(id: string, e: MouseEvent, hx?: number, hy?: number) {
    const s = this.findShape(id);
    if (!s) return;
    const r0 = this.shapeRect(s);
    const p0 = this.gridPoint(e);
    let moved = false;
    const move = (ev: MouseEvent) => {
      const p = this.gridPoint(ev);
      const dx = p.x - p0.x;
      const dy = p.y - p0.y;
      // 少し動かしただけ（クリックのぶれ）では動かさない
      if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return;
      moved = true;
      let x1 = r0.x;
      let y1 = r0.y;
      let x2 = r0.x + r0.w;
      let y2 = r0.y + r0.h;
      if (hx === undefined || hy === undefined) {
        // Shift を押していれば、横か縦のまっすぐにだけ動かす（Excel と同じ）
        const straight = ev.shiftKey;
        const mx = straight && Math.abs(dy) > Math.abs(dx) ? 0 : Math.max(-x1, dx);
        const my = straight && Math.abs(dx) >= Math.abs(dy) ? 0 : Math.max(-y1, dy);
        x1 += mx;
        x2 += mx;
        y1 += my;
        y2 += my;
      } else {
        if (hx === 0) x1 = Math.max(0, Math.min(x1 + dx, x2 - SHAPE_MIN_PX));
        if (hx === 100) x2 = Math.max(x2 + dx, x1 + SHAPE_MIN_PX);
        if (hy === 0) y1 = Math.max(0, Math.min(y1 + dy, y2 - SHAPE_MIN_PX));
        if (hy === 100) y2 = Math.max(y2 + dy, y1 + SHAPE_MIN_PX);
      }
      const rect = { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
      // Ctrl を押しながら動かすと複製になる（元の図形はそのまま。離したときに Ctrl を押していれば複製）
      dup = hx === undefined && (ev.ctrlKey || ev.metaKey);
      this.shapeDrag = dup ? { id: DUP_DRAFT_ID, rect, draft: { ...cloneShape(s)!, id: DUP_DRAFT_ID } } : { id, rect };
      this.render();
    };
    let dup = false;
    const up = (ev: MouseEvent) => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      const d = this.shapeDrag;
      this.shapeDrag = null;
      if (!moved || !d) return;
      const cur = this.findShape(id);
      if (!cur) {
        this.render();
        return;
      }
      const { x, y, w, h } = d.rect;
      if (dup && (ev.ctrlKey || ev.metaKey)) {
        void this.addShapeCopy(shapeForOp(cur), d.rect);
        return;
      }
      void this.changeShapes([{ before: cur, after: { ...cloneShape(cur)!, from: this.toAnchor(x, y), to: this.toAnchor(x + w, y + h) } }]).then(() => this.render());
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  /** 挿入する図形を、押した所からドラッグした所まで描く。クリックだけなら標準の大きさで置く */
  private startDrawShape(kind: ShapeKind, e: MouseEvent) {
    const p0 = this.gridPoint(e);
    let id = newShapeId();
    while (this.findShape(id)) id = newShapeId();
    const none = { row: 1, col: 1, dx: 0, dy: 0 };
    // 新しい図形の見た目（Excel の既定のテーマの図形に合わせた）
    const draft: Shape = { id, kind, from: none, to: none, fill: '#4472c4', line: '#2f528f', text: '', textColor: '#ffffff' };
    let rect = { x: p0.x, y: p0.y, w: 0, h: 0 };
    const move = (ev: MouseEvent) => {
      const p = this.gridPoint(ev);
      rect = { x: Math.min(p0.x, p.x), y: Math.min(p0.y, p.y), w: Math.abs(p.x - p0.x), h: Math.abs(p.y - p0.y) };
      this.shapeDrag = { id, rect, draft };
      this.render();
    };
    const up = async () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      this.shapeDrag = null;
      this.setInserting(null);
      if (rect.w < 3 && rect.h < 3) rect = { x: p0.x, y: p0.y, w: SHAPE_DEFAULT_PX, h: SHAPE_DEFAULT_PX };
      rect.w = Math.max(SHAPE_MIN_PX, rect.w);
      rect.h = Math.max(SHAPE_MIN_PX, rect.h);
      const shape: Shape = { ...draft, from: this.toAnchor(rect.x, rect.y), to: this.toAnchor(rect.x + rect.w, rect.y + rect.h) };
      await this.changeShapes([{ before: null, after: shape }]);
      if (this.findShape(id)) this.selectShape(id);
      else this.render();
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  /** コピーした図形を、同じ大きさで rect の位置に足して選ぶ（貼り付け・Ctrl+D・Ctrl+ドラッグ） */
  private async addShapeCopy(src: Omit<Shape, 'id' | 'raw' | 'rawSig'>, rect: { x: number; y: number; w: number; h: number }) {
    if (this.shapeEdit) this.closeShapeText(true);
    let id = newShapeId();
    while (this.findShape(id)) id = newShapeId();
    const x = Math.max(0, Math.round(rect.x));
    const y = Math.max(0, Math.round(rect.y));
    const shape = cleanShape({ ...src, from: this.toAnchor(x, y), to: this.toAnchor(x + rect.w, y + rect.h) }, id);
    if (!shape) return null;
    await this.changeShapes([{ before: null, after: shape }]);
    if (this.findShape(id)) {
      this.selectShape(id);
      return id;
    }
    this.render();
    return null;
  }

  /** クリップボードの図形の見分け（JSON で受け取ったものと手元の記録が同じ形になるように、clipShape を通してから比べる） */
  private clipSig(d: ShapeClipData) {
    return JSON.stringify(this.clipShape(JSON.stringify(d), null));
  }

  /** 選んでいる図形をクリップボードへ入れる（文字は他のアプリへ貼れるように text/plain にも入れる） */
  private copyShape(e: ClipboardEvent) {
    const s = this.selShape ? this.findShape(this.selShape) : undefined;
    e.preventDefault();
    if (!s) return;
    const data: ShapeClipData = { shape: shapeForOp(s), rect: this.shapeRect(s) };
    e.clipboardData?.setData('text/plain', s.text);
    e.clipboardData?.setData(SHAPE_MIME, JSON.stringify(data));
    this.shapeClip = { text: s.text, data };
    this.pasteRun = { sig: this.clipSig(data), n: 0, ids: new Set([s.id]) };
    // セルのコピーの記録は捨てる（後で同じ文字を貼ったとき、セルの書式を付けないように）
    this.clip = null;
  }

  /** Ctrl+X：図形を選んでいれば、コピーして消す（セルの切り取りは今までどおり扱わない） */
  private onCutShape(e: ClipboardEvent) {
    if (this.edit || this.shapeEdit || !this.selShape) return;
    const s = this.findShape(this.selShape);
    this.copyShape(e);
    if (s) void this.changeShapes([{ before: s, after: null }]);
  }

  /** 貼り付けで受け取ったものが図形なら、その中身を返す */
  private clipShape(json: string, text: string | null): ShapeClipData | null {
    if (json) {
      try {
        const o = JSON.parse(json);
        const r = o?.rect;
        const ok = (v: unknown) => typeof v === 'number' && Number.isFinite(v);
        const shape = cleanShape(o?.shape, 'clip');
        if (shape && r && ok(r.x) && ok(r.y) && ok(r.w) && ok(r.h) && r.w > 0 && r.h > 0) {
          const { id: _id, ...rest } = shape;
          return { shape: rest, rect: { x: r.x, y: r.y, w: Math.min(r.w, 100000), h: Math.min(r.h, 100000) } };
        }
      } catch {
        // 読めなければ図形ではない
      }
      return null;
    }
    // 独自の形式が届かないブラウザでは、コピーしたときの文字と同じなら図形とみなす
    if (this.shapeClip && text != null && this.shapeClip.text.replace(/\r/g, '') === text.replace(/\r/g, '')) return this.shapeClip.data;
    return null;
  }

  /**
   * 図形を貼る。置き場所は Excel で測った決まりに合わせる（scripts/excel-compat/measure-shape-paste.ps1、12/16）。
   * - セルを選んでいれば、選んだ範囲の左上のセルの左上へ（回数は数えない）
   * - コピー元か、そこから貼った図形を選んでいれば、コピー元から 12pt（16px）× 貼った回数だけ右下へ（元が画面の外でも同じ）
   * - 関係ない図形を選んでいれば、その図形の左上へ
   */
  private async pasteShape(c: ShapeClipData) {
    const sig = this.clipSig(c);
    if (this.pasteRun?.sig !== sig) this.pasteRun = { sig, n: 0, ids: new Set() };
    const run = this.pasteRun;
    const sel = this.selShape ? this.findShape(this.selShape) : undefined;
    if (!sel) {
      const g = this.range();
      await this.addShapeCopy(c.shape, { ...c.rect, x: this.xOf(g.c1), y: this.yOf(g.r1) });
      return;
    }
    const sr = this.shapeRect(sel);
    // 別のタブでコピーしたものは id を知らないので、コピー元と同じ位置の図形もコピー元とみなす
    const own = run.ids.has(sel.id) || (sr.x === c.rect.x && sr.y === c.rect.y);
    if (!own) {
      await this.addShapeCopy(c.shape, { ...c.rect, x: sr.x, y: sr.y });
      return;
    }
    run.n++;
    const id = await this.addShapeCopy(c.shape, { ...c.rect, x: c.rect.x + SHAPE_DUP_PX * run.n, y: c.rect.y + SHAPE_DUP_PX * run.n });
    if (id) run.ids.add(id);
  }

  /** 図形を選んでいるときのキー。処理したら true（セルへは渡さない） */
  private onShapeKey(e: KeyboardEvent): boolean {
    const s = this.selShape ? this.findShape(this.selShape) : undefined;
    if (!s) {
      this.selectShape(null);
      return false;
    }
    if (e.ctrlKey || e.metaKey) {
      const k = e.key.toLowerCase();
      // 元に戻す・やり直す・保存はそのまま。それ以外（太字など）はセルに使わない
      if (k === 'z' || k === 'y' || k === 's') return false;
      // 検索・置換はセルのときと同じく開く
      if ((k === 'f' || k === 'h') && !e.shiftKey && !e.altKey) return false;
      // コピー・切り取り・貼り付けは、ブラウザの copy・cut・paste に任せる（onCopy・onCutShape・onPaste が図形を扱う）
      if (k === 'c' || k === 'x' || k === 'v') return true;
      e.preventDefault();
      // Ctrl+D：少しずらした所に複製する（Excel と同じ）
      if (k === 'd' && !e.shiftKey && !e.altKey) {
        const r = this.shapeRect(s);
        void this.addShapeCopy(shapeForOp(s), { ...r, x: r.x + SHAPE_DUP_PX, y: r.y + SHAPE_DUP_PX });
      }
      return true;
    }
    if (e.altKey) return true;
    const arrows: Record<string, [number, number]> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
    if (arrows[e.key]) {
      e.preventDefault();
      const [ax, ay] = arrows[e.key];
      const r = this.shapeRect(s);
      const x = Math.max(0, r.x + ax);
      const y = Math.max(0, r.y + ay);
      if (x !== r.x || y !== r.y) void this.changeShapes([{ before: s, after: { ...cloneShape(s)!, from: this.toAnchor(x, y), to: this.toAnchor(x + r.w, y + r.h) } }]);
      return true;
    }
    switch (e.key) {
      case 'Escape':
        e.preventDefault();
        this.selectShape(null);
        return true;
      case 'Delete':
      case 'Backspace':
        e.preventDefault();
        void this.changeShapes([{ before: s, after: null }]);
        return true;
      case 'Enter':
      case 'F2':
        e.preventDefault();
        this.openShapeText(null);
        return true;
      case 'Tab': {
        // 同じシートの次（Shift なら前）の図形を選ぶ
        e.preventDefault();
        const list = this.sheet.shapes;
        const i = list.findIndex((x) => x.id === s.id);
        const next = list[(i + (e.shiftKey ? list.length - 1 : 1)) % list.length];
        if (next) this.selectShape(next.id);
        return true;
      }
    }
    if (e.key.length === 1) {
      e.preventDefault();
      this.openShapeText(e.key);
      return true;
    }
    // 日本語入力の開始（keydown では文字が取れない）
    if (e.key === 'Process' || e.isComposing) {
      this.openShapeText('');
      return true;
    }
    return true;
  }

  /** 選んでいる図形の文字を入力する。initial が null なら今の文字のまま、文字なら末尾に足して始める */
  private openShapeText(initial: string | null) {
    const s = this.selShape ? this.findShape(this.selShape) : undefined;
    if (!s || this.shapeEdit) return;
    const box = document.createElement('div');
    box.className = 'shape-edit';
    box.dataset.test = 'shape-edit';
    const el = document.createElement('div');
    el.className = 'shape-edit-text';
    el.contentEditable = 'plaintext-only';
    el.spellcheck = false;
    el.textContent = s.text + (initial ?? '');
    box.appendChild(el);
    this.layer.appendChild(box);
    this.shapeEdit = { id: s.id, sheet: this.sheet.name, el, box };
    el.addEventListener('keydown', (e) => {
      // Ctrl+S は保存へ通す（保存の前に確定する）。それ以外は表のキー操作に渡さない
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') return;
      e.stopPropagation();
      if (e.key === 'Escape' && !e.isComposing) {
        e.preventDefault();
        this.closeShapeText(true);
        this.wrap.focus();
      }
    });
    el.addEventListener('blur', () => this.closeShapeText(true));
    this.placeShapeText();
    this.render();
    el.focus();
    // カーソルを末尾へ
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(false);
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(range);
  }

  /** 文字の入力欄を、図形の位置・文字の書式に合わせる */
  private placeShapeText() {
    const ed = this.shapeEdit;
    if (!ed) return;
    const s = this.findShape(ed.id, ed.sheet);
    const show = !!s && ed.sheet === this.sheet.name;
    ed.box.hidden = !show;
    if (!s || !show) return;
    const d = this.shapeRect(s);
    const st = ed.box.style;
    st.left = `${HEAD_W + this.layerX(d.x)}px`;
    st.top = `${HEAD_H + this.layerY(d.y)}px`;
    st.width = `${d.w}px`;
    st.height = `${d.h}px`;
    st.justifyContent = s.vAlign === 'ctr' ? 'center' : s.vAlign === 'b' ? 'flex-end' : 'flex-start';
    st.textAlign = s.align === 'ctr' ? 'center' : s.align === 'r' ? 'right' : 'left';
    st.color = s.textColor ?? '#000000';
    st.fontSize = `${ptToPx(s.textSize ?? 11)}px`;
  }

  /** 図形の文字の入力を終える（commit なら入力した文字にする） */
  private closeShapeText(commit: boolean) {
    const ed = this.shapeEdit;
    if (!ed) return;
    this.shapeEdit = null;
    const text = (ed.el.textContent ?? '').replace(/\r\n?/g, '\n').slice(0, 32767);
    ed.box.remove();
    const s = this.findShape(ed.id, ed.sheet);
    if (commit && s && s.text !== text) void this.changeShapes([{ before: s, after: { ...cloneShape(s)!, text } }], ed.sheet).then(() => this.render());
    this.render();
  }

  /** ツールバーの書式を、選んでいる図形に使う（塗り・枠線・文字の色・大きさ・横の配置） */
  private async styleShape(patch: Record<string, unknown>) {
    if (this.shapeEdit) this.closeShapeText(true);
    await this.settled();
    const s = this.selShape ? this.findShape(this.selShape) : undefined;
    if (!s) return;
    const next = cloneShape(s)!;
    const color = (v: unknown) => (typeof v === 'string' && /^#[0-9a-fA-F]{6}$/.test(v) ? v.toLowerCase() : null);
    let other = false;
    for (const [k, v] of Object.entries(patch)) {
      if (k === 'fill') next.fill = color(v);
      else if (k === 'line') next.line = color(v);
      else if (k === 'color') {
        const c = color(v);
        if (c) next.textColor = c;
        else delete next.textColor;
      } else if (k === 'size' && typeof v === 'number') next.textSize = v;
      else if (k === 'h') {
        const a = v === 'center' ? 'ctr' : v === 'right' ? 'r' : v === 'left' ? 'l' : undefined;
        if (a) next.align = a;
        else delete next.align;
      } else other = true;
    }
    if (other) {
      this.toast('図形に使える書式は、塗りつぶし・枠線・フォントの色・フォント サイズ・横の配置だけです', 4000);
      this.refreshTools();
      return;
    }
    await this.changeShapes([{ before: s, after: next }]);
    this.refreshTools();
  }

  /** 図形の変更を元に戻す・やり直す。自分の後に他の人が変えた図形は戻さない */
  private async undoShapes(step: ShapeStep, redo: boolean, from: Step[], to: Step[]) {
    const sheet = step.shapeSheet;
    const done: ShapeStep['shapes'] = [];
    let changed = 0;
    for (const x of step.shapes) {
      const exp = redo ? x.before : x.after;
      if (shapeKeyOf(this.findShape(x.id, sheet)) === shapeKeyOf(exp)) done.push(x);
      else changed++;
    }
    if (done.length) {
      if (this.shapeEdit && done.some((x) => x.id === this.shapeEdit!.id)) this.closeShapeText(false);
      const gen = this.recordGen;
      try {
        await this.session.setShapes(done.map((x) => ({ sheet, id: x.id, shape: cloneShape(redo ? x.after : x.before) })));
      } catch (e) {
        from.push(step);
        this.toast(`${redo ? 'やり直せ' : '元に戻せ'}ませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
        return;
      }
      if (redo || gen === this.recordGen) to.push({ shapeSheet: sheet, shapes: done });
      // 戻した図形を選ぶ（Excel と同じ）
      const back = done.map((x) => (redo ? x.after : x.before)).find(Boolean);
      if (back && sheet === this.sheet.name && this.findShape(back.id)) this.selectShape(back.id);
    }
    if (changed) this.toast(`他の人が後から変えた図形（${changed} 個）は${redo ? 'やり直し' : '元に戻し'}ませんでした`, 5000);
    else if (!done.length) this.toast(`${redo ? 'やり直せる' : '元に戻せる'}図形はありませんでした`, 3000);
  }

  /** 入力規則の変更を元に戻す・やり直す。自分の後に他の人が変えた規則は戻さない */
  private async undoRules(step: RuleStep, redo: boolean, from: Step[], to: Step[]) {
    const sheet = step.ruleSheet;
    const list = this.session.workbook.sheet(sheet)?.validations ?? [];
    const now = (id: string) => list.find((v) => v.id === id) ?? null;
    const done: RuleStep['rules'] = [];
    let changed = 0;
    for (const x of step.rules) {
      if (ruleFullSig(now(x.id)) === ruleFullSig(redo ? x.before : x.after)) done.push(x);
      else changed++;
    }
    if (done.length) {
      const gen = this.recordGen;
      try {
        await this.session.setValidations(done.map((x) => ({ sheet, vid: x.id, rule: cloneRule(redo ? x.after : x.before) })));
      } catch (e) {
        from.push(step);
        this.toast(`${redo ? 'やり直せ' : '元に戻せ'}ませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
        return;
      }
      if (redo || gen === this.recordGen) to.push({ ruleSheet: sheet, rules: done });
    }
    if (changed) this.toast(`他の人が後から変えた入力規則（${changed} 個）は${redo ? 'やり直し' : '元に戻し'}ませんでした`, 5000);
    else if (!done.length) this.toast(`${redo ? 'やり直せる' : '元に戻せる'}入力規則はありませんでした`, 3000);
  }

  /* ---------- 入力規則（プルダウン） ---------- */

  /** セルにかかっているリストの規則（無ければ undefined） */
  private listRule(row = this.sel.row, col = this.sel.col, sheet: Sheet = this.sheet): Validation | undefined {
    if (!sheet.validations.length) return undefined;
    const v = ruleAt(sheet.validations, row, col);
    return v?.type === 'list' ? v : undefined;
  }

  /** リストの項目（式で決まるリストなど、読めなければ null） */
  private listOf(v: Validation, sheet: Sheet, limit?: number): string[] | null {
    const wb = this.session.workbook;
    const engine = this.session.viewEngine;
    return listItems(
      v,
      sheet.name,
      (name, r, c) => {
        const sh = wb.sheet(name);
        const cell = sh?.get(r, c);
        return sh && cell ? displayText(engine.value(sh, r, c).value, cell.fmt) : '';
      },
      (name) => {
        const sh = wb.sheet(name);
        return sh ? { maxRow: sh.maxRow, maxCol: sh.maxCol } : undefined;
      },
      limit,
    );
  }

  /** 一覧に無い値を止める規則のセルに、この値を書けるか（空・数式・読めないリストは通す） */
  private listAllows(pos: CellPos, value: string): boolean {
    const sh = this.session.workbook.sheet(pos.sheet);
    const v = sh && this.listRule(pos.row, pos.col, sh);
    if (!sh || !v?.strict || value.trim() === '' || value.startsWith('=')) return true;
    // 判定では一覧の表示の上限を付けない（マスタが多くても後ろの値を入力できるように）
    const items = this.listOf(v, sh, Infinity);
    if (!items) return true;
    const t = value.startsWith("'") ? value.slice(1) : value;
    const low = t.trim().toLowerCase();
    // 大文字・小文字は区別しない（私の推論：Excel の確かめはしていない）。数は値で比べる（「1,000」と「1000」）
    const num = (s: string) => {
      const p = parseInput(s);
      return typeof p.v === 'number' ? p.v : null;
    };
    const n = value.startsWith("'") ? null : num(t);
    return items.some((it) => it.trim().toLowerCase() === low || (n !== null && num(it) === n));
  }

  /** 選んでいるセルのリストを開く（もう一度押したら閉じる） */
  private openListMenu() {
    const m = this.dvMenu;
    if (!m.hidden) {
      m.hidden = true;
      this.wrap.focus();
      return;
    }
    if (this.edit || this.selShape) return;
    const v = this.listRule();
    if (!v) return;
    const items = this.listOf(v, this.sheet);
    if (!items) {
      this.toast('この一覧は式で決まるため、ここでは表示できません', 4000);
      return;
    }
    if (!items.length) {
      this.toast('一覧の項目がありません（元の範囲が空です）', 4000);
      return;
    }
    const pos = this.pos();
    const cur = this.shownText(pos.row, pos.col);
    let at = Math.max(0, items.indexOf(cur));
    m.innerHTML = items.map((it, i) => `<div class="dv-item${i === at ? ' on' : ''}" data-i="${i}" data-test="dv-item">${it === '' ? '&nbsp;' : esc(it)}</div>`).join('');
    const close = () => {
      m.hidden = true;
      this.wrap.focus();
    };
    const pick = (i: number) => {
      close();
      const it = items[i];
      if (it === undefined) return;
      // 「=」「'」で始まる項目は文字として入れる
      void this.quickSet(pos, /^[='']/.test(it) ? `'${it}` : it).then(() => this.render());
    };
    const mark = (i: number) => {
      at = Math.max(0, Math.min(items.length - 1, i));
      for (const d of m.querySelectorAll<HTMLElement>('.dv-item')) d.classList.toggle('on', Number(d.dataset.i) === at);
      m.querySelector<HTMLElement>(`.dv-item[data-i="${at}"]`)?.scrollIntoView({ block: 'nearest' });
    };
    m.onmousedown = (e) => e.preventDefault();
    m.onclick = (e) => {
      const d = (e.target as HTMLElement).closest<HTMLElement>('.dv-item');
      if (d) pick(Number(d.dataset.i));
    };
    m.onkeydown = (e) => {
      e.stopPropagation();
      if (e.key === 'Escape' || e.key === 'Tab') close();
      else if (e.key === 'Enter') pick(at);
      else if (e.key === 'ArrowDown') mark(at + 1);
      else if (e.key === 'ArrowUp') {
        if (e.altKey) close();
        else mark(at - 1);
      } else if (e.key === 'PageDown') mark(at + 10);
      else if (e.key === 'PageUp') mark(at - 10);
      else if (e.key === 'Home') mark(0);
      else if (e.key === 'End') mark(items.length - 1);
      else return;
      e.preventDefault();
    };
    // セルの下に、セルの左端に揃えて出す
    const mg = this.mergeAt(pos.row, pos.col);
    const host = (m.parentElement ?? this.el).getBoundingClientRect();
    const wr = this.wrap.getBoundingClientRect();
    const col = mg?.c1 ?? pos.col;
    const x = wr.left - host.left + HEAD_W + this.layerX(this.colX[col - 1]) - this.wrap.scrollLeft;
    const last = mg?.r2 ?? pos.row;
    const y = wr.top - host.top + HEAD_H + this.layerY(this.yOf(last)) + (this.yOf(last + 1) - this.yOf(last)) - this.wrap.scrollTop;
    const w = (mg ? this.colX[mg.c2] : this.colX[col]) - this.colX[col - 1];
    m.style.minWidth = `${Math.max(80, w + 18)}px`;
    m.hidden = false;
    m.style.left = `${Math.max(4, Math.min(x, host.width - m.offsetWidth - 4))}px`;
    m.style.top = `${y + 1}px`;
    m.focus();
    mark(at);
  }

  /** 選んでいる範囲に入力規則（リスト）を付ける・外すダイアログ */
  private async editValidation() {
    if (this.selShape) return;
    if (this.edit) await this.finishEdit(true);
    const g = this.range();
    const sheet = this.sheet;
    const cur = ruleIn(sheet.validations, g);
    const target = rangeText(g);
    const ans = await editRule(target, cur, this.session.workbook.sheets.map((s) => s.name), sheet.name);
    this.wrap.focus();
    if (!ans || this.sheet !== sheet) return;
    const changes = rulesForRange(sheet.validations, g, ans === 'clear' ? null : ans);
    const rules = changes
      .map((c) => ({ id: c.id, before: cloneRule(sheet.validations.find((v) => v.id === c.id)), after: cloneRule(c.rule) }))
      .filter((x) => ruleFullSig(x.before) !== ruleFullSig(x.after));
    if (!rules.length) return;
    try {
      await this.track(async () => {
        await this.session.setValidations(rules.map((x) => ({ sheet: sheet.name, vid: x.id, rule: cloneRule(x.after) })));
        this.recordStep({ ruleSheet: sheet.name, rules });
      });
    } catch (e) {
      this.toast(`入力規則を変えられませんでした: ${e instanceof Error ? e.message : String(e)}`, 5000);
      return;
    }
    this.toast(ans === 'clear' ? `${target} の入力規則を外しました` : `${target} に入力規則を付けました`, 3000);
  }

  /** 範囲の中身を消す（表示形式は残す。Excel の Delete と同じ） */
  private async clearRange() {
    if (!this.isMulti()) {
      await this.quickSet(this.pos(), '');
      return;
    }
    const g = this.range();
    const items: CellInput[] = [];
    for (const [r, c, cell] of this.sheet.entries()) {
      if (r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2 || (cell.v === null && !cell.f) || this.hid(r)) continue;
      items.push({ pos: this.pos(r, c), input: '' });
    }
    const skipped = await this.quickSetMany(items);
    if (skipped) this.toast(`編集中のセル ${skipped} 個は消しませんでした`);
  }

  private async onPaste(e: ClipboardEvent) {
    if (this.edit || this.shapeEdit) return;
    const text = e.clipboardData?.getData('text/plain');
    // 図形をコピーしてあれば、図形を貼る（他のタブでコピーした図形も、ブラウザの独自の形式で受け取る）
    const shape = this.clipShape(e.clipboardData?.getData(SHAPE_MIME) ?? '', text ?? null);
    if (shape) {
      e.preventDefault();
      await this.pasteShape(shape);
      return;
    }
    if (this.selShape) {
      // 図形を選んでいる間は、セルへ貼らない
      e.preventDefault();
      return;
    }
    if (text == null) return;
    e.preventDefault();
    const mode = this.pasteMode;
    this.pasteMode = 'all';
    await this.pasteCells(text, mode);
  }

  /** セルへ貼る。text がこのツールでコピーしたものなら、数式・表示形式・書式も mode に合わせて貼る */
  private async pasteCells(text: string, mode: PasteMode) {
    // 待つ間に選択が動いても、貼り付けを押したときの所へ貼る
    const g = this.range();
    const sheet = this.sheet;
    await this.idle();
    if (this.sheet !== sheet) return void this.toast('シートが切り替わったため、貼り付けませんでした');
    if (!this.clip && this.movedText !== null && this.movedText === text.replace(/\r/g, '')) return void this.toast('切り取ったセルは、もう貼り付けました', 3000);
    // Windows では改行が \r\n に変わることがある
    let clip = this.clip && this.clip.text.replace(/\r/g, '') === text.replace(/\r/g, '') ? this.clip : null;
    if (clip?.cut && clip.from) {
      if (mode === 'all') return this.moveCells(clip, g);
      this.toast('切り取ったセルは、形を選んだ貼り付けができません（コピーしてから行ってください）', 5000);
      return;
    }
    let rows = parseTsv(text);
    if (mode === 'transpose' && clip) {
      const turn = <T>(m: T[][]): T[][] => (m[0] ?? []).map((_, j) => m.map((l) => l[j]));
      // 数式は向きを変えると参照が合わなくなるので、値にして貼る
      const cells = clip.cells.map((l, i) => l.map((c, j): Cell | undefined => c && { v: clip!.vals[i][j], ...(c.fmt ? { fmt: c.fmt } : {}) }));
      clip = { ...clip, cells: turn(cells), styles: turn(clip.styles), vals: turn(clip.vals), rows: undefined };
      rows = turn(rows);
    }
    const items: CellInput[] = [];
    const inMerge = (r: number, c: number) => this.inMergeTail(r, c);
    // i, j はコピーした範囲の中の位置。書式もコピー元に合わせる
    const put = (r: number, c: number, plain: string, i: number, j: number) => {
      if (!clip) return items.push({ pos: this.pos(r, c), input: plain });
      const src = clip.cells[i]?.[j];
      const hereFmt = this.sheet.fmt(r, c) ?? 'General';
      if (mode === 'values') return items.push({ pos: this.pos(r, c), input: cellToInput({ v: clip.vals[i]?.[j] ?? null }), fmt: hereFmt });
      const o = copyCell(src, r - (clip.rows?.[i] ?? clip.r1 + i), c - (clip.c1 + j));
      if (mode === 'formulas') return items.push({ pos: this.pos(r, c), input: o.input, fmt: hereFmt });
      const style = diffStyle(this.sheet.style(r, c), clip.styles[i]?.[j]);
      if (mode === 'formats') return items.push({ pos: this.pos(r, c), fmt: src?.fmt ?? 'General', ...(style ? { style } : {}) });
      items.push({ pos: this.pos(r, c), input: o.input, fmt: o.fmt ?? 'General', ...(style ? { style } : {}) });
    };
    // 選んでいる範囲がコピーした大きさの倍数なら、繰り返して貼る。そうでなければ範囲の左上から1回だけ貼る
    const h = rows.length;
    const w = Math.max(...rows.map((r) => r.length));
    const [sh, sw] = [g.r2 - g.r1 + 1, g.c2 - g.c1 + 1];
    const tile = (sh > 1 || sw > 1) && sh % h === 0 && sw % w === 0;
    const r2 = Math.min(MAX_ROW, tile ? g.r2 : g.r1 + h - 1);
    const c2 = Math.min(MAX_COL, tile ? g.c2 : g.c1 + w - 1);
    if (tile && sh * sw > FILL_LIMIT && (sh > h || sw > w)) {
      this.toast(`選んでいる範囲が広すぎるため貼り付けませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    for (let r = g.r1; r <= r2; r++) {
      const i = (r - g.r1) % h;
      for (let c = g.c1; c <= c2; c++) {
        const j = (c - g.c1) % w;
        if (j < rows[i].length && !inMerge(r, c)) put(r, c, rows[i][j], i, j);
      }
    }
    const ext = { row: r2, col: c2 };
    if (this.anyHidden(g.r1, ext.row)) {
      this.toast('貼り付ける範囲にフィルターで隠れた行があるため、貼り付けませんでした（フィルターを解除してから貼り付けてください）', 6000);
      return;
    }
    const skipped = await this.quickSetMany(items);
    // 貼った範囲を選んだ状態にする（列まるごとに貼っても表示は動かさない）
    this.anchor = { row: g.r1, col: g.c1 };
    this.ext = ext;
    this.setActive(g.r1, g.c1, false);
    if (skipped) this.toast(`編集中のセル ${skipped} 個には貼り付けませんでした`);
  }

  private onCopy(e: ClipboardEvent) {
    // 図形の文字の入力中は、ブラウザのコピーのまま
    if (this.edit || this.shapeEdit) return;
    if (this.selShape) {
      this.copyShape(e);
      return;
    }
    e.clipboardData?.setData('text/plain', this.takeClip(false));
    e.preventDefault();
  }

  /** Ctrl+X：図形なら切り取り、セルなら元を覚えておき、貼ったときに動かす */
  private onCut(e: ClipboardEvent) {
    if (this.edit || this.shapeEdit) return;
    if (this.selShape) return this.onCutShape(e);
    e.clipboardData?.setData('text/plain', this.takeClip(true));
    e.preventDefault();
  }

  /** 選んでいる範囲をコピー（切り取り）として覚え、クリップボードに入れる文字を返す */
  private takeClip(cut: boolean): string {
    // 列・行をまるごと選んでいるときは、値のある所までにする
    const { r2, c2, ...g } = this.usedRange();
    const vals: Cell['v'][][] = [];
    const rows: string[][] = [];
    const cells: (Cell | undefined)[][] = [];
    const styles: (CellStyle | undefined)[][] = [];
    const srcRows: number[] = [];
    for (let r = g.r1; r <= r2; r++) {
      if (this.hid(r)) continue;
      srcRows.push(r);
      const line: string[] = [];
      const cline: (Cell | undefined)[] = [];
      const sline: (CellStyle | undefined)[] = [];
      const vline: Cell['v'][] = [];
      for (let c = g.c1; c <= c2; c++) {
        const cell = this.sheet.source(r, c);
        const v = cell ? this.session.viewEngine.value(this.sheet, r, c).value : null;
        vline.push(v);
        line.push(cell ? displayText(v, cell.fmt) : '');
        cline.push(cell ? { ...cell } : undefined);
        sline.push(this.sheet.style(r, c));
      }
      rows.push(line);
      cells.push(cline);
      styles.push(sline);
      vals.push(vline);
    }
    // 1セルだけなら改行を付けない（他のアプリの入力欄へ貼るとき邪魔になる）
    const one = rows.length === 1 && rows[0].length === 1 && !/[\t\n\r"]/.test(rows[0][0]);
    const text = one ? rows[0][0] : toTsv(rows);
    this.clip = { text, r1: g.r1, c1: g.c1, cells, styles, vals, rows: srcRows, from: { ...g, r2, c2, sheet: this.sheet.name }, cut };
    this.movedText = null;
    this.render();
    return text;
  }

  /** 切り取ったセルを、選んでいる範囲の左上へ動かす。動かしたセルを指す数式も付け替える（Excel と同じ） */
  private async moveCells(clip: ClipData, g: Merge) {
    const wb = this.session.workbook;
    const from = clip.from!;
    const src = wb.sheet(from.sheet);
    const to = { sheet: this.sheet.name, row: g.r1, col: g.c1 };
    const [h, w] = [from.r2 - from.r1 + 1, from.c2 - from.c1 + 1];
    const no = (msg: string) => this.toast(`${msg}ため、切り取ったセルを貼り付けませんでした`, 6000);
    if (!src) return no('元のシートが無くなった');
    if (to.row + h - 1 > MAX_ROW || to.col + w - 1 > MAX_COL) return no('表の端を越える');
    if (h * w > FILL_LIMIT) return no(`範囲が広すぎる（${FILL_LIMIT.toLocaleString()} セルまで）`);
    const dst = { r1: to.row, c1: to.col, r2: to.row + h - 1, c2: to.col + w - 1 };
    if (readMerges(src).some((m) => overlaps(m, from)) || this.merges.some((m) => overlaps(m, dst))) return no('結合したセルが掛かっている');
    if (this.hasLink(src, from) || this.hasLink(this.sheet, dst)) return no('リンクの付いたセルがある（リンクは動かせない）');
    const srcHidden = this.filters.get(src.name.toLowerCase())?.hidden;
    if (this.anyHidden(dst.r1, dst.r2) || [...(srcHidden ?? []), ...src.filteredRows].some((r) => this.hid(r, src) && r >= from.r1 && r <= from.r2)) return no('フィルターで隠れた行がある');
    const mv = { from, to };
    // 名前の定義はこのツールでは書き換えられないので、名前が指すセルは動かさない
    const named = (wb.names ?? []).find((d) => !/^_xlnm\./i.test(d.name) && moveRefs('=' + d.formula, d.sheet ?? '', mv, false) !== '=' + d.formula);
    if (named) return no(`名前「${named.name}」が指すセルが含まれている`);
    // ボタンなどのリンクするセル・入力範囲も書き換えられない
    const control = (wb.controlRefs ?? []).find((d) => moveRefs('=' + d.formula, d.sheet, mv, false) !== '=' + d.formula);
    if (control) return no(`シート「${control.sheet}」のボタンなどが指すセルが含まれている`);
    // 計算できない関数は、書き直すとファイルにあった結果が消える
    const fixed = (sh: Sheet, r: number, c: number) => !!this.session.viewEngine.value(sh, r, c).unsupported?.length;
    let stuck = '';
    const items = new Map<string, CellInput>();
    const put = (it: CellInput) => items.set(cellKey(it.pos), it);
    if (src !== this.sheet || to.row !== from.r1 || to.col !== from.c1) {
      const inRect = (r: number, c: number, x: Merge) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2;
      // 動かすセルを指している、ほかのセルの数式
      for (const sh of wb.sheets)
        for (const [r, c, cell] of sh.entries()) {
          if (!cell.f || (sh === src && inRect(r, c, from)) || (sh === this.sheet && inRect(r, c, dst))) continue;
          const now = cellToInput(cell);
          const next = moveRefs(now, sh.name, mv, false);
          if (next !== now && fixed(sh, r, c)) stuck ||= toAddr(r, c);
          if (next !== now) put({ pos: { sheet: sh.name, row: r, col: c }, input: next, fmt: cell.fmt ?? 'General' });
        }
      for (let i = 0; i < h; i++)
        for (let j = 0; j < w; j++) {
          const [r, c] = [from.r1 + i, from.c1 + j];
          const style = diffStyle(src.style(r, c), undefined);
          if (src.get(r, c) || style) put({ pos: { sheet: src.name, row: r, col: c }, input: '', fmt: 'General', ...(style ? { style } : {}) });
        }
      for (let i = 0; i < h; i++)
        for (let j = 0; j < w; j++) {
          const cell = src.source(from.r1 + i, from.c1 + j);
          const [r, c] = [to.row + i, to.col + j];
          if (cell?.f && fixed(src, from.r1 + i, from.c1 + j)) stuck ||= toAddr(from.r1 + i, from.c1 + j);
          const style = diffStyle(this.sheet.style(r, c), src.style(from.r1 + i, from.c1 + j));
          if (!cell && !this.sheet.get(r, c) && !style) {
            items.delete(cellKey(this.pos(r, c)));
            continue;
          }
          put({ pos: this.pos(r, c), input: moveRefs(cellToInput(cell), src.name, mv, true), fmt: cell?.fmt ?? 'General', ...(style ? { style } : {}) });
        }
    }
    if (stuck) return no(`${stuck} の数式に、このツールで計算できない関数がある`);
    const list = [...items.values()];
    // 一部だけ動くと中身が失われるので、書けないセルが1つでもあればやめる
    const pivot = list.map((it) => this.session.pivotBlockAt(it.pos)).find(Boolean);
    if (pivot) return void this.toast(pivot, 5000);
    const busy = list.find((it) => this.session.lockedBy(it.pos));
    if (busy) return no(`${toAddr(busy.pos.row, busy.pos.col)} をほかの人が編集中の`);
    if (list.length && (await this.quickSetMany(list, true))) return no('ほかの人が編集中のセルがある');
    this.movedText = clip.text.replace(/\r/g, '');
    this.clip = null;
    this.anchor = { row: dst.r1, col: dst.c1 };
    this.ext = { row: dst.r2, col: dst.c2 };
    this.ensureSize(dst.r2, dst.c2);
    this.setActive(dst.r1, dst.c1, false);
  }

  /* ---------- 右クリックのメニューと、セルの道具 ---------- */

  /** セルの右クリック。範囲の外を押したら、そのセルを選び直す */
  private onCellMenu(e: MouseEvent) {
    if (this.inserting || (e.target as HTMLElement).closest('.shape')) return;
    const p = this.hit(e);
    if (!p) return;
    e.preventDefault();
    if (this.edit) void this.finishEdit(true);
    if (this.shapeEdit) this.closeShapeText(true);
    if (this.selShape) this.selectShape(null);
    this.wrap.focus();
    const g = this.range();
    if (p.row < g.r1 || p.row > g.r2 || p.col < g.c1 || p.col > g.c2) this.select(p.row, p.col);
    this.openMenu(this.cellMenu(), e.clientX, e.clientY);
  }

  private cellMenu(): MenuItem[] {
    const ro = this.session.readOnlyReasons.length > 0;
    const g = this.range();
    const own = !!this.clip && !this.clip.cut;
    const [nr, nc] = [g.r2 - g.r1 + 1, g.c2 - g.c1 + 1];
    const struct = (axis: 'row' | 'col', insert: boolean) => {
      const [at, n] = axis === 'row' ? [g.r1, nr] : [g.c1, nc];
      const what = axis === 'row' ? `行 ${g.r1}${nr > 1 ? `〜${g.r2}` : ''}` : `列 ${colToName(g.c1)}${nc > 1 ? `〜${colToName(g.c2)}` : ''}`;
      if (!insert && !confirm(`${what} を削除します。よろしいですか？\n（他の人の画面にも反映されます）`)) return;
      void this.runStruct({ sheet: this.sheet.name, axis, at, n: insert ? n : -n });
    };
    const allRows = g.r1 === 1 && g.r2 === MAX_ROW;
    const allCols = g.c1 === 1 && g.c2 === MAX_COL;
    const paste = (mode: PasteMode) => () => this.clip && this.pasteCells(this.clip.text, mode);
    return [
      { id: 'cut', label: '切り取り', key: 'Ctrl+X', off: ro, run: () => this.menuCopy(true) },
      { id: 'copy', label: 'コピー', key: 'Ctrl+C', run: () => this.menuCopy(false) },
      { id: 'paste', label: '貼り付け', key: 'Ctrl+V', off: ro, run: () => this.menuPaste() },
      { id: 'paste-values', label: '値だけ貼り付け', key: 'Ctrl+Shift+V', off: ro || !own, run: paste('values') },
      { id: 'paste-formulas', label: '数式だけ貼り付け', off: ro || !own, run: paste('formulas') },
      { id: 'paste-formats', label: '書式だけ貼り付け', off: ro || !own, run: paste('formats') },
      { id: 'paste-transpose', label: '行と列を入れ替えて貼り付け（数式は値になる）', off: ro || !own, run: paste('transpose') },
      null,
      { id: 'row-insert', label: `上に ${nr} 行挿入`, off: ro || allRows, run: () => struct('row', true) },
      { id: 'col-insert', label: `左に ${nc} 列挿入`, off: ro || allCols, run: () => struct('col', true) },
      { id: 'row-delete', label: '行を削除', off: ro || allRows, run: () => struct('row', false) },
      { id: 'col-delete', label: '列を削除', off: ro || allCols, run: () => struct('col', false) },
      null,
      { id: 'clear', label: '数式と値を消す', key: 'Delete', off: ro, run: () => this.clearRange() },
      { id: 'clear-format', label: '書式を消す', off: ro, run: () => this.clearFormat() },
      null,
      { id: 'dedupe', label: '重複の削除…', off: ro, run: () => this.removeDuplicates() },
      { id: 'split', label: '区切り位置…', off: ro, run: () => this.splitColumn() },
      { id: 'link', label: 'リンクの挿入…', key: 'Ctrl+K', off: ro, run: () => this.insertLink() },
      { id: 'format', label: 'セルの書式設定…', key: 'Ctrl+1', off: ro, run: () => this.openFormat() },
    ];
  }

  /** メニューを (x, y) に出す。↑↓ と Enter でも選べる */
  private openMenu(items: MenuItem[], x: number, y: number) {
    const m = this.headMenu;
    m.innerHTML = items
      .map((it, k) =>
        it
          ? `<div class="dv-item${it.off ? ' off' : ''}" data-k="${k}" data-test="menu-${it.id}"><span>${esc(it.label)}</span>${it.key ? `<kbd>${esc(it.key)}</kbd>` : ''}</div>`
          : '<div class="menu-sep"></div>',
      )
      .join('');
    const close = () => {
      m.hidden = true;
      this.wrap.focus();
    };
    const run = (k: number) => {
      const it = items[k];
      if (!it || it.off) return;
      close();
      void it.run();
    };
    let at = -1;
    m.onmousedown = (ev) => ev.preventDefault();
    m.oncontextmenu = (ev) => ev.preventDefault();
    m.onclick = (ev) => {
      const d = (ev.target as HTMLElement).closest<HTMLElement>('.dv-item');
      if (d) run(Number(d.dataset.k));
    };
    m.onkeydown = (ev) => {
      ev.stopPropagation();
      if (ev.key === 'Escape' || ev.key === 'Tab') close();
      else if (ev.key === 'Enter') run(at);
      else if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
        const d = ev.key === 'ArrowDown' ? 1 : -1;
        const n = items.length;
        for (let i = 0, k = at < 0 && d < 0 ? 0 : at; i < n; i++) {
          k = (k + d + n) % n;
          if (items[k] && !items[k]!.off) {
            at = k;
            break;
          }
        }
        for (const el of m.querySelectorAll<HTMLElement>('.dv-item')) el.classList.toggle('on', Number(el.dataset.k) === at);
      } else return;
      ev.preventDefault();
    };
    const host = (m.parentElement ?? this.el).getBoundingClientRect();
    m.style.minWidth = '220px';
    m.hidden = false;
    m.style.left = `${Math.max(4, Math.min(x - host.left, host.width - m.offsetWidth - 4))}px`;
    m.style.top = `${Math.max(4, Math.min(y - host.top + 2, host.height - m.offsetHeight - 4))}px`;
    m.focus();
  }

  private async menuCopy(cut: boolean) {
    const text = this.takeClip(cut);
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      this.toast('ブラウザがクリップボードを使わせないため、ほかのアプリへは貼れません（この表の中では貼れます）', 5000);
    }
  }

  private async menuPaste() {
    let text: string | undefined;
    try {
      text = await navigator.clipboard.readText();
    } catch {
      // 許可されなければ、この表でコピーしたものを貼る
      text = this.clip?.text;
    }
    if (text === undefined) this.toast('ブラウザがクリップボードを読ませないため貼れません。Ctrl+V で貼ってください', 5000);
    else await this.pasteCells(text, 'all');
  }

  /** 右クリックや Ctrl の組み合わせのキー。受けたら true */
  private onToolKey(e: KeyboardEvent): boolean {
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key.toLowerCase();
    this.pasteMode = ctrl && e.shiftKey && k === 'v' ? 'values' : 'all';
    const { row, col } = this.sel;
    const g = this.range();
    let run: (() => unknown) | undefined;
    if (e.altKey && !ctrl && e.key === '=') run = () => this.autoSum();
    else if (e.altKey) return false;
    else if (ctrl && e.shiftKey) {
      // 記号はキーボードの配列で変わるので、数字のキーの位置で見る
      const fmt = { Digit1: '#,##0', Digit3: 'yyyy/m/d', Digit4: FMT_PRESETS.find((p) => p.id === 'currency')!.fmt, Digit5: '0%' }[e.code];
      if (fmt) run = () => this.applyFmt(fmt);
      else if (e.key === '~') run = () => this.applyFmt('General');
      else if (e.key === ':') run = () => this.typeNow(true);
    } else if (ctrl) {
      if (k === '1') run = () => this.openFormat();
      else if (k === 'k') run = () => this.insertLink();
      else if (k === 'g') run = () => this.openAddr();
      else if (k === ';') run = () => this.typeNow(false);
      else if (k === ':') run = () => this.typeNow(true);
      else if (e.key === ' ') run = () => this.selectBlock({ row: 1, col: g.c1 }, { row: MAX_ROW, col: g.c2 });
    } else if (e.shiftKey && e.key === ' ') run = () => this.selectBlock({ row: g.r1, col: 1 }, { row: g.r2, col: MAX_COL });
    else if (e.key === 'ContextMenu') {
      run = () => {
        const w = this.wrap.getBoundingClientRect();
        this.openMenu(this.cellMenu(), w.left + HEAD_W + this.layerX(this.colX[col - 1]) + 20 - this.wrap.scrollLeft, w.top + HEAD_H + this.layerY(this.yOf(row)) + ROW_H - this.wrap.scrollTop);
      };
    }
    if (!run) return false;
    e.preventDefault();
    void run();
    return true;
  }

  /** 今日の日付（今の時刻）を入れて編集を始める */
  private typeNow(time: boolean) {
    const d = new Date();
    void this.startEdit(time ? `${d.getHours()}:${String(d.getMinutes()).padStart(2, '0')}` : `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`, 'cell');
  }

  /** 範囲の広さを確かめる。広すぎれば知らせて true */
  private tooWide(g: Merge, what: string): boolean {
    if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) <= FILL_LIMIT) return false;
    this.toast(`選んでいる範囲が広すぎるため${what}ませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
    return true;
  }

  /** 選んでいる範囲の表示形式（と書式）を変える。値はそのまま */
  private async applyFmt(fmt: string | null, patch?: StylePatch) {
    if (this.selShape) return;
    if (this.edit) await this.finishEdit(true);
    await this.idle();
    const g = this.usedRange();
    if (this.tooWide(g, '表示形式を変え')) return;
    const def = this.session.workbook.defaultFont;
    const items: CellInput[] = [];
    for (let r = g.r1; r <= g.r2; r++)
      for (let c = g.c1; c <= g.c2; c++) {
        if (this.inMergeTail(r, c) || this.hid(r)) continue;
        const cell = this.sheet.get(r, c);
        const st = this.sheet.style(r, c);
        const style = patch && !sameStyle(st, patchStyle(st, patch, def)) ? patch : undefined;
        const f = fmt !== null && (this.sheet.fmt(r, c) ?? 'General') !== fmt;
        if (f || style) items.push({ pos: this.pos(r, c), ...(f ? { fmt } : {}), ...(style ? { style } : {}) });
      }
    const skipped = items.length ? await this.quickSetMany(items) : 0;
    this.render();
    if (skipped) this.toast(`編集中のセル ${skipped} 個は変えませんでした`);
  }

  /** 小数点以下の桁を増やす・減らす（アクティブセルの表示形式を元に、範囲全体を変える） */
  private async stepDec(by: 1 | -1) {
    if (this.edit) await this.finishEdit(true);
    await this.idle();
    const { row, col } = this.sel;
    const fmt = stepDecimals(this.sheet.fmt(row, col), by, this.shownText(row, col));
    if (fmt === null) this.toast('この表示形式は、小数点以下の桁を変えられません');
    else await this.applyFmt(fmt);
  }

  /** セルの書式設定（Ctrl+1） */
  private async openFormat() {
    if (this.selShape) return;
    if (this.edit) await this.finishEdit(true);
    await this.idle();
    const { row, col } = this.sel;
    const sheet = this.sheet;
    const v = this.session.viewEngine.value(sheet, row, col).value;
    const ans = await askFormat(sheet.fmt(row, col) ?? 'General', this.curStyle(), (f) => displayText(v ?? 1234.5, f));
    this.wrap.focus();
    if (!ans || this.sheet !== sheet) return;
    // 字下げは、左・右に寄せていないと Excel でも効果がないので、寄せが無ければ左にする
    const st = { ...ans.style };
    const h = 'h' in st ? st.h : this.curStyle()?.h;
    if (st.indent && h !== 'left' && h !== 'right') st.h = 'left';
    await this.applyFmt(ans.fmt, Object.keys(st).length ? st : undefined);
  }

  /** 書式と表示形式を標準に戻す（値は残す） */
  private clearFormat() {
    const patch: StylePatch = {};
    for (const k of STYLE_KEYS) patch[k] = null;
    return this.applyFmt('General', patch);
  }

  /** オートSUM（Alt+=）。1セルなら式を入力欄に出し、範囲なら下の行（1行だけなら右の列）に合計を入れる */
  private async autoSum() {
    if (this.selShape || this.edit) return;
    await this.idle();
    const num = (r: number, c: number) => typeof this.session.viewEngine.value(this.sheet, r, c).value === 'number';
    if (!this.isMulti()) {
      const t = sumRange(this.sel.row, this.sel.col, num);
      const ref = !t ? '' : t.r1 === t.r2 && t.c1 === t.c2 ? toAddr(t.r1, t.c1) : rangeText(t);
      void this.startEdit(`=SUM(${ref})`, 'cell');
      if (!this.edit) return;
      // 範囲を選んだ状態にして、クリック・ドラッグで選び直せるようにする
      this.input.setSelectionRange(5, 5 + ref.length);
      if (ref) this.pointed = { start: 5, end: 5 + ref.length, text: ref };
      this.updateTip();
      return;
    }
    const g = this.usedRange();
    if (this.tooWide(g, '合計を入れ')) return;
    const blank = (r: number, c: number) => !this.sheet.filled(r, c);
    const items: CellInput[] = [];
    const add = (r: number, c: number, t: Merge) => items.push({ pos: this.pos(r, c), input: `=SUM(${rangeText(t)})` });
    if (g.r1 === g.r2) {
      const end = blank(g.r1, g.c2) ? g.c2 : g.c2 + 1;
      if (end <= MAX_COL && blank(g.r1, end)) add(g.r1, end, { ...g, c2: end - 1 });
    } else {
      let last = true;
      for (let c = g.c1; c <= g.c2; c++) last &&= blank(g.r2, c);
      const end = last ? g.r2 : g.r2 + 1;
      for (let c = g.c1; c <= g.c2 && end <= MAX_ROW; c++) {
        let any = false;
        for (let r = g.r1; r < end && !any; r++) any = num(r, c);
        if (any && blank(end, c)) add(end, c, { r1: g.r1, r2: end - 1, c1: c, c2: c });
      }
    }
    if (!items.length) this.toast('合計を入れる空のセルがありません');
    else await this.quickSetMany(items);
  }

  /** Ctrl+Enter：入力した内容を、選んでいる範囲の全部に入れる（数式は参照をずらす）。1セルなら確定して動かない */
  private async finishToRange() {
    const ed = this.edit;
    if (!ed) return;
    const g = this.usedRange();
    if (!this.isMulti() || ed.pos.sheet !== this.sheet.name) return void (await this.finishEdit(true));
    if (this.tooWide(g, '入力し')) return;
    const raw = (ed.via === 'bar' ? this.bar : this.input).value;
    if (!this.listAllows(ed.pos, raw)) {
      this.toast('入力した値は、このセルの一覧にありません（入力規則）', 5000);
      return;
    }
    this.cancelEdit();
    const value = fileTableRefs(this.session.workbook, raw, ed.pos.sheet, ed.pos.row, ed.pos.col);
    // 改行を入れたら、折り返して表示する（1セルの確定と同じ）
    const lines = value.includes('\n') && !value.startsWith('=');
    const items: CellInput[] = [];
    for (let r = g.r1; r <= g.r2; r++)
      for (let c = g.c1; c <= g.c2; c++) {
        if (this.inMergeTail(r, c) || this.hid(r)) continue;
        const input = value.startsWith('=') && value.length > 1 ? copyCell({ v: null, f: value.slice(1) }, r - ed.pos.row, c - ed.pos.col).input : value;
        items.push({ pos: this.pos(r, c), input, ...(lines ? { style: { wrap: true } } : {}) });
      }
    const skipped = await this.quickSetMany(items);
    if (skipped) this.toast(`編集中のセル ${skipped} 個には入力しませんでした`);
    // 1つずつ広げると遅いので、広い範囲では行の高さはそのまま
    if (lines && g.r2 - g.r1 < 200) for (let r = g.r1; r <= g.r2; r++) if (!this.goneR(r)) await this.growRow(this.pos(r, g.c1));
  }

  /** 表の範囲（1セルだけ選んでいれば、周りのデータの続く所まで）。結合・隠れた行・広すぎるときは知らせて null */
  private tableRange(what: string): Merge | null {
    const last = this.sheet.lastUsed();
    const g = this.isMulti() ? this.usedRange() : currentRegion(this.filled, this.sel.row, this.sel.col, last.row, last.col);
    if (!g) {
      this.toast('データのあるセルを選んでください');
      return null;
    }
    g.r2 = Math.min(g.r2, Math.max(g.r1, last.row));
    if (this.tooWide(g, what)) return null;
    const why = this.merges.some((m) => overlaps(m, g)) ? '結合したセル' : this.hasLink(this.sheet, g) ? 'リンクの付いたセル' : this.anyHidden(g.r1, g.r2) ? 'フィルターで隠れた行' : '';
    if (why) this.toast(`範囲に${why}があるため、${what}ませんでした`, 5000);
    return why ? null : g;
  }

  /** 重複の削除：残す行を上に詰める */
  private async removeDuplicates() {
    if (this.edit) await this.finishEdit(true);
    await this.idle();
    const g = this.tableRange('重複を削除し');
    if (!g) return;
    this.anchor = { row: g.r1, col: g.c1 };
    this.ext = { row: g.r2, col: g.c2 };
    this.setActive(g.r1, g.c1, false);
    const sheet = this.sheet;
    const all = Array.from({ length: g.c2 - g.c1 + 1 }, (_, i) => g.c1 + i);
    const ans = await askDuplicates(rangeText(g), all.map((c) => ({ col: c, name: colToName(c), head: this.shownText(g.r1, c) })));
    this.wrap.focus();
    if (!ans || this.sheet !== sheet) return;
    await this.idle();
    const rows: number[] = [];
    for (let r = g.r1 + (ans.header ? 1 : 0); r <= g.r2; r++) rows.push(r);
    const keep = uniqueRows(rows, ans.cols, this.shownText);
    const gone = rows.length - keep.length;
    if (!gone) return void this.toast('重複する行はありません');
    const items: CellInput[] = [];
    rows.forEach((t, i) => {
      const from = keep[i];
      if (from === t) return;
      for (const c of all) {
        const o = from === undefined ? { input: '', fmt: this.sheet.fmt(t, c) } : copyCell(this.sheet.source(from, c), t - from, 0);
        const style = diffStyle(this.sheet.style(t, c), from === undefined ? undefined : this.sheet.style(from, c));
        items.push({ pos: this.pos(t, c), input: o.input, fmt: o.fmt ?? 'General', ...(style ? { style } : {}) });
      }
    });
    const pivot = items.map((it) => this.session.pivotBlockAt(it.pos)).find(Boolean);
    if (pivot) return void this.toast(pivot, 5000);
    if (await this.quickSetMany(items, true)) return void this.toast('範囲の中にほかの人が編集中のセルがあるため、重複を削除しませんでした', 6000);
    this.toast(`重複する ${gone} 行を削除しました（残り ${keep.length} 行）`, 5000);
  }

  /** 区切り位置：1つの列の文字を分けて右の列へ */
  private async splitColumn() {
    if (this.edit) await this.finishEdit(true);
    await this.idle();
    const g = this.usedRange();
    if (g.c1 !== g.c2) return void this.toast('区切り位置は、1つの列だけを選んで行ってください');
    if (this.tooWide(g, '分け')) return;
    const sheet = this.sheet;
    const read = () => {
      const out: { r: number; t: string }[] = [];
      for (let r = g.r1; r <= g.r2; r++) if (!this.hid(r) && this.sheet.filled(r, g.c1)) out.push({ r, t: this.shownText(r, g.c1) });
      return out;
    };
    let texts = read();
    if (!texts.length) return void this.toast('分ける文字がありません');
    const ans = await askSplit(rangeText(g), texts[0].t);
    this.wrap.focus();
    if (!ans) return;
    await this.idle();
    if (this.sheet !== sheet) return void this.toast('画面を出している間に表の行・列かシートが変わったため、分けませんでした', 5000);
    // 画面を出している間に他の人が変えたかもしれないので、読み直す
    texts = read();
    const items: CellInput[] = [];
    let over = 0;
    for (const { r, t } of texts) {
      const parts = splitText(t, ans.delims, ans.merge);
      if (parts.length < 2) continue;
      if (g.c1 + parts.length - 1 > MAX_COL) return void this.toast('表の右端を越えるため、分けませんでした');
      if (this.merges.some((m) => overlaps(m, { r1: r, r2: r, c1: g.c1, c2: g.c1 + parts.length - 1 }))) return void this.toast('結合したセルが掛かっているため、分けませんでした', 5000);
      parts.forEach((p, i) => {
        if (i && this.sheet.filled(r, g.c1 + i)) over++;
        const v = p.trim();
        // 「=」で始まる文字を数式にしない
        items.push({ pos: this.pos(r, g.c1 + i), input: v.startsWith('=') ? `'${v}` : v });
      });
    }
    if (!items.length) return void this.toast('選んだ文字で区切られているセルがありません');
    if (over && !confirm(`右の列の ${over} 個のセルに値があります。上書きしますか？`)) return;
    const skipped = await this.quickSetMany(items);
    if (skipped) this.toast(`編集中のセル ${skipped} 個には入力しませんでした`);
  }

  /** リンクの挿入（HYPERLINK 関数） */
  private async insertLink() {
    if (this.selShape) return;
    if (this.edit) await this.finishEdit(true);
    await this.idle();
    const pos = this.pos();
    const sheet = this.sheet;
    const cell = sheet.get(pos.row, pos.col);
    const was = snapKey(this.snap(pos));
    const old = cell?.f ? /^HYPERLINK\("((?:[^"]|"")*)"(?:,"((?:[^"]|"")*)")?\)$/i.exec(cell.f) : null;
    if (cell?.f && !old) return void this.toast('数式のセルにはリンクを付けられません（HYPERLINK 関数を使ってください）', 5000);
    const un = (t?: string) => (t ?? '').replace(/""/g, '"');
    const ans = await askLink(un(old?.[1]), old ? un(old[2]) : this.shownText(pos.row, pos.col));
    this.wrap.focus();
    if (!ans) return;
    await this.idle();
    if (this.sheet !== sheet || snapKey(this.snap(pos)) !== was) return void this.toast('画面を出している間にセルが変わったため、リンクを付けませんでした', 5000);
    const q = (t: string) => `"${t.replace(/"/g, '""')}"`;
    await this.quickSet(pos, `=HYPERLINK(${q(ans.url)}${ans.text ? `,${q(ans.text)}` : ''})`);
    this.render();
  }

  /* ---------- 番地の入力（名前ボックス） ---------- */

  private addrIn!: HTMLInputElement;
  private buildAddr(inp: HTMLInputElement) {
    this.addrIn = inp;
    this.addrBox.addEventListener('mousedown', (e) => {
      e.preventDefault();
      void this.openAddr();
    });
    const close = () => {
      inp.hidden = true;
      this.addrBox.hidden = false;
    };
    inp.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if (e.key === 'Enter') {
        e.preventDefault();
        if (!this.goTo(inp.value)) return void this.toast(`「${inp.value}」が見つかりません。B12・A1:C5・シート名!B12・名前で入れてください`, 5000);
      } else if (e.key !== 'Escape') return;
      close();
      this.wrap.focus();
    });
    inp.addEventListener('blur', close);
  }

  private async openAddr() {
    if (this.edit) await this.finishEdit(true);
    if (this.selShape) this.selectShape(null);
    this.addrIn.value = this.isMulti() ? rangeText(this.range()) : toAddr(this.sel.row, this.sel.col);
    this.addrBox.hidden = true;
    this.addrIn.hidden = false;
    this.addrIn.focus();
    this.addrIn.select();
  }

  /** 番地・範囲・名前・テーブルの所へ移って選ぶ */
  private goTo(text: string, depth = 0): boolean {
    const m = /^(?:(?:'((?:[^']|'')+)'|([^!']+))!)?([^!]+)$/.exec(text.trim());
    if (!m) return false;
    const wb = this.session.workbook;
    const sheet = m[1] || m[2] ? wb.sheet(m[1]?.replace(/''/g, "'") ?? m[2]) : this.sheet;
    if (!sheet || sheet.hidden) return false;
    const a = m[3].replace(/\$/g, '');
    let r = parseRange(a.includes(':') ? a : `${a}:${a}`);
    if (!r) {
      const low = m[3].trim().toLowerCase();
      const t = wb.tables?.find((x) => x.name.toLowerCase() === low);
      if (t) {
        const s = wb.sheet(t.sheet);
        if (!s || s.hidden) return false;
        if (s !== this.sheet) this.useSheet(s);
        r = { r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 };
      } else {
        const d = wb.names?.find((x) => x.name.toLowerCase() === low && x.sheet?.toLowerCase() === sheet.name.toLowerCase()) ?? wb.names?.find((x) => x.name.toLowerCase() === low && !x.sheet);
        return !!d && depth < 3 && this.goTo(d.formula, depth + 1);
      }
    } else if (sheet !== this.sheet) this.useSheet(sheet);
    this.select(r.r1, r.c1);
    if (r.r1 !== r.r2 || r.c1 !== r.c2) this.extendTo(r.r2, r.c2, false);
    return true;
  }

  /* ---------- 入力欄の補助（大きさ・関数の候補） ---------- */

  private inputBox = { x: 0, y: 0, w: 0, h: 0 };
  /** 入力欄を置く。打った文字に合わせて右と下へ広げる（画面の端まで） */
  private placeInput(x = this.inputBox.x, y = this.inputBox.y, w = this.inputBox.w, h = this.inputBox.h) {
    this.inputBox = { x, y, w, h };
    const inp = this.input;
    const base = Math.max(w, 120);
    const max = Math.max(base, this.wrap.clientWidth - (x - this.wrap.scrollLeft) - 4);
    const at = [inp.scrollLeft, inp.scrollTop];
    Object.assign(inp.style, { left: x + 'px', top: y + 'px', width: base + 'px', height: h + 'px' });
    if (inp.scrollWidth > inp.clientWidth) inp.style.width = Math.min(max, inp.scrollWidth + 6) + 'px';
    const lines = inp.value.split('\n').length;
    if (lines > 1) inp.style.height = Math.max(h, lines * 17 + 8) + 'px';
    [inp.scrollLeft, inp.scrollTop] = at;
  }

  /** 入力欄の文字を書き換え、カーソルを置く */
  private setEditText(inp: HTMLTextAreaElement, text: string, caret: number) {
    this.input.value = text;
    this.bar.value = text;
    this.pointed = null;
    inp.setSelectionRange(caret, caret);
    this.onEditInput();
  }

  /** 改行を入れたセルの行を、高さが標準のままなら文字に合わせて広げる。入力と合わせて1回で戻せるようにする */
  private async growRow(pos: CellPos) {
    if (this.sheet.name !== pos.sheet || this.sheet.rowHeights.get(pos.row) !== undefined) return;
    const cellStep = this.undoStack.at(-1);
    await this.autoFitRows(pos.row);
    const rowStep = this.undoStack.at(-1);
    if (cellStep && rowStep && rowStep !== cellStep && this.undoStack.at(-2) === cellStep) this.undoStack.splice(-2, 2, { group: [...('group' in cellStep ? cellStep.group : [cellStep]), rowStep] });
  }

  /** 関数・名前の候補（打ちかけの語があるとき）か、カーソルのある関数の引数の説明を出す */
  private updateTip() {
    const tip = this.fnTip;
    const ed = this.edit;
    const inp = ed?.via === 'bar' ? this.bar : this.input;
    const hide = () => {
      this.fnList = null;
      tip.hidden = true;
    };
    if (!ed || this.composing || !inp.value.startsWith('=')) return hide();
    const [text, caret] = [inp.value, inp.selectionStart];
    const w = this.fnClosed === text ? null : wordAt(text, caret);
    let html = '';
    if (w) {
      const low = w.word.toLowerCase();
      const wb = this.session.workbook;
      const items = [
        ...[...(wb.names ?? []), ...(wb.tables ?? [])].filter((n) => n.name.toLowerCase().startsWith(low)).map((n) => ({ name: n.name, call: false, desc: 'formula' in n ? n.formula : 'テーブル' })),
        ...[...FUNC_HELP].filter(([n]) => n.toLowerCase().startsWith(low)).map(([n, f]) => ({ name: n, call: true, desc: f.desc })),
      ];
      const same = this.fnList?.start === w.start ? this.fnList.items[this.fnList.at]?.name : undefined;
      if (items.length && !(items.length === 1 && !items[0].call && items[0].name.toLowerCase() === low)) {
        this.fnList = { items, at: Math.max(0, items.findIndex((x) => x.name === same)), start: w.start };
        html = items.map((x, i) => `<div class="fn-item${i === this.fnList!.at ? ' on' : ''}" data-i="${i}" data-test="fn-item"><b>${esc(x.name)}</b><span>${esc(x.desc)}</span></div>`).join('');
      }
    }
    if (!html) {
      this.fnList = null;
      const c = callAt(text, caret);
      const f = c && FUNC_HELP.get(c.name);
      if (!c || !f) return hide();
      const args = f.args ? f.args.split(/,\s*/) : [];
      const on = Math.min(c.arg, args.length - 1);
      html = `<div class="fn-args" data-test="fn-args">${esc(c.name)}(${args.map((a, i) => (i === on ? `<b>${esc(a)}</b>` : esc(a))).join(', ')})<span>${esc(f.desc)}</span></div>`;
    }
    if (tip.dataset.html !== html) {
      tip.innerHTML = html;
      tip.dataset.html = html;
    }
    tip.onmousedown = (e) => {
      e.preventDefault();
      const d = (e.target as HTMLElement).closest<HTMLElement>('.fn-item');
      if (d) this.pickFn(Number(d.dataset.i));
    };
    const host = (tip.parentElement ?? this.el).getBoundingClientRect();
    const r = inp.getBoundingClientRect();
    tip.hidden = false;
    tip.style.left = `${Math.max(4, Math.min(r.left - host.left, host.width - tip.offsetWidth - 4))}px`;
    const below = r.bottom - host.top + 2;
    tip.style.top = `${below + tip.offsetHeight > host.height ? Math.max(4, r.top - host.top - tip.offsetHeight - 2) : below}px`;
    tip.querySelector('.fn-item.on')?.scrollIntoView({ block: 'nearest' });
  }

  /** 候補を入れる（関数は ( まで） */
  private pickFn(i: number) {
    const l = this.fnList;
    const inp = this.edit?.via === 'bar' ? this.bar : this.input;
    const it = l?.items[i];
    if (!l || !it) return;
    const put = it.name + (it.call ? '(' : '');
    this.fnClosed = it.call ? '' : inp.value.slice(0, l.start) + put + inp.value.slice(inp.selectionStart);
    this.setEditText(inp, inp.value.slice(0, l.start) + put + inp.value.slice(inp.selectionStart), l.start + put.length);
  }

  /** 候補を出している間のキー。受けたら true */
  private onTipKey(e: KeyboardEvent): boolean {
    const l = this.fnList;
    if (!l || e.ctrlKey || e.altKey || e.metaKey || e.shiftKey) return false;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      l.at = (l.at + (e.key === 'ArrowDown' ? 1 : -1) + l.items.length) % l.items.length;
      this.updateTip();
    } else if (e.key === 'Tab') this.pickFn(l.at);
    else if (e.key === 'Escape') {
      this.fnClosed = (this.edit?.via === 'bar' ? this.bar : this.input).value;
      this.updateTip();
    } else return false;
    e.preventDefault();
    return true;
  }

  /* ---------- 選んだ範囲の合計など（右下） ---------- */

  /** 選んでいる範囲の平均・個数・合計を出す（選び終わってから計算する） */
  private refreshSums() {
    const g = this.range();
    const key = [this.sheet.name, g.r1, g.c1, g.r2, g.c2, this.cellGen, this.flt()?.hidden.size ?? 0].join();
    if (key === this.sumKey) return;
    this.sumKey = key;
    clearTimeout(this.sumTimer);
    if (!this.isMulti()) {
      this.sums.textContent = '';
      return;
    }
    this.sumTimer = setTimeout(() => {
      const nums: number[] = [];
      let count = 0;
      let bad = false;
      const add = (r: number, c: number) => {
        if (!this.sheet.filled(r, c) || this.hid(r)) return;
        const v = this.session.viewEngine.value(this.sheet, r, c).value;
        if (v === null) return;
        count++;
        if (typeof v === 'number') nums.push(v);
        else if (isError(v)) bad = true;
      };
      if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) <= this.sheet.cells.size) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) add(r, c);
      else for (const [r, c] of this.sheet.entries()) if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) add(r, c);
      const show = (n: number) => {
        const x = Number(n.toPrecision(12));
        return Math.abs(x) < 1e15 ? x.toLocaleString('ja-JP', { maximumFractionDigits: 6 }) : String(x);
      };
      const out: string[] = [];
      if (count > 1) {
        const sum = nums.reduce((a, b) => a + b, 0);
        if (nums.length && !bad) out.push(`平均: ${show(sum / nums.length)}`);
        out.push(`データの個数: ${count.toLocaleString()}`);
        if (nums.length && !bad) {
          if (nums.length > 1) out.push(`最小: ${show(nums.reduce((a, b) => Math.min(a, b)))}`, `最大: ${show(nums.reduce((a, b) => Math.max(a, b)))}`);
          out.push(`合計: ${show(sum)}`);
        }
      }
      this.sums.textContent = out.join('　');
    }, 60);
  }


  /** 結合セルの途中のセルか（そこには書かない） */
  private inMergeTail(r: number, c: number) {
    const m = this.mergeAt(r, c);
    return !!m && (m.r1 !== r || m.c1 !== c);
  }

  /* ---------- オートフィル・Ctrl+D・Ctrl+R ---------- */

  /** 範囲 g から dir の向きに count 個分の、埋める先の範囲（表の端で切る） */
  private fillArea(g: Merge, dir: FillDir, count: number): Merge {
    if (dir === 'down') return { ...g, r1: g.r2 + 1, r2: Math.min(MAX_ROW, g.r2 + count) };
    if (dir === 'up') return { ...g, r1: Math.max(1, g.r1 - count), r2: g.r1 - 1 };
    if (dir === 'right') return { ...g, c1: g.c2 + 1, c2: Math.min(MAX_COL, g.c2 + count) };
    return { ...g, c1: Math.max(1, g.c1 - count), c2: g.c1 - 1 };
  }

  /** ■をドラッグする。離した所まで、向きの長い方へ埋める */
  private startFill() {
    const g = this.range();
    if (g.r2 === MAX_ROW || g.c2 === MAX_COL) return;
    let to: { dir: FillDir; count: number } | null = null;
    const move = (ev: MouseEvent) => {
      if (!(ev.buttons & 1)) return up();
      const p = this.hitNear(ev);
      const dr = p.row > g.r2 ? p.row - g.r2 : p.row < g.r1 ? p.row - g.r1 : 0;
      const dc = p.col > g.c2 ? p.col - g.c2 : p.col < g.c1 ? p.col - g.c1 : 0;
      const next: { dir: FillDir; count: number } | null =
        !dr && !dc ? null : Math.abs(dr) >= Math.abs(dc) ? { dir: dr > 0 ? 'down' : 'up', count: Math.abs(dr) } : { dir: dc > 0 ? 'right' : 'left', count: Math.abs(dc) };
      to = next;
      const area = next && this.fillArea(g, next.dir, next.count);
      this.fillPreview = area && area.r1 <= area.r2 && area.c1 <= area.c2 ? area : null;
      if (next && area && this.fillPreview) {
        this.ensureSize(area.r2, area.c2);
        this.scrollIntoView(next.dir === 'up' ? area.r1 : area.r2, next.dir === 'left' ? area.c1 : area.c2);
      }
      this.render();
    };
    const up = () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      const t = this.fillPreview;
      const go = to;
      this.fillPreview = null;
      this.render();
      if (go && t) void this.fillRange(g, go.dir, go.count);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  }

  /** ■のダブルクリック。左（無ければ右）の列にデータが続く所まで下へ埋める */
  private async fillToNeighbor() {
    const g = this.range();
    if (g.r2 === MAX_ROW || g.c2 === MAX_COL) return;
    await this.settled();
    const has = (r: number, c: number) => {
      const x = this.sheet.get(r, c);
      return !!x && (x.v !== null || !!x.f);
    };
    const side = [g.c1 - 1, g.c2 + 1].find((c) => c >= 1 && c <= MAX_COL && has(g.r2 + 1, c));
    if (side === undefined) return;
    let end = g.r2 + 1;
    while (end < MAX_ROW && has(end + 1, side)) end++;
    await this.fillRange(g, 'down', end - g.r2);
  }

  /** 範囲 g を元に、dir の向きへ count 個分を連続データで埋め、埋めた所まで範囲を広げる */
  private async fillRange(g: Merge, dir: FillDir, count: number) {
    const t = this.fillArea(g, dir, count);
    if (t.r1 > t.r2 || t.c1 > t.c2) return;
    if ((t.r2 - t.r1 + 1) * (t.c2 - t.c1 + 1) > FILL_LIMIT) {
      this.toast(`範囲が広すぎるため埋めませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    if (this.anyHidden(Math.min(g.r1, t.r1), Math.max(g.r2, t.r2))) {
      this.toast(HIDDEN_FILL, 6000);
      return;
    }
    // 入力した直後の値は realtime 方式だと確定待ちでまだシートに無い。確定してから元を読む
    await this.settled();
    const vertical = dir === 'down' || dir === 'up';
    const back = dir === 'up' || dir === 'left';
    const n = vertical ? t.r2 - t.r1 + 1 : t.c2 - t.c1 + 1;
    const items: CellInput[] = [];
    if (vertical) {
      for (let c = g.c1; c <= g.c2; c++) {
        const src: (Cell | undefined)[] = [];
        const sty: (CellStyle | undefined)[] = [];
        for (let r = g.r1; r <= g.r2; r++) {
          src.push(this.sheet.source(r, c));
          sty.push(this.sheet.style(r, c));
        }
        // 書式は元の範囲を繰り返す（上へ埋めるときは下から）
        const L = sty.length;
        fillSeries(src, n, back, 'row').forEach((o, k) => this.pushFill(items, back ? g.r1 - 1 - k : g.r2 + 1 + k, c, o, sty[back ? L - 1 - (k % L) : k % L]));
      }
    } else {
      for (let r = g.r1; r <= g.r2; r++) {
        const src: (Cell | undefined)[] = [];
        const sty: (CellStyle | undefined)[] = [];
        for (let c = g.c1; c <= g.c2; c++) {
          src.push(this.sheet.source(r, c));
          sty.push(this.sheet.style(r, c));
        }
        const L = sty.length;
        fillSeries(src, n, back, 'col').forEach((o, k) => this.pushFill(items, r, back ? g.c1 - 1 - k : g.c2 + 1 + k, o, sty[back ? L - 1 - (k % L) : k % L]));
      }
    }
    const skipped = await this.quickSetMany(items);
    // 元と埋めた所を合わせて選ぶ（アクティブセルはそのまま）
    this.anchor = { row: Math.min(g.r1, t.r1), col: Math.min(g.c1, t.c1) };
    this.ext = { row: Math.max(g.r2, t.r2), col: Math.max(g.c2, t.c2) };
    this.ensureSize(this.ext.row, this.ext.col);
    this.setActive(this.sel.row, this.sel.col, false);
    if (skipped) this.toast(`編集中のセル ${skipped} 個には入力しませんでした`);
  }

  /** 埋める1セル分を足す（書式は src に合わせる）。結合セルの途中は飛ばし、空のままのセルには書式だけを書く */
  private pushFill(items: CellInput[], r: number, c: number, o: FillOut, src: CellStyle | undefined) {
    if (this.inMergeTail(r, c)) return;
    const style = diffStyle(this.sheet.style(r, c), src);
    if (o.input === '' && !o.fmt) {
      const cur = this.sheet.get(r, c);
      if (!cur || (cur.v === null && !cur.f && !cur.fmt)) {
        if (style) items.push({ pos: this.pos(r, c), style });
        return;
      }
    }
    items.push({ pos: this.pos(r, c), input: o.input, fmt: o.fmt ?? 'General', ...(style ? { style } : {}) });
  }

  /** Ctrl+D（下へ）・Ctrl+R（右へ）。範囲の先頭の行（列）を写す。1行（列）だけなら上（左）のセルから写す */
  private async fillCopyKey(down: boolean) {
    const g = this.range();
    await this.settled();
    // 列・行をまるごと選んでいるときは、値のある所までにする
    const last = this.sheet.lastUsed();
    const r2 = g.r2 === MAX_ROW ? Math.max(g.r1, last.row) : g.r2;
    const c2 = g.c2 === MAX_COL ? Math.max(g.c1, last.col) : g.c2;
    const src = down ? (g.r1 === r2 ? g.r1 - 1 : g.r1) : g.c1 === c2 ? g.c1 - 1 : g.c1;
    if (src < 1) return;
    if (this.anyHidden(down ? src : g.r1, r2)) {
      this.toast(HIDDEN_FILL, 6000);
      return;
    }
    const count = (down ? r2 : c2) - src;
    if (count * ((down ? c2 - g.c1 : r2 - g.r1) + 1) > FILL_LIMIT) {
      this.toast(`範囲が広すぎるため埋めませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    const items: CellInput[] = [];
    if (down) {
      for (let c = g.c1; c <= c2; c++) fillCopy([this.sheet.source(src, c)], count, false, 'row').forEach((o, k) => this.pushFill(items, src + 1 + k, c, o, this.sheet.style(src, c)));
    } else {
      for (let r = g.r1; r <= r2; r++) fillCopy([this.sheet.source(r, src)], count, false, 'col').forEach((o, k) => this.pushFill(items, r, src + 1 + k, o, this.sheet.style(r, src)));
    }
    const skipped = await this.quickSetMany(items);
    if (skipped) this.toast(`編集中のセル ${skipped} 個には入力しませんでした`);
  }

  /* ---------- 書式（ツールバー・書式のコピー） ---------- */

  private buildFmtBar() {
    const bar = this.fmtBar;
    // ボタンを押しても表からフォーカスを外さない
    bar.addEventListener('mousedown', (e) => {
      if ((e.target as HTMLElement).closest('button')) e.preventDefault();
    });
    const font = bar.querySelector<HTMLSelectElement>('.font')!;
    const size = bar.querySelector<HTMLSelectElement>('.size')!;
    font.addEventListener('change', () => {
      void this.applyStyle({ font: font.value || null });
      this.wrap.focus();
    });
    size.addEventListener('change', () => {
      void this.applyStyle({ size: Number(size.value) });
      this.wrap.focus();
    });
    for (const b of bar.querySelectorAll<HTMLButtonElement>('button[data-k]')) b.addEventListener('click', () => void this.toggleStyle(b.dataset.k as ToggleKey));
    for (const b of bar.querySelectorAll<HTMLButtonElement>('button[data-h]'))
      b.addEventListener('click', () => {
        const h = b.dataset.h as 'left' | 'center' | 'right';
        // 押している寄せをもう一度押したら外す（Excel と同じ）
        void this.applyStyle({ h: b.classList.contains('on') ? null : h });
      });
    for (const b of bar.querySelectorAll<HTMLButtonElement>('button[data-v]'))
      b.addEventListener('click', () => void this.applyStyle({ v: b.classList.contains('on') ? null : (b.dataset.v as 'top' | 'middle') }));
    const num = bar.querySelector<HTMLSelectElement>('.numfmt')!;
    num.addEventListener('change', () => {
      if (num.value === 'more') void this.openFormat();
      else void this.applyFmt(num.value);
      this.wrap.focus();
    });
    for (const b of bar.querySelectorAll<HTMLButtonElement>('button[data-n]')) b.addEventListener('click', () => void this.applyFmt(b.dataset.n!));
    for (const b of bar.querySelectorAll<HTMLButtonElement>('button[data-d]')) b.addEventListener('click', () => void this.stepDec(Number(b.dataset.d) as 1 | -1));
    bar.querySelector('.autosum')!.addEventListener('click', () => void this.autoSum());
    for (const sp of bar.querySelectorAll<HTMLElement>('.split')) {
      const kind = sp.dataset.kind as ColorKind;
      sp.querySelector('.main')!.addEventListener('click', () => void this.applyColor(kind, this.lastColor[kind]));
      sp.querySelector('.drop')!.addEventListener('click', (e) => this.openPalette(kind, e.currentTarget as HTMLElement));
    }
    bar.querySelector('.merge')!.addEventListener('click', () => void this.toggleMerge());
    bar.querySelector('.filter')!.addEventListener('click', () => void this.toggleFilter());
    bar.querySelector('.freeze')!.addEventListener('click', () => this.toggleFreeze());
    bar.querySelector('.dv')!.addEventListener('click', () => void this.editValidation());
    const painter = bar.querySelector<HTMLButtonElement>('.painter')!;
    painter.addEventListener('click', (e) => {
      // 2回目のクリック（ダブルクリック）なら続けて貼る形にする
      if (e.detail === 2 && this.painter) {
        this.painter.sticky = true;
        this.refreshTools();
      } else if (this.painter) this.setPainter(null);
      else void this.startPainter();
    });
    // 図形の挿入：一覧を開き、選んだ図形を表の上で描く
    const ins = bar.querySelector<HTMLButtonElement>('.shape-insert')!;
    this.shapeMenu.innerHTML = SHAPE_MENU.map(
      ([k, name]) =>
        `<button data-kind="${k}" data-test="shape-${k}" title="${esc(name)}"><svg width="30" height="22"><path d="${shapePath(k, 28, 18)}" transform="translate(1,1)" fill="#dbe4f3" stroke="#2f528f"/></svg><span>${esc(name)}</span></button>`,
    ).join('');
    ins.addEventListener('click', () => {
      if (this.inserting) {
        this.setInserting(null);
        return;
      }
      const m = this.shapeMenu;
      if (!m.hidden) {
        m.hidden = true;
        return;
      }
      const r = ins.getBoundingClientRect();
      const host = (m.parentElement ?? this.el).getBoundingClientRect();
      m.hidden = false;
      // 右端からはみ出すときは左へずらす（「…」の一覧から開いたとき）
      m.style.left = `${Math.max(4, Math.min(r.left - host.left, host.width - m.offsetWidth - 4))}px`;
      m.style.top = `${r.bottom - host.top + 2}px`;
    });
    this.shapeMenu.addEventListener('mousedown', (e) => e.preventDefault());
    for (const b of this.shapeMenu.querySelectorAll<HTMLButtonElement>('button[data-kind]'))
      b.addEventListener('click', async () => {
        if (this.edit) await this.finishEdit(true);
        this.selectShape(null);
        this.setInserting(b.dataset.kind as ShapeKind);
        this.toast('表の上をドラッグして図形を描きます（クリックだけなら標準の大きさ。Esc でやめる）', 4000);
        this.wrap.focus();
      });
    // 罫線：主ボタンは最後に選んだ種類を引き、▾ で一覧を開く
    const bsp = bar.querySelector<HTMLElement>('.border-split')!;
    const bmain = bsp.querySelector<HTMLButtonElement>('.main')!;
    const paintBorderBtn = () => {
      bmain.innerHTML = borderIcon(this.lastBorder);
      bmain.title = `罫線：${BORDER_KINDS.find(([k]) => k === this.lastBorder)![1]}`;
    };
    paintBorderBtn();
    bmain.addEventListener('click', () => void this.applyBorder(this.lastBorder));
    this.borderMenu.innerHTML = BORDER_KINDS.map(([k, name]) => `<button data-kind="${k}" data-test="border-${k}">${borderIcon(k)}<span>${esc(name)}</span></button>`).join('');
    bsp.querySelector('.drop')!.addEventListener('click', () => {
      const m = this.borderMenu;
      if (!m.hidden) {
        m.hidden = true;
        return;
      }
      const r = bsp.getBoundingClientRect();
      const host = (m.parentElement ?? this.el).getBoundingClientRect();
      m.hidden = false;
      // 右端からはみ出すときは左へずらす（「…」の一覧から開いたとき）
      m.style.left = `${Math.max(4, Math.min(r.left - host.left, host.width - m.offsetWidth - 4))}px`;
      m.style.top = `${r.bottom - host.top + 2}px`;
    });
    this.borderMenu.addEventListener('mousedown', (e) => e.preventDefault());
    for (const b of this.borderMenu.querySelectorAll<HTMLButtonElement>('button[data-kind]'))
      b.addEventListener('click', () => {
        this.borderMenu.hidden = true;
        this.lastBorder = b.dataset.kind as BorderKind;
        paintBorderBtn();
        void this.applyBorder(this.lastBorder);
      });
    document.addEventListener('mousedown', this.onDocDown, true);
    this.paintSwatches();
    // 幅が足りないときは、右端のまとまりから「…」の中へ移す（2段に折り返さない）
    const more = bar.querySelector<HTMLButtonElement>('.fmt-more')!;
    const pop = bar.querySelector<HTMLElement>('.fmt-more-pop')!;
    more.addEventListener('click', () => {
      pop.hidden = !pop.hidden;
      more.classList.toggle('on', !pop.hidden);
    });
    // 通知の中で DOM を動かすと「ResizeObserver loop」のエラーになりうるので、次の描画の前にまとめて並べ直す
    this.fmtRO = new ResizeObserver(() => {
      cancelAnimationFrame(this.fmtFrame);
      this.fmtFrame = requestAnimationFrame(() => this.fitFmtBar());
    });
    this.fmtRO.observe(bar);
    // 文字の読み込みでボタンの幅が変わることがある（バーの幅は変わらないので、上では気づけない）
    void document.fonts?.ready.then(() => this.fitFmtBar());
  }

  private fmtGroups: HTMLElement[] | null = null;
  /** 書式バーを1段に収める：入らないまとまりを「…」の一覧へ移す */
  private fitFmtBar() {
    const bar = this.fmtBar;
    if (!bar?.isConnected) return;
    const more = bar.querySelector<HTMLButtonElement>('.fmt-more')!;
    const pop = bar.querySelector<HTMLElement>('.fmt-more-pop')!;
    // いったん全部バーに元の順で戻してから、はみ出す分を移す（数値の形式のまとまりを先に、あとは後ろから）
    this.fmtGroups ??= [...bar.querySelectorAll<HTMLElement>(':scope > .grp')];
    if (pop.childElementCount) for (const g of this.fmtGroups) bar.insertBefore(g, more);
    const limit = () => bar.getBoundingClientRect().right - parseFloat(getComputedStyle(bar).paddingRight);
    const over = (el: HTMLElement) => el.getBoundingClientRect().right > limit() + 0.5;
    const inBar = () => [...bar.querySelectorAll<HTMLElement>(':scope > .grp')];
    more.hidden = true;
    if (!over(inBar().at(-1)!)) {
      pop.hidden = true;
      more.classList.remove('on');
      return;
    }
    more.hidden = false;
    while (inBar().length > 1 && over(more)) pop.prepend(inBar().find((g) => g.dataset.fold) ?? inBar().at(-1)!);
  }

  /** 選んでいる範囲に罫線を引く（消す）。図形を選んでいるときは何もしない */
  private async applyBorder(kind: BorderKind) {
    if (this.selShape) return;
    if (this.edit) await this.finishEdit(true);
    const g = this.usedRange();
    if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > FILL_LIMIT) {
      this.toast(`選んでいる範囲が広すぎるため罫線を引きませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    const sel = this.range();
    const open = { bottom: g.r2 < sel.r2, right: g.c2 < sel.c2 };
    const patches = borderPatches(g, kind, (r, c) => this.sheet.style(r, c), '#000000', { row: MAX_ROW, col: MAX_COL }, (r, c) => this.mergeAt(r, c), open);
    const skipped = await this.quickSetMany(patches.map((p) => ({ pos: this.pos(p.row, p.col), style: p.patch })));
    this.render();
    if (skipped) this.toast(`編集中のセル ${skipped} 個は罫線を変えませんでした`);
  }

  /** アクティブセルの書式 */
  private curStyle() {
    return this.sheet.style(this.sel.row, this.sel.col);
  }

  /** ツールバーをアクティブセルの書式に合わせる */
  private refreshTools() {
    if (!this.fmtBar) return;
    const st = this.curStyle();
    const def = this.session.workbook.defaultFont;
    const font = this.fmtBar.querySelector<HTMLSelectElement>('.font')!;
    const size = this.fmtBar.querySelector<HTMLSelectElement>('.size')!;
    const fonts = [...new Set([...(def.name ? [def.name] : []), ...FONTS, ...(st?.font ? [st.font] : [])])];
    const fopts = (def.name ? '' : '<option value="">（既定のフォント）</option>') + fonts.map((f) => `<option value="${esc(f)}">${esc(f)}</option>`).join('');
    if (font.dataset.opts !== fopts) {
      font.innerHTML = fopts;
      font.dataset.opts = fopts;
    }
    font.value = st?.font ?? def.name ?? '';
    const fsize = st?.size ?? def.size;
    const sizes = [...new Set([...SIZES, def.size, fsize])].sort((a, b) => a - b);
    const sopts = sizes.map((n) => `<option value="${n}">${n}</option>`).join('');
    if (size.dataset.opts !== sopts) {
      size.innerHTML = sopts;
      size.dataset.opts = sopts;
    }
    size.value = String(fsize);
    for (const b of this.fmtBar.querySelectorAll<HTMLButtonElement>('button[data-k]')) b.classList.toggle('on', !!st?.[b.dataset.k as ToggleKey]);
    for (const b of this.fmtBar.querySelectorAll<HTMLButtonElement>('button[data-h]')) b.classList.toggle('on', st?.h === b.dataset.h);
    for (const b of this.fmtBar.querySelectorAll<HTMLButtonElement>('button[data-v]')) b.classList.toggle('on', st?.v === b.dataset.v);
    const num = this.fmtBar.querySelector<HTMLSelectElement>('.numfmt')!;
    const fmt = this.sheet.fmt(this.sel.row, this.sel.col) ?? 'General';
    const nopts = FMT_PRESETS.map((p) => `<option value="${esc(p.fmt)}">${esc(p.name)}</option>`).join('') + (FMT_PRESETS.some((p) => p.fmt === fmt) ? '' : `<option value="${esc(fmt)}">ユーザー定義</option>`) + '<option value="more">その他…</option>';
    if (num.dataset.opts !== nopts) {
      num.innerHTML = nopts;
      num.dataset.opts = nopts;
    }
    num.value = fmt;
    this.fmtBar.querySelector('.painter')!.classList.toggle('on', !!this.painter);
    const g = this.range();
    this.fmtBar.querySelector('.merge')!.classList.toggle('on', this.merges.some((m) => overlaps(m, g)));
    this.fmtBar.querySelector('.filter')!.classList.toggle('on', !!this.flt());
    const fz = this.view().freeze;
    this.fmtBar.querySelector('.freeze')!.classList.toggle('on', fz.rows > 0 || fz.cols > 0);
    this.fmtBar.querySelector('.dv')!.classList.toggle('on', !!this.sheet.validations.length && !!ruleIn(this.sheet.validations, g));
    // 図形を選んでいる間は、枠線の色を出し、文字の大きさ・横の配置を図形に合わせる
    const shape = this.selShape ? this.findShape(this.selShape) : undefined;
    const lineSplit = this.fmtBar.querySelector<HTMLElement>('.split[data-kind="line"]')!;
    if (lineSplit.hidden !== !shape) {
      lineSplit.hidden = !shape;
      this.fitFmtBar(); // ボタンが増減して幅が変わる
    }
    if (shape) {
      const sz = shape.textSize ?? 11;
      if (![...size.options].some((o) => o.value === String(sz))) {
        size.add(new Option(String(sz), String(sz)));
        size.dataset.opts = '';
      }
      size.value = String(sz);
      const h = shape.align === 'ctr' ? 'center' : shape.align === 'r' ? 'right' : shape.align === 'l' ? 'left' : undefined;
      for (const b of this.fmtBar.querySelectorAll<HTMLButtonElement>('button[data-h]')) b.classList.toggle('on', h === b.dataset.h);
      for (const b of this.fmtBar.querySelectorAll<HTMLButtonElement>('button[data-k]')) b.classList.remove('on');
    }
  }

  /* ---------- フィルター（自分の画面だけ） ---------- */

  private flt() {
    return this.filters.get(this.sheet.name.toLowerCase());
  }

  /** (r, c) に値か数式があるか */
  private filled = (r: number, c: number) => {
    const cell = this.sheet.get(r, c);
    return !!cell && (cell.v !== null || !!cell.f);
  };

  /** (r, c) の画面に出している文字 */
  private shownText = (r: number, c: number) => {
    const cell = this.sheet.get(r, c);
    return cell ? displayText(this.session.viewEngine.value(this.sheet, r, c).value, cell.fmt) : '';
  };

  /** 表の下に書き足した行まで、フィルターの範囲を伸ばす（隠す行はもう一度絞り込むまでそのまま。Excel と同じ） */
  private growFilter() {
    const st = this.flt();
    if (st) st.r2 = extendBottom(this.filled, st, this.sheet.maxRow);
  }

  /** 条件から隠す行を決め直して、表を描き直す */
  private applyFilter(recompute = true) {
    const st = this.flt();
    if (st && recompute) {
      this.growFilter();
      st.hidden = hiddenRows(st, this.look);
    }
    this.layoutRows();
    // 選んでいるセルが隠れたら、表の見出しへ移す
    if (st && this.hid(this.sel.row)) this.select(st.header, this.sel.col);
    else this.render();
    this.refreshTools();
  }

  /** フィルターを変えて、元に戻せるように記録する（next が null なら外す） */
  private setFilter(next: FilterState | null) {
    const key = this.sheet.name.toLowerCase();
    const before = cloneFilter(this.filters.get(key));
    if (next) this.filters.set(key, next);
    else this.filters.delete(key);
    this.applyFilter();
    this.recordStep({ fltSheet: key, before, after: cloneFilter(this.filters.get(key)) });
  }

  /** フィルターをかける・外す。範囲は、複数のセルを選んでいればその範囲、そうでなければ周りの続いた表 */
  private async toggleFilter() {
    if (this.edit) await this.finishEdit(true);
    this.fltMenu.hidden = true;
    const key = this.sheet.name.toLowerCase();
    if (this.filters.has(key)) {
      this.setFilter(null);
      return;
    }
    await this.settled();
    const g = this.isMulti() ? this.usedRange() : currentRegion(this.filled, this.sel.row, this.sel.col, this.sheet.maxRow, this.sheet.maxCol);
    if (!g) {
      this.toast('フィルターをかける表の中のセルを選んでから押してください', 4000);
      return;
    }
    this.setFilter({ header: g.r1, c1: g.c1, c2: g.c2, r2: g.r2, conds: new Map(), hidden: new Set() });
  }

  /** 色・数でのフィルター・並べ替えに使う、セルの見え方 */
  private get look(): Look {
    return {
      text: this.shownText,
      num: (r, c) => {
        const v = this.session.viewEngine.value(this.sheet, r, c).value;
        return typeof v === 'number' ? v : null;
      },
      style: (r, c) => this.sheet.style(r, c),
    };
  }

  /**
   * 表のデータ行を、列 col で並べ替える（見えている行だけ。隠れている行は動かさない。Excel と同じ）。
   * セルの中身と書式を書き換えるので、保存と共同編集に流れ、Ctrl+Z で戻せる
   */
  private async sortBy(col: number, key: SortKey) {
    this.fltMenu.hidden = true;
    this.wrap.focus();
    if (this.edit) await this.finishEdit(true);
    await this.settled();
    const st = this.flt();
    if (!st) return;
    this.growFilter();
    const area = { r1: st.header + 1, c1: st.c1, r2: st.r2, c2: st.c2 };
    if (area.r2 < area.r1) return;
    if (this.merges.some((m) => overlaps(m, area))) {
      this.toast('並べ替える範囲に結合したセルがあるため、並べ替えませんでした（結合を解除してから並べ替えてください）', 6000);
      return;
    }
    if (this.hasLink(this.sheet, area)) {
      this.toast('並べ替える範囲にリンクの付いたセルがあるため、並べ替えませんでした（リンクが別の行に付いてしまうため）', 6000);
      return;
    }
    const rows: number[] = [];
    for (let r = area.r1; r <= area.r2; r++) if (!this.hid(r)) rows.push(r);
    const order = sortOrder(rows, this.look, col, key);
    const items: CellInput[] = [];
    rows.forEach((t, i) => {
      const s = order[i];
      if (s === t) return;
      for (let c = area.c1; c <= area.c2; c++) {
        const o = copyCell(this.sheet.source(s, c), t - s, 0);
        const now = copyCell(this.sheet.source(t, c), 0, 0);
        const style = diffStyle(this.sheet.style(t, c), this.sheet.style(s, c));
        // 中身も書式も変わらないセルは書かない（共同編集の衝突を減らす）
        if (o.input === now.input && (o.fmt ?? 'General') === (now.fmt ?? 'General') && !style) continue;
        items.push({ pos: this.pos(t, c), input: o.input, fmt: o.fmt ?? 'General', ...(style ? { style } : {}) });
      }
    });
    if (!items.length) {
      this.toast('すでにこの順に並んでいます');
      return;
    }
    if (items.length > FILL_LIMIT) {
      this.toast(`表が大きすぎるため並べ替えませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    const busy = items.find((it) => this.session.lockedBy(it.pos));
    if (busy) {
      this.toast(`並べ替える範囲の ${toAddr(busy.pos.row, busy.pos.col)} を、ほかの人が編集中のため、並べ替えませんでした`, 6000);
      return;
    }
    const skipped = await this.quickSetMany(items);
    if (skipped) this.toast(`編集中のセル ${skipped} 個は並べ替えられませんでした`, 5000);
    this.render();
  }

  /** 列 col のメニュー（並べ替え・色フィルター・テキスト／数値フィルター・値の一覧）を出す。もう一度押したら閉じる */
  private openFilterMenu(col: number, btn: HTMLElement) {
    const m = this.fltMenu;
    const st = this.flt();
    if (!st) return;
    if (!m.hidden && m.dataset.col === String(col)) {
      m.hidden = true;
      return;
    }
    this.palette.hidden = true;
    m.dataset.col = String(col);
    const look = this.look;
    const cond = st.conds.get(col);
    const name = colToName(col);
    const numeric = isNumberColumn(st, look, col);
    const fills = columnColors(st, look, col, 'fill');
    const fonts = columnColors(st, look, col, 'color');
    const hasColor = (list: (string | null)[]) => list.some((c) => c !== null);
    const anyColor = hasColor(fills) || hasColor(fonts);
    const close = () => {
      m.hidden = true;
      this.wrap.focus();
    };
    /** 条件を変えて閉じる（null ならこの列の条件を外す） */
    const apply = (next: ColCond | null) => {
      const s2 = cloneFilter(st)!;
      if (next) s2.conds.set(col, next);
      else s2.conds.delete(col);
      close();
      this.setFilter(s2);
    };
    const place = () => {
      const r = btn.getBoundingClientRect();
      const host = (m.parentElement ?? this.el).getBoundingClientRect();
      m.hidden = false;
      m.style.left = `${Math.max(4, Math.min(r.right - host.left - m.offsetWidth, host.width - m.offsetWidth - 4))}px`;
      m.style.top = `${r.bottom - host.top + 2}px`;
    };
    m.onkeydown = (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        close();
      } else if (e.key === 'Enter' && !(e.target instanceof HTMLButtonElement)) {
        const ok = m.querySelector<HTMLButtonElement>('.btns .ok');
        if (ok && !ok.disabled) {
          e.preventDefault();
          ok.click();
        }
      }
    };

    /** 色の一覧（並べ替え・フィルターで共通）。pick に選んだ色を渡す */
    const colorPanel = (title: string, pick: (target: ColorTarget, color: string | null) => void, test: string) => {
      const sw = (target: ColorTarget, list: (string | null)[]) =>
        list
          .map((c, i) => {
            const on = cond?.kind === 'color' && test === 'flt' && cond.target === target && cond.color === c ? ' on' : '';
            const label = c ?? (target === 'fill' ? '塗りつぶしなし' : '自動');
            const chip = target === 'fill' ? `<span class="chip" style="background:${c ?? 'transparent'}"></span>` : `<span class="chip font" style="color:${c ?? '#000'}">A</span>`;
            return `<button class="mi${on}" data-test="${test}-${target}-${i}" data-t="${target}" data-i="${i}">${chip}${esc(label)}</button>`;
          })
          .join('');
      m.innerHTML = `
        <div class="fh">${esc(name)} 列：${title}</div>
        ${hasColor(fills) ? `<div class="sh">セルの色で</div>${sw('fill', fills)}` : ''}
        ${hasColor(fonts) ? `<div class="sh">フォントの色で</div>${sw('color', fonts)}` : ''}
        <div class="btns"><button class="back">戻る</button></div>`;
      for (const b of m.querySelectorAll<HTMLButtonElement>('button[data-t]')) {
        b.addEventListener('click', () => {
          const t = b.dataset.t as ColorTarget;
          pick(t, (t === 'fill' ? fills : fonts)[Number(b.dataset.i)]);
        });
      }
      m.querySelector('.back')!.addEventListener('click', main);
      m.querySelector<HTMLButtonElement>('button[data-t]')?.focus();
    };

    /** テキスト・数値フィルター（2つの条件）。数の列ではトップテン・平均も出す */
    const customPanel = () => {
      const textOps: [RuleOp, string][] = [
        ['eq', '指定の値に等しい'],
        ['ne', '指定の値に等しくない'],
        ['begins', '指定の値で始まる'],
        ['nbegins', '指定の値で始まらない'],
        ['ends', '指定の値で終わる'],
        ['nends', '指定の値で終わらない'],
        ['has', '指定の値を含む'],
        ['nhas', '指定の値を含まない'],
      ];
      const numOps: [RuleOp, string][] = [
        ['gt', 'より大きい'],
        ['ge', '以上'],
        ['lt', 'より小さい'],
        ['le', '以下'],
      ];
      const ops = numeric ? [...textOps.slice(0, 2), ...numOps, ...textOps.slice(2)] : [...textOps, ...numOps];
      const cur = cond?.kind === 'custom' ? cond : null;
      const opts = (sel: RuleOp | '', none: boolean) =>
        (none ? `<option value="">（なし）</option>` : '') + ops.map(([v, l]) => `<option value="${v}" ${v === sel ? 'selected' : ''}>${l}</option>`).join('');
      const top = cond?.kind === 'top' ? cond : null;
      m.innerHTML = `
        <div class="fh">${esc(name)} 列：${numeric ? '数値' : 'テキスト'}フィルター</div>
        <div class="rule"><select class="op1" data-test="flt-op1">${opts(cur?.a.op ?? (numeric ? 'gt' : 'has'), false)}</select><input class="v1" data-test="flt-v1" value="${esc(cur?.a.v ?? '')}" /></div>
        <div class="join"><label><input type="radio" name="flt-join" value="and" ${cur?.or ? '' : 'checked'} /> かつ</label><label><input type="radio" name="flt-join" value="or" data-test="flt-or" ${cur?.or ? 'checked' : ''} /> または</label></div>
        <div class="rule"><select class="op2" data-test="flt-op2">${opts(cur?.b?.op ?? '', true)}</select><input class="v2" data-test="flt-v2" value="${esc(cur?.b?.v ?? '')}" /></div>
        <div class="hint">? は任意の1文字、* は任意の文字列（「等しい」「等しくない」で使えます）</div>
        ${
          numeric
            ? `<div class="sh">そのほか</div>
        <div class="top"><select class="tb" data-test="flt-top-dir"><option value="top">上位</option><option value="bottom" ${top?.bottom ? 'selected' : ''}>下位</option></select><input class="tn" type="number" min="1" max="500" value="${top?.n ?? 10}" data-test="flt-top-n" /><select class="tu"><option value="items">項目</option><option value="percent" ${top?.percent ? 'selected' : ''}>パーセント</option></select><button class="tok" data-test="flt-top">トップテン</button></div>
        <button class="mi${cond?.kind === 'avg' && !cond.below ? ' on' : ''}" data-test="flt-above">平均より上</button>
        <button class="mi${cond?.kind === 'avg' && cond.below ? ' on' : ''}" data-test="flt-below">平均より下</button>`
            : ''
        }
        <div class="btns"><button class="back">戻る</button><button class="ok" data-test="flt-custom-ok">OK</button></div>`;
      const q = <T extends HTMLElement>(s: string) => m.querySelector<T>(s)!;
      const v1 = q<HTMLInputElement>('.v1');
      const ok = q<HTMLButtonElement>('.ok');
      const sync = () => (ok.disabled = v1.value.trim() === '' && !/^n?(eq|ne)$/.test(q<HTMLSelectElement>('.op1').value));
      v1.addEventListener('input', sync);
      q('.op1').addEventListener('change', sync);
      sync();
      ok.addEventListener('click', () => {
        const op2 = q<HTMLSelectElement>('.op2').value as RuleOp | '';
        apply({
          kind: 'custom',
          a: { op: q<HTMLSelectElement>('.op1').value as RuleOp, v: v1.value.trim() },
          ...(op2 ? { b: { op: op2, v: q<HTMLInputElement>('.v2').value.trim() } } : {}),
          ...(op2 && q<HTMLInputElement>('input[value="or"]').checked ? { or: true } : {}),
        });
      });
      if (numeric) {
        q('.tok').addEventListener('click', () => {
          const n = Math.round(Number(q<HTMLInputElement>('.tn').value));
          const percent = q<HTMLSelectElement>('.tu').value === 'percent';
          if (!(n >= 1 && n <= (percent ? 100 : 500))) {
            this.toast(percent ? '1 から 100 までの数を入れてください' : '1 から 500 までの数を入れてください', 4000);
            return;
          }
          apply({ kind: 'top', n, ...(q<HTMLSelectElement>('.tb').value === 'bottom' ? { bottom: true } : {}), ...(percent ? { percent: true } : {}) });
        });
        q('[data-test="flt-above"]').addEventListener('click', () => apply({ kind: 'avg' }));
        q('[data-test="flt-below"]').addEventListener('click', () => apply({ kind: 'avg', below: true }));
      }
      q('.back').addEventListener('click', main);
      v1.focus();
    };

    /** 最初の画面：並べ替え・色・条件・検索欄・値の一覧 */
    const main = () => {
      const values = columnValues(st, look, col);
      const allow = cond?.kind === 'values' ? cond.allow : null;
      const on = (v: string) => !allow || allow.has(v);
      const kindName = cond ? { values: '', color: '色フィルター', custom: numeric ? '数値フィルター' : 'テキストフィルター', top: 'トップテン', avg: '平均' }[cond.kind] : '';
      m.innerHTML = `
        <div class="fh">${esc(name)} 列${kindName ? `（${kindName}で絞り込み中）` : ''}</div>
        <button class="mi" data-test="sort-asc">${numeric ? '小さい順' : '昇順'}で並べ替え</button>
        <button class="mi" data-test="sort-desc">${numeric ? '大きい順' : '降順'}で並べ替え</button>
        <button class="mi sub" data-test="sort-color" ${anyColor ? '' : 'disabled'}>色で並べ替え<span>▸</span></button>
        <hr />
        <button class="mi" data-test="flt-clear" ${cond ? '' : 'disabled'}>「${esc(name)}」の絞り込みをやめる</button>
        <button class="mi sub" data-test="flt-color" ${anyColor ? '' : 'disabled'}>色フィルター<span>▸</span></button>
        <button class="mi sub" data-test="flt-custom">${numeric ? '数値' : 'テキスト'}フィルター<span>▸</span></button>
        <input class="search" type="search" placeholder="検索" data-test="flt-search" />
        <label class="all"><input type="checkbox" data-test="flt-all" /> (すべて選択)</label>
        <div class="vals">${values
          .map((v, i) => `<label><input type="checkbox" data-i="${i}" ${on(v) ? 'checked' : ''} /> ${v === '' ? '<span class="blank">(空白セル)</span>' : esc(v)}</label>`)
          .join('')}</div>
        <div class="btns"><button class="cancel">キャンセル</button><button class="ok" data-test="flt-ok">OK</button></div>`;
      const all = m.querySelector<HTMLInputElement>('.all input')!;
      const boxes = [...m.querySelectorAll<HTMLInputElement>('.vals input')];
      const search = m.querySelector<HTMLInputElement>('.search')!;
      const ok = m.querySelector<HTMLButtonElement>('.ok')!;
      let touched = false;
      const shown = () => boxes.filter((b) => !b.parentElement!.hidden);
      const sync = () => {
        const list = shown();
        const n = list.filter((b) => b.checked).length;
        all.checked = list.length > 0 && n === list.length;
        all.indeterminate = n > 0 && n < list.length;
        ok.disabled = n === 0;
      };
      sync();
      // 検索：合う値だけを出して全部に印を付ける（OK で、出ている値のうち印の付いたものだけ残す。Excel と同じ）
      search.addEventListener('input', () => {
        const w = search.value.trim().toLowerCase();
        for (const b of boxes) {
          const v = values[Number(b.dataset.i)];
          b.parentElement!.hidden = !!w && !v.toLowerCase().includes(w);
          if (w) b.checked = !b.parentElement!.hidden;
          else b.checked = on(v);
        }
        touched = !!w;
        sync();
      });
      all.addEventListener('change', () => {
        for (const b of shown()) b.checked = all.checked;
        touched = true;
        sync();
      });
      for (const b of boxes)
        b.addEventListener('change', () => {
          touched = true;
          sync();
        });
      ok.addEventListener('click', () => {
        // 色・条件で絞り込んでいる列で、一覧に触らずに OK したときは、そのままにする
        if (cond && cond.kind !== 'values' && !touched) return close();
        const list = search.value.trim() ? shown() : boxes;
        const picked = list.filter((b) => b.checked).map((b) => values[Number(b.dataset.i)]);
        if (!search.value.trim() && picked.length === values.length) return apply(null);
        // 一覧に出ていない値（ほかの列の条件で隠れていた行の値）は、これまでの条件のままにする
        const keep = allow && !search.value.trim() ? [...allow].filter((v) => !values.includes(v)) : [];
        apply({ kind: 'values', allow: new Set([...keep, ...picked]) });
      });
      m.querySelector('.cancel')!.addEventListener('click', close);
      m.querySelector('[data-test="flt-clear"]')!.addEventListener('click', () => apply(null));
      m.querySelector('[data-test="sort-asc"]')!.addEventListener('click', () => void this.sortBy(col, {}));
      m.querySelector('[data-test="sort-desc"]')!.addEventListener('click', () => void this.sortBy(col, { desc: true }));
      m.querySelector('[data-test="sort-color"]')!.addEventListener('click', () => colorPanel('色で並べ替え（選んだ色を上に）', (target, color) => void this.sortBy(col, { target, color }), 'sort'));
      m.querySelector('[data-test="flt-color"]')!.addEventListener('click', () => colorPanel('色フィルター', (target, color) => apply({ kind: 'color', target, color }), 'flt'));
      m.querySelector('[data-test="flt-custom"]')!.addEventListener('click', customPanel);
      ok.focus();
    };

    main();
    place();
    m.querySelector<HTMLButtonElement>('.btns .ok')?.focus();
  }

  /** 色のボタンの下の帯を、最後に選んだ色にする */
  private paintSwatches() {
    for (const sp of this.fmtBar.querySelectorAll<HTMLElement>('.split')) {
      const c = this.lastColor[sp.dataset.kind as ColorKind];
      const sw = sp.querySelector<HTMLElement>('.swatch')!;
      sw.style.background = c ?? 'transparent';
      sw.classList.toggle('none', !c);
    }
  }

  /** 選んでいる範囲（列・行をまるごと選んでいるときは、値のある所まで） */
  private usedRange(): Merge {
    const g = this.range();
    const last = this.sheet.lastUsed();
    return {
      r1: g.r1,
      c1: g.c1,
      r2: g.r2 === MAX_ROW ? Math.max(g.r1, Math.min(g.r2, last.row)) : g.r2,
      c2: g.c2 === MAX_COL ? Math.max(g.c1, Math.min(g.c2, last.col)) : g.c2,
    };
  }

  /** 選んでいる範囲の書式を変える。結合セルの途中と、変わらないセルは飛ばす */
  private async applyStyle(patch: StylePatch) {
    if (this.selShape) return this.styleShape(patch);
    if (this.edit) await this.finishEdit(true);
    const g = this.usedRange();
    if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > FILL_LIMIT) {
      this.toast(`選んでいる範囲が広すぎるため書式を変えませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    const def = this.session.workbook.defaultFont;
    const items: CellInput[] = [];
    for (let r = g.r1; r <= g.r2; r++)
      for (let c = g.c1; c <= g.c2; c++) {
        if (this.inMergeTail(r, c) || this.hid(r)) continue;
        const cur = this.sheet.style(r, c);
        if (!sameStyle(cur, patchStyle(cur, patch, def))) items.push({ pos: this.pos(r, c), style: patch });
      }
    const skipped = await this.quickSetMany(items);
    this.render();
    if (skipped) this.toast(`編集中のセル ${skipped} 個は書式を変えませんでした`);
  }

  /** 太字・斜体・下線・取り消し線を、アクティブセルの状態の逆にする */
  private toggleStyle(k: ToggleKey) {
    const st = this.curStyle();
    return this.applyStyle(k === 'underline' ? { underline: st?.underline ? null : 'single' } : { [k]: !st?.[k] });
  }

  private applyColor(kind: ColorKind, c: string | null) {
    this.lastColor[kind] = c;
    this.paintSwatches();
    this.palette.hidden = true;
    if (this.selShape) return this.styleShape({ [kind]: c });
    if (kind === 'line') return;
    return this.applyStyle({ [kind]: c });
  }

  /** 色を選ぶ一覧を出す（なし・テーマの色・標準の色・その他の色） */
  private openPalette(kind: ColorKind, btn: HTMLElement) {
    const p = this.palette;
    if (!p.hidden && p.dataset.kind === kind) {
      p.hidden = true;
      return;
    }
    const cell = (hex: string, name: string) => `<button class="sw" data-c="${hex}" title="${esc(name)}" style="background:${hex}"></button>`;
    const hex = (i: number, tint?: number) => resolveColor({ theme: i, ...(tint ? { tint } : {}) } as any, THEME)!;
    let theme = '';
    for (let i = 0; i < THEME.length; i++) {
      theme += `<div class="col">${cell(hex(i), THEME_NAMES[i])}`;
      for (const t of TINTS(i)) theme += cell(hex(i, t), `${THEME_NAMES[i]}、${t > 0 ? '白' : '黒'} + ${Math.round(Math.abs(t) * 100)}%`);
      theme += '</div>';
    }
    p.dataset.kind = kind;
    p.innerHTML = `
      <button class="auto" data-c="" data-test="palette-none">${kind === 'fill' ? '塗りつぶしなし' : kind === 'line' ? '枠線なし' : '自動'}</button>
      <div class="ph">テーマの色</div><div class="theme">${theme}</div>
      <div class="ph">標準の色</div><div class="std">${STANDARD.map(([h, n]) => cell(h, n)).join('')}</div>
      <label class="more">その他の色…<input type="color" data-test="palette-more" value="${this.lastColor[kind] ?? '#000000'}" /></label>`;
    p.querySelectorAll<HTMLButtonElement>('button[data-c]').forEach((b) =>
      b.addEventListener('click', () => {
        void this.applyColor(kind, b.dataset.c || null);
        this.wrap.focus();
      }),
    );
    p.querySelector<HTMLInputElement>('input[type=color]')!.addEventListener('change', (e) => {
      void this.applyColor(kind, (e.target as HTMLInputElement).value.toLowerCase());
      this.wrap.focus();
    });
    const r = btn.getBoundingClientRect();
    const host = (p.parentElement ?? this.el).getBoundingClientRect();
    p.hidden = false;
    p.style.left = `${Math.max(4, Math.min(r.left - host.left - 24, host.width - p.offsetWidth - 4))}px`;
    p.style.top = `${r.bottom - host.top + 2}px`;
  }

  /** 書式のコピー：選んでいる範囲の書式を取る */
  private async startPainter() {
    if (this.edit) await this.finishEdit(true);
    const g = this.usedRange();
    if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > FILL_LIMIT) {
      this.toast(`選んでいる範囲が広すぎるため書式をコピーしませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    const cells: (CellStyle | undefined)[][] = [];
    for (let r = g.r1; r <= g.r2; r++) {
      const line: (CellStyle | undefined)[] = [];
      for (let c = g.c1; c <= g.c2; c++) line.push(this.sheet.style(r, c));
      cells.push(line);
    }
    this.setPainter({ cells, sticky: false });
    this.wrap.focus();
  }

  private setPainter(p: Editor['painter']) {
    this.painter = p;
    this.wrap.classList.toggle('painting', !!p);
    this.refreshTools();
  }

  /** 書式のコピー：選び終えた範囲に貼る。1セルだけ選んだらコピー元と同じ大きさに、広い範囲には繰り返して貼る */
  private async paint() {
    const pt = this.painter;
    if (!pt) return;
    if (!pt.sticky) this.setPainter(null);
    const g = this.usedRange();
    const h = pt.cells.length;
    const w = pt.cells[0].length;
    const one = !this.isMulti();
    const r2 = one ? Math.min(MAX_ROW, g.r1 + h - 1) : g.r2;
    const c2 = one ? Math.min(MAX_COL, g.c1 + w - 1) : g.c2;
    if ((r2 - g.r1 + 1) * (c2 - g.c1 + 1) > FILL_LIMIT) {
      this.toast(`範囲が広すぎるため書式を貼りませんでした（${FILL_LIMIT.toLocaleString()} セルまで）`, 5000);
      return;
    }
    const items: CellInput[] = [];
    for (let r = g.r1; r <= r2; r++)
      for (let c = g.c1; c <= c2; c++) {
        if (this.inMergeTail(r, c) || this.hid(r)) continue;
        const style = diffStyle(this.sheet.style(r, c), pt.cells[(r - g.r1) % h][(c - g.c1) % w]);
        if (style) items.push({ pos: this.pos(r, c), style });
      }
    const skipped = await this.quickSetMany(items);
    this.anchor = { row: g.r1, col: g.c1 };
    this.ext = { row: r2, col: c2 };
    this.ensureSize(r2, c2);
    this.setActive(this.sel.row, this.sel.col, false);
    if (skipped) this.toast(`編集中のセル ${skipped} 個には書式を貼りませんでした`);
  }

  /* ---------- 保存 ---------- */

  async save(force: boolean) {
    if (this.saving) return;
    if (this.edit) await this.finishEdit(true);
    // 図形の文字を入力中なら、確定して書き終えてから保存する
    if (this.shapeEdit) {
      this.closeShapeText(true);
      await this.settled();
    }
    this.saving = true;
    this.refreshStatus();
    try {
      const r = await this.session.save(force);
      const lost = r.lost ? `。シートが無くなっていたため、${r.lost} 個のセルの変更は保存できませんでした` : '';
      const pulled = (r.pulled ? `。他の人の変更 ${r.pulled} 個を画面に反映しました` : '') + lost;
      if (r.ok) {
        this.unsaved = this.stillUnsaved();
        this.toast(`保存しました（控え：${r.backup}）${pulled}`, pulled ? 5000 : 3000);
      } else if (r.reason === 'nothing') {
        this.unsaved = this.stillUnsaved();
        this.toast(pulled ? `保存する変更はありません${pulled}` : '保存する変更はありません', pulled ? 5000 : 3000);
      } else if (r.reason === 'cancelled') {
        this.toast(`保存をやめました（変更はこの画面に残っています）${pulled}`, 5000);
      } else if (r.reason === 'busy') {
        this.toast(`${r.detail ? r.detail + ' さんが' : '他の人が'}保存中です。少し待ってからもう一度押してください`);
      } else {
        this.toast(r.detail ?? '保存できませんでした', 6000);
      }
    } catch (e) {
      this.toast(`保存できませんでした：${(e as Error).message ?? e}`, 6000);
    } finally {
      this.saving = false;
      this.refreshStatus();
    }
  }
}
