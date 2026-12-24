/**
 * save 方式：保存するときだけファイルサーバを読み書きする。
 *
 * - 開く：.xlsx を読むだけ（ops・presence・state.json は使わない。定期の読み書きもしない）
 * - 編集：手元のブックに当てるだけ。セルごとに「最初に触る前の入力」を覚えておく
 * - 保存：save.lock を取り、.xlsx の更新時刻を見る
 *     変わっていない → 自分の変更を書く（更新時刻ではなく中身の指紋で比べる。時刻の粒度が粗いファイルサーバでも見落とさない）
 *     変わっている   → 読み直して3方向で比べる（merge.ts）。相手だけ・自分だけの変更はそのまま合わせ、
 *                      同じセルを両方が違う値にしていたら、ロックを外して利用者に選ばせ、もう一度最初から
 * 他の人の選択中のセル・編集中の鍵は扱わない（同じセルの同時編集は保存のときに選ぶ）。
 */
import { toAddr } from './addr';
import { normRange, parseRange, putMerge } from './cellMerge';
import { copyLinks } from './links';
import { Engine } from './formula';
import { pivotEditMessage, pivotOverlap } from './pivots';
import { toBytes } from './fs';
import { formatNumber } from './format';
import { type Change, type Choice, type Choices, cellKey, changedCells, contentHash, keepMineCell, mergeStyle, planMerge } from './merge';
import { type Sheet, cellToInput } from './model';
import { type Shape, cleanShape, shapeSig } from './drawing';
import { type Validation, cleanRule, isRuleId, putRule, ruleFullSig } from './validation';
import {
  type CellInput,
  type CellPos,
  type ColWidth,
  MAX_COL_WIDTH,
  MAX_ROW_HEIGHT,
  type MergeChange,
  type RowHeight,
  type SaveResult,
  Session,
  type SessionOptions,
  type RuleChange,
  type ShapeChange,
  type StructRec,
  STRUCT_MOVED,
  applyFmt,
  applyInput,
  parseStructs,
  plainOp,
  putShape,
  validPos,
  typedInput,
} from './session';
import { type StructOp, StructError, applyStruct, isStructOp, parseRange as parseRect, rangeText, shiftCell, shiftInput, shiftLine, shiftRect, shiftRule, shiftShape } from './structure';
import { type CellStyle, type StylePatch, patchStyle, sameStyle } from './style';
import { BrokenXlsxError, readXlsx, writeXlsx } from './xlsxio';

/** 読めなければ null（壊れている）。それ以外の失敗はそのまま投げる */
async function readOrNull(fileName: string, bytes: Uint8Array) {
  try {
    return await readXlsx(fileName, bytes);
  } catch (e) {
    if (e instanceof BrokenXlsxError) return null;
    throw e;
  }
}

export interface Conflict extends Change {
  /** 画面に出す文字列（日付は日付で） */
  mineText: string;
  theirsText: string;
}

const show = (s: string | null, cell: Parameters<typeof cellToInput>[0]) =>
  s === null ? '' : cellToInput(cell, (v, f) => formatNumber(v, f));

/** 選んでもまた別の人に先を越されたときに、聞き直す回数の上限 */
const MAX_ROUNDS = 5;
/** 行・列の付け替えの途中で編集され、作り直す回数の上限 */
const MAX_SHIFT_ROUNDS = 10;

const colEditKey = (sheet: string, col: number) => `${sheet.toLowerCase()}\u0000${col}`;
const rowEditKey = (sheet: string, row: number) => `${sheet.toLowerCase()}\u0000r\u0000${row}`;
const mergeEditKey = (sheet: string, range: string) => `${sheet.toLowerCase()}\u0000m\u0000${range}`;

const shapeEditKey = (sheet: string, id: string) => `${sheet.toLowerCase()}\u0000s\u0000${id}`;
const findShape = (sh: Sheet | undefined, id: string) => sh?.shapes.find((x) => x.id === id) ?? null;
const sigOf = (s: Shape | null) => (s ? shapeSig(s) : '');
const ruleEditKey = (sheet: string, id: string) => `${sheet.toLowerCase()}\u0000v\u0000${id}`;
const findRule = (sh: Sheet | undefined, id: string) => sh?.validations.find((x) => x.id === id) ?? null;

/**
 * 中身の指紋が hash の .xlsx に、struct.json の何件目までが当たっているか。
 * 後ろから見て、ある操作の後の指紋と同じならその操作まで、前の指紋と同じならその手前まで。
 * どちらでもなければ（その後で誰かが保存した）全部当たっている
 */
export function epFor(list: StructRec[], hash: string): number {
  for (let i = list.length - 1; i >= 0; i--) {
    if (list[i].after === hash) return i + 1;
    if (list[i].before === hash) return i;
  }
  return list.length;
}

/** struct.json として読める形か（JSON の配列） */
function isStructJson(bytes: Uint8Array): boolean {
  try {
    return Array.isArray(JSON.parse(new TextDecoder().decode(bytes)));
  } catch {
    return false;
  }
}

const sameRec =(a: StructRec | undefined, b: StructRec | undefined) => !!a && !!b && JSON.stringify(plainOp(a)) === JSON.stringify(plainOp(b));

const hasMerge = (sh: Sheet, range: string) => sh.merges.some((m) => normRange(m) === range);

export class MergeSession extends Session {
  override readonly mode = 'save' as const;

  /** 手元のブックを作った .xlsx の中身の指紋 */
  private fileHash = '';
  /** 手元のブックの元になった .xlsx の中身（書き込みに失敗したとき、保存用のブックを作り直すのに使う） */
  private goodBytes: Uint8Array = new Uint8Array();
  /** 自分が変えたセルと、最初に触る前の入力・表示形式・書式 */
  private edits = new Map<string, { pos: CellPos; base: string; baseFmt?: string; baseStyle?: CellStyle }>();
  /** 自分が幅を変えた列と、最初に変える前の幅（undefined は標準の幅） */
  private colEdits = new Map<string, { sheet: string; col: number; base: number | undefined }>();
  /** 自分が高さを変えた行と、最初に変える前の高さ（undefined は標準の高さ） */
  private rowEdits = new Map<string, { sheet: string; row: number; base: number | undefined }>();
  /** 自分が結合・解除した範囲と、最初に変える前に結合していたか */
  private mergeEdits = new Map<string, { sheet: string; range: string; on: boolean; base: boolean }>();
  /** 自分が変えた図形と、最初に変える前の中身（null は無かった） */
  private shapeEdits = new Map<string, { sheet: string; id: string; base: Shape | null }>();
  /** 自分が変えた入力規則と、最初に変える前の中身（null は無かった） */
  private ruleEdits = new Map<string, { sheet: string; id: string; base: Validation | null }>();
  private workReady = false;
  /** 手元のブックを編集するたびに増やす（行・列の付け替えの途中で編集されたかを見る） */
  private localVer = 0;
  /** 実行中の保存（保存の途中や、ぶつかったセルを選んでいる間は次の保存を待たせる） */
  private running: Promise<SaveResult> | null = null;
  /** 自動保存でぶつかったセルが見つかった（手で保存して選ぶまで自動保存しない） */
  needsMerge = false;
  /** 外で書き戻せない内容（グラフなど）が足されていた。手で保存して確かめ直すまで自動保存しない */
  blockedReason = '';

  /** ぶつかったセルを利用者に選ばせる。null なら取り消し */
  resolveConflicts: (conflicts: Conflict[]) => Promise<Map<string, Choice> | null> = async () => null;
  /** 保存しようとした .xlsx が壊れていた。true ならこの画面の内容で上書きする（手で保存したときだけ聞く） */
  confirmBroken: (detail: string) => Promise<boolean> = async () => false;
  /** 新しい .xlsx を読み直してブックを差し替えた（画面はシートを取り直す） */
  onReload: () => void = () => {};

  constructor(o: SessionOptions) {
    super(o);
  }

  override async open() {
    const f = await this.dir.read(this.fileName);
    if (!f) throw new Error(`${this.fileName} が見つかりません`);
    this.loaded = await readXlsx(this.fileName, f.bytes);
    this.engine = new Engine(this.loaded.wb);
    this.fileHash = contentHash(f.bytes);
    this.goodBytes = f.bytes;
    const list = await this.readStructs();
    this.ep = epFor(list, this.fileHash);
    this.structs = list.slice(0, this.ep);
  }

  /** struct.json を読む（作業フォルダが無ければ空。save 方式は開くときに作業フォルダを作らない） */
  private async readStructs(): Promise<StructRec[]> {
    let w: typeof this.work;
    try {
      w = this.workReady ? this.work : await this.dir.getDir(this.fileName + '.coedit', false);
    } catch (e) {
      if (e instanceof DOMException && e.name === 'NotFoundError') return [];
      throw e;
    }
    // 書いている途中を読んだ・一時的に読めないときは、少し待って読み直す
    // （空として扱うと、履歴を消して書いたり、変更を古い位置に書いたりする）。ファイルが無いときだけ空
    for (let i = 0; ; i++) {
      let f: { bytes: Uint8Array } | null;
      let ok = false;
      try {
        f = await w.read('struct.json');
        if (!f) return [];
        ok = isStructJson(f.bytes);
      } catch {
        f = null;
      }
      if (f && ok) return parseStructs(f.bytes);
      if (i >= 4) throw new Error(`struct.json が壊れているか読めません。しばらくしてからもう一度試してください。直らないときは、作業フォルダ（${this.fileName}.coedit）の struct.json を消すか名前を変えると開けます`);
      await this.sleep(200);
    }
  }

  /**
   * 中身が cur の .xlsx まで、行・列の操作の履歴を進め、手元のブックの後に当たった操作を返す
   * （履歴が手元の続きでなければ、付け替えられないので空）
   */
  private async syncStructs(cur: { bytes: Uint8Array }): Promise<{ ops: StructOp[]; lost: boolean; commit: () => void }> {
    const list = await this.readStructs();
    const ep = epFor(list, contentHash(cur.bytes));
    const cont = this.structs.every((x, i) => sameRec(x, list[i]));
    const ops = cont && ep > this.ep ? list.slice(this.ep, ep).map(plainOp) : [];
    return {
      ops,
      // 履歴が差し替わった・.xlsx が操作の前に戻った：手元の変更をどこへ当てればよいか分からない
      lost: !cont || ep < this.ep,
      commit: () => {
        this.ep = ep;
        this.structs = list.slice(0, ep);
      },
    };
  }

  /** 保存用のブックを、基準の .xlsx から作り直す。画面のリンクも同じ中身に揃える */
  private async resetBook() {
    const l = await readXlsx(this.fileName, this.goodBytes);
    this.loaded.book = l.book;
    copyLinks(l.wb, this.loaded.wb);
  }

  /**
   * 手元のブックと未保存の変更の一覧を、行・列の操作の後の位置へ付け替える。
   * 基準（goodBytes）と、未保存を当てた中身をそれぞれ書き出して操作を当て、読み直す（消えた行・列の変更は捨てる）
   */
  private async shiftLocal(ops: StructOp[]): Promise<void> {
    let mine: Awaited<ReturnType<typeof readXlsx>>;
    let base: Awaited<ReturnType<typeof readXlsx>>;
    let baseBytes: Uint8Array;
    for (let round = 0; ; round++) {
      // 作っている間に編集されたら、その編集が抜けないように作り直す
      if (round >= MAX_SHIFT_ROUNDS) throw new StructError('編集が続いているため、変更を新しい位置へ移せませんでした');
      const ver = this.localVer;
      const written = new Map(this.loaded.written);
      let mineBytes: Uint8Array;
      try {
        mineBytes = await this.buildBook(
          [...this.edits.values()].map((e) => e.pos),
          [...this.colEdits.values()],
          [...this.rowEdits.values()],
          new Set([...this.mergeEdits.values()].map((e) => e.sheet)),
        );
        baseBytes = await writeXlsx(await readXlsx(this.fileName, this.goodBytes));
        for (const op of ops) {
          mineBytes = await applyStruct(mineBytes, op);
          baseBytes = await applyStruct(baseBytes, op);
        }
      } finally {
        // 保存用のブックに未保存の値が入ったので、元の .xlsx から作り直す（付け替えに失敗したときもこのまま使える）
        await this.resetBook();
        this.loaded.written = written;
      }
      mine = await readXlsx(this.fileName, mineBytes);
      base = await readXlsx(this.fileName, baseBytes);
      if (this.localVer === ver) break;
    }
    const pos = (sheet: string, row: number, col: number) => {
      let p: { row: number; col: number } | null = { row, col };
      for (const op of ops) if (p) p = shiftCell(op, sheet, p.row, p.col);
      return p;
    };
    const onSheet = (sheet: string, op: StructOp) => sheet.toLowerCase() === op.sheet.toLowerCase();
    const edits = new Map<string, { pos: CellPos; base: string; baseFmt?: string; baseStyle?: CellStyle }>();
    for (const e of this.edits.values()) {
      const p = pos(e.pos.sheet, e.pos.row, e.pos.col);
      if (!p) continue;
      const np = { sheet: e.pos.sheet, ...p };
      edits.set(cellKey(np), { ...e, pos: np, base: ops.reduce((s, op) => shiftInput(op, e.pos.sheet, s), e.base) });
    }
    const cols = new Map<string, { sheet: string; col: number; base: number | undefined }>();
    for (const e of this.colEdits.values()) {
      // 列幅は列の操作だけで動く（行の操作で消えたと見なさない）
      let c: number | null = e.col;
      for (const op of ops) if (c !== null) c = shiftLine(op, e.sheet, 'col', c);
      if (c !== null) cols.set(colEditKey(e.sheet, c), { ...e, col: c });
    }
    const rows = new Map<string, { sheet: string; row: number; base: number | undefined }>();
    for (const e of this.rowEdits.values()) {
      let r: number | null = e.row;
      for (const op of ops) if (r !== null) r = shiftLine(op, e.sheet, 'row', r);
      if (r !== null) rows.set(rowEditKey(e.sheet, r), { ...e, row: r });
    }
    const merges = new Map<string, { sheet: string; range: string; on: boolean; base: boolean }>();
    for (const e of this.mergeEdits.values()) {
      let r = parseRect(e.range);
      for (const op of ops) if (r && onSheet(e.sheet, op)) r = shiftRect(r, op);
      const range = r && normRange(rangeText(r));
      if (range) merges.set(mergeEditKey(e.sheet, range), { ...e, range });
    }
    const shapes = new Map<string, { sheet: string; id: string; base: Shape | null }>();
    for (const [k, e] of this.shapeEdits) shapes.set(k, { ...e, base: e.base && ops.reduce((s, op) => shiftShape(op, e.sheet, s), e.base) });
    const rules = new Map<string, { sheet: string; id: string; base: Validation | null }>();
    for (const [k, e] of this.ruleEdits) {
      let b: Validation | null = e.base;
      for (const op of ops) if (b) b = shiftRule(op, e.sheet, b);
      rules.set(k, { ...e, base: b });
    }
    this.edits = edits;
    this.colEdits = cols;
    this.rowEdits = rows;
    this.mergeEdits = merges;
    this.shapeEdits = shapes;
    this.ruleEdits = rules;
    // 画面のブックは未保存を当てたもの、保存用のブックは基準のもの（開いた直後に編集したときと同じ形）
    // リンクも基準のもの（未保存の変更で外れたリンクは mine に無いので、元に戻したときに画面に出なくなる）
    copyLinks(base.wb, mine.wb);
    this.loaded = { ...base, wb: mine.wb };
    this.engine = new Engine(mine.wb);
    this.goodBytes = baseBytes;
  }

  /** 手元のブックを作った後に .xlsx の中身が変わったか（更新時刻だけ変わって中身が同じなら、変わっていない） */
  private fileChanged(f: { bytes: Uint8Array }): boolean {
    return contentHash(f.bytes) !== this.fileHash;
  }

  /** 定期の読み書きはせず、自動保存だけ */
  override start() {
    this.stop();
    this.startAutosave();
  }
  override async leave() {
    this.stop();
  }
  override async tick() {}

  override async beginEdit(): Promise<boolean> {
    return true;
  }

  protected override async afterCommit(_pos: CellPos, _since?: number) {}

  protected override async commitNow(pos: CellPos, input: string) {
    const ng = validPos(pos) ? this.pivotBlockAt(pos) : undefined;
    if (ng) return this.onBlocked(ng);
    const p = this.applyLocal(pos, input);
    if (!p) return;
    this.engine.invalidate();
    this.onCells([p]);
  }

  protected override async commitManyNow(items: CellInput[]) {
    let blocked: string | undefined;
    const changed = items
      .filter((it) => {
        const ng = validPos(it.pos) ? this.pivotBlockAt(it.pos) : undefined;
        blocked ??= ng;
        return !ng;
      })
      .map((it) => this.applyLocal(it.pos, it.input, it.fmt, it.style))
      .filter((p): p is CellPos => !!p);
    if (blocked) this.onBlocked(blocked);
    if (!changed.length) return;
    this.engine.invalidate();
    this.onCells(changed);
  }

  /** 手元のブックに当てて、変更の一覧を更新する */
  private applyLocal(pos: CellPos, input: string | undefined, fmt?: string, style?: StylePatch): CellPos | undefined {
    if (!validPos(pos)) return;
    this.localVer++;
    const sh = this.loaded.wb.sheet(pos.sheet);
    if (!sh) return;
    const p = { sheet: sh.name, row: pos.row, col: pos.col };
    const k = cellKey(p);
    const prev = this.edits.get(k);
    const before = sh.get(p.row, p.col);
    const base = prev ? prev.base : cellToInput(before);
    const baseFmt = prev ? prev.baseFmt : before?.fmt;
    const baseStyle = prev ? prev.baseStyle : sh.style(p.row, p.col);
    const typed = typedInput(sh, p.row, p.col, input, fmt);
    if (typed.input !== undefined) applyInput(sh, p.row, p.col, typed.input, typed.fmt);
    else if (typed.fmt !== undefined) applyFmt(sh, p.row, p.col, typed.fmt);
    if (style) sh.patchStyle(p.row, p.col, style, this.loaded.wb.defaultFont);
    // 元の入力・表示形式・書式に戻したら、変更なしとして扱う（標準と決めたセルと、指定の無いセルは同じ）
    const same = (f: string | undefined) => f ?? sh.colFmts.get(p.col) ?? 'General';
    const now = sh.get(p.row, p.col);
    if (cellToInput(now) === base && same(now?.fmt) === same(baseFmt) && sameStyle(sh.style(p.row, p.col), baseStyle)) this.edits.delete(k);
    else this.edits.set(k, { pos: p, base, baseFmt, baseStyle });
    return p;
  }

  /** 列の幅を手元のブックに当てて、変更の一覧を更新する（保存のときに書く） */
  protected override async setColWidthsNow(items: ColWidth[]) {
    this.localVer++;
    let hit = false;
    for (const it of items) {
      if (!validPos({ sheet: it.sheet, row: 1, col: it.col })) continue;
      if (it.width !== undefined && !(it.width > 0 && it.width <= MAX_COL_WIDTH)) continue;
      const sh = this.loaded.wb.sheet(it.sheet);
      if (!sh) continue;
      const k = colEditKey(sh.name, it.col);
      const base = this.colEdits.has(k) ? this.colEdits.get(k)!.base : sh.colWidths.get(it.col);
      if (sh.colWidths.get(it.col) !== it.width) hit = true;
      if (it.width === undefined) sh.colWidths.delete(it.col);
      else sh.colWidths.set(it.col, it.width);
      // 元の幅に戻したら、変更なしとして扱う
      if (it.width === base) this.colEdits.delete(k);
      else this.colEdits.set(k, { sheet: sh.name, col: it.col, base });
    }
    if (hit) this.onCols();
  }

  /** 行の高さを手元のブックに当てて、変更の一覧を更新する（保存のときに書く） */
  protected override async setRowHeightsNow(items: RowHeight[]) {
    this.localVer++;
    let hit = false;
    for (const it of items) {
      if (!validPos({ sheet: it.sheet, row: it.row, col: 1 })) continue;
      if (it.height !== undefined && !(it.height > 0 && it.height <= MAX_ROW_HEIGHT)) continue;
      const sh = this.loaded.wb.sheet(it.sheet);
      if (!sh) continue;
      const k = rowEditKey(sh.name, it.row);
      const base = this.rowEdits.has(k) ? this.rowEdits.get(k)!.base : sh.rowHeights.get(it.row);
      if (sh.rowHeights.get(it.row) !== it.height) hit = true;
      if (it.height === undefined) sh.rowHeights.delete(it.row);
      else sh.rowHeights.set(it.row, it.height);
      // 元の高さに戻したら、変更なしとして扱う
      if (it.height === base) this.rowEdits.delete(k);
      else this.rowEdits.set(k, { sheet: sh.name, row: it.row, base });
    }
    if (hit) this.onRows();
  }

  /** 結合・解除を手元のブックに当てて、変更の一覧を更新する（保存のときに書く） */
  protected override async setMergesNow(items: MergeChange[]) {
    this.localVer++;
    let hit = false;
    for (const it of items) {
      const range = typeof it.sheet === 'string' ? normRange(it.range) : null;
      const sh = range && this.loaded.wb.sheet(it.sheet);
      if (!range || !sh) continue;
      const ng = this.pivotBlock(sh.name, parseRange(range)!);
      if (ng) {
        this.onBlocked(ng);
        continue;
      }
      const on = !!it.on;
      const k = mergeEditKey(sh.name, range);
      const base = this.mergeEdits.has(k) ? this.mergeEdits.get(k)!.base : hasMerge(sh, range);
      if (hasMerge(sh, range) !== on) hit = true;
      sh.merges = putMerge(sh.merges, range, on);
      // 元に戻したら、変更なしとして扱う
      if (on === base) this.mergeEdits.delete(k);
      else this.mergeEdits.set(k, { sheet: sh.name, range, on, base });
    }
    if (hit) this.onMerges();
  }

  /** 図形を手元のブックに当てて、変更の一覧を更新する（保存のときに書く） */
  protected override async setShapesNow(items: ShapeChange[]) {
    this.localVer++;
    let hit = false;
    for (const it of items) {
      const sh = typeof it.sheet === 'string' ? this.loaded.wb.sheet(it.sheet) : undefined;
      if (!sh || typeof it.id !== 'string') continue;
      const shape = it.shape ? (cleanShape(it.shape, it.id) ?? null) : null;
      if (it.shape && !shape) continue;
      const k = shapeEditKey(sh.name, it.id);
      const cur = findShape(sh, it.id);
      const base = this.shapeEdits.has(k) ? this.shapeEdits.get(k)!.base : cur && { ...cur };
      if (sigOf(cur) !== sigOf(shape) || !cur !== !shape) hit = true;
      putShape(sh.shapes, it.id, shape);
      // 元の中身に戻したら、変更なしとして扱う
      if (sigOf(findShape(sh, it.id)) === sigOf(base) && !base === !shape) this.shapeEdits.delete(k);
      else this.shapeEdits.set(k, { sheet: sh.name, id: it.id, base });
    }
    if (hit) this.onShapes();
  }

  /** 入力規則を手元のブックに当てて、変更の一覧を更新する（保存のときに書く） */
  protected override async setValidationsNow(items: RuleChange[]) {
    this.localVer++;
    let hit = false;
    for (const it of items) {
      const sh = typeof it.sheet === 'string' ? this.loaded.wb.sheet(it.sheet) : undefined;
      if (!sh || !isRuleId(it.vid)) continue;
      const rule = it.rule ? (cleanRule(it.rule, it.vid) ?? null) : null;
      if (it.rule && !rule) continue;
      const k = ruleEditKey(sh.name, it.vid);
      const cur = findRule(sh, it.vid);
      const base = this.ruleEdits.has(k) ? this.ruleEdits.get(k)!.base : cur && { ...cur };
      if (ruleFullSig(cur) !== ruleFullSig(rule)) hit = true;
      putRule(sh.validations, it.vid, rule, sh.name);
      // 元の中身に戻したら、変更なしとして扱う
      if (ruleFullSig(findRule(sh, it.vid)) === ruleFullSig(base)) this.ruleEdits.delete(k);
      else this.ruleEdits.set(k, { sheet: sh.name, id: it.vid, base });
    }
    if (hit) this.onRules();
  }

  /** まだ書いていない変更（セル・列・行・結合・図形・入力規則）の数 */
  private get unsavedTotal() {
    return this.edits.size + this.colEdits.size + this.rowEdits.size + this.mergeEdits.size + this.shapeEdits.size + this.ruleEdits.size;
  }

  override async hasUnsaved(): Promise<boolean> {
    return this.unsavedTotal > 0;
  }
  get unsavedCount() {
    return this.unsavedTotal;
  }

  override async autoSave(): Promise<SaveResult | null> {
    // ぶつかったセルは利用者が選ぶまで書けないので、毎回ロックを取って失敗しないようにする
    if (this.running || this.structQ || this.readOnlyReasons.length || this.needsMerge || this.blockedReason || !this.unsavedTotal) return null;
    const r = await this.save(false, true);
    this.onAutoSaved(r);
    return r;
  }

  private async ensureWork() {
    if (this.workReady) return;
    this.work = await this.dir.getDir(this.fileName + '.coedit');
    this.backupDir = await this.work.getDir('backup');
    // ファイルサーバの時計との差を測る（save 方式は presence を書かないので、最初の保存の前にここで測る。
    // 測らないままだと、他の人の save.lock を古いと見誤って取ってしまう）
    const before = this.now();
    await this.work.write('clock', new Uint8Array());
    const lm = await this.work.lastModified('clock');
    if (lm !== null) this.skew = lm - Math.round((before + this.now()) / 2);
    this.workReady = true;
  }

  private inputAt(p: CellPos) {
    return cellToInput(this.loaded.wb.sheet(p.sheet)?.get(p.row, p.col));
  }
  private fmtAt(p: CellPos) {
    return this.loaded.wb.sheet(p.sheet)?.get(p.row, p.col)?.fmt;
  }
  private styleAt(p: CellPos) {
    return this.loaded.wb.sheet(p.sheet)?.style(p.row, p.col);
  }
  private widthAt(c: { sheet: string; col: number }) {
    return this.loaded.wb.sheet(c.sheet)?.colWidths.get(c.col);
  }
  private heightAt(r: { sheet: string; row: number }) {
    return this.loaded.wb.sheet(r.sheet)?.rowHeights.get(r.row);
  }

  /** 新しい .xlsx と手元の変更を比べる */
  private changesAgainst(next: Awaited<ReturnType<typeof readXlsx>>): { changes: Change[]; conflictsView: Map<string, Conflict> } {
    const changes: Change[] = [];
    const view = new Map<string, Conflict>();
    for (const [key, e] of this.edits) {
      const mineCell = this.loaded.wb.sheet(e.pos.sheet)?.get(e.pos.row, e.pos.col);
      const ns = next.wb.sheet(e.pos.sheet);
      const theirsCell = ns?.get(e.pos.row, e.pos.col);
      const c: Change = {
        key,
        pos: e.pos,
        base: e.base,
        mine: cellToInput(mineCell),
        theirs: ns ? cellToInput(theirsCell) : null,
        baseFmt: e.baseFmt,
        mineFmt: mineCell?.fmt,
        theirsFmt: theirsCell?.fmt,
        baseStyle: e.baseStyle,
        mineStyle: this.styleAt(e.pos),
        theirsStyle: ns?.style(e.pos.row, e.pos.col),
      };
      changes.push(c);
      view.set(key, { ...c, mineText: show(c.mine, mineCell), theirsText: show(c.theirs, theirsCell) });
    }
    return { changes, conflictsView: view };
  }

  /** 相手の結合の中（左上以外）で、自分の結合・解除を当てた後も結合が残るセルか */
  private inTheirMerge(ns: Sheet, row: number, col: number): boolean {
    let after = ns.merges;
    for (const e of this.mergeEdits.values()) if (e.sheet.toLowerCase() === ns.name.toLowerCase()) after = putMerge(after, e.range, e.on);
    return ns.merges.some((m) => {
      const r = parseRange(m);
      return !!r && row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2 && (row !== r.r1 || col !== r.c1) && after.includes(m);
    });
  }

  /**
   * 新しい .xlsx を手元のブックにする。自分の変更のうち keep のセルは値を当て直し、
   * drop・styleOnly のセルは値を相手のままにする。書式はどれも項目ごとに3方向で合わせる（シートが無くなったセルは捨てる）。
   * 基準は新しい .xlsx に進める。戻り値は、相手の変更で値か書式が変わったセルの数
   */
  private rebase(next: Awaited<ReturnType<typeof readXlsx>>, file: { bytes: Uint8Array }, keep: Change[], drop: Change[], styleOnly: Change[] = [], fmtOnly: Change[] = []): number {
    const old = this.loaded.wb;
    const pulled = changedCells(old, next.wb, new Set(this.edits.keys())).length;
    const keepSet = new Set(keep);
    const fmtSet = new Set(fmtOnly);
    // 相手がピボットテーブルを作った・広げた所には、自分の変更を書かない（ピボットの中は Excel でしか変えられない）
    let blocked: string | undefined;
    const pivotAt = (ns: Sheet, r: { r1: number; c1: number; r2: number; c2: number }) => {
      const p = pivotOverlap(ns.pivots, r);
      if (p) blocked ??= pivotEditMessage(p.name);
      return !!p;
    };
    for (const c of [...keep, ...drop, ...styleOnly, ...fmtOnly]) {
      const ns = next.wb.sheet(c.pos.sheet);
      const e = this.edits.get(c.key);
      const { row, col } = c.pos;
      if (!ns || c.theirs === null || !e || pivotAt(ns, { r1: row, c1: col, r2: row, c2: col })) {
        this.edits.delete(c.key);
        continue;
      }
      // 相手が結合した中（左上以外）には値を書けない（自分がその結合を外しているときは書ける）
      if (keepSet.has(c) && this.inTheirMerge(ns, row, col)) {
        if (c.mine !== '') blocked ??= `${toAddr(row, col)} は、ほかの人がセルを結合したため、入力した「${c.mine}」を保存できませんでした`;
        this.edits.delete(c.key);
        continue;
      }
      const style = patchStyle(undefined, mergeStyle(e.baseStyle, c.mineStyle, c.theirsStyle) ?? {}, next.wb.defaultFont);
      ns.setStyle(row, col, style);
      const pos = { ...c.pos, sheet: ns.name };
      if (keepSet.has(c)) {
        const placed = keepMineCell(old.sheet(c.pos.sheet)?.get(row, col), e.baseFmt, c.theirsFmt);
        ns.set(row, col, placed);
        // これからは新しい .xlsx が基準（その後で相手がまた変えたら、そこからの差で比べる）。
        // 表示形式は手元に置いたものを基準にする（相手の値に戻したときに、表示形式の違いだけで未保存に残らないように）
        this.edits.set(c.key, { pos, base: c.theirs, baseFmt: placed?.fmt, baseStyle: c.theirsStyle });
      } else if (fmtSet.has(c) && (c.mineFmt ?? 'General') !== (c.theirsFmt ?? 'General')) {
        // 値は相手のまま、自分の表示形式を書く
        applyFmt(ns, row, col, c.mineFmt ?? 'General');
        this.edits.set(c.key, { pos, base: c.theirs, baseFmt: c.theirsFmt, baseStyle: c.theirsStyle });
      } else if (!sameStyle(style, c.theirsStyle)) {
        // 値は相手のまま、自分の書式だけを書く
        this.edits.set(c.key, { pos, base: c.theirs, baseFmt: c.theirsFmt, baseStyle: c.theirsStyle });
      } else this.edits.delete(c.key);
    }
    // 幅を変えた列は、自分の幅を新しい .xlsx に当て直す（同じ列を相手も変えていたら、後から保存する自分の幅にする）。
    // 相手の幅を基準にし、相手と同じ幅になっていたら書くものは無い
    for (const [k, e] of [...this.colEdits]) {
      const ns = next.wb.sheet(e.sheet);
      this.colEdits.delete(k);
      if (!ns) continue;
      const mine = old.sheet(e.sheet)?.colWidths.get(e.col);
      const theirs = ns.colWidths.get(e.col);
      if (mine === theirs) continue;
      if (mine === undefined) ns.colWidths.delete(e.col);
      else ns.colWidths.set(e.col, mine);
      this.colEdits.set(colEditKey(ns.name, e.col), { sheet: ns.name, col: e.col, base: theirs });
    }
    // 高さを変えた行も同じ
    for (const [k, e] of [...this.rowEdits]) {
      const ns = next.wb.sheet(e.sheet);
      this.rowEdits.delete(k);
      if (!ns) continue;
      const mine = old.sheet(e.sheet)?.rowHeights.get(e.row);
      const theirs = ns.rowHeights.get(e.row);
      if (mine === theirs) continue;
      if (mine === undefined) ns.rowHeights.delete(e.row);
      else ns.rowHeights.set(e.row, mine);
      this.rowEdits.set(rowEditKey(ns.name, e.row), { sheet: ns.name, row: e.row, base: theirs });
    }
    // 結合・解除も、変えた順に新しい .xlsx に当て直す（重なる相手の結合は外れる）
    for (const [k, e] of [...this.mergeEdits]) {
      const ns = next.wb.sheet(e.sheet);
      this.mergeEdits.delete(k);
      if (!ns) continue;
      const theirs = hasMerge(ns, e.range);
      if (theirs === e.on) continue;
      const rect = parseRange(e.range);
      if (rect && pivotAt(ns, rect)) continue;
      ns.merges = putMerge(ns.merges, e.range, e.on);
      this.mergeEdits.set(mergeEditKey(ns.name, e.range), { sheet: ns.name, range: e.range, on: e.on, base: theirs });
    }
    // 図形も、自分の中身を新しい .xlsx に当て直す（同じ図形を相手も変えていたら、後から保存する自分の中身にする）
    for (const [k, e] of [...this.shapeEdits]) {
      const ns = next.wb.sheet(e.sheet);
      this.shapeEdits.delete(k);
      if (!ns) continue;
      const mine = findShape(old.sheet(e.sheet), e.id);
      const theirs = findShape(ns, e.id);
      if (sigOf(mine) === sigOf(theirs) && !mine === !theirs) continue;
      putShape(ns.shapes, e.id, mine);
      this.shapeEdits.set(shapeEditKey(ns.name, e.id), { sheet: ns.name, id: e.id, base: theirs && { ...theirs } });
    }
    // 入力規則も、自分の中身を新しい .xlsx に当て直す（同じ規則を相手も変えていたら、後から保存する自分の中身にする）
    for (const [k, e] of [...this.ruleEdits]) {
      const ns = next.wb.sheet(e.sheet);
      this.ruleEdits.delete(k);
      if (!ns) continue;
      const mine = findRule(old.sheet(e.sheet), e.id);
      const theirs = findRule(ns, e.id);
      if (ruleFullSig(mine) === ruleFullSig(theirs)) continue;
      putRule(ns.validations, e.id, mine, ns.name);
      this.ruleEdits.set(ruleEditKey(ns.name, e.id), { sheet: ns.name, id: e.id, base: theirs && { ...theirs } });
    }
    this.loaded = next;
    this.engine = new Engine(next.wb);
    this.fileHash = contentHash(file.bytes);
    this.goodBytes = file.bytes;
    this.onReload();
    if (blocked) this.onBlocked(blocked);
    return pulled;
  }

  /**
   * 保存する（Ctrl+S・保存ボタン・自動保存）。変更が無いときは、.xlsx が変わっていれば読み直すだけ。
   * auto: 自動保存。ぶつかったセルがあれば選ばせずに止める
   */
  override async save(_force = false, auto = false): Promise<SaveResult> {
    // 行・列の挿入・削除と、その間の編集を書き終えてから
    await this.structSettled();
    // 自動保存の途中で手で保存したら、終わるのを待ってから（2つ同時に走るとロックを自分で取り合う）
    while (this.running) await this.running.catch(() => {});
    const p = this.saveOnce(auto);
    this.running = p;
    try {
      return await p;
    } finally {
      if (this.running === p) this.running = null;
    }
  }

  private async saveOnce(auto: boolean): Promise<SaveResult> {
    if (this.readOnlyReasons.length) return { ok: false, reason: 'readonly', detail: this.readOnlyReasons.join('\n') };
    this.blockedReason = '';
    const choices: Choices = new Map();
    /** 上書きを了承した、壊れた .xlsx の指紋 */
    let allowBroken = '';
    let pulled = 0;
    let lost = 0;
    for (let round = 0; round < MAX_ROUNDS; round++) {
      if (!this.unsavedTotal) {
        // 書くものが無い：.xlsx が変わっていれば読み直して画面に出す（ロックは要らない）
        const f = await this.dir.read(this.fileName);
        if (f && this.fileChanged(f)) {
          const next = await readOrNull(this.fileName, f.bytes);
          // 読んでいる間に入力されたら、読み直すと消えてしまうので、書く流れに回す
          if (this.unsavedTotal) continue;
          // 壊れていて読めない：画面はそのまま（開き直すと控えから戻せる）
          if (!next) return { ok: false, reason: 'readonly', detail: `${this.fileName} が壊れていて読めません。開き直すと控えから戻せます`, pulled };
          const sync = await this.syncStructs(f);
          if (this.unsavedTotal) continue;
          sync.commit();
          pulled += this.rebase(next, f, [], []);
          if (sync.ops.length || sync.lost) this.structChanged(sync.lost ? null : sync.ops);
        }
        this.needsMerge = false;
        return { ok: false, reason: 'nothing', pulled };
      }
      await this.ensureWork();
      const lock = await this.takeLock();
      if (!lock.ok) return lock.busy;
      let conflicts: Conflict[] = [];
      let askBroken = '';
      try {
        const cur = await this.dir.read(this.fileName);
        if (!cur) return { ok: false, reason: 'conflict', detail: `${this.fileName} が見つかりません` };
        if (this.fileChanged(cur)) {
          const next = await readOrNull(this.fileName, cur.bytes);
          if (!next) {
            // 他の人の書き込みが途中で失敗したなど。他の人の変更は取り出せないので、この画面の内容で上書きするかを聞く
            // （このツールで読めないだけの正しいファイルかもしれないので、黙って上書きはしない。上書き前の中身は控えに残す）
            if (auto) {
              this.blockedReason = `${this.fileName} が壊れていて読めません。保存を押すと、この画面の内容で上書きできます`;
              return { ok: false, reason: 'readonly', detail: this.blockedReason, pulled };
            }
            // 了承済みで、壊れたファイルが前に見たものと同じなら書く。違えば（誰かが書き直した）聞き直す
            if (allowBroken !== contentHash(cur.bytes)) askBroken = contentHash(cur.bytes);
          } else if (next.readOnlyReasons.length) {
            // 外（Excel など）でグラフ・ピボットなどが足されていたら、書き戻すと消えるので書かない
            this.blockedReason = `${this.fileName} が他で変更され、このツールでは保存できない内容になりました。\n${next.readOnlyReasons.join('\n')}\nExcel で直したら「保存」をもう一度押してください`;
            return { ok: false, reason: 'readonly', detail: this.blockedReason, pulled };
          } else {
            // 他の人が行・列を挿入・削除していたら、手元の変更を新しい位置へ付け替えてから比べる
            const sync = await this.syncStructs(cur);
            if (sync.lost) {
              // 未保存の変更をそのまま書くと、別のセルに当たるおそれがある
              this.blockedReason = `${this.fileName} の行・列の並びが、この画面を開いた後で元に戻されたため、この画面の変更を正しい位置に保存できません。変更を控えてから開き直してください`;
              return { ok: false, reason: 'readonly', detail: this.blockedReason, pulled };
            }
            if (sync.ops.length) {
              try {
                await this.shiftLocal(sync.ops);
              } catch (e) {
                if (!(e instanceof StructError)) throw e;
                this.blockedReason = `他の人が行・列を挿入・削除しましたが、この画面の変更を新しい位置へ移せませんでした（${e.message}）。変更を控えてから開き直してください`;
                return { ok: false, reason: 'readonly', detail: this.blockedReason, pulled };
              }
              sync.commit();
              this.onReload();
              this.structChanged(sync.ops);
            } else sync.commit();
            const { changes, conflictsView } = this.changesAgainst(next);
            const plan = planMerge(changes, choices);
            if (plan.conflicts.length) {
              conflicts = plan.conflicts.map((c) => conflictsView.get(c.key)!);
            } else {
              // シートが無くなったセルは書けない（件数を知らせる）
              lost += plan.dropMine.filter((c) => c.theirs === null).length;
              pulled += this.rebase(next, cur, plan.keepMine, plan.dropMine, plan.styleOnly, plan.fmtOnly);
              // 相手と同じ値だったなどで、書くものが無くなった
              if (!this.unsavedTotal) {
                this.needsMerge = false;
                return { ok: false, reason: 'nothing', pulled, lost };
              }
            }
          }
        }
        if (!conflicts.length && !askBroken) {
          const backup = await this.backupIfDue(cur.bytes, auto);
          // 書いている間に入力されたセルを未保存のまま残すため、書く内容を控えておく
          const snap = [...this.edits].map(([k, e]) => ({ k, pos: e.pos, input: this.inputAt(e.pos), fmt: this.fmtAt(e.pos), style: this.styleAt(e.pos) }));
          const snapCols = [...this.colEdits].map(([k, e]) => ({ k, sheet: e.sheet, col: e.col, width: this.widthAt(e) }));
          const snapRows = [...this.rowEdits].map(([k, e]) => ({ k, sheet: e.sheet, row: e.row, height: this.heightAt(e) }));
          const snapMerges = [...this.mergeEdits].map(([k, e]) => ({ k, sheet: e.sheet, range: e.range, on: e.on }));
          const snapShapes = [...this.shapeEdits].map(([k, e]) => {
            const cur = findShape(this.loaded.wb.sheet(e.sheet), e.id);
            return { k, sheet: e.sheet, id: e.id, shape: cur && { ...cur } };
          });
          const snapRules = [...this.ruleEdits].map(([k, e]) => {
            const cur = findRule(this.loaded.wb.sheet(e.sheet), e.id);
            return { k, sheet: e.sheet, id: e.id, rule: cur && { ...cur } };
          });
          const written = new Map(this.loaded.written);
          try {
            await this.writeBook(
              lock.token,
              snap.map((x) => x.pos),
              snapCols,
              snapRows,
              new Set(snapMerges.map((x) => x.sheet)),
            );
            this.fileHash = contentHash(this.lastWritten!);
            this.goodBytes = this.lastWritten!;
          } catch (e) {
            // 書き込みに失敗した：保存用のブックには書きかけの値が入っているので、手元のブックの元の .xlsx から作り直す
            // （残すと、後で元に戻したセルの値が別の保存のときに書かれてしまう。.xlsx が壊れていたときも作り直せるよう、今の .xlsx は使わない）
            await this.resetBook();
            this.loaded.written = written;
            throw e;
          }
          for (const x of snap) {
            // 書いた値のままなら保存済み。変わっていたら、書いた値を基準にして未保存に残す
            if (this.inputAt(x.pos) === x.input && this.fmtAt(x.pos) === x.fmt && sameStyle(this.styleAt(x.pos), x.style)) this.edits.delete(x.k);
            else this.edits.set(x.k, { pos: x.pos, base: x.input, baseFmt: x.fmt, baseStyle: x.style });
          }
          for (const x of snapCols) {
            if (this.widthAt(x) === x.width) this.colEdits.delete(x.k);
            else this.colEdits.set(x.k, { sheet: x.sheet, col: x.col, base: x.width });
          }
          for (const x of snapRows) {
            if (this.heightAt(x) === x.height) this.rowEdits.delete(x.k);
            else this.rowEdits.set(x.k, { sheet: x.sheet, row: x.row, base: x.height });
          }
          for (const x of snapMerges) {
            const sh = this.loaded.wb.sheet(x.sheet);
            if (!sh || hasMerge(sh, x.range) === x.on) this.mergeEdits.delete(x.k);
            else this.mergeEdits.set(x.k, { sheet: x.sheet, range: x.range, on: !x.on, base: x.on });
          }
          for (const x of snapShapes) {
            const cur = findShape(this.loaded.wb.sheet(x.sheet), x.id);
            if (sigOf(cur) === sigOf(x.shape) && !cur === !x.shape) this.shapeEdits.delete(x.k);
            else this.shapeEdits.set(x.k, { sheet: x.sheet, id: x.id, base: x.shape });
          }
          for (const x of snapRules) {
            const cur = findRule(this.loaded.wb.sheet(x.sheet), x.id);
            if (ruleFullSig(cur) === ruleFullSig(x.rule)) this.ruleEdits.delete(x.k);
            else this.ruleEdits.set(x.k, { sheet: x.sheet, id: x.id, base: x.rule });
          }
          this.needsMerge = false;
          return { ok: true, backup, pulled, lost };
        }
      } finally {
        await this.releaseLock(lock.token);
      }
      // ここから先は利用者に聞く。呼び出し元から預かったロックも外す（聞いている間、他の人の保存を止めない。
      // 長く聞いている間に他の人が古いロックとして取り直すと、預かった印のまま書いてしまうため）。呼び出し元は取り直す
      if (lock.token === this.heldLock) {
        this.heldLock = null;
        await this.releaseLock(lock.token);
      }
      // .xlsx が壊れていた：ロックを外してから、この画面の内容で上書きするかを聞く
      if (askBroken) {
        const ok = await this.confirmBroken(`${this.fileName} が壊れていて読めません（このツールで読めないだけのこともあります）。`);
        if (!ok) {
          // 自動保存がまた読み書きしないよう止めておく
          this.blockedReason = `${this.fileName} が壊れていて読めません。保存を押すと、この画面の内容で上書きできます`;
          return { ok: false, reason: 'cancelled', pulled };
        }
        allowBroken = askBroken;
        // 了承の往復は周回に数えない（最後の周回で了承しても書けるように）
        round--;
        continue;
      }
      // ぶつかった：ロックを外してから選んでもらう（選んでいる間、他の人の保存を止めない）
      if (auto) {
        this.needsMerge = true;
        return { ok: false, reason: 'conflict', detail: `他の人と同じセルを変えています（${conflicts.length} 個）。保存を押して、どちらを残すか選んでください`, pulled };
      }
      const picked = await this.resolveConflicts(conflicts);
      if (!picked) {
        this.needsMerge = true;
        return { ok: false, reason: 'cancelled', pulled };
      }
      for (const c of conflicts) choices.set(c.key, { choice: picked.get(c.key) ?? 'mine', theirs: c.theirs });
    }
    return { ok: false, reason: 'busy', detail: '他の人の保存が続いています', pulled };
  }

  /**
   * 行・列を挿入・削除する本体（save）。未保存の変更を先に保存してから、ロックを取って .xlsx に当てて書き、読み直す。
   * ep0 は操作を選んだ時点の位置（その後で他の人の行・列の操作を取り込んでいたら断る）。
   * できないとき（メモのあるシート・テーブルに交わる列など）は StructError の文言を detail で返す
   */
  protected override async structBody(op: StructOp, ep0: number): Promise<SaveResult> {
    while (this.running) await this.running.catch(() => {});
    const p = this.structOnce(op, ep0);
    this.running = p;
    try {
      return await p;
    } finally {
      if (this.running === p) this.running = null;
    }
  }

  /** 積んだ操作が全部済んだ：手元のブックを画面に出し直してから、位置の移し方を知らせる */
  protected override structDone(ops: StructOp[] | null, others: boolean) {
    this.endPreview();
    this.onReload();
    this.onStruct(ops, others);
  }

  private async structOnce(op: StructOp, ep0: number): Promise<SaveResult> {
    if (this.readOnlyReasons.length) return { ok: false, reason: 'readonly', detail: this.readOnlyReasons.join('\n') };
    if (!isStructOp(op) || !this.loaded.wb.sheet(op.sheet)) return { ok: false, reason: 'nothing' };
    await this.ensureWork();
    const got = await this.takeLock();
    if (!got.ok) return got.busy;
    let lock: { token: string } = got;
    const unsaved: SaveResult = { ok: false, reason: 'busy', detail: '保存していない変更があります。保存してから、もう一度行・列を挿入・削除してください' };
    try {
      if (this.unsavedTotal) {
        // 未保存の変更を先に保存する。取ったロックの中で行い、確認の待ちを2回にしない
        this.heldLock = lock.token;
        let kept = false;
        try {
          const r = await this.saveOnce(false);
          kept = this.heldLock === lock.token;
          if (!r.ok && r.reason !== 'nothing') return r;
        } finally {
          this.heldLock = null;
        }
        if (this.unsavedTotal) return unsaved;
        if (!kept) {
          // 保存の途中で利用者に聞くためにロックを外した：取り直す
          const again = await this.takeLock();
          if (!again.ok) return again.busy;
          lock = again;
        }
      }
      const cur = await this.dir.read(this.fileName);
      if (!cur) return { ok: false, reason: 'conflict', detail: `${this.fileName} が見つかりません` };
      if (this.fileChanged(cur)) {
        // 保存の後で他の人が書いた：読み直してから当てる
        const next = await readOrNull(this.fileName, cur.bytes);
        if (!next) return { ok: false, reason: 'readonly', detail: `${this.fileName} が壊れていて読めません。開き直すと控えから戻せます` };
        if (next.readOnlyReasons.length) return { ok: false, reason: 'readonly', detail: next.readOnlyReasons.join('\n') };
        const sync = await this.syncStructs(cur);
        if (this.unsavedTotal) return unsaved;
        sync.commit();
        this.rebase(next, cur, [], []);
        if (sync.ops.length || sync.lost) this.structChanged(sync.lost ? null : sync.ops);
        // 履歴から外れた（struct.json が作り直された等）：どこに当てるか分からないので断る
        if (sync.lost) return STRUCT_MOVED;
      }
      if (this.ep !== ep0) return STRUCT_MOVED;
      if (this.unsavedTotal) return unsaved;
      const sheet = this.loaded.wb.sheet(op.sheet);
      if (!sheet) return { ok: false, reason: 'nothing' };
      const sop: StructOp = { sheet: sheet.name, axis: op.axis, at: op.at, n: op.n };
      const made = await this.tryStruct(sop);
      if ('refused' in made) return made.refused;
      const next = made.next;
      // 控え → 履歴 → .xlsx の順に書く。履歴は今の .xlsx に当たっている所までにして足す
      const backup = await this.backupIfDue(cur.bytes, false);
      const list = await this.readStructs();
      const records: StructRec[] = [...list.slice(0, epFor(list, contentHash(cur.bytes))), { ...sop, before: contentHash(cur.bytes), after: contentHash(next) }];
      await this.checkLock(lock.token);
      await this.work.write('struct.json', toBytes(JSON.stringify(records)));
      await this.checkLock(lock.token);
      await this.dir.write(this.fileName, next);
      this.lastWritten = next;
      this.loaded = await readXlsx(this.fileName, next);
      this.engine = new Engine(this.loaded.wb);
      this.fileHash = contentHash(next);
      this.goodBytes = next;
      this.ep = records.length;
      this.structs = records;
      return { ok: true, backup };
    } finally {
      await this.releaseLock(lock.token);
    }
  }

  /** 手元のブック（未保存の変更は含めない）に行・列の操作を当てる。できないときは断る文言を返す */
  private async tryStruct(sop: StructOp): Promise<{ next: Uint8Array } | { refused: SaveResult }> {
    try {
      // applyStruct は writeXlsx が書いた形を前提にするので、変更が無くても書き出し直す
      return { next: await applyStruct(await this.buildBook([]), sop) };
    } catch (e) {
      if (e instanceof StructError) return { refused: { ok: false, reason: 'cancelled', detail: e.message } };
      throw e;
    }
  }
}
