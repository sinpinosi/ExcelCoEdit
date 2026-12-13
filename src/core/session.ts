/**
 * 共同編集の仕組み。共有フォルダを掲示板として使う。
 *
 * <ファイル名>.coedit/
 *   ops/<参加ID>.jsonl      自分の編集だけを1行ずつ追記（書き込みがぶつからない）
 *   presence/<参加ID>.json  名前・色・選択中のセル・編集中のセル（生存の判定はファイルの更新時刻）
 *   backup/                 書き戻す前の控え
 *   save.lock               書き戻し中の印
 *   state.json              最後に書き戻したときの .xlsx の更新時刻と、どこまでの編集を含めたか
 *
 * 時刻は PC ごとにずれるので、ファイルの更新時刻（ファイルサーバの時計）に合わせて補正する。
 */
import { Engine } from './formula';
import type { Dir, FileInfo } from './fs';
import { toBytes, toText } from './fs';
import { type Value, Sheet, Workbook, parseInput } from './model';
import { type Loaded, applyCells, readXlsx, refreshResults, writeXlsx } from './xlsxio';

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
  /** 打ち込んだ文字列そのもの（"" は消去） */
  input: string;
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
}

export type SaveResult =
  /** backup: 作った控えの名前（自動保存で控えを作らなかったときは空） */
  | { ok: true; backup: string }
  | { ok: false; reason: 'readonly' | 'busy' | 'conflict' | 'nothing'; detail?: string };

export interface SessionOptions {
  dir: Dir;
  fileName: string;
  id: string;
  name: string;
  color?: string;
  /** 時計（テストで差し替える） */
  now?: () => number;
  sleep?: (ms: number) => Promise<void>;
  /** ロックの確認を待つ時間 */
  confirmMs?: number;
  /** これより古い presence の人は居ないものとする */
  aliveMs?: number;
}

export const COLORS = ['#e6194b', '#3cb44b', '#4363d8', '#f58231', '#911eb4', '#008080', '#f032e6', '#9a6324', '#800000', '#000075'];

export function colorFor(id: string): string {
  let h = 0;
  for (const ch of id) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return COLORS[h % COLORS.length];
}

export const samePos = (a: CellPos | null | undefined, b: CellPos | null | undefined) =>
  !!a && !!b && a.row === b.row && a.col === b.col && a.sheet.toLowerCase() === b.sheet.toLowerCase();

const posKey = (p: CellPos) => `${p.sheet.toLowerCase()}\u0000${p.row}\u0000${p.col}`;

/** 後勝ちの順番（時刻 → 参加ID → 連番） */
function later(a: Pick<Op, 'ts' | 'user' | 'seq'>, b: Pick<Op, 'ts' | 'user' | 'seq'>): boolean {
  if (a.ts !== b.ts) return a.ts > b.ts;
  if (a.user !== b.user) return a.user > b.user;
  return a.seq > b.seq;
}

/** 入力した文字列をセルに当てる（表示形式はセルに既にあればそれを残す） */
export function applyInput(sheet: Sheet, row: number, col: number, input: string) {
  const p = parseInput(input);
  const old = sheet.get(row, col);
  if (p.v === null && !p.f) {
    sheet.set(row, col, old?.fmt ? { v: null, fmt: old.fmt } : undefined);
    return;
  }
  const fmt = old?.fmt ?? p.fmt;
  sheet.set(row, col, { v: p.v, ...(p.f ? { f: p.f } : {}), ...(fmt ? { fmt } : {}) });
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
  return (
    validPos(o) &&
    Number.isFinite(x.ts) &&
    // 過去の行は、保存されずに何日も残った編集かもしれないので通す
    x.ts > 0 &&
    x.ts <= now + DAY &&
    typeof x.user === 'string' &&
    isInt(x.seq, 0, Number.MAX_SAFE_INTEGER) &&
    typeof x.input === 'string'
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

/** 自動保存の間隔。ファイルサーバへの書き込みを減らしつつ、Excel 側へ数分で反映する */
export const AUTOSAVE = {
  /** 書き戻すかどうかを確かめる間隔 */
  checkMs: 60 * 1000,
  /** 最後の編集からこれだけたったら書き戻す */
  idleMs: 60 * 1000,
  /** 編集が続いていても、これだけたったら書き戻す */
  maxWaitMs: 5 * 60 * 1000,
  /** 自動保存で控えを作る間隔 */
  backupGapMs: 30 * 60 * 1000,
  /** 残す控えの数（30分おきなら約10時間分） */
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

  private dir: Dir;
  readonly fileName: string;
  private now: () => number;
  private sleep: (ms: number) => Promise<void>;
  private confirmMs: number;
  private aliveMs: number;

  private work!: Dir;
  private opsDir!: Dir;
  private presenceDir!: Dir;
  private backupDir!: Dir;

  /** 自分の時計とファイルサーバの時計の差 */
  private skew = 0;
  private seq = 0;
  private readOffsets = new Map<string, number>();
  private partial = new Map<string, Uint8Array>();
  private stamps = new Map<string, Pick<Op, 'ts' | 'user' | 'seq'>>();
  /** 開いてから変更があったセル（書き戻しの対象） */
  private touched = new Map<string, CellPos>();
  private peers = new Map<string, PeerPresence>();
  private me: Presence;
  private lastPresenceWrite = 0;
  private presenceDirty = true;
  /** 手元のブックがどの更新時刻の .xlsx から作られているか（自分や同じ基準の人が保存したら進める） */
  private baseModified = 0;
  /** 取り消した編集（開始時刻） */
  private abandoned = new Set<number>();
  /** 確認を待っている編集（開始時刻） */
  private pending = new Set<number>();
  /** ops の読み書きを1本に並べる（並行すると追記が消えたり位置がずれたりする） */
  private opsQueue: Promise<unknown> = Promise.resolve();
  private stateRaw = '';
  private timer: ReturnType<typeof setInterval> | null = null;
  private autosaveTimer: ReturnType<typeof setInterval> | null = null;
  private ticking = false;
  /** 誰かが最後に編集した時刻（ファイルサーバの時計） */
  private lastEditAt = 0;
  /** 書き戻していない変更に最初に気づいた時刻（0 は無し） */
  private unsavedSince = 0;

  constructor(o: SessionOptions) {
    this.dir = o.dir;
    this.fileName = o.fileName;
    this.id = o.id;
    this.name = o.name;
    this.color = o.color ?? colorFor(o.id);
    this.now = o.now ?? (() => Date.now());
    this.sleep = o.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
    this.confirmMs = o.confirmMs ?? 1500;
    this.aliveMs = o.aliveMs ?? 10000;
    this.me = { id: this.id, name: this.name, color: this.color, sel: null, editing: null };
  }

  get workbook(): Workbook {
    return this.loaded.wb;
  }
  get readOnlyReasons(): string[] {
    return this.loaded.readOnlyReasons;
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
        const init = JSON.stringify({ xlsxModified: file.lastModified, base: file.lastModified, offsets: {}, savedBy: '', savedAt: 0 } satisfies SaveState);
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
      if ((!state || state.xlsxModified !== file.lastModified) && !last) {
        await this.sleep(200);
        continue;
      }
      break;
    }
    if (!state) {
      // 記録が読めない：Excel での変更を古い編集で上書きしないよう、外の変更として扱う
      state = { xlsxModified: 0, base: 0, offsets: {}, savedBy: '', savedAt: 0 };
    }
    this.loaded = await readXlsx(this.fileName, file.bytes);
    this.engine = new Engine(this.loaded.wb);
    this.baseModified = file.lastModified;
    this.stateRaw = raw;
    for (const [id, off] of Object.entries(state.offsets ?? {})) if (Number.isInteger(off) && off >= 0) this.readOffsets.set(id, off);
    // 最後に保存した後で Excel などで変更されている。残っている編集を当てて保存すると、その変更とぶつかる
    if (state.xlsxModified !== file.lastModified) this.externalChange = true;
    await this.writePresence(true);
    await this.pullOps();
    await this.pullPresence();
  }

  /** 1秒ごとの読み書きと、1分ごとの自動保存の確認を始める */
  start(intervalMs = 1000, autosaveCheckMs = AUTOSAVE.checkMs) {
    this.stop();
    this.timer = setInterval(() => void this.tick(), intervalMs);
    if (autosaveCheckMs > 0) this.autosaveTimer = setInterval(() => void this.autoSave().catch(() => {}), autosaveCheckMs);
  }

  /**
   * 自動保存。ファイルサーバに .xlsx を丸ごと書くので、毎回は書かない。
   * 書き戻していない変更があり、最後の編集から idleMs たった（手が止まった）か、
   * 変更に気づいてから maxWaitMs たった（編集が続いている）ときだけ書き戻す。
   */
  async autoSave(): Promise<SaveResult | null> {
    // 外で変更されているときは、利用者が上書きを選ぶまで試さない（毎分ロックを書いて失敗するだけになる）
    if (this.readOnlyReasons.length || this.externalChange) return null;
    if (!(await this.hasUnsaved())) {
      this.unsavedSince = 0;
      return null;
    }
    const now = this.serverNow();
    if (!this.unsavedSince) this.unsavedSince = now;
    const idle = now - this.lastEditAt >= AUTOSAVE.idleMs;
    const waited = now - this.unsavedSince >= AUTOSAVE.maxWaitMs;
    if (!idle && !waited) return null;
    const r = await this.save(false, true);
    if (r.ok || r.reason === 'nothing') this.unsavedSince = 0;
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
    const cur = this.stamps.get(k);
    // 時計が進んだ人の op で先の時刻にならないよう、今の時刻までに抑える
    this.lastEditAt = Math.max(this.lastEditAt, Math.min(op.ts, this.serverNow()));
    if (cur && !later(op, cur)) return;
    const sh = this.loaded.wb.sheet(op.sheet);
    if (!sh) return;
    this.stamps.set(k, { ts: op.ts, user: op.user, seq: op.seq });
    applyInput(sh, op.row, op.col, op.input);
    const pos = { sheet: sh.name, row: op.row, col: op.col };
    this.touched.set(k, pos);
    changed.push(pos);
  }

  private serial<T>(fn: () => Promise<T>): Promise<T> {
    const run = this.opsQueue.then(fn, fn);
    this.opsQueue = run.catch(() => {});
    return run;
  }

  /** 自分の入力を確定する */
  async commit(pos: CellPos, input: string, since?: number) {
    if (!validPos(pos)) return;
    const changed: CellPos[] = [];
    await this.serial(async () => {
      const cur = this.stamps.get(posKey(pos));
      const ts = Math.max(this.serverNow(), cur ? cur.ts + 1 : 0);
      const op: Op = { sheet: pos.sheet, row: pos.row, col: pos.col, ts, user: this.id, seq: ++this.seq, input };
      this.applyOp(op, changed);
      this.engine.invalidate();
      const name = this.id + '.jsonl';
      // 自分のファイルを読み直さないよう位置を進める（読んでいない分が残っていれば、そのままにして後で読む）
      const before = (await this.opsDir.size(name)) ?? 0;
      // 前の追記が行の途中で途切れていたら（書き込み中に切断など）、改行を足して自分の行を別の行にする
      const tail = before > 0 ? (await this.opsDir.readFrom(name, before - 1))?.bytes : undefined;
      const lead = tail?.length && tail[tail.length - 1] !== 0x0a ? '\n' : '';
      await this.opsDir.append(name, toBytes(lead + JSON.stringify(op) + '\n'));
      if ((this.readOffsets.get(this.id) ?? 0) === before) this.readOffsets.set(this.id, (await this.opsDir.size(name)) ?? 0);
    });
    this.onCells(changed);
    // 鍵の印がすぐ消えるよう、次の回を待たずに presence も書く
    // 書いている間に同じセルの編集を始め直していたら（Enter の後すぐ戻ったなど）、その編集は残す
    if (samePos(this.me.editing, pos) && (since === undefined || this.me.editing?.since === since)) {
      this.endEdit();
      await this.writePresence(true);
    }
  }

  private pullOps() {
    return this.serial(() => this.pullOpsNow());
  }

  private async pullOpsNow() {
    const changed: CellPos[] = [];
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
          const op = JSON.parse(line);
          if (!validOp(op, nowS)) continue;
          if (op.user === this.id && op.seq > this.seq) this.seq = op.seq;
          this.applyOp(op, changed);
        } catch {
          // 壊れた行は飛ばす
        }
      }
    }
    if (changed.length) {
      this.engine.invalidate();
      this.onCells(changed);
    }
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
    const due = this.now() - this.lastPresenceWrite >= 3000;
    if (!force && !this.presenceDirty && !due) return;
    const before = this.now();
    await this.presenceDir.write(this.id + '.json', toBytes(JSON.stringify(this.me)));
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
    return [...this.peers.values()];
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
    try {
      const s = JSON.parse(raw) as SaveState;
      if (s.savedBy === this.id) return;
      if (s.base === this.baseModified) {
        // 同じ .xlsx から作ったブックに同じ編集を当てたもの → 手元と同じ内容なので基準を進める
        this.baseModified = s.xlsxModified;
        this.externalChange = false;
      } else if (s.xlsxModified === this.baseModified) {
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
    await this.pullOps();
    if (!force && !(await this.hasUnsaved())) return { ok: false, reason: 'nothing' };

    // save.lock を取る（古い印は無視する）
    const readLock = async () => {
      const f = await this.work.read('save.lock');
      if (!f) return null;
      try {
        const j = JSON.parse(toText(f.bytes));
        return { name: String(j?.name ?? ''), token: String(j?.token ?? ''), lastModified: f.lastModified };
      } catch {
        return { name: '', token: '', lastModified: f.lastModified };
      }
    };
    const lock = await readLock();
    if (lock && this.serverNow() - lock.lastModified < 60000) return { ok: false, reason: 'busy', detail: lock.name || undefined };
    const token = `${this.id}:${this.serverNow()}:${Math.random().toString(36).slice(2)}`;
    await this.work.write('save.lock', toBytes(JSON.stringify({ id: this.id, name: this.name, token })));
    await this.sleep(this.confirmMs);
    if ((await readLock())?.token !== token) return { ok: false, reason: 'busy' };

    try {
      // ロックを待つ間に他の人が保存していたら、その基準を取り込んでから比べる
      await this.pullState();
      const cur = await this.dir.read(this.fileName);
      if (!cur) return { ok: false, reason: 'conflict', detail: `${this.fileName} が見つかりません` };
      if (!force && (this.externalChange || cur.lastModified !== this.baseModified)) {
        this.externalChange = true;
        return { ok: false, reason: 'conflict', detail: `${this.fileName} がこのツールの外で変更されています` };
      }
      // 読み込みの最後の位置を、書き戻しに含めた位置として記録する
      await this.pullOps();
      // 行の途中まで読んだ分は含めない（後から開いた人がその行を頭から読めるように）
      const offsets = Object.fromEntries([...this.readOffsets].map(([id, off]) => [id, off - (this.partial.get(id)?.length ?? 0)]));

      const base = this.fileName.replace(/\.[^.]+$/, '');
      const ext = this.fileName.slice(base.length);
      // 手で保存したとき・上書きするときは必ず控えを作る。自動保存では間を空ける
      let backup = '';
      if (!auto || force || this.serverNow() - (await this.lastBackupAt(base, ext)) >= AUTOSAVE.backupGapMs) {
        backup = `${base}_${stamp(new Date(this.serverNow()))}${ext}`;
        await this.backupDir.write(backup, cur.bytes);
        await this.pruneBackups(base, ext, AUTOSAVE.keepBackups);
      }

      const value = (p: CellPos): Value => {
        const sh = this.loaded.wb.sheet(p.sheet);
        return sh ? this.engine.value(sh, p.row, p.col).value : null;
      };
      applyCells(this.loaded, this.touched.values(), value);
      refreshResults(this.loaded, value);
      const bytes = await writeXlsx(this.loaded);
      await this.dir.write(this.fileName, bytes);
      const lm = (await this.dir.lastModified(this.fileName)) ?? 0;
      // 上書き（force）でも、書いた中身は手元のブック＝ baseModified から作ったもの
      const state: SaveState = { xlsxModified: lm, base: this.baseModified, offsets, savedBy: this.id, savedAt: this.serverNow() };
      this.baseModified = lm;
      this.externalChange = false;
      this.stateRaw = JSON.stringify(state);
      await this.work.write('state.json', toBytes(this.stateRaw));
      return { ok: true, backup };
    } finally {
      // 自分のロックのときだけ消す（時間切れで他の人が取り直していたら残す）
      if ((await readLock())?.token === token) await this.work.remove('save.lock');
    }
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
