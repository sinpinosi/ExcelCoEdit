/**
 * 入力規則（データの入力規則）。画面で扱うのはリスト（プルダウン）だけで、ほかの種類は元の XML のまま書き戻す。
 *
 * - Excel は、別シートを参照するリストを extLst の x14:dataValidations に書き、それ以外を dataValidations に書く
 * - ExcelJS は x14 を読まず、書き出しでも落とすので、読み書きはここで .xlsx の XML を直接扱う
 * - 共同編集では規則ごと（id）に後勝ちで当てる。範囲に規則を付けるときは、ほかの規則からその範囲を引く
 */
import JSZip from 'jszip';
import { colToName, nameToCol, toAddr } from './addr';
import { type Rect, overlaps } from './cellMerge';
import { type XNode, parseXml, sheetPaths } from './drawing';

export interface Validation {
  /** xr:uid の GUID（"{…}"）。ファイルに無ければ "n<番号>" */
  id: string;
  /** 範囲（"B2:B10 D2" の形。空白区切り） */
  sqref: string;
  /** list・whole・decimal・date・time・textLength・custom・none */
  type: string;
  /** 1つ目の式（先頭の = は付けない）。リストは '"はい,いいえ"' か 'マスタ!$A$1:$A$3' */
  formula?: string;
  /** 一覧に無い値の入力を止める（エラーメッセージを出す・停止） */
  strict?: boolean;
  /** 元の XML（変えていなければこのまま書く） */
  raw?: string;
  /** raw が extLst（x14）にあった */
  ext?: boolean;
  /** 読んだときの中身（type・formula・strict）。今と同じなら raw の範囲だけ書き換えて書く */
  rawSig?: string;
  /** ファイルに無く、開いた後に足した規則（並び順をそろえるため。手元だけ） */
  added?: boolean;
}

/** 記録に書く規則（元の XML は書かない） */
export type RuleData = Omit<Validation, 'raw' | 'ext' | 'rawSig' | 'added'>;

/**
 * ファイルから読んだ規則の元の XML（シート名と id → raw とファイル内の順番）。規則を消してから元に戻したとき・保存時の付け直しで、
 * 画面で扱わない項目（上限の formula2・operator・メッセージなど）を落とさないために使う。
 * id は Excel の GUID か、元の XML から決めた値なので、同じ id なら同じ XML を指す
 */
const rawById = new Map<string, Pick<Validation, 'raw' | 'rawSig' | 'ext'> & { ord: number }>();
/** rawById の鍵（別のシートに同じ xr:uid の規則があっても取り違えないように、シート名も含める） */
const rawKey = (sheet: string, id: string) => `${sheet}\u0000${id}`;

/** 文字列から GUID の形の id を決める（xr:uid の無い規則に、誰が読んでも同じ id を付ける） */
function hashId(s: string): string {
  const h = [0x811c9dc5, 0x01000193, 0x9e3779b9, 0x85ebca6b];
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    for (let k = 0; k < 4; k++) h[k] = Math.imul(h[k] ^ c ^ (k * 0x5bd1e995), 0x01000193 + k * 2) >>> 0;
  }
  const x = h.map((n) => n.toString(16).padStart(8, '0')).join('').toUpperCase();
  return `{${x.slice(0, 8)}-${x.slice(8, 12)}-4${x.slice(13, 16)}-8${x.slice(17, 20)}-${x.slice(20)}}`;
}

/** XML に書けない文字（制御文字など） */
const BAD_XML_CHAR = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

const MAX_ROW = 1048576;
const MAX_COL = 16384;
const TYPES = ['list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom', 'none'];

export const isRuleId = (id: unknown): id is string => typeof id === 'string' && /^(\{[0-9A-Fa-f-]{36}\}|n\d{1,6})$/.test(id);

/** 新しい規則の id（Excel と同じ GUID の形） */
export function newRuleId(): string {
  const b = new Uint8Array(16);
  crypto.getRandomValues(b);
  b[6] = (b[6] & 0x0f) | 0x40;
  b[8] = (b[8] & 0x3f) | 0x80;
  const h = [...b].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase();
  return `{${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}}`;
}

/* ---------- 範囲 ---------- */

/** "A1"・"A1:B2" を範囲にする。読めなければ null */
function parseRef(a: string): Rect | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?$/i.exec(a);
  if (!m) return null;
  const ra = Number(m[2]);
  const rb = m[4] ? Number(m[4]) : ra;
  const ca = nameToCol(m[1]);
  const cb = m[3] ? nameToCol(m[3]) : ca;
  const r = { r1: Math.min(ra, rb), c1: Math.min(ca, cb), r2: Math.max(ra, rb), c2: Math.max(ca, cb) };
  if (r.r1 < 1 || r.c1 < 1 || r.r2 > MAX_ROW || r.c2 > MAX_COL) return null;
  return r;
}

/** "B2:B10 D2" を範囲の並びにする。読めない部分は飛ばす */
export function parseSqref(s: string): Rect[] {
  return s
    .trim()
    .split(/\s+/)
    .flatMap((p) => {
      const r = p ? parseRef(p) : null;
      return r ? [r] : [];
    });
}

const refText = (r: Rect) => (r.r1 === r.r2 && r.c1 === r.c2 ? toAddr(r.r1, r.c1) : `${toAddr(r.r1, r.c1)}:${toAddr(r.r2, r.c2)}`);
export const sqrefText = (rs: Rect[]) => rs.map(refText).join(' ');

/** a から b を引いた残り（重ならなければ a のまま） */
export function subtractRect(a: Rect, b: Rect): Rect[] {
  if (!overlaps(a, b)) return [a];
  const out: Rect[] = [];
  if (a.r1 < b.r1) out.push({ r1: a.r1, c1: a.c1, r2: b.r1 - 1, c2: a.c2 });
  if (a.r2 > b.r2) out.push({ r1: b.r2 + 1, c1: a.c1, r2: a.r2, c2: a.c2 });
  const r1 = Math.max(a.r1, b.r1);
  const r2 = Math.min(a.r2, b.r2);
  if (a.c1 < b.c1) out.push({ r1, c1: a.c1, r2, c2: b.c1 - 1 });
  if (a.c2 > b.c2) out.push({ r1, c1: b.c2 + 1, r2, c2: a.c2 });
  return out;
}

const inRect = (r: Rect, row: number, col: number) => row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2;

/** セルに当たる規則（重なっていたら後の規則。Excel も後の規則で判定する。並びは putRule で全員同じにしている） */
export function ruleAt(list: Validation[], row: number, col: number): Validation | undefined {
  for (let i = list.length - 1; i >= 0; i--) if (parseSqref(list[i].sqref).some((r) => inRect(r, row, col))) return list[i];
  return undefined;
}

/** 範囲に重なる規則のうち最後のもの（ダイアログの初期値） */
export function ruleIn(list: Validation[], rect: Rect): Validation | undefined {
  for (let i = list.length - 1; i >= 0; i--) if (parseSqref(list[i].sqref).some((r) => overlaps(r, rect))) return list[i];
  return undefined;
}

/**
 * 範囲にリストの規則を付ける（rule が null なら範囲の規則を外す）ときの変更。
 * ほかの規則からは範囲を引き、残りが無くなった規則は消す。
 */
export function rulesForRange(list: Validation[], rect: Rect, rule: { formula: string; strict: boolean } | null, id = newRuleId()): { id: string; rule: Validation | null }[] {
  const out: { id: string; rule: Validation | null }[] = [];
  for (const v of list) {
    const rs = parseSqref(v.sqref);
    if (!rs.some((r) => overlaps(r, rect))) continue;
    const rest = rs.flatMap((r) => subtractRect(r, rect));
    out.push({ id: v.id, rule: rest.length ? { ...v, sqref: sqrefText(rest) } : null });
  }
  if (rule) out.push({ id, rule: { id, sqref: refText(rect), type: 'list', formula: rule.formula, strict: rule.strict } });
  return out;
}

/** 規則の中身（保存のときの比較用）。範囲・id・元の XML は含めない */
export const ruleSig = (v: Pick<Validation, 'type' | 'formula' | 'strict'>) => JSON.stringify([v.type, v.formula ?? null, !!v.strict]);
/** 規則の全体（範囲も含む）の比較用 */
export const ruleFullSig = (v: Validation | null | undefined) => (v ? JSON.stringify([v.sqref, v.type, v.formula ?? null, !!v.strict]) : '');

/** 他の人が書いた記録の規則を確かめて、使う項目だけにする。読めなければ undefined */
export function cleanRule(o: any, id: string): Validation | undefined {
  // 範囲の上限は大きめにとる（飛び飛びのセルに付いた規則から範囲を引くと長くなるため。弾くと変更が黙って捨てられる）
  if (!o || typeof o !== 'object' || typeof o.sqref !== 'string' || o.sqref.length > 262144) return undefined;
  if (!TYPES.includes(o.type)) return undefined;
  const rs = parseSqref(o.sqref);
  if (!rs.length) return undefined;
  const v: Validation = { id, sqref: sqrefText(rs), type: o.type };
  if (o.formula !== undefined) {
    if (typeof o.formula !== 'string' || o.formula.length > 8192 || BAD_XML_CHAR.test(o.formula)) return undefined;
    v.formula = o.formula;
  }
  if (o.strict === true) v.strict = true;
  return v;
}

export function ruleForOp(v: Validation): RuleData {
  const { raw: _r, ext: _e, rawSig: _s, added: _a, ...rest } = v;
  return rest;
}

/**
 * 規則の一覧の id の規則を置き換える（無ければ足す、null なら消す）。sheet は一覧のシート名。
 * 元の XML は、渡した規則・今の規則・ファイルから読んだもの（rawById）の順に引き継ぐ
 * （中身が同じなら元の XML の範囲だけ書き換えて書けるので、画面で扱わない項目が残る）。
 * 足すときは、ファイルにあった規則はファイル内の順番の位置へ、開いた後に足した規則は末尾に id の順で入れる
 * （記録の届く順や、消した規則が戻ったかどうかが人によって違っても、重なったセルに当たる規則・保存したときの並びが全員同じになるように）
 */
export function putRule(list: Validation[], id: string, rule: Validation | null, sheet: string) {
  const i = list.findIndex((x) => x.id === id);
  if (!rule) {
    if (i >= 0) list.splice(i, 1);
    return;
  }
  const old = list[i];
  const next: Validation = { ...ruleForOp(rule), id };
  const file = rawById.get(rawKey(sheet, id));
  const src = rule.raw !== undefined ? rule : old?.raw !== undefined ? old : file;
  if (src?.raw !== undefined) {
    next.raw = src.raw;
    next.rawSig = src.rawSig;
    if (src.ext) next.ext = true;
  }
  if (i >= 0) {
    if (old.added) next.added = true;
    list[i] = next;
    return;
  }
  if (!file) next.added = true;
  // 並び：ファイルにあった規則（ファイル内の順）→ 開いた後に足した規則（id の順）
  const rank = (v: Validation): [number, number | string] => {
    // 足した印の無い規則はファイルにあったもの（位置が分からなければ、ファイルの規則の最後に置く）
    if (v.added) return [1, v.id];
    return [0, rawById.get(rawKey(sheet, v.id))?.ord ?? Infinity];
  };
  const [a0, a1] = rank(next);
  let at = list.findIndex((v) => {
    const [b0, b1] = rank(v);
    return b0 > a0 || (b0 === a0 && b1 > a1);
  });
  if (at < 0) at = list.length;
  list.splice(at, 0, next);
}

/* ---------- リストの中身 ---------- */

/** 直接入力のリスト（'"はい,いいえ"'）なら項目の配列 */
function literalItems(f: string): string[] | null {
  const m = /^"([\s\S]*)"$/.exec(f.trim());
  if (!m) return null;
  return m[1]
    .replace(/""/g, '"')
    .split(',')
    .map((s) => s.trim())
    .filter((s) => s !== '');
}

/** リストの元の範囲（シート名と範囲）。参照でなければ null */
export function listSource(f: string, curSheet: string): { sheet: string; rect: Rect } | null {
  const m = /^\s*=?\s*(?:(?:'((?:[^']|'')+)'|([^'!\s()]+))!)?\s*(\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d{1,7}:\$?\d{1,7})\s*$/i.exec(f);
  if (!m) return null;
  const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : (m[2] ?? curSheet);
  const ref = m[3].replace(/\$/g, '');
  let rect: Rect | null;
  if (/^[A-Z]+:[A-Z]+$/i.test(ref)) {
    const [a, b] = ref.split(':').map(nameToCol);
    rect = a >= 1 && b >= 1 && a <= MAX_COL && b <= MAX_COL ? { r1: 1, c1: Math.min(a, b), r2: MAX_ROW, c2: Math.max(a, b) } : null;
  } else if (/^\d+:\d+$/.test(ref)) {
    const [a, b] = ref.split(':').map(Number);
    rect = a >= 1 && b >= 1 && a <= MAX_ROW && b <= MAX_ROW ? { r1: Math.min(a, b), c1: 1, r2: Math.max(a, b), c2: MAX_COL } : null;
  } else rect = parseRef(ref);
  return rect ? { sheet, rect } : null;
}

/** 一覧に出す項目の上限（大きな範囲を指定されても固まらないように） */
const MAX_ITEMS = 1000;

/**
 * リストの項目。text はセルの表示文字列（無ければ ''）、size はシートの使っている大きさ（無いシートは undefined）。
 * 空のセルは出さない。読めない式（INDIRECT・名前など）は null
 */
export function listItems(
  v: Pick<Validation, 'type' | 'formula'>,
  curSheet: string,
  text: (sheet: string, row: number, col: number) => string,
  size: (sheet: string) => { maxRow: number; maxCol: number } | undefined,
  /** 項目の上限（一覧の表示用。入力の判定では Infinity を渡す） */
  limit = MAX_ITEMS,
): string[] | null {
  if (v.type !== 'list' || !v.formula) return null;
  const lit = literalItems(v.formula);
  if (lit) return lit;
  const src = listSource(v.formula, curSheet);
  if (!src) return null;
  const sz = size(src.sheet);
  if (!sz) return null;
  const { r1, c1 } = src.rect;
  const r2 = Math.min(src.rect.r2, sz.maxRow);
  const c2 = Math.min(src.rect.c2, sz.maxCol);
  const out: string[] = [];
  for (let r = r1; r <= r2; r++)
    for (let c = c1; c <= c2; c++) {
      const t = text(src.sheet, r, c);
      if (t !== '') out.push(t);
      if (out.length >= limit) return out;
    }
  return out;
}

/** 範囲の参照の式（'マスタ'!$A$1:$A$3）。シート名は必要なら引用符で囲む */
export function refFormula(sheet: string, rect: Rect): string {
  // 引用符を省くのは、英数字・_・かな・漢字・全角英数だけの名前（・゛゜などの記号・空白を含む名前、迷う名前は囲む。囲んでも Excel は読める）
  const name = /^[A-Za-z_ぁ-ゖゝゞァ-ヺー-ヾ々一-鿿０-９Ａ-Ｚａ-ｚ][\wぁ-ゖゝゞァ-ヺー-ヾ々一-鿿０-９Ａ-Ｚａ-ｚ]*$/.test(sheet) && !/^[A-Z]{1,3}\d+$/i.test(sheet) && !/^R\d*C\d*$/i.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
  const a = `$${colToName(rect.c1)}$${rect.r1}`;
  const b = `$${colToName(rect.c2)}$${rect.r2}`;
  return `${name}!${a === b ? a : `${a}:${b}`}`;
}

/** 直接入力の項目を式にする（"a,b"）。, を含む項目は書けないので除く */
export const literalFormula = (items: string[]) => `"${items.map((s) => s.trim()).filter((s) => s && !s.includes(',')).join(',').replace(/"/g, '""')}"`;

/* ---------- 読み書き ---------- */

const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const NS_XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const EXT_URI = '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}';

const kid = (n: XNode | undefined, local: string) => n?.children.find((c) => c.local === local);

/** 1つの規則の要素を読む */
function readRule(xml: string, n: XNode, ext: boolean): Validation | undefined {
  const sq = ext ? kid(n, 'sqref')?.text : n.attrs.sqref;
  if (!sq) return undefined;
  const rs = parseSqref(sq);
  if (!rs.length) return undefined;
  const f1 = kid(n, 'formula1');
  const formula = ext ? kid(f1, 'f')?.text : f1?.text;
  const uid = n.attrs['xr:uid'];
  const type = n.attrs.type ?? 'none';
  // xr:uid が無ければ、readValidations が元の XML から id を決める
  const v: Validation = { id: isRuleId(uid) && uid.startsWith('{') ? uid.toUpperCase() : '', sqref: sqrefText(rs), type: TYPES.includes(type) ? type : 'none' };
  if (formula !== undefined && formula !== '') v.formula = formula.trim();
  const show = n.attrs.showErrorMessage;
  if ((show === '1' || show === 'true') && (n.attrs.errorStyle ?? 'stop') === 'stop') v.strict = true;
  v.raw = xml.slice(n.start, n.end);
  if (ext) v.ext = true;
  v.rawSig = ruleSig(v);
  return v;
}

/** シートの XML から規則を読む（dataValidations と extLst の x14:dataValidations）。sheet はシート名（元の XML を覚えておく鍵） */
export function readValidations(xml: string, sheet: string): Validation[] {
  if (!/dataValidation/.test(xml)) return [];
  const root = parseXml(xml).children.find((c) => c.local === 'worksheet');
  if (!root) return [];
  const out: Validation[] = [];
  const seen = new Set<string>();
  const add = (v: Validation | undefined) => {
    if (!v) return;
    // xr:uid が無い・重なっている規則は、元の XML（同じものが続けばその何番目か）から id を決める。
    // 番号で振ると、ほかの規則が消えて保存された後に別の規則を指してしまうため。保存のときはこの id を xr:uid に書く
    if (!v.id || seen.has(v.id)) {
      let k = 0;
      do v.id = hashId(`${v.ext ? 'x' : 'm'}|${k++}|${v.raw}`);
      while (seen.has(v.id));
    }
    seen.add(v.id);
    rawById.set(rawKey(sheet, v.id), { raw: v.raw, rawSig: v.rawSig, ext: v.ext, ord: out.length });
    out.push(v);
  };
  for (const n of kid(root, 'dataValidations')?.children ?? []) if (n.local === 'dataValidation') add(readRule(xml, n, false));
  for (const e of kid(root, 'extLst')?.children ?? []) {
    if (e.local !== 'ext' || e.attrs.uri !== EXT_URI) continue;
    for (const n of kid(e, 'dataValidations')?.children ?? []) if (n.local === 'dataValidation') add(readRule(xml, n, true));
  }
  return out;
}

/** ブックの全シートの規則（シート名 → 規則） */
export async function readBookValidations(bytes: Uint8Array): Promise<Map<string, Validation[]>> {
  const zip = await JSZip.loadAsync(bytes);
  const out = new Map<string, Validation[]>();
  for (const [name, path] of await sheetPaths(zip)) {
    const xml = await zip.file(path)?.async('string');
    if (!xml) continue;
    const list = readValidations(xml, name);
    if (list.length) out.set(name, list);
  }
  return out;
}

const uidAttr = (id: string) => (id.startsWith('{') ? ` xr:uid="${id}"` : '');
const errAttrs = (strict: boolean) => `allowBlank="1" showInputMessage="1" showErrorMessage="${strict ? 1 : 0}"`;

/** 規則を XML にする。元の XML が使えるなら範囲だけ書き換える */
function ruleXml(v: Validation, ext: boolean): string {
  if (v.raw && v.rawSig === ruleSig(v) && !!v.ext === ext) {
    // 先頭タグは属性ごとに読んで組み直す（属性の値の中の > や sqref= に惑わされないように）。
    // id は xr:uid に書く（無ければ足し、重なっていて付け替えたものは書き換える）。次に読んでも同じ id になる
    const end = startTagEnd(v.raw);
    const set: Record<string, string> = {};
    if (!ext) set.sqref = v.sqref;
    if (v.id.startsWith('{')) set['xr:uid'] = v.id;
    const body = v.raw.slice(end);
    return setAttrs(v.raw.slice(0, end), set) + (ext ? body.replace(/(<(?:\w+:)?sqref>)[^<]*(<\/(?:\w+:)?sqref>)/, `$1${v.sqref}$2`) : body);
  }
  // 要素の中なので " はそのまま（Excel と同じ）。XML に書けない文字は除く
  const f = (v.formula ?? '').replace(new RegExp(BAD_XML_CHAR.source, 'g'), '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const type = v.type === 'none' ? '' : ` type="${v.type}"`;
  if (ext)
    return `<x14:dataValidation${type} ${errAttrs(!!v.strict)}${uidAttr(v.id)}>${v.formula !== undefined ? `<x14:formula1><xm:f>${f}</xm:f></x14:formula1>` : ''}<xm:sqref>${v.sqref}</xm:sqref></x14:dataValidation>`;
  return `<dataValidation${type} ${errAttrs(!!v.strict)} sqref="${v.sqref}"${uidAttr(v.id)}>${v.formula !== undefined ? `<formula1>${f}</formula1>` : ''}</dataValidation>`;
}

/** 先頭タグの終わり（引用符の中の > は飛ばす） */
function startTagEnd(x: string): number {
  let q = '';
  for (let i = 1; i < x.length; i++) {
    const c = x[i];
    if (q) {
      if (c === q) q = '';
    } else if (c === '"' || c === "'") q = c;
    else if (c === '>') return i + 1;
  }
  return x.length;
}

/** 開始タグの属性を書き換える（無ければ要素名の後ろに足す）。ほかの属性は元の書き方のまま */
function setAttrs(tag: string, set: Record<string, string>): string {
  const name = /^<[^\s/>]+/.exec(tag)![0];
  const re = /\s*([^\s=/>]+)\s*=\s*("[^"]*"|'[^']*')/y;
  re.lastIndex = name.length;
  const left = { ...set };
  let attrs = '';
  let end = name.length;
  for (let m = re.exec(tag); m; m = re.exec(tag)) {
    end = re.lastIndex;
    const k = m[1];
    if (k in left) {
      attrs += ` ${k}="${left[k]}"`;
      delete left[k];
    } else attrs += ` ${k}=${m[2]}`;
  }
  const extra = Object.entries(left).map(([k, val]) => ` ${k}="${val}"`).join('');
  return name + extra + attrs + (tag.slice(end).trim().startsWith('/') ? '/>' : '>');
}

/** extLst に書くか（元が x14 のもの・別シートを参照するもの） */
const isExt = (v: Validation) => (v.raw && v.rawSig === ruleSig(v) ? !!v.ext : (v.formula ?? '').includes('!'));

/** dataValidations より後に来る、worksheet 直下の要素（この前に入れる） */
const AFTER = new Set(['hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);

/**
 * シートの XML に規則を書く（ExcelJS が書いた dataValidations は置き換える）。
 * 差し込む場所は worksheet 直下の要素から探す（条件付き書式の cfRule の中にも extLst があるため、文字列の検索では誤る）
 */
export function putValidations(xml: string, list: Validation[]): string {
  const ws0 = parseXml(xml).children.find((c) => c.local === 'worksheet');
  const old = kid(ws0, 'dataValidations');
  let out = old ? xml.slice(0, old.start) + xml.slice(old.end) : xml;
  if (!list.length) return out;
  const main = list.filter((v) => !isExt(v));
  const ext = list.filter(isExt);
  if (main.length) {
    const block = `<dataValidations count="${main.length}">${main.map((v) => ruleXml(v, false)).join('')}</dataValidations>`;
    const ws = parseXml(out).children.find((c) => c.local === 'worksheet');
    const next = ws?.children.find((c) => AFTER.has(c.local));
    const at = next ? next.start : out.lastIndexOf('</');
    out = out.slice(0, at) + block + out.slice(at);
  }
  if (ext.length) {
    const block = `<ext uri="${EXT_URI}" xmlns:x14="${NS_X14}"><x14:dataValidations count="${ext.length}" xmlns:xm="${NS_XM}">${ext.map((v) => ruleXml(v, true)).join('')}</x14:dataValidations></ext>`;
    const ws = parseXml(out).children.find((c) => c.local === 'worksheet');
    const lst = kid(ws, 'extLst');
    if (lst) {
      // 直下の extLst の閉じタグの前（<extLst/> の形なら開いて書く）
      const body = out.slice(lst.start, lst.end);
      if (/\/>$/.test(body)) out = `${out.slice(0, lst.start)}${body.replace(/\s*\/>$/, '>')}${block}</${lst.name}>${out.slice(lst.end)}`;
      else {
        const end = out.lastIndexOf('</', lst.end - 1);
        out = out.slice(0, end) + block + out.slice(end);
      }
    } else {
      const at = out.lastIndexOf('</');
      out = `${out.slice(0, at)}<extLst>${block}</extLst>${out.slice(at)}`;
    }
  }
  if (/\sxr:uid\s*=/.test(out)) out = addXrNamespace(out);
  return out;
}

/** ルート要素に xmlns:xr を足し、mc:Ignorable に xr を足す（古い Excel が読み飛ばせるように） */
function addXrNamespace(xml: string): string {
  const m = /<worksheet\b[^>]*>/.exec(xml);
  if (!m) return xml;
  let tag = m[0];
  if (!/\sxmlns:xr=/.test(tag)) tag = tag.replace(/>$/, ` xmlns:xr="${NS_XR}">`);
  if (!/\sxmlns:mc=/.test(tag)) tag = tag.replace(/>$/, ` xmlns:mc="${NS_MC}">`);
  const ig = /\smc:Ignorable="([^"]*)"/.exec(tag);
  if (!ig) tag = tag.replace(/>$/, ` mc:Ignorable="xr">`);
  else if (!ig[1].split(/\s+/).includes('xr')) tag = tag.replace(ig[0], ` mc:Ignorable="${`${ig[1]} xr`.trim()}"`);
  return xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length);
}

/** 書き出した .xlsx の各シートに規則を書く */
export async function writeValidations(bytes: Uint8Array, sheets: Map<string, Validation[]>): Promise<Uint8Array> {
  const todo = [...sheets].filter(([, l]) => l.length);
  if (!todo.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const paths = await sheetPaths(zip);
  for (const [name, list] of todo) {
    const path = paths.get(name);
    const f = path ? zip.file(path) : null;
    if (!path || !f) continue;
    zip.file(path, putValidations(await f.async('string'), list));
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
