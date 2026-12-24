/**
 * メモ（セルのコメント）を元のファイルのまま書き戻す。
 * ExcelJS はメモを読み書きできるが、値の無いセルのメモを読み込みで捨て、作成者を「Author」に、
 * 吹き出しの位置・大きさ（vml）を書き直す。スレッド形式のコメント（threadedComments・persons）は読まずに落とす。
 * ツールはメモを編集しないので、読み込んだときの部品（comments・legacyDrawing の vml とその画像・threadedComments、
 * ブックの persons）を取っておき、保存のときに ExcelJS が書いたメモの部品と差し替える。
 * 行・列の挿入・削除はメモのあるシートでは断っている（structure.ts）ので、セルの位置がずれることは無い
 * ボタンなど（フォーム コントロール・ActiveX）も同じ vml に入っているので、メモの無いシートでも vml があれば取っておく
 * （シートの <controls> と、それが指す部品は controls.ts）
 */
import JSZip from 'jszip';
import { nameToCol } from './addr';
import { type XNode, parseXml, relsPathOf, sheetPaths } from './drawing';
import { Sheet } from './model';
import { type Captured, CtEditor, type Part, capture, escAttr, isType, place, rawRels, readCt, relTag, relative, relsXml, resolve } from './parts';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const COMMENT_KINDS = ['comments', 'threadedComment'];
const PERSON_KIND = 'person';

interface KeptNote {
  type: string;
  part: Part;
  /** legacyDrawing が指す vml（メモの吹き出しとボタンなど） */
  legacy?: boolean;
  /** legacyDrawingHF が指す vml（ヘッダー・フッターの画像） */
  hf?: boolean;
}
export interface KeptComments {
  /** シート名 → メモの部品（rel の種類と部品）。vml は legacyDrawing が指すものだけ */
  sheets: Map<string, KeptNote[]>;
  /** ブックの persons（スレッド形式のコメントの作者） */
  persons?: { type: string; part: Part };
}

/** 元のファイルのメモの部品を取っておく。メモが無ければ undefined */
export async function readComments(bytes: Uint8Array): Promise<KeptComments | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const ct = await readCt(zip);
  const sheets = new Map<string, KeptNote[]>();
  for (const [name, path] of await sheetPaths(zip)) {
    const rels = await rawRels(zip, path);
    const sheetXml = (await zip.file(path)?.async('string')) ?? '';
    const legacyId = legacyRid(sheetXml, 'legacyDrawing');
    const hfId = legacyRid(sheetXml, 'legacyDrawingHF');
    if (legacyId === undefined && hfId === undefined && !rels.some((r) => COMMENT_KINDS.some((k) => isType(r.type, k)))) continue;
    const list: KeptNote[] = [];
    const seen: Captured = new Map();
    for (const r of rels) {
      if (r.external) continue;
      const legacy = r.id === legacyId;
      const hf = r.id === hfId;
      if (!legacy && !hf && !COMMENT_KINDS.some((k) => isType(r.type, k))) continue;
      const part = await capture(zip, resolve(path, r.target), ct, seen);
      // 図形の無い vml（ボタンを全部消した後など）は要らない
      if (legacy && part && !/<(?:[\w.-]+:)?ClientData\b/.test(new TextDecoder().decode(part.data))) continue;
      if (part) list.push({ type: r.type, part, ...(legacy ? { legacy } : {}), ...(hf ? { hf } : {}) });
    }
    if (list.length) sheets.set(name, list);
  }
  if (!sheets.size) return undefined;
  const pr = (await rawRels(zip, 'xl/workbook.xml')).find((r) => !r.external && isType(r.type, PERSON_KIND));
  const personPart = pr ? await capture(zip, resolve('xl/workbook.xml', pr.target), ct, new Map()) : undefined;
  return { sheets, ...(pr && personPart ? { persons: { type: pr.type, part: personPart } } : {}) };
}

/* ---------- 書き戻し ---------- */

/** 部品とその rels（とそこから指す部品）を消す */
async function removePart(zip: JSZip, path: string, ct: CtEditor) {
  for (const r of await rawRels(zip, path)) {
    // vml の画像などは他からも指されていることがあるので、メモの部品だけを消す
    if (!r.external && /\.(xml|vml)$/i.test(r.target)) await removePart(zip, resolve(path, r.target), ct);
  }
  zip.remove(relsPathOf(path));
  zip.remove(path);
  ct.removeOverride(path);
}

/** シートの XML の中で <legacyDrawing> を置く位置（スキーマの並び順で、これらより前に置く） */
const AFTER_LEGACY = ['drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];

/** <legacyDrawing>・<legacyDrawingHF> の指す rId */
function legacyRid(sheetXml: string, name: string): string | undefined {
  return new RegExp(`<(?:[\\w.-]+:)?${name}\\b[^>]*?\\s[\\w.-]+:id="([^"]*)"`).exec(sheetXml)?.[1];
}

function putLegacyTag(sheetXml: string, local: 'legacyDrawing' | 'legacyDrawingHF', rid: string | undefined): string {
  let xml = sheetXml.replace(new RegExp(`<(?:[\\w.-]+:)?${local}\\b[^>]*?/>|<((?:[\\w.-]+:)?${local})\\b[^>]*>[\\s\\S]*?</\\1>`, 'g'), '');
  if (!rid) return xml;
  const root = parseXml(xml).children.find((c) => c.local === 'worksheet');
  if (!root) throw new Error('シートの XML が読めません');
  let prefix = Object.entries(root.attrs).find(([k, v]) => k.startsWith('xmlns:') && v === NS_R)?.[0].slice(6);
  let shift = 0;
  if (!prefix) {
    prefix = 'r';
    const at = root.start + root.name.length + 1;
    const ins = ` xmlns:r="${NS_R}"`;
    xml = xml.slice(0, at) + ins + xml.slice(at);
    shift = ins.length;
  }
  const next = root.children.find((c) => AFTER_LEGACY.includes(c.local) || (local === 'legacyDrawing' && c.local === 'legacyDrawingHF'));
  const tagName = root.name.includes(':') ? `${root.name.split(':')[0]}:${local}` : local;
  const at = next ? next.start + shift : xml.lastIndexOf('</');
  return xml.slice(0, at) + `<${tagName} ${prefix}:id="${escAttr(rid)}"/>` + xml.slice(at);
}

/**
 * ExcelJS が書いたファイルのメモを、取っておいた元の部品に差し替える。
 * kept が無ければ（元のファイルにメモが無ければ）そのまま返す
 */
export async function restoreComments(bytes: Uint8Array, kept: KeptComments | undefined): Promise<Uint8Array> {
  if (!kept?.sheets.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  const paths = await sheetPaths(zip);
  let changed = false;
  for (const [name, list] of kept.sheets) {
    const sheetPath = paths.get(name);
    if (!sheetPath || !zip.file(sheetPath)) continue;
    changed = true;
    // ExcelJS が書いたメモ（comments と legacyDrawing の vml）を外す
    const rels = await rawRels(zip, sheetPath);
    const sheetXml = await zip.file(sheetPath)!.async('string');
    const legacyId = legacyRid(sheetXml, 'legacyDrawing');
    const drop = rels.filter((r) => !r.external && (r.id === legacyId || COMMENT_KINDS.some((k) => isType(r.type, k)) || isType(r.type, 'vmlDrawing')));
    for (const r of drop) await removePart(zip, resolve(sheetPath, r.target), ct);
    const keep = rels.filter((r) => !drop.includes(r));
    // 元の部品を置いて rels を足す
    const used = new Set(keep.map((r) => r.id));
    const freeId = () => {
      let n = 1;
      while (used.has(`rId${n}`)) n++;
      used.add(`rId${n}`);
      return `rId${n}`;
    };
    const items = keep.map((r) => relTag(r.id, r.type, r.target, r.external));
    let vmlRid: string | undefined;
    let hfRid: string | undefined;
    for (const k of list) {
      const id = freeId();
      if (k.legacy) vmlRid = id;
      if (k.hf) hfRid = id;
      items.push(relTag(id, k.type, relative(sheetPath, place(zip, k.part, ct))));
    }
    zip.file(relsPathOf(sheetPath), relsXml(items));
    zip.file(sheetPath, putLegacyTag(putLegacyTag(sheetXml, 'legacyDrawing', vmlRid), 'legacyDrawingHF', hfRid));
  }
  if (!changed) return bytes;
  // スレッド形式のコメントの作者（ブックに1つ）
  if (kept.persons) {
    const wbRels = await rawRels(zip, 'xl/workbook.xml');
    if (!wbRels.some((r) => isType(r.type, PERSON_KIND))) {
      const used = new Set(wbRels.map((r) => r.id));
      let n = 1;
      while (used.has(`rId${n}`)) n++;
      const path = place(zip, kept.persons.part, ct);
      const items = [...wbRels.map((r) => relTag(r.id, r.type, r.target, r.external)), relTag(`rId${n}`, kept.persons.type, relative('xl/workbook.xml', path))];
      zip.file(relsPathOf('xl/workbook.xml'), relsXml(items));
    }
  }
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

/** シートのメモの文字（Sheet.key → 文字）。スレッド形式のコメントは、返信を続けて並べる */
export function noteTexts(kept: KeptComments, sheet: string): Map<number, string> {
  const out = new Map<number, string>();
  const threads = new Map<number, string>();
  const at = (ref: string | undefined) => {
    const m = /^([A-Z]{1,3})(\d{1,7})$/i.exec(ref ?? '');
    return m ? Sheet.key(Number(m[2]), nameToCol(m[1])) : null;
  };
  const text = (n: XNode): string => (n.local === 't' || n.local === 'text' ? n.text : '') + n.children.filter((c) => c.local !== 'rPh').map(text).join('');
  const find = (n: XNode, local: string): XNode[] => (n.local === local ? [n] : n.children.flatMap((c) => find(c, local)));
  for (const { type, part, legacy, hf } of kept.sheets.get(sheet) ?? []) {
    if (legacy || hf) continue;
    const thread = isType(type, 'threadedComment');
    const root = parseXml(new TextDecoder().decode(part.data));
    for (const n of find(root, thread ? 'threadedComment' : 'comment')) {
      const k = at(n.attrs.ref);
      if (k === null) continue;
      const t = text(n).trim();
      if (!thread) out.set(k, t);
      else threads.set(k, threads.has(k) ? `${threads.get(k)}\n― ${t}` : t);
    }
  }
  for (const [k, t] of threads) out.set(k, t);
  return out;
}
