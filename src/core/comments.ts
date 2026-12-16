/**
 * メモ（セルのコメント）を元のファイルのまま書き戻す。
 * ExcelJS はメモを読み書きできるが、値の無いセルのメモを読み込みで捨て、作成者を「Author」に、
 * 吹き出しの位置・大きさ（vml）を書き直す。スレッド形式のコメント（threadedComments・persons）は読まずに落とす。
 * ツールはメモを編集しないので、読み込んだときの部品（comments・legacyDrawing の vml とその画像・threadedComments、
 * ブックの persons）を取っておき、保存のときに ExcelJS が書いたメモの部品と差し替える。
 * 行・列の挿入・削除はメモのあるシートでは断っている（structure.ts）ので、セルの位置がずれることは無い
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf, sheetPaths } from './drawing';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const isType = (t: string, kind: string) => t.endsWith(`/relationships/${kind}`);
const COMMENT_KINDS = ['comments', 'threadedComment'];
const PERSON_KIND = 'person';

/** 取っておく部品1つ（子の部品があれば一緒に） */
interface Part {
  path: string;
  data: Uint8Array;
  /** Override の ContentType（無ければ拡張子の Default に任せる） */
  ct?: string;
  /** 拡張子の Default の ContentType（書き戻す先に無ければ足す） */
  defaultCt?: string;
  rels: { id: string; type: string; external?: string; part?: Part }[];
}

export interface KeptComments {
  /** シート名 → メモの部品（rel の種類と部品）。vml は legacyDrawing が指すものだけ */
  sheets: Map<string, { type: string; part: Part; legacy?: boolean }[]>;
  /** ブックの persons（スレッド形式のコメントの作者） */
  persons?: { type: string; part: Part };
}

interface Rel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

async function rawRels(zip: JSZip, part: string): Promise<Rel[]> {
  const xml = await zip.file(relsPathOf(part))?.async('string');
  if (!xml) return [];
  return parseXml(xml)
    .children.flatMap((r) => r.children)
    .filter((r) => r.local === 'Relationship')
    .map((r) => ({ id: r.attrs.Id ?? '', type: r.attrs.Type ?? '', target: r.attrs.Target ?? '', external: r.attrs.TargetMode === 'External' }));
}

function resolve(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.' && p !== '') parts.push(p);
  }
  return parts.join('/');
}

/** from の部品から to の部品への相対パス */
function relative(from: string, to: string): string {
  const a = from.split('/').slice(0, -1);
  const b = to.split('/');
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...a.slice(i).map(() => '..'), ...b.slice(i)].join('/');
}

interface ContentTypes {
  overrides: Map<string, string>;
  defaults: Map<string, string>;
}
async function readCt(zip: JSZip): Promise<ContentTypes> {
  const xml = (await zip.file('[Content_Types].xml')?.async('string')) ?? '';
  const overrides = new Map<string, string>();
  const defaults = new Map<string, string>();
  for (const n of parseXml(xml).children.flatMap((c) => c.children)) {
    if (n.local === 'Override' && n.attrs.PartName) overrides.set(n.attrs.PartName.replace(/^\//, '').toLowerCase(), n.attrs.ContentType ?? '');
    if (n.local === 'Default' && n.attrs.Extension) defaults.set(n.attrs.Extension.toLowerCase(), n.attrs.ContentType ?? '');
  }
  return { overrides, defaults };
}
const extOf = (path: string) => /\.([^./]+)$/.exec(path)?.[1].toLowerCase() ?? '';

async function capture(zip: JSZip, path: string, ct: ContentTypes, seen: Set<string>): Promise<Part | undefined> {
  const f = zip.file(path);
  if (!f || seen.has(path)) return undefined;
  seen.add(path);
  const part: Part = {
    path,
    data: await f.async('uint8array'),
    ct: ct.overrides.get(path.toLowerCase()),
    defaultCt: ct.defaults.get(extOf(path)),
    rels: [],
  };
  for (const r of await rawRels(zip, path)) {
    if (r.external) part.rels.push({ id: r.id, type: r.type, external: r.target });
    else {
      const child = await capture(zip, resolve(path, r.target), ct, seen);
      if (child) part.rels.push({ id: r.id, type: r.type, part: child });
    }
  }
  return part;
}

/**
 * vml からメモ（ObjectType="Note"）以外の図形を外す。
 * フォームコントロール（チェックボックスなど）は vml とシートの <controls>・ctrlProps の組で、ExcelJS は後者を落とす。
 * vml だけを戻すと中途半端になるので、今までどおり（ExcelJS が書いたときと同じく）落とす
 */
function onlyNotes(data: Uint8Array): Uint8Array {
  const xml = new TextDecoder().decode(data);
  const out = xml.replace(/<v:shape\b[^>]*[^/]>[\s\S]*?<\/v:shape>|<v:shape\b[^>]*\/>/g, (s) => (/<x:ClientData\b[^>]*ObjectType="Note"/.test(s) ? s : ''));
  return out === xml ? data : new TextEncoder().encode(out);
}

/** 元のファイルのメモの部品を取っておく。メモが無ければ undefined */
export async function readComments(bytes: Uint8Array): Promise<KeptComments | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const ct = await readCt(zip);
  const sheets = new Map<string, { type: string; part: Part; legacy?: boolean }[]>();
  for (const [name, path] of await sheetPaths(zip)) {
    const rels = await rawRels(zip, path);
    if (!rels.some((r) => COMMENT_KINDS.some((k) => isType(r.type, k)))) continue;
    const sheetXml = (await zip.file(path)?.async('string')) ?? '';
    const legacyId = /<(?:[\w.-]+:)?legacyDrawing\b[^>]*?\s[\w.-]+:id="([^"]*)"/.exec(sheetXml)?.[1];
    const list: { type: string; part: Part; legacy?: boolean }[] = [];
    const seen = new Set<string>();
    for (const r of rels) {
      if (r.external) continue;
      const legacy = r.id === legacyId;
      if (!legacy && !COMMENT_KINDS.some((k) => isType(r.type, k))) continue;
      const part = await capture(zip, resolve(path, r.target), ct, seen);
      if (part && legacy) part.data = onlyNotes(part.data);
      if (part) list.push({ type: r.type, part, ...(legacy ? { legacy } : {}) });
    }
    if (list.length) sheets.set(name, list);
  }
  if (!sheets.size) return undefined;
  const pr = (await rawRels(zip, 'xl/workbook.xml')).find((r) => !r.external && isType(r.type, PERSON_KIND));
  const personPart = pr ? await capture(zip, resolve('xl/workbook.xml', pr.target), ct, new Set()) : undefined;
  return { sheets, ...(pr && personPart ? { persons: { type: pr.type, part: personPart } } : {}) };
}

/* ---------- 書き戻し ---------- */

const relsXml = (items: string[]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${REL_NS}">${items.join('')}</Relationships>`;
const escAttr = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const relTag = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${escAttr(id)}" Type="${escAttr(type)}" Target="${escAttr(target)}"${external ? ' TargetMode="External"' : ''}/>`;

/** 同じフォルダで、同じ名前の付け方（comments1.xml なら comments2.xml…）の空いている名前 */
function freePath(zip: JSZip, path: string): string {
  if (!zip.file(path)) return path;
  const m = /^(.*?)(\d*)(\.[^./]+)?$/.exec(path)!;
  for (let n = 1; ; n++) {
    const p = `${m[1]}${n}${m[3] ?? ''}`;
    if (!zip.file(p)) return p;
  }
}

class CtEditor {
  constructor(public xml: string) {}
  private add(tag: string) {
    this.xml = this.xml.replace(/<\/Types>\s*$/, `${tag}</Types>`);
  }
  removeOverride(path: string) {
    const esc = path.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    this.xml = this.xml.replace(new RegExp(`<Override\\b[^>]*PartName="/${esc}"[^>]*/>`, 'gi'), '');
  }
  override(path: string, ct: string) {
    this.removeOverride(path);
    this.add(`<Override PartName="/${escAttr(path)}" ContentType="${escAttr(ct)}"/>`);
  }
  ensureDefault(ext: string, ct: string) {
    if (new RegExp(`<Default\\b[^>]*Extension="${ext.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"`, 'i').test(this.xml)) return;
    this.add(`<Default Extension="${escAttr(ext)}" ContentType="${escAttr(ct)}"/>`);
  }
}

/** 取っておいた部品を書き込み、書いたパスを返す（子の部品も新しいパスに置き、rels を付け直す） */
function place(zip: JSZip, part: Part, ct: CtEditor): string {
  const path = freePath(zip, part.path);
  zip.file(path, part.data);
  if (part.ct) ct.override(path, part.ct);
  else if (part.defaultCt) ct.ensureDefault(extOf(path), part.defaultCt);
  if (part.rels.length) {
    const items = part.rels.map((r) => (r.part ? relTag(r.id, r.type, relative(path, place(zip, r.part, ct))) : relTag(r.id, r.type, r.external ?? '', true)));
    zip.file(relsPathOf(path), relsXml(items));
  }
  return path;
}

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
const AFTER_LEGACY = ['legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];

function putLegacyTag(sheetXml: string, rid: string | undefined): string {
  let xml = sheetXml.replace(/<(?:[\w.-]+:)?legacyDrawing\b[^>]*?\/>|<((?:[\w.-]+:)?legacyDrawing)\b[^>]*>[\s\S]*?<\/\1>/g, '');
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
  const next = root.children.find((c) => AFTER_LEGACY.includes(c.local));
  const tagName = root.name.includes(':') ? `${root.name.split(':')[0]}:legacyDrawing` : 'legacyDrawing';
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
    const legacyId = /<(?:[\w.-]+:)?legacyDrawing\b[^>]*?\s[\w.-]+:id="([^"]*)"/.exec(sheetXml)?.[1];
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
    let legacyRid: string | undefined;
    for (const k of list) {
      const id = freeId();
      if (k.legacy) legacyRid = id;
      items.push(relTag(id, k.type, relative(sheetPath, place(zip, k.part, ct))));
    }
    zip.file(relsPathOf(sheetPath), relsXml(items));
    zip.file(sheetPath, putLegacyTag(sheetXml, legacyRid));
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
