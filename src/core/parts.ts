/**
 * ExcelJS が読み書きしない部品（メモ・外部リンクなど）を、元のファイルから取っておいて書き戻すための道具。
 * 部品は子の部品（rels の先）ごと取っておき、書き戻すときは空いている名前に置いて rels と [Content_Types].xml を付け直す
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf } from './drawing';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const isType = (t: string, kind: string) => t.endsWith(`/relationships/${kind}`);

/** 取っておく部品1つ（子の部品があれば一緒に） */
export interface Part {
  path: string;
  data: Uint8Array;
  /** Override の ContentType（無ければ拡張子の Default に任せる） */
  ct?: string;
  /** 拡張子の Default の ContentType（書き戻す先に無ければ足す） */
  defaultCt?: string;
  rels: { id: string; type: string; external?: string; part?: Part }[];
}

export interface Rel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

export async function rawRels(zip: JSZip, part: string): Promise<Rel[]> {
  const xml = await zip.file(relsPathOf(part))?.async('string');
  if (!xml) return [];
  return parseXml(xml)
    .children.flatMap((r) => r.children)
    .filter((r) => r.local === 'Relationship')
    .map((r) => ({ id: r.attrs.Id ?? '', type: r.attrs.Type ?? '', target: r.attrs.Target ?? '', external: r.attrs.TargetMode === 'External' }));
}

export function resolve(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.' && p !== '') parts.push(p);
  }
  return parts.join('/');
}

/** 関係（rels）を指す属性の名前空間（Transitional と Strict） */
const REF_NS = ['http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships'];
/** グラフ（graphicData の uri）。部品ごと残して書き戻せるのはこれだけ（SmartArt などは部品の中にも rId があり、付け替えられない） */
export const CHART_URIS = ['http://schemas.openxmlformats.org/drawingml/2006/chart', 'http://schemas.microsoft.com/office/drawing/2014/chartex'];

/**
 * 図形のアンカーの XML の中で、関係を指す属性（r:id・r:embed・r:link・r:dm など）の値。
 * 関係の名前空間に結んだ接頭辞（外側の宣言 outer と、アンカーの中の宣言）の属性だけを見る。引用符は " と ' のどちらも
 */
export function relRefs(raw: string, outer: Record<string, string>): string[] {
  const prefixes = new Set<string>();
  for (const [k, v] of Object.entries(outer)) if (k.startsWith('xmlns:') && REF_NS.includes(v)) prefixes.add(k.slice(6));
  for (const m of raw.matchAll(/\sxmlns:([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if (REF_NS.includes(m[2] ?? m[3])) prefixes.add(m[1]);
  const out: string[] = [];
  for (const m of raw.matchAll(/\s([\w.-]+):[\w.-]+\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if (prefixes.has(m[1]) && m[1] !== 'xmlns') out.push(m[2] ?? m[3]);
  return out;
}

/** 部品ごと残せない図形があるときの読み取り専用の理由（readonlyParts の linkedShape と同じ文。箇所付きの文に置き換わる） */
export const LINKED_SHAPE_MESSAGE = '画像やリンクを含む図形があり、書き戻すと壊れるおそれがあります';

/** 図形のアンカーの graphicData の uri（無ければ空の配列） */
export const graphicUris = (raw: string) => [...raw.matchAll(/<(?:[\w.-]+:)?graphicData\b[^>]*?\suri\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => m[1] ?? m[2]);

/** from の部品から to の部品への相対パス */
export function relative(from: string, to: string): string {
  const a = from.split('/').slice(0, -1);
  const b = to.split('/');
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...a.slice(i).map(() => '..'), ...b.slice(i)].join('/');
}

export interface ContentTypes {
  overrides: Map<string, string>;
  defaults: Map<string, string>;
}
export async function readCt(zip: JSZip): Promise<ContentTypes> {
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

/** zip の中の実際の名前（rels の書き方と大文字小文字や %20 が違うことがある）。無ければ undefined */
export function realPath(zip: JSZip, path: string): string | undefined {
  if (zip.file(path)) return path;
  let p = path;
  try {
    p = decodeURI(path);
  } catch {
    // そのまま探す
  }
  const low = p.toLowerCase();
  return Object.keys(zip.files).find((n) => n.toLowerCase() === low && !zip.files[n].dir);
}

/** 取り終えた部品（元のパス → 部品）。たどっている途中と、たどらないと決めたものは undefined */
export type Captured = Map<string, Part | undefined>;

/** 部品とその子の部品（rels の先）を取っておく。同じ部品を2か所から指していれば同じ Part を返す（place が1回だけ置く）。子の外部の参照（TargetMode="External"）は先のアドレスだけ持つ */
export async function capture(zip: JSZip, target: string, ct: ContentTypes, seen: Captured): Promise<Part | undefined> {
  const path = realPath(zip, target);
  if (!path) return undefined;
  if (seen.has(path)) return seen.get(path);
  seen.set(path, undefined);
  const f = zip.file(path)!;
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
  seen.set(path, part);
  return part;
}

/* ---------- 書き戻し ---------- */

export const relsXml = (items: string[]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${REL_NS}">${items.join('')}</Relationships>`;
export const escAttr = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const relTag = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${escAttr(id)}" Type="${escAttr(type)}" Target="${escAttr(target)}"${external ? ' TargetMode="External"' : ''}/>`;

/** 同じフォルダで、同じ名前の付け方（comments1.xml なら comments2.xml…）の空いている名前 */
function freePath(zip: JSZip, path: string): string {
  // 大文字小文字だけが違う部品が2つあると Excel が開けない
  const names = new Set(Object.keys(zip.files).map((n) => n.toLowerCase()));
  if (!names.has(path.toLowerCase())) return path;
  const m = /^(.*?)(\d*)(\.[^./]+)?$/.exec(path)!;
  for (let n = 1; ; n++) {
    const p = `${m[1]}${n}${m[3] ?? ''}`;
    if (!names.has(p.toLowerCase())) return p;
  }
}

export class CtEditor {
  /** 置いた部品 → そのパス */
  readonly placed = new Map<Part, string>();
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
  /** 拡張子の Default に任せる。同じ拡張子がほかの種類（.bin など）で決まっていれば、その部品だけの Override にする */
  ensureDefault(path: string, ext: string, ct: string) {
    const tag = new RegExp(`<Default\\b[^>]*Extension="${ext.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*>`, 'i').exec(this.xml)?.[0];
    if (tag) {
      if (!tag.includes(`ContentType="${escAttr(ct)}"`)) this.override(path, ct);
      return;
    }
    this.add(`<Default Extension="${escAttr(ext)}" ContentType="${escAttr(ct)}"/>`);
  }
}

/** 取っておいた部品を書き込み、書いたパスを返す（子の部品も新しいパスに置き、rels を付け直す） */
export function place(zip: JSZip, part: Part, ct: CtEditor): string {
  const done = ct.placed.get(part);
  if (done) return done;
  const path = freePath(zip, part.path);
  ct.placed.set(part, path);
  zip.file(path, part.data);
  if (part.ct) ct.override(path, part.ct);
  else if (part.defaultCt) ct.ensureDefault(path, extOf(path), part.defaultCt);
  if (part.rels.length) {
    const items = part.rels.map((r) => (r.part ? relTag(r.id, r.type, relative(path, place(zip, r.part, ct))) : relTag(r.id, r.type, r.external ?? '', true)));
    zip.file(relsPathOf(path), relsXml(items));
  }
  return path;
}

/** rels の中で使われていない rId */
export function freeRelId(used: Set<string>): string {
  let n = 1;
  while (used.has(`rId${n}`)) n++;
  used.add(`rId${n}`);
  return `rId${n}`;
}
