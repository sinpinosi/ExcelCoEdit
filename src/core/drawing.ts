/**
 * .xlsx の中の図形（xl/drawings/drawingN.xml）の読み書き。
 * ExcelJS は画像しか読み書きしないので、図形はここで zip を直接扱う。
 * - 四角・角丸四角・吹き出し・角丸吹き出しの4種（回転・反転なし、セルに掛かる形のもの）は、画面に出して編集できる Shape にする
 * - それ以外の図形は元の XML のまま残し、保存のときにそのまま書き戻す（画面には出さない）
 * - 画像は ExcelJS が書き戻すので触らない。保存では ExcelJS が書いた drawing に図形を足す
 */
import JSZip from 'jszip';
import { type ContentTypes, type Part, CHART_URIS, CtEditor, LINKED_SHAPE_MESSAGE, capture, graphicUris, place, rawRels, readCt, relRefs, relTag, relative, relsXml } from './parts';

export const SHAPE_KINDS = ['rect', 'roundRect', 'wedgeRectCallout', 'wedgeRoundRectCallout'] as const;
export type ShapeKind = (typeof SHAPE_KINDS)[number];

/**
 * 図形ごとの調整値（adj）の名前と既定値（ECMA-376 presetShapeDefinitions.xml の値）。
 * Excel は avLst に一部の名前だけがあると開けない（wedgeRoundRectCallout で adj1・adj2 だけ → 開けない、を Excel 16.0 で確認）ので、書くときはこの既定値で補う
 */
export const DEFAULT_ADJ: Record<ShapeKind, Record<string, number>> = {
  rect: {},
  roundRect: { adj: 16667 },
  wedgeRectCallout: { adj1: -20833, adj2: 62500 },
  wedgeRoundRectCallout: { adj1: -20833, adj2: 62500, adj3: 16667 },
};

/** 書き出す avLst の中身。調整値が1つも無ければ空、あれば図形の持つ名前を全部そろえる（知らない名前は捨てる） */
export function fullAdj(kind: ShapeKind, adj: Record<string, number> | undefined): Record<string, number> {
  if (!adj || !Object.keys(adj).length) return {};
  const out: Record<string, number> = {};
  for (const [k, v] of Object.entries(DEFAULT_ADJ[kind])) out[k] = adj[k] ?? v;
  return out;
}

/** セル（1始まり）と、その左上からのずれ（EMU。1px = 9525） */
export interface ShapeAnchor {
  row: number;
  col: number;
  dx: number;
  dy: number;
}

export interface Shape {
  id: string;
  kind: ShapeKind;
  from: ShapeAnchor;
  to: ShapeAnchor;
  /** 塗り・枠線の色（#RRGGBB）。null は「なし」 */
  fill: string | null;
  line: string | null;
  /** 中の文字（改行は \n） */
  text: string;
  textColor?: string;
  /** 文字の大きさ（ポイント） */
  textSize?: number;
  align?: 'l' | 'ctr' | 'r';
  vAlign?: 't' | 'ctr' | 'b';
  /** 形の調整値（吹き出しの先の位置・角の丸みなど）。Excel の avLst のまま */
  adj?: Record<string, number>;
  /** ファイルから読んだときの元の XML。変えていなければ保存でそのまま書く */
  raw?: string;
  /** 読み込んだときの中身（shapeSig）。今の中身と同じなら raw をそのまま書く */
  rawSig?: string;
}

/** 編集できない図形（元の XML のまま残す）と、その XML が使う名前空間 */
export interface KeptDrawing {
  ns: Record<string, string>;
  /** after は直前にあった編集できる図形の id（null は先頭）。重なり順を保つために使う */
  anchors: { xml: string; after: string | null; pic?: PicInfo }[];
  /** 残す図形が指す部品（グラフ・画像など）。キーは元の drawing の rels の rId。書き戻すときに新しい rId に付け替える */
  parts?: Record<string, { type: string; part?: Part; external?: string }>;
}
/**
 * 画像（ExcelJS が書き戻す）の元の名前（エスケープ済み）と番号。
 * ExcelJS は名前を「Picture 1」、番号を 1〜n に書き換え、画像を drawing の先頭にまとめるので、保存で元の名前・番号・重なり順に戻す
 */
export interface PicInfo {
  name: string;
  id: number;
}

export const EMU_PER_PX = 9525;

/* ---------- 小さな XML の読み取り（位置つき） ---------- */

export interface XNode {
  name: string;
  local: string;
  attrs: Record<string, string>;
  children: XNode[];
  text: string;
  start: number;
  end: number;
}

const unescapeXml = (s: string) =>
  s.replace(/&(lt|gt|amp|quot|apos|#x[0-9a-fA-F]+|#\d+);/g, (_, e: string) =>
    e === 'lt' ? '<' : e === 'gt' ? '>' : e === 'amp' ? '&' : e === 'quot' ? '"' : e === 'apos' ? "'" : String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)),
  );
/** XML に書けない文字（制御文字・対になっていないサロゲート）を除いてからエスケープする */
export const escapeXml = (s: string) =>
  s
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export function parseXml(xml: string): XNode {
  const root: XNode = { name: '#doc', local: '#doc', attrs: {}, children: [], text: '', start: 0, end: xml.length };
  const stack: XNode[] = [root];
  const re = /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>|<!DOCTYPE[^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g;
  let last = 0;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const top = stack[stack.length - 1];
    if (m.index > last) top.text += unescapeXml(xml.slice(last, m.index));
    last = re.lastIndex;
    if (m[1] !== undefined) top.text += m[1];
    else if (m[2]) {
      const node = stack.pop()!;
      node.end = re.lastIndex;
      if (stack.length === 0) throw new Error('XML の閉じタグが多すぎます');
    } else if (m[3]) {
      const attrs: Record<string, string> = {};
      for (const a of m[4].matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) attrs[a[1]] = unescapeXml(a[2] ?? a[3] ?? '');
      const node: XNode = { name: m[3], local: m[3].replace(/^.*:/, ''), attrs, children: [], text: '', start: m.index, end: re.lastIndex };
      top.children.push(node);
      if (!m[5]) stack.push(node);
    }
  }
  return root;
}

const child = (n: XNode | undefined, local: string) => n?.children.find((c) => c.local === local);
const childText = (n: XNode | undefined, local: string) => child(n, local)?.text.trim();
function* walk(n: XNode): Generator<XNode> {
  yield n;
  for (const c of n.children) yield* walk(c);
}
/** 属性を名前空間の接頭辞を除いた名前で引く */
const attrLocal = (n: XNode, local: string) => {
  for (const [k, v] of Object.entries(n.attrs)) if (k === local || k.endsWith(`:${local}`)) return v;
  return undefined;
};

/* ---------- 色 ---------- */

/** テーマの色（style.ts の themeColors の並び: lt1, dk1, lt2, dk2, accent1〜6, hlink, folHlink）を名前で引けるようにする */
export function schemeMap(theme: string[]): Record<string, string> {
  const [lt1, dk1, lt2, dk2, ...rest] = theme;
  const m: Record<string, string> = { lt1, dk1, lt2, dk2, bg1: lt1, tx1: dk1, bg2: lt2, tx2: dk2, hlink: rest[6], folHlink: rest[7] };
  for (let i = 0; i < 6; i++) m[`accent${i + 1}`] = rest[i];
  return m;
}

function rgbToHsl(hex: string): [number, number, number] {
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  const d = max - min;
  if (!d) return [0, 0, l];
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  h /= 6;
  return [h, s, l];
}
function hslToRgb(h: number, s: number, l: number): string {
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  let r = l;
  let g = l;
  let b = l;
  if (s) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    r = hue(p, q, h + 1 / 3);
    g = hue(p, q, h);
    b = hue(p, q, h - 1 / 3);
  }
  return [r, g, b].map((v) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** srgbClr・schemeClr・prstClr・sysClr（と明るさの調整）を #RRGGBB にする。読めなければ undefined */
function readColor(n: XNode | undefined, scheme: Record<string, string>, phClr?: string): string | undefined {
  if (!n) return undefined;
  let hex: string | undefined;
  if (n.local === 'srgbClr') hex = n.attrs.val;
  else if (n.local === 'sysClr') hex = n.attrs.lastClr ?? (n.attrs.val === 'window' ? 'FFFFFF' : '000000');
  else if (n.local === 'schemeClr') hex = n.attrs.val === 'phClr' ? phClr?.slice(1) : scheme[n.attrs.val];
  else if (n.local === 'prstClr') hex = ({ black: '000000', white: 'FFFFFF', red: 'FF0000', blue: '0000FF', green: '008000', yellow: 'FFFF00' } as Record<string, string>)[n.attrs.val];
  if (!hex || !/^[0-9A-Fa-f]{6}$/.test(hex)) return undefined;
  hex = hex.toUpperCase();
  for (const mod of n.children) {
    const v = Number(mod.attrs.val) / 100000;
    if (!Number.isFinite(v)) continue;
    const [h, s, l] = rgbToHsl(hex);
    if (mod.local === 'lumMod') hex = hslToRgb(h, s, l * v);
    else if (mod.local === 'lumOff') hex = hslToRgb(h, s, l + v);
    else if (mod.local === 'shade') hex = [0, 2, 4].map((i) => Math.round(parseInt(hex!.slice(i, i + 2), 16) * v).toString(16).padStart(2, '0')).join('').toUpperCase();
    else if (mod.local === 'tint') hex = [0, 2, 4].map((i) => Math.round(255 - (255 - parseInt(hex!.slice(i, i + 2), 16)) * v).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  return `#${hex}`;
}
const COLOR_LOCALS = new Set(['srgbClr', 'schemeClr', 'prstClr', 'sysClr']);
const colorChild = (n: XNode | undefined) => n?.children.find((c) => COLOR_LOCALS.has(c.local));

/**
 * 塗り（spPr の直下、または ln の直下）を読む。
 * 戻り値: 色 / null（なし）/ 'style'（指定が無いので style の参照に従う）/ undefined（グラデーションなど扱えない）
 */
function readFill(parent: XNode | undefined, scheme: Record<string, string>): string | null | 'style' | undefined {
  const f = parent?.children.find((c) => /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/.test(c.local));
  if (!f) return 'style';
  if (f.local === 'noFill') return null;
  if (f.local === 'solidFill') return readColor(colorChild(f), scheme);
  return undefined;
}

/* ---------- 図形の読み取り ---------- */

function readAnchorPoint(n: XNode | undefined): ShapeAnchor | undefined {
  const col = Number(childText(n, 'col'));
  const row = Number(childText(n, 'row'));
  const dx = Number(childText(n, 'colOff') ?? 0);
  const dy = Number(childText(n, 'rowOff') ?? 0);
  if (![col, row, dx, dy].every(Number.isFinite)) return undefined;
  // 負のずれは Excel では 0 と同じ。そのままだと記録の検査（okAnchor）で捨てられるので 0 にする
  return { row: row + 1, col: col + 1, dx: Math.max(0, dx), dy: Math.max(0, dy) };
}

/** アンカー1つを、編集できる図形として読む。できなければ undefined */
export function readShape(anchor: XNode, raw: string, scheme: Record<string, string>, id: string): Shape | undefined {
  if (anchor.local !== 'twoCellAnchor') return undefined;
  const from = readAnchorPoint(child(anchor, 'from'));
  const to = readAnchorPoint(child(anchor, 'to'));
  const sp = child(anchor, 'sp');
  if (!from || !to || !sp) return undefined;
  if (/\s[\w.-]+:(id|embed|link)="/.test(raw)) return undefined;
  const spPr = child(sp, 'spPr');
  const xfrm = child(spPr, 'xfrm');
  if (xfrm && (Number(xfrm.attrs.rot ?? 0) !== 0 || xfrm.attrs.flipH === '1' || xfrm.attrs.flipV === '1')) return undefined;
  const geom = child(spPr, 'prstGeom');
  const kind = geom?.attrs.prst as ShapeKind | undefined;
  if (!kind || !SHAPE_KINDS.includes(kind)) return undefined;
  const adj: Record<string, number> = {};
  for (const gd of child(geom, 'avLst')?.children ?? []) {
    const m = /^val\s+(-?\d+)$/.exec(gd.attrs.fmla ?? '');
    if (!m || !gd.attrs.name) return undefined;
    adj[gd.attrs.name] = Number(m[1]);
  }
  const style = child(sp, 'style');
  const fromStyle = (ref: string) => {
    const r = child(style, ref);
    if (!r || r.attrs.idx === '0') return null;
    return readColor(colorChild(r), scheme) ?? null;
  };
  let fill = readFill(spPr, scheme);
  if (fill === undefined) return undefined;
  if (fill === 'style') fill = fromStyle('fillRef');
  const ln = child(spPr, 'ln');
  let line: string | null | 'style' | undefined = ln ? readFill(ln, scheme) : 'style';
  if (line === undefined) return undefined;
  if (line === 'style') line = fromStyle('lnRef');
  // 文字（段落ごとに改行。書式は最初に見つかったものだけ画面に使う）
  const body = child(sp, 'txBody');
  const paras = (body?.children ?? []).filter((c) => c.local === 'p');
  // 段落の中の改行（a:br）も改行にする
  const text = paras
    .map((p) =>
      [...walk(p)]
        .filter((n) => n.local === 't' || n.local === 'br')
        .map((n) => (n.local === 'br' ? '\n' : n.text))
        .join(''),
    )
    .join('\n');
  // 書式は最初のランの rPr、無ければ最初の endParaRPr（保存の patchRaw と同じ探し方）
  const pNodes = paras.flatMap((p) => [...walk(p)]);
  const rPr = pNodes.find((n) => n.local === 'rPr') ?? pNodes.find((n) => n.local === 'endParaRPr');
  const textColor = readColor(colorChild(child(rPr, 'solidFill')), scheme) ?? (style ? readColor(colorChild(child(style, 'fontRef')), scheme) : undefined);
  const sz = Number(rPr?.attrs.sz);
  const algn = paras.map((p) => child(p, 'pPr')?.attrs.algn).find(Boolean);
  const anchorV = child(body, 'bodyPr')?.attrs.anchor;
  const shape: Shape = { id, kind, from, to, fill, line, text, raw };
  if (textColor) shape.textColor = textColor;
  if (sz > 0) shape.textSize = sz / 100;
  if (algn === 'l' || algn === 'ctr' || algn === 'r') shape.align = algn;
  if (anchorV === 't' || anchorV === 'ctr' || anchorV === 'b') shape.vAlign = anchorV;
  if (Object.keys(adj).length) shape.adj = adj;
  shape.rawSig = shapeSig(shape);
  return shape;
}

/** 図形の中身（保存のときの比較用）。raw と id は含めない */
export function shapeSig(s: Shape): string {
  const { id: _i, raw: _r, rawSig: _s, ...rest } = s;
  return JSON.stringify(sorted(rest));
}
/** キーの順を揃える（入れ子の from・to・adj も）。JSON.stringify にキーの配列を渡すと入れ子のキーまで絞られて位置が消えるので使わない */
const sorted = (v: unknown): unknown =>
  v && typeof v === 'object' && !Array.isArray(v)
    ? Object.fromEntries(
        Object.keys(v)
          .sort()
          .map((k) => [k, sorted((v as Record<string, unknown>)[k])]),
      )
    : v;

const HEX = /^#[0-9a-fA-F]{6}$/;
const okAnchor = (a: any): a is ShapeAnchor =>
  !!a && Number.isInteger(a.row) && a.row >= 1 && a.row <= 1048576 && Number.isInteger(a.col) && a.col >= 1 && a.col <= 16384 && Number.isFinite(a.dx) && a.dx >= 0 && Number.isFinite(a.dy) && a.dy >= 0;

/**
 * 他の人が書いた記録の図形を確かめて、使う項目だけの Shape にする（raw・rawSig は捨てる）。読めなければ undefined
 */
export function cleanShape(o: any, id: string): Shape | undefined {
  if (!o || typeof o !== 'object') return undefined;
  if (!SHAPE_KINDS.includes(o.kind) || !okAnchor(o.from) || !okAnchor(o.to)) return undefined;
  if (!(o.fill === null || (typeof o.fill === 'string' && HEX.test(o.fill)))) return undefined;
  if (!(o.line === null || (typeof o.line === 'string' && HEX.test(o.line)))) return undefined;
  if (typeof o.text !== 'string' || o.text.length > 32767) return undefined;
  const s: Shape = { id, kind: o.kind, from: { ...pick(o.from) }, to: { ...pick(o.to) }, fill: o.fill, line: o.line, text: o.text };
  if (typeof o.textColor === 'string' && HEX.test(o.textColor)) s.textColor = o.textColor;
  if (typeof o.textSize === 'number' && o.textSize >= 1 && o.textSize <= 409) s.textSize = o.textSize;
  if (o.align === 'l' || o.align === 'ctr' || o.align === 'r') s.align = o.align;
  if (o.vAlign === 't' || o.vAlign === 'ctr' || o.vAlign === 'b') s.vAlign = o.vAlign;
  if (o.adj && typeof o.adj === 'object') {
    const adj: Record<string, number> = {};
    for (const [k, v] of Object.entries(o.adj)) if (/^adj\d*$/.test(k) && Number.isFinite(v)) adj[k] = Math.round(v as number);
    if (Object.keys(adj).length) s.adj = adj;
  }
  return s;
}
const pick = (a: ShapeAnchor): ShapeAnchor => ({ row: a.row, col: a.col, dx: a.dx, dy: a.dy });

/** 記録に書く図形（元の XML は書かない） */
export function shapeForOp(s: Shape): Omit<Shape, 'raw' | 'rawSig'> {
  const { raw: _r, rawSig: _s, ...rest } = s;
  return rest;
}

/* ---------- zip の中のパーツの対応 ---------- */

function resolvePath(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.') parts.push(p);
  }
  return parts.join('/');
}
export const relsPathOf = (part: string) => {
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`;
};

export async function readRels(zip: JSZip, part: string): Promise<{ id: string; type: string; target: string; path: string }[]> {
  const f = zip.file(relsPathOf(part));
  if (!f) return [];
  return parseXml(await f.async('string'))
    .children.flatMap((r) => r.children)
    .filter((r) => r.local === 'Relationship')
    .map((r) => ({ id: r.attrs.Id, type: r.attrs.Type ?? '', target: r.attrs.Target ?? '', path: resolvePath(part, r.attrs.Target ?? '') }));
}

/** シート名 → シートの XML のパス */
export async function sheetPaths(zip: JSZip): Promise<Map<string, string>> {
  const wbXml = await zip.file('xl/workbook.xml')?.async('string');
  const out = new Map<string, string>();
  if (!wbXml) return out;
  const rels = new Map((await readRels(zip, 'xl/workbook.xml')).map((r) => [r.id, r.path]));
  for (const n of walk(parseXml(wbXml))) {
    if (n.local !== 'sheet') continue;
    const rid = attrLocal(n, 'id');
    const path = rid ? rels.get(rid) : undefined;
    if (path && n.attrs.name) out.set(n.attrs.name, path);
  }
  return out;
}

const isDrawingRel = (type: string) => /\/relationships\/drawing$/.test(type);

/* ---------- 読み込み ---------- */

export interface SheetDrawing {
  shapes: Shape[];
  kept?: KeptDrawing;
}

/**
 * ファイルの図形をシートごとに読む。
 * readOnly には書き戻すと壊れる図形があるときの理由を入れる（他の部品を指す図形は部品ごと残す。
 * 指す部品が見つからないものと、グラフ以外の graphicData を含むものだけが理由になる）
 */
export async function readDrawings(bytes: Uint8Array, theme: string[]): Promise<{ sheets: Map<string, SheetDrawing>; readOnly: string[] }> {
  const sheets = new Map<string, SheetDrawing>();
  const readOnly = new Set<string>();
  const zip = await JSZip.loadAsync(bytes);
  if (!Object.keys(zip.files).some((n) => /^xl\/drawings\/[^/]+\.xml$/.test(n))) return { sheets, readOnly: [] };
  const scheme = schemeMap(theme);
  let ct: ContentTypes | undefined;
  for (const [name, path] of await sheetPaths(zip)) {
    const rel = (await readRels(zip, path)).find((r) => isDrawingRel(r.type));
    const xml = rel && (await zip.file(rel.path)?.async('string'));
    if (!xml) continue;
    const root = parseXml(xml).children.find((c) => c.local === 'wsDr');
    if (!root) continue;
    const ns: Record<string, string> = {};
    for (const [k, v] of Object.entries(root.attrs)) if (k.startsWith('xmlns:') || k.endsWith(':Ignorable')) ns[k] = v;
    const shapes: Shape[] = [];
    const anchors: KeptDrawing['anchors'] = [];
    const seen = new Set<string>();
    // 残す図形が指す部品（グラフ・画像・リンク先）。drawing の rels の rId ごとに1回だけ取っておく
    const drawingRels = new Map((await rawRels(zip, rel.path)).map((r) => [r.id, r]));
    const parts: NonNullable<KeptDrawing['parts']> = {};
    // 指す部品が見つからない rId や、グラフ以外の graphicData（SmartArt など。部品の中にも rId がある）は付け替えられない。
    // 元の rId のまま書くと ExcelJS の画像の rId と重なって壊れるので、読み取り専用にする（スライサーは readonlyParts が理由にする）
    const keep = async (raw: string) => {
      if (graphicUris(raw).some((u) => !CHART_URIS.includes(u) && !/slicer/i.test(u))) readOnly.add(LINKED_SHAPE_MESSAGE);
      for (const id of relRefs(raw, ns)) {
        const r = drawingRels.get(id);
        if (!r) {
          readOnly.add(LINKED_SHAPE_MESSAGE);
          continue;
        }
        if (parts[r.id]) continue;
        if (r.external) parts[r.id] = { type: r.type, external: r.target };
        else {
          ct ??= await readCt(zip);
          // 別の図形・別のシートと同じ部品を指していても、それぞれに写しを持つ（書き戻しで別の名前に置く）
          const part = await capture(zip, resolvePath(rel.path, r.target), ct, new Set());
          if (part) parts[r.id] = { type: r.type, part };
          else readOnly.add(LINKED_SHAPE_MESSAGE);
        }
      }
    };
    for (const a of root.children) {
      const raw = xml.slice(a.start, a.end);
      const body = a.children.find((c) => !/^(from|to|pos|ext|clientData)$/.test(c.local));
      // 画像は ExcelJS が書き戻す（twoCell・oneCell だけ。absoluteAnchor の画像は ExcelJS が読まずに落とすので、元の XML ごと残す）
      if (body?.local === 'pic' && (a.local === 'twoCellAnchor' || a.local === 'oneCellAnchor')) {
        const name = /cNvPr\b[^>]*?\sname="([^"]*)"/.exec(raw)?.[1] ?? '';
        const pid = Number(/cNvPr\b[^>]*?\sid="(\d+)"/.exec(raw)?.[1] ?? 0);
        anchors.push({ xml: '', after: shapes.at(-1)?.id ?? null, pic: { name, id: pid } });
        continue;
      }
      // グラフ（graphicFrame）・グループ・画像を含む図形などは、指す部品ごと残す
      if (body?.local === 'graphicFrame' || body?.local === 'pic') {
        await keep(raw);
        anchors.push({ xml: raw, after: shapes.at(-1)?.id ?? null });
        continue;
      }
      // id は図形の番号（cNvPr の id）から作る。読み直しても同じ図形には同じ id が付く
      const num = /cNvPr\b[^>]*?\sid="(\d+)"/.exec(raw)?.[1] ?? '0';
      let id = `c${num}`;
      for (let k = 2; seen.has(id); k++) id = `c${num}_${k}`;
      const sh = readShape(a, raw, scheme, id);
      if (sh) {
        seen.add(id);
        shapes.push(sh);
        continue;
      }
      await keep(raw);
      anchors.push({ xml: raw, after: shapes.at(-1)?.id ?? null });
    }
    const kept: KeptDrawing = { ns, anchors, ...(Object.keys(parts).length ? { parts } : {}) };
    sheets.set(name, { shapes, ...(anchors.length ? { kept } : {}) });
  }
  return { sheets, readOnly: [...readOnly] };
}

/* ---------- 書き出し ---------- */

const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DRAWING_CT = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const DRAWING_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';

const point = (tag: string, p: ShapeAnchor) =>
  `<xdr:${tag}><xdr:col>${p.col - 1}</xdr:col><xdr:colOff>${Math.round(p.dx)}</xdr:colOff><xdr:row>${p.row - 1}</xdr:row><xdr:rowOff>${Math.round(p.dy)}</xdr:rowOff></xdr:${tag}>`;
const fillXml = (c: string | null) => (c ? `<a:solidFill><a:srgbClr val="${c.slice(1).toUpperCase()}"/></a:solidFill>` : '<a:noFill/>');
const KIND_NAME: Record<ShapeKind, string> = { rect: '正方形/長方形', roundRect: '四角形: 角を丸くする', wedgeRectCallout: '吹き出し: 四角形', wedgeRoundRectCallout: '吹き出し: 角を丸めた四角形' };

/** 図形1つのアンカーの XML（Excel の標準図形として書く）。読み込んだ図形は元の名前（「四角1」など）を引き継ぐ */
export function shapeXml(s: Shape, cNvPrId: number): string {
  // raw の属性値はエスケープ済みなのでそのまま使う
  const rawName = s.raw ? /cNvPr\b[^>]*?\sname="([^"]*)"/.exec(s.raw)?.[1] : undefined;
  const name = rawName || `${escapeXml(KIND_NAME[s.kind])} ${cNvPrId}`;
  const av = Object.entries(fullAdj(s.kind, s.adj))
    .map(([k, v]) => `<a:gd name="${escapeXml(k)}" fmla="val ${Math.round(v)}"/>`)
    .join('');
  const color = s.textColor ?? '#000000';
  const rPr = `lang="ja-JP" altLang="en-US" sz="${Math.round((s.textSize ?? 11) * 100)}"`;
  const fill = `<a:solidFill><a:srgbClr val="${color.slice(1).toUpperCase()}"/></a:solidFill>`;
  const paras = s.text
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map(
      (line) =>
        `<a:p><a:pPr algn="${s.align ?? 'l'}"/>${line ? `<a:r><a:rPr ${rPr}>${fill}</a:rPr><a:t>${escapeXml(line)}</a:t></a:r>` : ''}<a:endParaRPr ${rPr}>${fill}</a:endParaRPr></a:p>`,
    )
    .join('');
  return (
    `<xdr:twoCellAnchor editAs="oneCell">${point('from', s.from)}${point('to', s.to)}` +
    `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${cNvPrId}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr>` +
    `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="${s.kind}"><a:avLst>${av}</a:avLst></a:prstGeom>` +
    `${fillXml(s.fill)}<a:ln w="9525">${fillXml(s.line)}</a:ln></xdr:spPr>` +
    `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" rtlCol="0" anchor="${s.vAlign ?? 't'}"/><a:lstStyle/>${paras}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`
  );
}

/** シートの XML の中で <drawing> を置く位置（スキーマの並び順で、これらより前に置く） */
const AFTER_DRAWING = ['legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];

function addDrawingTag(sheetXml: string, rid: string): string {
  const root = parseXml(sheetXml).children.find((c) => c.local === 'worksheet');
  if (!root) throw new Error('シートの XML が読めません');
  const rPrefix = Object.entries(root.attrs).find(([k, v]) => k.startsWith('xmlns:') && v === NS_R)?.[0].slice(6);
  let xml = sheetXml;
  let prefix = rPrefix;
  if (!prefix) {
    prefix = 'r';
    const at = root.start + root.name.length + 1;
    xml = `${xml.slice(0, at)} xmlns:r="${NS_R}"${xml.slice(at)}`;
  }
  const shift = xml.length - sheetXml.length;
  const next = root.children.find((c) => AFTER_DRAWING.includes(c.local));
  const tagName = root.name.includes(':') ? `${root.name.split(':')[0]}:drawing` : 'drawing';
  const tag = `<${tagName} ${prefix}:id="${rid}"/>`;
  const at = next ? next.start + shift : xml.lastIndexOf('</');
  return xml.slice(0, at) + tag + xml.slice(at);
}

/** drawing の根の要素に、残す図形が使う名前空間を足す */
function addNamespaces(xml: string, ns: Record<string, string>): string {
  const root = parseXml(xml).children.find((c) => c.local === 'wsDr');
  if (!root) throw new Error('図形の XML が読めません');
  const add = Object.entries(ns)
    .filter(([k]) => !(k in root.attrs))
    .map(([k, v]) => ` ${k}="${escapeXml(v)}"`)
    .join('');
  const at = root.start + root.name.length + 1;
  return xml.slice(0, at) + add + xml.slice(at);
}

/**
 * ExcelJS が書いたファイルに、シートごとの図形を足す。図形が1つも無ければそのまま返す。
 * shapes が変わっていない図形（raw があり中身が同じ）は元の XML のまま書く
 */
export async function writeDrawings(bytes: Uint8Array, sheets: Map<string, SheetDrawing>): Promise<Uint8Array> {
  const todo = [...sheets].filter(([, d]) => d.shapes.length || d.kept?.anchors.length);
  if (!todo.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const paths = await sheetPaths(zip);
  const cte = new CtEditor(await zip.file('[Content_Types].xml')!.async('string'));
  for (const [name, d] of todo) {
    const sheetPath = paths.get(name);
    if (!sheetPath) continue;
    const rels = await readRels(zip, sheetPath);
    const rel = rels.find((r) => isDrawingRel(r.type));
    let drawingPath: string;
    let xml: string;
    const kept = d.kept?.anchors ?? [];
    const picInfos = kept.flatMap((k) => (k.pic ? [k.pic] : []));
    /** ExcelJS が書いた画像のアンカー（元の名前・番号に戻したもの）。数が合わなければ undefined（ExcelJS の書いたまま残す） */
    let pics: string[] | undefined;
    if (rel && zip.file(rel.path)) {
      drawingPath = rel.path;
      xml = await zip.file(rel.path)!.async('string');
      const root = parseXml(xml).children.find((c) => c.local === 'wsDr');
      const picNodes = (root?.children ?? []).filter((a) => a.children.some((c) => c.local === 'pic'));
      if (picInfos.length && picNodes.length === picInfos.length) {
        pics = picNodes.map((n, i) => restorePic(xml.slice(n.start, n.end), picInfos[i]));
        // 抜き出して、元の重なり順の位置に入れ直す
        for (const n of [...picNodes].reverse()) xml = xml.slice(0, n.start) + xml.slice(n.end);
      }
    } else {
      // 画像の名前だけを戻す用事なら、drawing を新しく作らない
      if (!d.shapes.length && !kept.some((k) => !k.pic)) continue;
      let i = 1;
      while (zip.file(`xl/drawings/drawing${i}.xml`)) i++;
      drawingPath = `xl/drawings/drawing${i}.xml`;
      xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"></xdr:wsDr>`;
      cte.override(drawingPath, DRAWING_CT);
      let n = 1;
      while (rels.some((r) => r.id === `rId${n}`)) n++;
      const rid = `rId${n}`;
      const relXml = `<Relationship Id="${rid}" Type="${DRAWING_REL}" Target="../drawings/drawing${i}.xml"/>`;
      const rp = relsPathOf(sheetPath);
      const old = await zip.file(rp)?.async('string');
      zip.file(
        rp,
        old
          ? old.replace(/<\/Relationships>\s*$/, `${relXml}</Relationships>`)
          : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relXml}</Relationships>`,
      );
      zip.file(sheetPath, addDrawingTag(await zip.file(sheetPath)!.async('string'), rid));
    }
    xml = addNamespaces(xml, { 'xmlns:xdr': NS_XDR, 'xmlns:a': NS_A, ...(d.kept?.ns ?? {}) });
    const ridMap = await placeKeptParts(zip, drawingPath, d.kept?.parts, cte);
    // 図形の番号（cNvPr の id）は drawing の中で重ならないようにする
    // xml に残っている画像（数が合わず ExcelJS の番号 1〜n のまま）の番号は、ほかを決めてから付け直す
    const used = new Set([...kept.map((a) => a.xml), ...(pics ?? [])].flatMap((x) => [...x.matchAll(/cNvPr\b[^>]*?\sid="(\d+)"/g)]).map((m) => Number(m[1])));
    const keepRaw = d.shapes.map((s) => s.raw && sameAsRaw(s));
    for (const [i, s] of d.shapes.entries()) if (keepRaw[i]) for (const m of s.raw!.matchAll(/cNvPr\b[^>]*?\sid="(\d+)"/g)) used.add(Number(m[1]));
    // 新しく書く図形は、id の数字が空いていればそれを番号にする（読み直しても id が変わらない）
    const nums = d.shapes.map((s, i) => {
      if (keepRaw[i]) return 0;
      const m = /^c(\d+)$/.exec(s.id);
      const v = m ? Number(m[1]) : 0;
      if (v > 0 && v <= 0xffffffff && !used.has(v)) {
        used.add(v);
        return v;
      }
      return 0;
    });
    // 空いている番号を小さい順に配る（unsignedInt の上限を超えないように）
    let next = 1;
    const freeId = () => {
      while (used.has(next)) next++;
      used.add(next);
      return next;
    };
    xml = xml.replace(/(<(?:[\w.-]+:)?cNvPr\b[^>]*?\sid=")(\d+)(")/g, (_x, p: string, v: string, q: string) => {
      const n = Number(v);
      if (!used.has(n)) {
        used.add(n);
        return p + v + q;
      }
      return p + freeId() + q;
    });
    // 残す図形・画像は元の重なり順の位置に戻す（直前の図形が消されていたら最後に置く）
    let picIdx = 0;
    const keptXml = kept.map((k) => (k.pic ? (pics?.[picIdx++] ?? '') : renameRids(k.xml, ridMap)));
    const ids = new Set(d.shapes.map((s) => s.id));
    const keptAfter = (id: string | null) => kept.flatMap((k, i) => (k.after === id ? [keptXml[i]] : []));
    const anchors = [
      ...keptAfter(null),
      ...d.shapes.flatMap((s, i) => {
        const xml1 = keepRaw[i] ? s.raw! : s.raw && s.rawSig ? patchRaw(s, nums[i] || freeId()) : shapeXml(s, nums[i] || freeId());
        return [xml1, ...keptAfter(s.id)];
      }),
      ...kept.flatMap((k, i) => (k.after !== null && !ids.has(k.after) ? [keptXml[i]] : [])),
    ];
    const close = xml.lastIndexOf('</');
    xml = xml.slice(0, close) + anchors.join('') + xml.slice(close);
    zip.file(drawingPath, xml);
  }
  zip.file('[Content_Types].xml', cte.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

/**
 * 残す図形が指す部品を書き込み、drawing の rels に足す。元の rId → 新しい rId を返す。
 * drawing の rels には ExcelJS が書いた画像の rId があるので、重ならない番号を付け直す
 */
async function placeKeptParts(zip: JSZip, drawingPath: string, parts: KeptDrawing['parts'], cte: CtEditor): Promise<Map<string, string>> {
  const map = new Map<string, string>();
  if (!parts || !Object.keys(parts).length) return map;
  const used = new Set((await rawRels(zip, drawingPath)).map((r) => r.id));
  const items: string[] = [];
  for (const [rid, p] of Object.entries(parts)) {
    let n = 1;
    while (used.has(`rId${n}`)) n++;
    const id = `rId${n}`;
    used.add(id);
    map.set(rid, id);
    if (p.part) items.push(relTag(id, p.type, relative(drawingPath, place(zip, p.part, cte))));
    else items.push(relTag(id, p.type, p.external ?? '', true));
  }
  const rp = relsPathOf(drawingPath);
  const old = await zip.file(rp)?.async('string');
  zip.file(rp, old ? old.replace(/<\/Relationships>\s*$/, `${items.join('')}</Relationships>`) : relsXml(items));
  return map;
}

/** 図形の XML の中の rId（r:id・r:embed など、名前空間の付いた属性の値）を付け替える */
export function renameRids(xml: string, map: Map<string, string>): string {
  if (!map.size) return xml;
  return xml.replace(/(\s[\w.-]+:[\w.-]+\s*=\s*)(?:"([^"]*)"|'([^']*)')/g, (m, p: string, dq: string | undefined, sq: string | undefined) => {
    if (p.trimStart().startsWith('xmlns:')) return m;
    const n = map.get(dq ?? sq ?? '');
    const q = dq === undefined ? "'" : '"';
    return n === undefined ? m : p + q + n + q;
  });
}

/**
 * ExcelJS が書いた画像のアンカー1つの名前（「Picture 1」）と番号（1〜n）を、読み込んだときのものに戻す。
 * ExcelJS は画像を読んだ順に書くので、呼ぶ側で数が合うときだけ順に当てる
 */
export function restorePic(anchor: string, info: PicInfo): string {
  return anchor.replace(/(<(?:[\w.-]+:)?cNvPr\b)([^>]*?)(\/?>)/, (_m, a: string, attrs: string, c: string) => {
    let at = attrs;
    // 名前に $ があっても置換のパターンとして読まれないよう、関数で置き換える
    if (info.name) at = at.replace(/(\sname=")[^"]*(")/, (_x, p: string, q: string) => p + info.name + q);
    if (info.id > 0) at = at.replace(/(\sid=")\d+(")/, (_x, p: string, q: string) => p + info.id + q);
    return a + at + c;
  });
}

/** 開始タグの属性を1つ書き換える（無ければ足す）。値はエスケープして書く */
function setAttr(openTag: string, name: string, value: string): string {
  const re = new RegExp(`(\\s${name}\\s*=\\s*)(?:"[^"]*"|'[^']*')`);
  if (re.test(openTag)) return openTag.replace(re, (_x, p: string) => `${p}"${escapeXml(value)}"`);
  return openTag.replace(/\s*(\/?>)$/, ` ${name}="${escapeXml(value)}"$1`);
}
const prefixOf = (n: XNode) => (n.name.includes(':') ? `${n.name.split(':')[0]}:` : '');
/** xml の start から始まる開始タグの終わり（> の次）。属性値の中の > は飛ばす */
export function openTagEnd(xml: string, start: number): number {
  let q = '';
  for (let i = start + 1; i < xml.length; i++) {
    const ch = xml[i];
    if (q) {
      if (ch === q) q = '';
    } else if (ch === '"' || ch === "'") q = ch;
    else if (ch === '>') return i + 1;
  }
  return xml.length;
}

/**
 * 読み込んだ図形を変えたときの XML。元の XML を土台に、変わった所（位置・形・塗り・枠の色・文字・配置）だけを書き換える。
 * モデルに無いもの（線の太さ・太字・フォント・影・縦書き・editAs など）は元のまま残る。
 * 文字を変えたときは、最初の文字の書式（rPr）と段落の書式（pPr）を全段落に使う
 */
export function patchRaw(s: Shape, cNvPrId: number): string {
  const raw = s.raw!;
  const orig = JSON.parse(s.rawSig!) as Partial<Shape>;
  const anchor = parseXml(raw).children[0];
  const sp = child(anchor, 'sp');
  const spPr = child(sp, 'spPr');
  const geom = child(spPr, 'prstGeom');
  const from = child(anchor, 'from');
  const to = child(anchor, 'to');
  if (!anchor || !sp || !spPr || !geom || !from || !to) return shapeXml(s, cNvPrId);
  const xp = prefixOf(anchor).slice(0, -1);
  const a = prefixOf(geom);
  const edits: { start: number; end: number; text: string; i: number }[] = [];
  const put = (start: number, end: number, text: string) => edits.push({ start, end, text, i: edits.length });
  const openEnd = (n: XNode) => openTagEnd(raw, n.start);
  const isEmpty = (n: XNode) => raw.slice(n.start, n.end).endsWith('/>');
  const same = (k: keyof Shape) => JSON.stringify(sorted(orig[k] ?? null)) === JSON.stringify(sorted(s[k] ?? null));
  const fillOf = (c: string | null) => (c ? `<${a}solidFill><${a}srgbClr val="${c.slice(1).toUpperCase()}"/></${a}solidFill>` : `<${a}noFill/>`);
  const FILL = /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;

  // 位置（point は xdr: で書くので、接頭辞を合わせる）
  /** xdr: で書いたタグの接頭辞を元の図形に合わせる（文字の中身は < がエスケープ済みなので触らない） */
  const toXp = (x: string) => x.replace(/<(\/?)xdr:/g, `<$1${xp ? `${xp}:` : ''}`);
  const pt = (tag: string, p: ShapeAnchor) => toXp(point(tag, p));
  if (!same('from')) put(from.start, from.end, pt('from', s.from));
  if (!same('to')) put(to.start, to.end, pt('to', s.to));
  // 形と調整値
  if (!same('kind') || !same('adj')) {
    const av = Object.entries(fullAdj(s.kind, s.adj))
      .map(([k, v]) => `<${a}gd name="${escapeXml(k)}" fmla="val ${Math.round(v)}"/>`)
      .join('');
    put(geom.start, geom.end, `<${a}prstGeom prst="${s.kind}"><${a}avLst>${av}</${a}avLst></${a}prstGeom>`);
  }
  // 塗り（spPr の並び: xfrm, prstGeom, 塗り, ln, …）
  const f = spPr.children.find((c) => FILL.test(c.local));
  if (!same('fill')) {
    if (f) put(f.start, f.end, fillOf(s.fill));
    else put(geom.end, geom.end, fillOf(s.fill));
  }
  // 枠の色（線の太さ・破線などは残す）
  if (!same('line')) {
    const ln = child(spPr, 'ln');
    if (ln) {
      const lf = ln.children.find((c) => FILL.test(c.local));
      if (lf) put(lf.start, lf.end, fillOf(s.line));
      else if (isEmpty(ln)) put(ln.start, ln.end, `${raw.slice(ln.start, ln.end).replace(/\s*\/>$/, '>')}${fillOf(s.line)}</${ln.name}>`);
      else put(openEnd(ln), openEnd(ln), fillOf(s.line));
    } else {
      const at = f ? f.end : geom.end;
      put(at, at, `<${a}ln>${fillOf(s.line)}</${a}ln>`);
    }
  }
  // 文字
  const body = child(sp, 'txBody');
  const textSame = same('text') && same('textColor') && same('textSize') && same('align');
  if (!textSame || !same('vAlign')) {
    if (!body) {
      // 文字の無い図形に文字を足す: 新しく書く図形と同じ txBody を sp の最後に入れる
      const tb = toXp(/<xdr:txBody>[\s\S]*<\/xdr:txBody>/.exec(shapeXml(s, cNvPrId))![0]).replace(/<(\/?)a:/g, `<$1${a}`);
      const close = sp.end - `</${sp.name}>`.length;
      put(close, close, tb);
    } else {
      const bodyPr = child(body, 'bodyPr');
      if (bodyPr && !same('vAlign')) {
        const ot = raw.slice(bodyPr.start, openEnd(bodyPr));
        put(bodyPr.start, openEnd(bodyPr), setAttr(ot, 'anchor', s.vAlign ?? 't'));
      }
      const paras = body.children.filter((c) => c.local === 'p');
      const nodes = paras.flatMap((p) => [...walk(p)]);
      const rPrNode = nodes.find((n) => n.local === 'rPr') ?? nodes.find((n) => n.local === 'endParaRPr');
      /** 文字の書式の要素を、元（node）の属性と中身をもとに大きさと色だけ差し替えて書く */
      const rPrXml = (node: XNode | undefined, tag: string) => {
        let ot = node ? raw.slice(node.start, openEnd(node)).replace(/^<[^\s/>]+/, `<${a}${tag}`).replace(/\s*\/>$/, '>') : `<${a}${tag} lang="ja-JP" altLang="en-US">`;
        if (s.textSize && (!node || !same('textSize'))) ot = setAttr(ot, 'sz', String(Math.round(s.textSize * 100)));
        let kids = node && !isEmpty(node) ? node.children.map((c) => raw.slice(c.start, c.end)) : [];
        if (!same('textColor') && s.textColor) {
          const ci = node ? node.children.findIndex((c) => FILL.test(c.local)) : -1;
          const nf = fillOf(s.textColor);
          if (ci >= 0) kids[ci] = nf;
          else {
            // 塗りは ln の後（無ければ先頭）
            const li = node ? node.children.findIndex((c) => c.local === 'ln') : -1;
            kids = [...kids.slice(0, li + 1), nf, ...kids.slice(li + 1)];
          }
        }
        return `${ot}${kids.join('')}</${a}${tag}>`;
      };
      /** 段落の書式の開始タグに配置を書く */
      const withAlgn = (pPr: string) => {
        const e = openTagEnd(pPr, 0);
        return setAttr(pPr.slice(0, e), 'algn', s.align ?? 'l') + pPr.slice(e);
      };
      if (!same('text') && paras.length) {
        // 文字を変えたときは、最初の文字の書式（rPr）と段落の書式（pPr）を全段落に使う
        const pPrNode = nodes.find((n) => n.local === 'pPr');
        let pPr = pPrNode ? raw.slice(pPrNode.start, pPrNode.end) : `<${a}pPr/>`;
        if (!same('align') || s.align) pPr = withAlgn(pPr);
        const r = rPrXml(rPrNode, 'rPr');
        const end = rPrXml(rPrNode, 'endParaRPr');
        const text = s.text
          .replace(/\r\n?/g, '\n')
          .split('\n')
          .map((line) => `<${a}p>${pPr}${line ? `<${a}r>${r}<${a}t>${escapeXml(line)}</${a}t></${a}r>` : ''}${end}</${a}p>`)
          .join('');
        put(paras[0].start, paras.at(-1)!.end, text);
      } else if (paras.length) {
        // 文字が同じなら段落ごとの書式は残し、変わった項目だけを各段落・各ランに書く
        if (!same('align')) {
          for (const p of paras) {
            const pp = child(p, 'pPr');
            if (pp) put(pp.start, openEnd(pp), withAlgn(raw.slice(pp.start, openEnd(pp))));
            // 空の段落（<a:p/>）は開いて pPr を中に入れる
            else if (isEmpty(p)) put(p.start, p.end, `<${p.name}>${withAlgn(`<${a}pPr/>`)}</${p.name}>`);
            else put(openEnd(p), openEnd(p), withAlgn(`<${a}pPr/>`));
          }
        }
        if (!same('textSize') || !same('textColor')) {
          for (const p of paras) {
            for (const c of p.children) {
              // 読むとき（readShape）は改行（br）の中の rPr も書式として見るので、br も書き換える
              if (c.local === 'r' || c.local === 'fld' || c.local === 'br') {
                const rp = child(c, 'rPr');
                if (rp) put(rp.start, rp.end, rPrXml(rp, 'rPr'));
                else if (isEmpty(c)) put(c.start, c.end, `<${c.name}>${rPrXml(undefined, 'rPr')}</${c.name}>`);
                else put(openEnd(c), openEnd(c), rPrXml(undefined, 'rPr'));
              } else if (c.local === 'endParaRPr') put(c.start, c.end, rPrXml(c, 'endParaRPr'));
            }
          }
        }
      }
    }
  }
  // 後ろから当てる（同じ位置に入れるものは先に足したものが前に来る）
  edits.sort((x, y) => y.start - x.start || y.i - x.i);
  let out = raw;
  for (const e of edits) out = out.slice(0, e.start) + e.text + out.slice(e.end);
  return out.replace(/(<(?:[\w.-]+:)?cNvPr\b[^>]*?\sid=")\d+(")/, `$1${cNvPrId}$2`);
}

/** 新しい図形の id（ファイルの図形の番号と重なりにくい大きな数） */
export const newShapeId = () => `c${100000000 + Math.floor(Math.random() * 900000000)}`;

/** 読み込んだときから中身が変わっていないか */
function sameAsRaw(s: Shape): boolean {
  return !!s.raw && s.rawSig !== undefined && s.rawSig === shapeSig(s);
}
