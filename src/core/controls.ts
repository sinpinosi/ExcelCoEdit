/**
 * シートの上のボタンなど（フォーム コントロール・ActiveX コントロール・埋め込みオブジェクト）を保存で崩さない。
 * Excel は1つのボタンを次の組で持つ。ExcelJS は図形の XML 以外をすべて捨てるので、揃えて書き戻す。
 * - シートの XML の <controls>・<oleObjects>（mc:AlternateContent に包まれていることが多い）と、それが指す部品
 *   （ctrlProps・activeX・embeddings・画像）→ このファイル
 * - legacyDrawing の vml → comments.ts（メモと同じ vml に入るため、一緒に戻す）
 * - drawing の図形 → drawing.ts（編集できない図形として元の XML のまま残す）
 * ボタンのあるシートの行・列の操作は断る（structure.ts）ので、位置がずれることは無い
 */
import JSZip from 'jszip';
import type { KeptComments } from './comments';
import { decodeEntities } from './definedNames';
import { type XNode, openTagEnd, parseXml, relsPathOf, renameRids, sheetPaths } from './drawing';
import { type Captured, type Part, CtEditor, capture, escAttr, freeRelId, isType, place, rawRels, readCt, relRefs, relTag, relative, relsXml, realPath, resolve } from './parts';

/** 読み取り専用の理由（readonlyParts の control と同じ文。箇所付きの文に置き換わる） */
export const CONTROL_MESSAGE = 'ボタンなど（フォーム コントロール・ActiveX・埋め込みオブジェクト）の部品が欠けていて、書き戻すと壊れるおそれがあります';

const KINDS = ['oleObjects', 'controls'];
/** シートの XML の中で <oleObjects>・<controls> を置く位置（スキーマの並び順で、これらより前に置く） */
const AFTER = ['webPublishItems', 'tableParts', 'extLst'];

interface KeptBlock {
  /** 元の XML（外側の名前空間の宣言を書き足してある） */
  xml: string;
  /** 元の rId → 指す部品 */
  rels: Map<string, { type: string; external?: string; part?: Part }>;
}
export interface KeptControls {
  /** シート名 → 要素（元の並び） */
  sheets: Map<string, KeptBlock[]>;
  /** 書き戻せないもの（箇所の文） */
  unsupported: string[];
}

const holds = (n: XNode): boolean => KINDS.includes(n.local) || (['AlternateContent', 'Choice', 'Fallback'].includes(n.local) && n.children.some(holds));

/** 元のファイルのボタンなど。無ければ undefined */
export async function readControls(bytes: Uint8Array): Promise<KeptControls | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const kept: KeptControls = { sheets: new Map(), unsupported: [] };
  const ct = await readCt(zip);
  for (const [name, path] of await sheetPaths(zip)) {
    const xml = (await zip.file(path)?.async('string')) ?? '';
    if (!KINDS.some((k) => xml.includes(k))) continue;
    const root = parseXml(xml).children.find((c) => c.local === 'worksheet');
    const nodes = root?.children.filter(holds) ?? [];
    if (!root || !nodes.length) continue;
    const ns = Object.fromEntries(Object.entries(root.attrs).filter(([k]) => k === 'xmlns' || k.startsWith('xmlns:')));
    const rels = new Map((await rawRels(zip, path)).map((r) => [r.id, r]));
    const bad = () => kept.unsupported.push(`シート「${name}」のボタンなど`);
    // 位置と見た目は legacyDrawing の vml が持つ（comments.ts が戻す）
    const vml = [...rels.values()].find((r) => isType(r.type, 'vmlDrawing') && !r.external);
    if (!vml || !realPath(zip, resolve(path, vml.target))) bad();
    const blocks: KeptBlock[] = [];
    const seen: Captured = new Map();
    for (const n of nodes) {
      // 取り出した要素だけで読めるように、シートの根の名前空間の宣言を写す
      const end = openTagEnd(xml, n.start);
      const decl = Object.entries(ns).filter(([k]) => !(k in n.attrs)).map(([k, v]) => ` ${k}="${escAttr(v)}"`).join('');
      const open = xml.slice(n.start, end).replace(/\s*(\/?>)$/, (_, c: string) => decl + c);
      const block: KeptBlock = { xml: open + xml.slice(end, n.end), rels: new Map() };
      for (const id of new Set(relRefs(block.xml, {}))) {
        const r = rels.get(id);
        if (r?.external) block.rels.set(id, { type: r.type, external: r.target });
        else {
          const part = r && (await capture(zip, resolve(path, r.target), ct, seen));
          if (part) block.rels.set(id, { type: r.type, part });
          else bad();
        }
      }
      blocks.push(block);
    }
    kept.sheets.set(name, blocks);
  }
  kept.unsupported = [...new Set(kept.unsupported)];
  return kept.sheets.size ? kept : undefined;
}

/** ボタンなどが指すセル（リンクするセル・入力範囲）の式。comments は vml だけでボタンを持つ古い形（Excel 2007）のため */
export function controlRefs(kept: KeptControls | undefined, comments: KeptComments | undefined): { sheet: string; formula: string }[] {
  const out: { sheet: string; formula: string }[] = [];
  const read = (sheet: string, part: Part | undefined) => {
    if (!part || !/\.(?:vml|xml)$/i.test(part.path)) return;
    const xml = new TextDecoder().decode(part.data);
    for (const m of xml.matchAll(/\sfmla(?:Link|Range|Group|Txbx)="([^"]*)"|<x:Fmla(?:Link|Range|Group|Txbx|Pict)>([^<]*)</g)) out.push({ sheet, formula: decodeEntities(m[1] ?? m[2]).trim() });
  };
  for (const [sheet, blocks] of kept?.sheets ?? [])
    for (const b of blocks) {
      for (const m of b.xml.matchAll(/\s(?:linkedCell|listFillRange)="([^"]*)"/g)) out.push({ sheet, formula: decodeEntities(m[1]).trim() });
      for (const r of b.rels.values()) read(sheet, r.part);
    }
  for (const [sheet, list] of comments?.sheets ?? []) for (const k of list) if (k.legacy) read(sheet, k.part);
  return out.filter((r) => r.formula);
}

/** ExcelJS が書いたファイルに、取っておいたボタンなどを書き戻す。kept が無ければそのまま返す */
export async function restoreControls(bytes: Uint8Array, kept: KeptControls | undefined): Promise<Uint8Array> {
  if (!kept?.sheets.size) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  const paths = await sheetPaths(zip);
  for (const [name, blocks] of kept.sheets) {
    const path = paths.get(name);
    if (!path) throw new Error(`シート「${name}」が見つかりません`);
    const rels = await rawRels(zip, path);
    const used = new Set(rels.map((r) => r.id));
    const items = rels.map((r) => relTag(r.id, r.type, r.target, r.external));
    let add = '';
    for (const b of blocks) {
      const map = new Map<string, string>();
      for (const [old, r] of b.rels) {
        const id = freeRelId(used);
        map.set(old, id);
        if (!r.part) {
          items.push(relTag(id, r.type, r.external ?? '', true));
          continue;
        }
        items.push(relTag(id, r.type, relative(path, place(zip, r.part, ct))));
      }
      add += renameRids(b.xml, map);
    }
    zip.file(relsPathOf(path), relsXml(items));
    const xml = await zip.file(path)!.async('string');
    const root = parseXml(xml).children.find((c) => c.local === 'worksheet');
    if (!root) throw new Error('シートの XML が読めません');
    const next = root.children.find((c) => AFTER.includes(c.local));
    const at = next ? next.start : xml.lastIndexOf('</');
    zip.file(path, xml.slice(0, at) + add + xml.slice(at));
  }
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
