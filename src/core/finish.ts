/**
 * 保存の仕上げ。ExcelJS が書いた後に残る、部品をまたいだ食い違いを直す。
 * - 名前の定義：ExcelJS はセル範囲の名前しか扱えず、定数（0.1）・数式（OFFSET(…)）・空の名前を消すか壊し、hidden なども落とす。
 *   ツールは名前を変えないので、元の要素をそのまま戻す（行・列の操作は、書き戻した後のファイルに当てて読み直す）
 * - テーマ：元のファイルに無くても ExcelJS は rel と種類だけを書き、Excel が開けなくなるので外す
 * - 画像：ExcelJS は xl/media の画像をすべて書き出す。書き戻す部品の画像は別に置くので、どこからも指されていないものを消す
 *   （消さないと、開いて保存するたびに同じ画像が増える）
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf } from './drawing';
import { CtEditor, isType, rawRels, realPath, relTag, relsXml, resolve } from './parts';
import { AFTER_NAMES } from './slicers';

const WB = 'xl/workbook.xml';

export interface KeptNames {
  /** シートの名前（元の並び。localSheetId はこの番号） */
  sheets: string[];
  /** definedName の元の XML */
  items: { key: string; xml: string }[];
}

function namesOf(xml: string) {
  const root = parseXml(xml).children.find((c) => c.local === 'workbook');
  const sheets = (root?.children.find((c) => c.local === 'sheets')?.children ?? []).filter((c) => c.local === 'sheet').map((c) => c.attrs.name ?? '');
  const node = root?.children.find((c) => c.local === 'definedNames');
  const items = (node?.children ?? [])
    .filter((c) => c.local === 'definedName')
    .map((c) => ({ key: `${(c.attrs.name ?? '').toLowerCase()}|${c.attrs.localSheetId ?? ''}`, xml: xml.slice(c.start, c.end) }));
  return { root, sheets, node, items };
}

/** 元のファイルの名前の定義。無ければ undefined */
export async function readKeptNames(bytes: Uint8Array): Promise<KeptNames | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const { root, sheets, items } = namesOf((await zip.file(WB)?.async('string')) ?? '');
  // 接頭辞の付いた形（<x:workbook>）は ExcelJS が読めないので、ここには来ない
  return root && !root.name.includes(':') && items.length ? { sheets, items } : undefined;
}

/** 名前の定義を元のものにする。元に無かったもののうち、フィルターの範囲（definedNames.ts が足す）だけは残す */
export function putNames(xml: string, kept: KeptNames): string {
  const now = namesOf(xml);
  if (!now.root || now.sheets.join('\n') !== kept.sheets.join('\n')) throw new Error('シートの並びが読み込んだときと合わないため、名前の定義を書き戻せません');
  const have = new Set(kept.items.map((d) => d.key));
  const add = now.items.filter((d) => d.key.startsWith('_xlnm._filterdatabase|') && !have.has(d.key));
  const tag = `<definedNames>${[...kept.items, ...add].map((d) => d.xml).join('')}</definedNames>`;
  if (now.node) return xml.slice(0, now.node.start) + tag + xml.slice(now.node.end);
  const next = now.root.children.find((c) => AFTER_NAMES.includes(c.local));
  const at = next ? next.start : xml.lastIndexOf('</');
  return xml.slice(0, at) + tag + xml.slice(at);
}

export async function finishBook(bytes: Uint8Array, names: KeptNames | undefined): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  if (names) zip.file(WB, putNames(await zip.file(WB)!.async('string'), names));

  const wbRels = await rawRels(zip, WB);
  const noTheme = wbRels.filter((r) => !r.external && isType(r.type, 'theme') && !zip.file(resolve(WB, r.target)));
  if (noTheme.length) {
    zip.file(relsPathOf(WB), relsXml(wbRels.filter((r) => !noTheme.includes(r)).map((r) => relTag(r.id, r.type, r.target, r.external))));
    for (const r of noTheme) ct.removeOverride(resolve(WB, r.target));
  }

  const media = Object.keys(zip.files).filter((n) => /^xl\/media\/[^/]+$/i.test(n));
  if (media.length) {
    // zip の中の実際の名前で比べる（my%20logo.png のような名前や、大文字小文字だけが違う名前があるため）
    const used = new Set<string | undefined>();
    for (const f of Object.values(zip.files)) {
      const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(f.name);
      if (f.dir || !m) continue;
      for (const r of await rawRels(zip, m[1] + m[2])) if (!r.external) used.add(realPath(zip, resolve(m[1] + m[2], r.target)));
    }
    for (const n of media) {
      if (used.has(n)) continue;
      zip.remove(n);
      ct.removeOverride(n);
    }
  }
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
