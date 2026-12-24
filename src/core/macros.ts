/**
 * マクロ（VBA）を保存で崩さない。
 * ExcelJS は次のものを捨てるので、読み込んだときのものを取っておいて書き戻す。
 * - ブックの rels から指される vbaProject.bin（署名は子の部品として一緒に戻す）と attachedToolbars.bin
 * - リボンの追加（_rels/.rels から指される customUI）
 * - コード名（workbookPr・sheetPr の codeName）。VBA のモジュールとシートを結ぶ名前で、欠けると Excel が別のモジュールを作り、
 *   シートのマクロが動かなくなる。グラフシートのものは chartsheets.ts が部品ごと戻す
 * - ブックの種類（[Content_Types].xml の macroEnabled）。拡張子と合わないと Excel が開かない
 * 部品の欠けと、ワークシート・グラフシート以外のシート（Excel 4.0 のマクロシート・ダイアログシート）は書き戻せないので、
 * unsupported に入れてブックを読み取り専用にする
 */
import JSZip from 'jszip';
import { openTagEnd, parseXml, relsPathOf, sheetPaths } from './drawing';
import { type Captured, type Part, CtEditor, capture, escAttr, freeRelId, isType, place, rawRels, readCt, relTag, relative, relsXml, resolve } from './parts';

/** 読み取り専用の理由（readonlyParts の macro と同じ文。箇所付きの文に置き換わる） */
export const MACRO_MESSAGE = 'マクロに書き戻せないものがあり、保存すると消えるおそれがあります';

const WB = 'xl/workbook.xml';
const BOOK_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const BOOK_KINDS = ['vbaProject', 'attachedToolbars'];
const ROOT_KINDS = ['ui/extensibility', 'ui/userCustomization'];

interface KeptRel {
  type: string;
  part: Part;
}
export interface KeptMacros {
  /** ブックの種類（ふつうの .xlsx と違うときだけ） */
  bookCt?: string;
  book: KeptRel[];
  root: KeptRel[];
  /** ブックのコード名 */
  codeName?: string;
  /** シート名 → コード名 */
  sheets: Map<string, string>;
  /** 書き戻せないもの（箇所の文） */
  unsupported: string[];
}

/** 元のファイルのマクロ。関係するものが何も無ければ undefined */
export async function readMacros(bytes: Uint8Array): Promise<KeptMacros | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const ct = await readCt(zip);
  const kept: KeptMacros = { book: [], root: [], sheets: new Map(), unsupported: [] };
  const bookCt = ct.overrides.get(WB);
  if (bookCt && bookCt !== BOOK_CT) kept.bookCt = bookCt;
  const seen: Captured = new Map();
  const wbRels = await rawRels(zip, WB);
  for (const r of wbRels) {
    if (r.external || !BOOK_KINDS.some((k) => isType(r.type, k))) continue;
    const part = await capture(zip, resolve(WB, r.target), ct, seen);
    if (part) kept.book.push({ type: r.type, part });
    else kept.unsupported.push('ブック全体（マクロの部品が欠けている）');
  }
  if (!wbRels.some((r) => isType(r.type, 'vbaProject')) && Object.keys(zip.files).some((n) => /^xl\/vbaProject\.bin$/i.test(n)))
    kept.unsupported.push('ブック全体（どこからも指されていないマクロ）');
  for (const r of await rawRels(zip, '')) {
    if (r.external || !ROOT_KINDS.some((k) => isType(r.type, k))) continue;
    const part = await capture(zip, resolve('', r.target), ct, seen);
    if (part) kept.root.push({ type: r.type, part });
    else kept.unsupported.push('ブック全体（リボンの部品が欠けている）');
  }

  const root = parseXml((await zip.file(WB)?.async('string')) ?? '').children.find((c) => c.local === 'workbook');
  const relOf = new Map(wbRels.map((r) => [r.id, r]));
  for (const n of root?.children.find((c) => c.local === 'sheets')?.children ?? []) {
    if (n.local !== 'sheet') continue;
    const rid = Object.entries(n.attrs).find(([k]) => k.endsWith(':id') && !k.startsWith('xmlns'))?.[1];
    const type = relOf.get(rid ?? '')?.type;
    if (type && /\/(?:xl(?:Intl)?Macrosheet|dialogsheet)$/i.test(type)) kept.unsupported.push(`マクロシート「${n.attrs.name ?? ''}」`);
  }
  // コード名は VBA のモジュールと結ぶためのものなので、VBA があるときだけ戻す
  if (kept.book.some((r) => isType(r.type, 'vbaProject'))) {
    kept.codeName = root?.children.find((c) => c.local === 'workbookPr')?.attrs.codeName;
    for (const [name, path] of await sheetPaths(zip)) {
      const sheet = parseXml(headOf((await zip.file(path)?.async('string')) ?? '')).children.find((c) => c.local === 'worksheet');
      const code = sheet?.children.find((c) => c.local === 'sheetPr')?.attrs.codeName;
      if (code) kept.sheets.set(name, code);
    }
  }
  if (!kept.bookCt && !kept.book.length && !kept.root.length && !kept.unsupported.length) return undefined;
  return kept;
}

/** シートの XML の、セルより前だけ（コード名を見るのに大きな表まで読まない） */
function headOf(xml: string): string {
  const m = /<((?:[\w.-]+:)?)sheetData\b/.exec(xml);
  return m ? `${xml.slice(0, m.index)}</${m[1]}worksheet>` : xml;
}

/* ---------- 書き戻し ---------- */

/** at から始まる開始タグに codeName を付ける（あれば置き換える） */
function setCodeName(xml: string, at: number, code: string): string {
  const end = openTagEnd(xml, at);
  const tag = xml.slice(at, end).replace(/\scodeName\s*=\s*(?:"[^"]*"|'[^']*')/, '');
  return xml.slice(0, at) + tag.replace(/\s*(\/?>)$/, (_, c: string) => ` codeName="${escAttr(code)}"${c}`) + xml.slice(end);
}

async function addRels(zip: JSZip, ct: CtEditor, owner: string, list: KeptRel[]) {
  if (!list.length) return;
  const rels = await rawRels(zip, owner);
  const used = new Set(rels.map((r) => r.id));
  const items = rels.map((r) => relTag(r.id, r.type, r.target, r.external));
  for (const r of list) items.push(relTag(freeRelId(used), r.type, relative(owner, place(zip, r.part, ct))));
  zip.file(relsPathOf(owner), relsXml(items));
}

/** ExcelJS が書いたファイルに、取っておいたマクロを書き戻す。kept が無ければそのまま返す */
export async function restoreMacros(bytes: Uint8Array, kept: KeptMacros | undefined): Promise<Uint8Array> {
  if (!kept) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  await addRels(zip, ct, WB, kept.book);
  await addRels(zip, ct, '', kept.root);
  if (kept.bookCt) ct.override(WB, kept.bookCt);

  if (kept.codeName) {
    const xml = await zip.file(WB)!.async('string');
    const pr = parseXml(xml).children.find((c) => c.local === 'workbook')?.children.find((c) => c.local === 'workbookPr');
    if (!pr) throw new Error('workbook.xml に workbookPr がありません');
    zip.file(WB, setCodeName(xml, pr.start, kept.codeName));
  }
  if (kept.sheets.size) {
    const paths = await sheetPaths(zip);
    for (const [name, code] of kept.sheets) {
      const path = paths.get(name);
      if (!path) throw new Error(`シート「${name}」が見つかりません`);
      const xml = await zip.file(path)!.async('string');
      const sheet = parseXml(headOf(xml)).children.find((c) => c.local === 'worksheet');
      if (!sheet) throw new Error('シートの XML が読めません');
      const pr = sheet.children.find((c) => c.local === 'sheetPr');
      if (pr) zip.file(path, setCodeName(xml, pr.start, code));
      else {
        // sheetPr はシートの最初の要素
        const at = openTagEnd(xml, sheet.start);
        const el = sheet.name.includes(':') ? `${sheet.name.split(':')[0]}:` : '';
        zip.file(path, `${xml.slice(0, at)}<${el}sheetPr codeName="${escAttr(code)}"/>${xml.slice(at)}`);
      }
    }
  }
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
