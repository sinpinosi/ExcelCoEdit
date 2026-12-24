/**
 * グラフシート（xl/chartsheets/sheet1.xml など）を保存で崩さない。
 * ExcelJS はグラフシートを読まず、書くときに <sheet> も部品も捨てる。さらに名前の localSheetId をワークシートだけの
 * 並び順として読むので、グラフシートより後ろのシートの印刷範囲などが別のシートにずれる。
 * - 読み込み：グラフシートの部品を子の部品ごと取っておき、ExcelJS には <sheet> を外して番号
 *   （localSheetId・activeTab・firstSheet）を詰めた workbook.xml を渡す
 * - 保存：部品を置き、<sheet> を元の位置に差し込み、番号を元の並びに戻す
 * シートの追加・削除・並べ替えはツールに無いので、元の位置はそのまま使える
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf } from './drawing';
import { CtEditor, type Part, capture, escAttr, freeRelId, isType, place, rawRels, readCt, relTag, relative, relsXml, resolve } from './parts';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const KIND = 'chartsheet';
/** definedName の localSheetId（二重引用符・単引用符のどちらも） */
const LOCAL_ID = /(<(?:[\w.-]+:)?definedName\b[^>]*?\slocalSheetId\s*=\s*)(["'])(\d+)\2/g;

export interface KeptChartsheet {
  /** 元の <sheets> の中の位置（0 から） */
  index: number;
  name: string;
  sheetId: string;
  state?: string;
  type: string;
  part: Part;
}

export interface KeptChartsheets {
  sheets: KeptChartsheet[];
  /** 元の <sheets> の数 */
  total: number;
  /** グラフシートに付いた名前（localSheetId がグラフシートを指すもの）の元の XML */
  names: string[];
  /** workbookView ごとの元の activeTab・firstSheet（無ければ undefined） */
  views: { activeTab?: string; firstSheet?: string }[];
  /** 部品が欠けていて書き戻せない（読み取り専用にする） */
  broken?: boolean;
  /** 書き戻せない並び（ワークシートが無い・ワークシートとグラフシート以外のシートがある）。読み取り専用にする理由 */
  unsupported?: string;
}

/** 部品から rels をたどり、外部でない参照の先が欠けていれば true */
async function missingChild(zip: JSZip, path: string, seen = new Set<string>()): Promise<boolean> {
  if (seen.has(path.toLowerCase())) return false;
  seen.add(path.toLowerCase());
  for (const r of await rawRels(zip, path)) {
    if (r.external) continue;
    const p = resolve(path, r.target);
    if (!zip.file(p) || (await missingChild(zip, p, seen))) return true;
  }
  return false;
}

const attrOf = (attrs: Record<string, string>, local: string) => {
  for (const [k, v] of Object.entries(attrs)) if (k === local || k.endsWith(`:${local}`)) return v;
  return undefined;
};
const relIdOf = (attrs: Record<string, string>) => Object.entries(attrs).find(([k]) => k === 'r:id' || (k.endsWith(':id') && !k.startsWith('xmlns')))?.[1];

/** 開きタグの属性 name を置き換える（無ければ足す。value が undefined なら外す） */
function setTagAttr(tag: string, name: string, value: string | undefined): string {
  const re = new RegExp(`\\s${name}\\s*=\\s*(?:"[^"]*"|'[^']*')`);
  if (re.test(tag)) return tag.replace(re, value === undefined ? '' : ` ${name}="${value}"`);
  return value === undefined ? tag : tag.replace(/\s*(\/?>)$/, ` ${name}="${value}"$1`);
}

/**
 * 元のファイルのグラフシートを取っておき、ExcelJS に渡す（グラフシートを外した）ファイルを作る。
 * グラフシートが無ければ undefined
 */
export async function readChartsheets(bytes: Uint8Array): Promise<{ kept: KeptChartsheets; forExcelJS: Uint8Array } | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const root = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  const sheetsNode = root?.children.find((c) => c.local === 'sheets');
  if (!root || !sheetsNode) return undefined;
  const rels = new Map((await rawRels(zip, 'xl/workbook.xml')).map((r) => [r.id, r]));
  const sheetNodes = sheetsNode.children.filter((c) => c.local === 'sheet');
  const chartIdx = sheetNodes.flatMap((n, i) => {
    const rel = rels.get(relIdOf(n.attrs) ?? '');
    return rel && isType(rel.type, KIND) ? [i] : [];
  });
  if (!chartIdx.length) return undefined;

  const ct = await readCt(zip);
  const kept: KeptChartsheets = { sheets: [], total: sheetNodes.length, names: [], views: [] };
  for (const i of chartIdx) {
    const n = sheetNodes[i];
    const rel = rels.get(relIdOf(n.attrs)!)!;
    const path = resolve('xl/workbook.xml', rel.target);
    const part = rel.external || (await missingChild(zip, path)) ? undefined : await capture(zip, path, ct, new Map());
    if (!part) {
      kept.broken = true;
      continue;
    }
    kept.sheets.push({ index: i, name: n.attrs.name ?? '', sheetId: n.attrs.sheetId ?? '', state: n.attrs.state, type: rel.type, part });
  }

  // ExcelJS に渡す workbook.xml：グラフシートの <sheet> と、グラフシートに付いた名前を外し、番号を詰める
  const shift = (i: number) => i - chartIdx.filter((k) => k < i).length;
  const worksheets = sheetNodes.length - chartIdx.length;
  // ExcelJS が読まないシート（ダイアログシートなど）があると番号を合わせられない。ワークシートが無いと ExcelJS が <sheets> を空で書く
  const others = sheetNodes.filter((n) => {
    const rel = rels.get(relIdOf(n.attrs) ?? '');
    return !rel || !(isType(rel.type, KIND) || isType(rel.type, 'worksheet'));
  });
  if (others.length) kept.unsupported = `ワークシートとグラフシート以外のシート（${others.map((n) => `「${n.attrs.name ?? ''}」`).join('・')}）があり、保存するとシートの並びが崩れます`;
  else if (!worksheets) kept.unsupported = 'ワークシートが無く、グラフシートだけのブックは保存できません';
  const spans: { start: number; end: number }[] = chartIdx.map((i) => sheetNodes[i]);
  const namesNode = root.children.find((c) => c.local === 'definedNames');
  for (const d of namesNode?.children.filter((c) => c.local === 'definedName') ?? []) {
    const local = d.attrs.localSheetId;
    if (local !== undefined && chartIdx.includes(Number(local))) {
      kept.names.push(wbXml.slice(d.start, d.end));
      spans.push(d);
    }
  }
  let xml = wbXml;
  for (const s of spans.sort((a, b) => b.start - a.start)) xml = xml.slice(0, s.start) + xml.slice(s.end);
  xml = xml.replace(LOCAL_ID, (_, h: string, q: string, n: string) => `${h}${q}${shift(Number(n))}${q}`);
  // activeTab・firstSheet：グラフシートを指していたら、その後ろの（無ければ前の）ワークシート
  const toWorksheet = (i: number) => Math.max(0, Math.min(shift(i), worksheets - 1));
  for (const v of (root.children.find((c) => c.local === 'bookViews')?.children ?? []).filter((c) => c.local === 'workbookView')) {
    kept.views.push({ activeTab: v.attrs.activeTab, firstSheet: v.attrs.firstSheet });
  }
  xml = xml.replace(/<(?:[\w.-]+:)?workbookView\b[^>]*>/g, (tag) =>
    tag.replace(/(\s(?:activeTab|firstSheet)\s*=\s*)(["'])(\d+)\2/g, (_, h: string, q: string, n: string) => `${h}${q}${toWorksheet(Number(n))}${q}`),
  );
  zip.file('xl/workbook.xml', xml);
  const forExcelJS = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  return { kept, forExcelJS };
}

/** ExcelJS が書いたファイルに、取っておいたグラフシートを書き戻す。kept が無ければそのまま返す */
export async function restoreChartsheets(bytes: Uint8Array, kept: KeptChartsheets | undefined): Promise<Uint8Array> {
  if (!kept?.sheets.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  let wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const root = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  const sheetsNode = root?.children.find((c) => c.local === 'sheets');
  if (!root || !sheetsNode) throw new Error('workbook.xml が読めません');
  const outSheets = sheetsNode.children.filter((c) => c.local === 'sheet');
  if (outSheets.length + kept.sheets.length !== kept.total) throw new Error('シートの数が読み込んだときと合わないため、グラフシートを書き戻せません');

  // ExcelJS が何か書いていれば外す（今の ExcelJS は書かない）
  const wbRels = (await rawRels(zip, 'xl/workbook.xml')).filter((r) => {
    if (r.external || !isType(r.type, KIND)) return true;
    const p = resolve('xl/workbook.xml', r.target);
    zip.remove(relsPathOf(p));
    zip.remove(p);
    ct.removeOverride(p);
    return false;
  });
  const used = new Set(wbRels.map((r) => r.id));
  const items = wbRels.map((r) => relTag(r.id, r.type, r.target, r.external));

  // r の名前空間の接頭辞（無ければ足す）
  let prefix = Object.entries(root.attrs).find(([k, v]) => k.startsWith('xmlns:') && v === NS_R)?.[0].slice(6);
  const addNs = !prefix;
  if (!prefix) prefix = 'r';
  const el = root.name.includes(':') ? `${root.name.split(':')[0]}:` : '';
  // sheetId が ExcelJS の振った番号とぶつかれば、空いている番号にする
  const usedIds = new Set(outSheets.map((n) => n.attrs.sheetId));
  let nextId = Math.max(0, ...[...usedIds].map(Number).filter(Number.isFinite), ...kept.sheets.map((s) => Number(s.sheetId) || 0)) + 1;
  const tags = new Map<number, string>();
  for (const s of kept.sheets) {
    const id = freeRelId(used);
    items.push(relTag(id, s.type, relative('xl/workbook.xml', place(zip, s.part, ct))));
    let sheetId = s.sheetId;
    if (!/^\d+$/.test(sheetId) || usedIds.has(sheetId)) sheetId = String(nextId++);
    usedIds.add(sheetId);
    const state = s.state && s.state !== 'visible' ? ` state="${escAttr(s.state)}"` : '';
    tags.set(s.index, `<${el}sheet name="${escAttr(s.name)}" sheetId="${sheetId}"${state} ${prefix}:id="${escAttr(id)}"/>`);
  }
  zip.file(relsPathOf('xl/workbook.xml'), relsXml(items));

  // <sheets> を元の並びで組み直す。ExcelJS の番号 k → 元の番号
  const toOrig: number[] = [];
  const parts: string[] = [];
  let k = 0;
  for (let i = 0; i < kept.total; i++) {
    const tag = tags.get(i);
    if (tag !== undefined) parts.push(tag);
    else if (kept.sheets.some((s) => s.index === i)) continue; // 書き戻せなかったもの（broken。ここには来ない）
    else {
      const n = outSheets[k++];
      toOrig.push(i);
      parts.push(wbXml.slice(n.start, n.end));
    }
  }
  const inner = sheetsNode.children.length ? { start: sheetsNode.children[0].start, end: sheetsNode.children[sheetsNode.children.length - 1].end } : undefined;
  if (!inner) throw new Error('workbook.xml の <sheets> が空です');
  // 後ろから書き換える：名前・bookViews は <sheets> より前後にあるので、先に <sheets> の中を差し替えてから正規表現で直す
  wbXml = wbXml.slice(0, inner.start) + parts.join('') + wbXml.slice(inner.end);
  wbXml = wbXml.replace(LOCAL_ID, (m, h: string, q: string, n: string) => {
    const o = toOrig[Number(n)];
    return o === undefined ? m : `${h}${q}${o}${q}`;
  });
  // グラフシートに付いた名前を戻す
  if (kept.names.length) {
    const add = kept.names.join('');
    const close = new RegExp(`</${el.replace('.', '\\.')}definedNames>`);
    const empty = new RegExp(`<${el.replace('.', '\\.')}definedNames\\s*/>`);
    if (empty.test(wbXml)) wbXml = wbXml.replace(empty, `<${el}definedNames>${add}</${el}definedNames>`);
    else if (close.test(wbXml)) wbXml = wbXml.replace(close, `${add}</${el}definedNames>`);
    else wbXml = wbXml.replace(new RegExp(`</${el.replace('.', '\\.')}sheets>`), (m) => `${m}<${el}definedNames>${add}</${el}definedNames>`);
  }
  // activeTab・firstSheet：シートの並びは読み込んだときと同じなので、元の値に戻す
  let v = 0;
  wbXml = wbXml.replace(/<(?:[\w.-]+:)?workbookView\b[^>]*>/g, (tag) => {
    const orig = kept.views[v++];
    if (!orig) return tag;
    return setTagAttr(setTagAttr(tag, 'activeTab', orig.activeTab), 'firstSheet', orig.firstSheet);
  });
  if (addNs) {
    const at = root.start + root.name.length + 1;
    wbXml = wbXml.slice(0, at) + ` xmlns:r="${NS_R}"` + wbXml.slice(at);
  }
  zip.file('xl/workbook.xml', wbXml);
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
