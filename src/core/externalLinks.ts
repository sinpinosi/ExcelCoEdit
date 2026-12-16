/**
 * 他のブックへのリンク（xl/externalLinks/externalLink1.xml など）を保存で崩さない。
 * ExcelJS は数式の [1]Sheet!A1 と名前の定義は残すが、外部リンクの部品（externalLink の XML・その rels・
 * workbook.xml の <externalReferences>）を捨てるので、読み込んだときの部品を取っておいて書き戻す。
 * 計算は、部品にある値の控え（Excel が最後にリンク先を読んだときの値）を使う
 */
import JSZip from 'jszip';
import { parseXml, relsPathOf } from './drawing';
import { CtEditor, type Part, capture, escAttr, freeRelId, isType, place, rawRels, readCt, relTag, relative, relsXml, resolve } from './parts';
import type { ExternalSheet, Value } from './model';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const KIND = 'externalLink';

export interface KeptExternalLinks {
  /** <externalReferences> の並び順（数式の [1] が 1 番目）の部品 */
  parts: { type: string; part: Part }[];
  /** 番号（1 から）→ シート名の小文字 → 値の控え */
  books: Map<number, Map<string, ExternalSheet>>;
  /** 部品が欠けていて書き戻せない（読み取り専用にする） */
  broken?: boolean;
}

const cellRc = (ref: string): [number, number] | undefined => {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref);
  if (!m) return undefined;
  let c = 0;
  for (const ch of m[1].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64;
  return [Number(m[2]), c];
};

/** externalLink の XML から、シートごとの値の控えを読む（読み直しに失敗した refreshError のシートは控え無し） */
export function readExternalBook(xml: string): Map<string, ExternalSheet> {
  const out = new Map<string, ExternalSheet>();
  const book = parseXml(xml).children.find((c) => c.local === 'externalLink')?.children.find((c) => c.local === 'externalBook');
  if (!book) return out;
  const names = (book.children.find((c) => c.local === 'sheetNames')?.children ?? []).filter((c) => c.local === 'sheetName').map((c) => c.attrs.val ?? '');
  for (const sd of book.children.find((c) => c.local === 'sheetDataSet')?.children ?? []) {
    if (sd.local !== 'sheetData') continue;
    const name = names[Number(sd.attrs.sheetId)];
    if (name === undefined || sd.attrs.refreshError === '1' || sd.attrs.refreshError === 'true') continue;
    const sheet: ExternalSheet = { cells: new Map(), maxRow: 0, maxCol: 0 };
    for (const row of sd.children) {
      if (row.local !== 'row') continue;
      for (const cell of row.children) {
        if (cell.local !== 'cell') continue;
        const rc = cellRc(cell.attrs.r ?? '');
        const vNode = cell.children.find((c) => c.local === 'v');
        if (!rc) continue;
        sheet.maxRow = Math.max(sheet.maxRow, rc[0]);
        sheet.maxCol = Math.max(sheet.maxCol, rc[1]);
        // 値の無い <cell> は空のセルとして控えにある
        if (!vNode) {
          sheet.cells.set(`${rc[0]},${rc[1]}`, null);
          continue;
        }
        const text = vNode.text;
        const t = cell.attrs.t ?? 'n';
        let v: Value;
        if (t === 'b') v = text === '1' || text.toLowerCase() === 'true';
        else if (t === 'e') v = { error: text };
        else if (t === 'n') {
          const n = Number(text);
          v = text.trim() !== '' && Number.isFinite(n) ? n : text;
        } else v = text;
        sheet.cells.set(`${rc[0]},${rc[1]}`, v);
      }
    }
    out.set(name.toLowerCase(), sheet);
  }
  return out;
}

/** 元のファイルの外部リンクの部品と値の控えを読む。外部リンクが無ければ undefined */
export async function readExternalLinks(bytes: Uint8Array): Promise<KeptExternalLinks | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const root = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  const refs = root?.children.find((c) => c.local === 'externalReferences')?.children.filter((c) => c.local === 'externalReference') ?? [];
  if (!refs.length) {
    // externalReferences が無いのに部品だけある（手で直した・他のツールが書いた）ときは、書き戻せないので broken
    const stray = Object.keys(zip.files).some((n) => /^xl\/externalLinks\/[^/]+\.xml$/i.test(n));
    return stray ? { parts: [], books: new Map(), broken: true } : undefined;
  }
  const rels = new Map((await rawRels(zip, 'xl/workbook.xml')).map((r) => [r.id, r]));
  const ct = await readCt(zip);
  const kept: KeptExternalLinks = { parts: [], books: new Map() };
  for (const [i, ref] of refs.entries()) {
    const id = Object.entries(ref.attrs).find(([k]) => k === 'r:id' || k.endsWith(':id'))?.[1];
    const rel = id ? rels.get(id) : undefined;
    if (!rel || rel.external) continue;
    const path = resolve('xl/workbook.xml', rel.target);
    const part = await capture(zip, path, ct, new Set());
    if (!part) continue;
    // 番号は並び順で決まるので、読めなかった部品があっても後ろの番号はずらさない（そのときは書き戻さない）
    kept.parts.push({ type: rel.type, part });
    kept.books.set(i + 1, readExternalBook(new TextDecoder().decode(part.data)));
  }
  if (kept.parts.length !== refs.length) kept.broken = true;
  return kept;
}

/* ---------- 書き戻し ---------- */

/** 名前の定義の '[1]Price'!$A$1（ExcelJS が書く形）を、Excel が書く [1]Price!$A$1 に戻す（引用符が要らない名前だけ） */
export function unquoteExternalNames(xml: string): string {
  return xml.replace(/(<definedName\b[^>]*>)([^<]*)(<\/definedName>)/g, (_, a: string, body: string, b: string) => {
    const fixed = body
      .split(/("(?:[^"]|"")*")/)
      .map((s, i) =>
        i % 2
          ? s
          : s.replace(/(?:'|&apos;)\[([1-9]\d*)\]((?:[^'&]|&(?!apos;))+)(?:'|&apos;)!/g, (m, n: string, name: string) =>
              // 外すのは英数字・_・.・かな・漢字だけ（全角の記号や空白、A1・R1C1 と紛れる名前は引用符のまま）
              // かなは ・（30FB）・ー（30FC）などの記号を除く。TRUE・FALSE も外さない
              /^[A-Za-z_ぁ-ゖァ-ヺ㐀-鿿][A-Za-z0-9_.ぁ-ゖァ-ヺ㐀-鿿]*$/.test(name) &&
              !/^(true|false)$/i.test(name) &&
              !/^[A-Za-z]{1,3}\d+$/.test(name) &&
              !/^([Rr]\d*([Cc]\d*)?|[Cc]\d*)$/.test(name)
                ? `[${n}]${name}!`
                : m,
            ),
      )
      .join('');
    return a + fixed + b;
  });
}

/** ExcelJS が書いたファイルに、取っておいた外部リンクの部品を書き戻す。kept が無ければそのまま返す */
export async function restoreExternalLinks(bytes: Uint8Array, kept: KeptExternalLinks | undefined): Promise<Uint8Array> {
  if (!kept?.parts.length) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = new CtEditor((await zip.file('[Content_Types].xml')?.async('string')) ?? '');
  let wbXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  if (!wbXml.includes('</sheets>')) throw new Error('workbook.xml が読めません');
  // ExcelJS が何か書いていれば外す（今の ExcelJS は書かない）
  const wbRels = (await rawRels(zip, 'xl/workbook.xml')).filter((r) => {
    if (r.external || !isType(r.type, KIND)) return true;
    const p = resolve('xl/workbook.xml', r.target);
    zip.remove(relsPathOf(p));
    zip.remove(p);
    ct.removeOverride(p);
    return false;
  });
  wbXml = wbXml.replace(/<(?:[\w.-]+:)?externalReferences\b[^>]*\/>|<((?:[\w.-]+:)?externalReferences)\b[^>]*>[\s\S]*?<\/\1>/g, '');
  const used = new Set(wbRels.map((r) => r.id));
  const items = wbRels.map((r) => relTag(r.id, r.type, r.target, r.external));
  const ids: string[] = [];
  for (const k of kept.parts) {
    const id = freeRelId(used);
    ids.push(id);
    items.push(relTag(id, k.type, relative('xl/workbook.xml', place(zip, k.part, ct))));
  }
  zip.file(relsPathOf('xl/workbook.xml'), relsXml(items));
  // r の名前空間の接頭辞（無ければ足す）
  const root = parseXml(wbXml).children.find((c) => c.local === 'workbook');
  if (!root) throw new Error('workbook.xml が読めません');
  let prefix = Object.entries(root.attrs).find(([k, v]) => k.startsWith('xmlns:') && v === NS_R)?.[0].slice(6);
  if (!prefix) {
    prefix = 'r';
    const at = root.start + root.name.length + 1;
    wbXml = wbXml.slice(0, at) + ` xmlns:r="${NS_R}"` + wbXml.slice(at);
  }
  const el = root.name.includes(':') ? `${root.name.split(':')[0]}:` : '';
  const tag = `<${el}externalReferences>${ids.map((id) => `<${el}externalReference ${prefix}:id="${escAttr(id)}"/>`).join('')}</${el}externalReferences>`;
  // スキーマの並び：sheets → functionGroups → externalReferences → definedNames
  const after = /<\/(?:[\w.-]+:)?functionGroups>|<(?:[\w.-]+:)?functionGroups\b[^>]*\/>/.exec(wbXml) ?? /<\/(?:[\w.-]+:)?sheets>/.exec(wbXml)!;
  const at = after.index + after[0].length;
  wbXml = unquoteExternalNames(wbXml.slice(0, at) + tag + wbXml.slice(at));
  zip.file('xl/workbook.xml', wbXml);
  zip.file('[Content_Types].xml', ct.xml);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

/* ---------- 計算のための式の書き換え ---------- */

/** 部品の parser に渡す、他のブックのシートの名前（'番号シート名'）。parser は [ ] を含むシート名を読めない */
export const EXT_OPEN = '';
export const EXT_SEP = '';
export function parseExternalSheet(name: string): { book: number; sheet: string } | undefined {
  const m = /^(\d+)([\s\S]*)$/.exec(name);
  return m ? { book: Number(m[1]), sheet: m[2] } : undefined;
}

const NAME_CHAR = /[A-Za-z0-9_.\u0080-￿]/;

/**
 * 式の [1]Sheet!A1・'[1]My Sheet'!A1 を、部品の parser が読める '1Sheet'!A1 に書き換える。
 * [1]!Name（他のブックの名前）など控えから引けない形があれば unresolved
 */
export function externalize(formula: string): { formula: string; unresolved: boolean } {
  if (!formula.includes('[')) return { formula, unresolved: false };
  let out = '';
  let unresolved = false;
  let i = 0;
  const quoted = (name: string) => `'${name.replace(/'/g, "''")}'`;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < formula.length && !(formula[j] === '"' && formula[j + 1] !== '"')) j += formula[j] === '"' ? 2 : 1;
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === "'") {
      let j = i + 1;
      while (j < formula.length && !(formula[j] === "'" && formula[j + 1] !== "'")) j += formula[j] === "'" ? 2 : 1;
      const inner = formula.slice(i + 1, j).replace(/''/g, "'");
      const m = /^\[([1-9]\d*)\]([\s\S]*)$/.exec(inner);
      if (m) {
        if (!m[2] || m[2].includes(':')) unresolved = true; // 3D 参照など
        out += quoted(`${EXT_OPEN}${m[1]}${EXT_SEP}${m[2]}`);
      } else out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === '[') {
      const m = /^\[([1-9]\d*)\]/.exec(formula.slice(i));
      if (m && !NAME_CHAR.test(formula[i - 1] ?? '')) {
        // [1]Sheet!A1 の Sheet!
        const rest = formula.slice(i + m[0].length);
        const s = /^([^\s'!:()+\-*/^&=<>,;"{}[\]%]+)!/.exec(rest);
        if (s) {
          out += quoted(`${EXT_OPEN}${m[1]}${EXT_SEP}${s[1]}`) + '!';
          i += m[0].length + s[0].length;
          continue;
        }
        unresolved = true; // [1]!Name など
      }
      // 構造化参照（Table1[列]）など：対応する ] まで写す
      let depth = 0;
      let j = i;
      while (j < formula.length) {
        const c = formula[j];
        if (c === "'") {
          j += 2;
          continue;
        }
        if (c === '[') depth++;
        else if (c === ']' && --depth === 0) break;
        j++;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    out += ch;
    i++;
  }
  return { formula: out, unresolved };
}
