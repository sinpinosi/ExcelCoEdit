/**
 * ExcelJS が書く名前の定義（xl/workbook.xml の definedNames）を、Excel が書く形に直す。
 * - _xlnm._FilterDatabase（フィルターの範囲）: ExcelJS は名前で1つにまとめるので、フィルターのあるシートが2つ以上だと
 *   最後のシートの分しか残らず、localSheetId と hidden も落とす。各シートの autoFilter から作り直す
 * - _xlnm.Print_Area（印刷範囲）: ExcelJS は行番号の $ を落とす（$A$1:$F$8 → $A1:$F8）ので付け直す
 */
import JSZip from 'jszip';

const ENT: Record<string, string> = { apos: "'", quot: '"', lt: '<', gt: '>', amp: '&' };
export const decodeEntities = (s: string) =>
  s.replace(/&(?:(apos|quot|lt|gt|amp)|#(\d+)|#x([0-9a-fA-F]+));/g, (_, e: string, d: string, h: string) =>
    e ? ENT[e] : String.fromCodePoint(d ? Number(d) : parseInt(h, 16)),
  );
const encode = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/'/g, '&apos;');

/** 参照の先頭のシート名（'シート名'! か シート名!）。無ければ null */
function refSheet(ref: string): string | null {
  const q = /^'((?:[^']|'')*)'!/.exec(ref);
  if (q) return q[1].replace(/''/g, "'");
  return /^([^!']+)!/.exec(ref)?.[1] ?? null;
}

/** A1:B3 → $A$1:$B$3 */
const absRef = (ref: string) => ref.replace(/\$?([A-Z]{1,3})\$?(\d+)/g, '$$$1$$$2');

/** 印刷範囲の $列 行 を $列$行 にする（引用符で囲んだシート名の中は触らない） */
const fixPrintArea = (ref: string) =>
  ref
    .split(/('(?:[^']|'')*')/)
    .map((part, i) => (i % 2 ? part : part.replace(/([!:,])(\$[A-Z]{1,3})(\d+)/g, '$1$2$$$3')))
    .join('');

/**
 * @param filters シートの並び順の番号 → そのシートの autoFilter の範囲（A1:B3 の形）
 */
export function fixDefinedNames(xml: string, filters: Map<number, string> = new Map()): string {
  const sheets = [...xml.matchAll(/<sheet\b[^>]*?\sname="([^"]*)"/g)].map((m) => decodeEntities(m[1]));
  const done = new Set<number>();
  let out = xml.replace(/<definedName\b([^>]*)>([^<]*)<\/definedName>/g, (m, attrs: string, body: string) => {
    const name = /\sname="([^"]*)"/.exec(attrs)?.[1];
    if (name === '_xlnm._FilterDatabase') {
      const local = /\slocalSheetId="(\d+)"/.exec(attrs);
      if (local) {
        done.add(Number(local[1]));
        return m;
      }
      const sheet = refSheet(decodeEntities(body));
      const idx = sheet == null ? -1 : sheets.indexOf(sheet);
      if (idx < 0) return m;
      done.add(idx);
      const hidden = /\shidden="/.test(attrs) ? '' : ' hidden="1"';
      return `<definedName${attrs} localSheetId="${idx}"${hidden}>${body}</definedName>`;
    }
    if (name === '_xlnm.Print_Area') return `<definedName${attrs}>${encode(fixPrintArea(decodeEntities(body)))}</definedName>`;
    return m;
  });
  // ExcelJS が落としたシートのフィルターの名前を足す
  const add = [...filters]
    .filter(([idx]) => !done.has(idx) && sheets[idx] != null)
    .sort((a, b) => a[0] - b[0])
    .map(([idx, ref]) => {
      const body = `'${sheets[idx].replace(/'/g, "''")}'!${absRef(ref)}`;
      return `<definedName name="_xlnm._FilterDatabase" localSheetId="${idx}" hidden="1">${encode(body)}</definedName>`;
    })
    .join('');
  if (add) {
    if (/<definedNames\s*\/>/.test(out)) out = out.replace(/<definedNames\s*\/>/, `<definedNames>${add}</definedNames>`);
    else if (out.includes('</definedNames>')) out = out.replace('</definedNames>', `${add}</definedNames>`);
    else out = out.replace('</sheets>', `</sheets><definedNames>${add}</definedNames>`);
  }
  return out;
}

/** シートの並び順の番号 → autoFilter の範囲 */
async function sheetFilters(zip: JSZip, wbXml: string): Promise<Map<number, string>> {
  const out = new Map<number, string>();
  const rels = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? '';
  const target = new Map(
    [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => [/\sId="([^"]*)"/.exec(m[0])?.[1], /\sTarget="([^"]*)"/.exec(m[0])?.[1]]),
  );
  const ids = [...wbXml.matchAll(/<sheet\b[^>]*>/g)].map((m) => /\sr:id="([^"]*)"/.exec(m[0])?.[1]);
  for (const [i, id] of ids.entries()) {
    const t = id ? target.get(id) : undefined;
    if (!t) continue;
    const path = t.startsWith('/') ? t.slice(1) : `xl/${t}`;
    const sx = await zip.file(path)?.async('string');
    const ref = sx && /<autoFilter\b[^>]*?\sref="([A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?)"/.exec(sx)?.[1];
    if (ref) out.set(i, ref.includes(':') ? ref : `${ref}:${ref}`);
  }
  return out;
}

export async function fixWorkbookNames(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const f = zip.file('xl/workbook.xml');
  if (!f) return bytes;
  const xml = await f.async('string');
  const fixed = fixDefinedNames(xml, await sheetFilters(zip, xml));
  if (fixed === xml) return bytes;
  zip.file('xl/workbook.xml', fixed);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
