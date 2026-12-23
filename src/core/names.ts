/**
 * 名前の定義（消費税率 など）と、テーブルの構造化参照（表1[金額]・[@数量]）。
 * 計算の部品はどちらも扱えないので、計算の前に普通の参照（'シート'!$A$1:$A$9）へ書き換える。
 */
import JSZip from 'jszip';
import { colToName } from './addr';
import { parseXml } from './drawing';
import type { Sheet, Workbook } from './model';
import { rawRels, isType, resolve } from './parts';
import { moveRelative, parseRange } from './structure';

export interface DefinedName {
  name: string;
  /** シートだけの名前なら、そのシート名 */
  sheet?: string;
  /** 指す先（= は付けない） */
  formula: string;
}

export interface TableInfo {
  name: string;
  sheet: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  /** 見出し・集計の行数（0 か 1） */
  header: number;
  totals: number;
  cols: string[];
}

/** ファイルの名前とテーブルを読む（非表示の名前・印刷範囲などの組み込みの名前は除く） */
export async function readNames(bytes: Uint8Array): Promise<{ names: DefinedName[]; tables: TableInfo[] }> {
  const zip = await JSZip.loadAsync(bytes);
  const root = parseXml((await zip.file('xl/workbook.xml')?.async('string')) ?? '').children.find((c) => c.local === 'workbook');
  const kids = (l: string) => root?.children.find((c) => c.local === l)?.children ?? [];
  const sheets = kids('sheets').filter((c) => c.local === 'sheet');
  const names: DefinedName[] = [];
  for (const n of kids('definedNames')) {
    const name = n.attrs.name;
    const formula = n.text?.trim();
    if (!name || !formula || name.startsWith('_xlnm.') || n.attrs.hidden === '1') continue;
    const local = n.attrs.localSheetId;
    names.push({ name, formula, ...(local !== undefined ? { sheet: sheets[Number(local)]?.attrs.name } : {}) });
  }
  const tables: TableInfo[] = [];
  const rels = await rawRels(zip, 'xl/workbook.xml');
  for (const s of sheets) {
    const rid = Object.entries(s.attrs).find(([k]) => /(^|:)id$/.test(k) && k !== 'sheetId')?.[1];
    const rel = rels.find((r) => r.id === rid);
    if (!rel) continue;
    const path = resolve('xl/workbook.xml', rel.target);
    for (const r of await rawRels(zip, path)) {
      if (!isType(r.type, 'table')) continue;
      const t = parseXml((await zip.file(resolve(path, r.target))?.async('string')) ?? '').children.find((c) => c.local === 'table');
      const rect = t && parseRange(t.attrs.ref ?? '');
      if (!t || !rect) continue;
      const cols = t.children.find((c) => c.local === 'tableColumns')?.children.filter((c) => c.local === 'tableColumn') ?? [];
      tables.push({
        name: t.attrs.displayName ?? t.attrs.name ?? '',
        sheet: s.attrs.name ?? '',
        ...rect,
        header: t.attrs.headerRowCount === '0' ? 0 : 1,
        totals: Number(t.attrs.totalsRowCount ?? 0) || 0,
        cols: cols.map((c) => (c.attrs.name ?? '').replace(/_x([0-9a-fA-F]{4})_/g, (_m, x: string) => String.fromCharCode(parseInt(x, 16)))),
      });
    }
  }
  return { names, tables };
}

/** そのセルを含むテーブル */
export const tableAt = (wb: Workbook, sheet: string, row: number, col: number): TableInfo | undefined =>
  wb.tables?.find((t) => t.sheet.toLowerCase() === sheet.toLowerCase() && row >= t.r1 && row <= t.r2 && col >= t.c1 && col <= t.c2);

const ID = /[A-Za-z_\\\u0080-\uffff][A-Za-z0-9_.\\?\u0080-\uffff]*/y;
const NUM = /\d+(?:\.\d*)?(?:[eE][+-]?\d+)?/y;
const sticky = (re: RegExp, s: string, i: number) => {
  re.lastIndex = i;
  return re.exec(s)?.[0];
};
const quote = (s: string) => `'${s.replace(/'/g, "''")}'`;

/** s[i] の [ に対応する ] の次の位置（' は次の1文字をそのまま使う印） */
function bracketEnd(s: string, i: number): number {
  let depth = 0;
  for (let j = i; j < s.length; j++) {
    if (s[j] === "'") j++;
    else if (s[j] === '[') depth++;
    else if (s[j] === ']' && --depth === 0) return j + 1;
  }
  return s.length;
}
const unesc = (s: string) => s.replace(/'(.)/g, '$1');

interface Spec {
  items: string[];
  cols: string[];
}
/** 構造化参照の [ ] の中身を、#見出しなどの指定と列名に分ける */
function parseSpec(inner: string): Spec | null {
  const out: Spec = { items: [], cols: [] };
  let s = inner.trim();
  if (s.startsWith('@')) {
    out.items.push('#this row');
    s = s.slice(1).trim();
    if (!s) return out;
    if (!s.startsWith('[')) return { ...out, cols: [unesc(s)] };
  }
  if (!s) return out;
  if (!s.startsWith('[')) {
    if (s.startsWith('#')) out.items.push(s.toLowerCase());
    else out.cols.push(unesc(s));
    return out;
  }
  for (let i = 0; i < s.length; ) {
    if (/[\s,:]/.test(s[i])) {
      i++;
      continue;
    }
    if (s[i] !== '[') return null;
    const e = bracketEnd(s, i);
    const t = s.slice(i + 1, e - 1);
    if (t.startsWith('#')) out.items.push(t.toLowerCase());
    else out.cols.push(unesc(t));
    i = e;
  }
  return out.cols.length <= 2 ? out : null;
}

/** 構造化参照を普通の参照にする。指す先が無ければ #REF!、行が表の外の [@…] は #VALUE! */
function tableRef(wb: Workbook, t: TableInfo, inner: string, sheet: string, row: number): string {
  const sp = parseSpec(inner);
  if (!sp) return '#REF!';
  // 見出しを書き換えた後は、今のセルの文字が列名
  const sh = wb.sheet(t.sheet);
  const colOf = (name: string) => {
    const low = name.toLowerCase();
    const now = t.cols.map((c, i) => {
      const v = t.header ? sh?.get(t.r1, t.c1 + i)?.v : null;
      return (typeof v === 'string' || typeof v === 'number' ? String(v) : c).toLowerCase();
    });
    const i = now.indexOf(low);
    return i >= 0 ? i : t.cols.findIndex((c) => c.toLowerCase() === low);
  };
  let [c1, c2] = [t.c1, t.c2];
  if (sp.cols.length) {
    const is = sp.cols.map(colOf);
    if (is.some((i) => i < 0)) return '#REF!';
    [c1, c2] = [t.c1 + Math.min(...is), t.c1 + Math.max(...is)];
  }
  const [d1, d2] = [t.r1 + t.header, t.r2 - t.totals];
  let [r1, r2] = [d1, d2];
  if (sp.items.length) {
    const parts = sp.items.map((it): [number, number] | string => {
      if (it === '#all') return [t.r1, t.r2];
      if (it === '#data') return [d1, d2];
      if (it === '#headers') return t.header ? [t.r1, t.r1] : '#REF!';
      if (it === '#totals') return t.totals ? [t.r2, t.r2] : '#REF!';
      if (it === '#this row') return t.sheet.toLowerCase() === sheet.toLowerCase() && row >= d1 && row <= d2 ? [row, row] : '#VALUE!';
      return '#REF!';
    });
    const bad = parts.find((p) => typeof p === 'string');
    if (bad) return bad as string;
    const ok = parts as [number, number][];
    r1 = Math.min(...ok.map((p) => p[0]));
    r2 = Math.max(...ok.map((p) => p[1]));
  }
  if (r1 > r2) return '#REF!';
  const a = `$${colToName(c1)}$${r1}`;
  const b = `$${colToName(c2)}$${r2}`;
  return `${quote(t.sheet)}!${a}${a === b ? '' : ':' + b}`;
}

const PLAIN_REF = /^(?:'(?:[^']|'')+'|[^\s'!:()+\-*/^&=<>,;"{}[\]%]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$/i;

/** 数式の中の名前と構造化参照を、普通の参照（か式）に書き換える */
export function expandNames(wb: Workbook, f: string, sheet: Sheet, row: number, col: number, depth = 0): string {
  if (!wb.names?.length && !wb.tables?.length) return f;
  if (depth > 10) return f;
  const find = (name: string, scope?: string): DefinedName | undefined => {
    const low = name.toLowerCase();
    const all = (wb.names ?? []).filter((d) => d.name.toLowerCase() === low);
    const sc = (scope ?? sheet.name).toLowerCase();
    return all.find((d) => d.sheet?.toLowerCase() === sc) ?? all.find((d) => d.sheet === undefined);
  };
  const expand = (d: DefinedName) => {
    const body = expandNames(wb, moveRelative(d.formula, row - 1, col - 1, true), sheet, row, col, depth + 1);
    return PLAIN_REF.test(body) ? body : `(${body})`;
  };
  let out = '';
  for (let i = 0; i < f.length; ) {
    const ch = f[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < f.length && !(f[j] === '"' && f[j + 1] !== '"')) j += f[j] === '"' ? 2 : 1;
      out += f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    // シート名（'…'! か 名前!）。後ろが名前なら、そのシートの名前として引く
    let scope: string | undefined;
    let head = '';
    if (ch === "'") {
      let j = i + 1;
      while (j < f.length && !(f[j] === "'" && f[j + 1] !== "'")) j += f[j] === "'" ? 2 : 1;
      head = f.slice(i, j + 1);
      scope = head.slice(1, -1).replace(/''/g, "'");
      i = j + 1;
      if (f[i] !== '!') {
        out += head;
        continue;
      }
      head += '!';
      i++;
    }
    const num = scope === undefined ? sticky(NUM, f, i) : undefined;
    if (num) {
      out += num;
      i += num.length;
      continue;
    }
    if (ch === '[' && scope === undefined) {
      const e = bracketEnd(f, i);
      // [1]Sheet1!A1 は他のブックへの参照
      const own = /[A-Za-z0-9_.\u0080-\uffff]/.test(f[i - 1] ?? '') || /^\d+$/.test(f.slice(i + 1, e - 1)) ? undefined : tableAt(wb, sheet.name, row, col);
      out += own ? tableRef(wb, own, f.slice(i + 1, e - 1), sheet.name, row) : f.slice(i, e);
      i = e;
      continue;
    }
    if (ch === '$' && scope === undefined) {
      const m = sticky(/\$[A-Za-z]*\$?\d*/y, f, i)!;
      out += m;
      i += m.length;
      continue;
    }
    let id = sticky(ID, f, i);
    if (!id) {
      out += head + (scope === undefined ? ch : '');
      if (scope === undefined) i++;
      continue;
    }
    i += id.length;
    if (f[i] === '!' && scope === undefined) {
      scope = id;
      head = id + '!';
      i++;
      const next = sticky(ID, f, i);
      if (!next) {
        out += head;
        // 後ろの $A$1 を名前として見ないよう、番地ごと写す
        const ref = sticky(/\$?[A-Za-z]*\$?\d*/y, f, i) ?? '';
        out += ref;
        i += ref.length;
        continue;
      }
      id = next;
      i += next.length;
    }
    const rangeCol = /^[A-Za-z]{1,3}$/.test(id) && (f[i] === ':' || out.endsWith(':'));
    if (f[i] === '(' || rangeCol || f[i] === '$') {
      out += head + id;
      continue;
    }
    if (scope === undefined) {
      const t = wb.tables?.find((x) => x.name.toLowerCase() === id!.toLowerCase());
      if (t) {
        const e = f[i] === '[' ? bracketEnd(f, i) : i;
        out += tableRef(wb, t, f.slice(i + 1, Math.max(i + 1, e - 1)), sheet.name, row);
        i = e;
        continue;
      }
    }
    const d = find(id, scope);
    out += d ? expand(d) : head + id;
  }
  return out;
}

/**
 * 入力した数式の構造化参照を、ファイルに書ける形にする（[@数量] → 表1[[#This Row],[数量]]）。
 * Excel の画面の書き方のまま書くと、Excel が修復を求める
 */
export function fileTableRefs(wb: Workbook, input: string, sheet: string, row: number, col: number): string {
  if (!input.startsWith('=') || !input.includes('[') || !wb.tables?.length) return input;
  let out = '';
  for (let i = 0; i < input.length; ) {
    const ch = input[i];
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < input.length && !(input[j] === ch && input[j + 1] !== ch)) j += input[j] === ch ? 2 : 1;
      out += input.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch !== '[') {
      out += ch;
      i++;
      continue;
    }
    const e = bracketEnd(input, i);
    const inner = input.slice(i + 1, e - 1);
    const named = /[A-Za-z0-9_.\u0080-\uffff]$/.test(out);
    // [1]Sheet!A1 は他のブックへの参照
    const own = named || /^\d+$/.test(inner) ? undefined : tableAt(wb, sheet, row, col);
    const known = named && wb.tables.some((t) => out.toLowerCase().endsWith(t.name.toLowerCase()));
    if (own) out += own.name;
    if ((own || known) && inner.trim().startsWith('@')) {
      const c = inner.trim().slice(1).trim();
      out += c ? `[[#This Row],${c.startsWith('[') ? c : `[${c}]`}]` : '[#This Row]';
    } else out += `[${inner}]`;
    i = e;
  }
  return out;
}
