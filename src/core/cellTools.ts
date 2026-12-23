/** セルの範囲に対する道具（切り取って貼る・重複の削除・区切り位置・オートSUM の範囲） */
import { colToName } from './addr';
import type { Rect } from './cellMerge';
import { findRefs } from './refs';

const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
const PLAIN_SHEET = /^[A-Za-z_\u3040-\u30ff\u3400-\u9fff\uff66-\uff9f][A-Za-z0-9_\u3040-\u30ff\u3400-\u9fff\uff66-\uff9f]*$/;
/** 数式に書くシート名（記号や、番地に見える名前は '…' で囲む） */
export const sheetPrefix = (name: string) => (PLAIN_SHEET.test(name) && !/^([A-Za-z]{1,3}\d+|[Rr]\d*([Cc]\d*)?|[Cc]\d*)$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`) + '!';

export interface MoveSpec {
  from: Rect & { sheet: string };
  to: { sheet: string; row: number; col: number };
}

/** 参照の番地の部分だけを、$ を残したままずらす */
const shiftText = (ref: string, dr: number, dc: number) =>
  ref.replace(/(\$?)([A-Za-z]{1,3})(\$?)(\d+)/g, (_m, a: string, c: string, b: string, r: string) => {
    const col = [...c.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    return `${a}${colToName(col + dc)}${b}${Number(r) + dr}`;
  });

/**
 * セルを切り取って貼ったとき、数式（= 付きの入力）の参照を付け替える（Excel と同じ）。
 * - 動かした範囲の中を丸ごと指す参照は、動かした先を指す
 * - 動かしたセルの数式（moved）が別のシートへ移るときは、元のシートの参照にシート名を付ける
 * @param own 数式のあったシート
 */
export function moveRefs(input: string, own: string, mv: MoveSpec, moved: boolean): string {
  if (!input.startsWith('=')) return input;
  const { from, to } = mv;
  const dr = to.row - from.r1;
  const dc = to.col - from.c1;
  /** 付け替えた後の数式があるシート */
  const home = moved ? to.sheet : own;
  let out = '';
  let at = 0;
  for (const r of findRefs(input)) {
    const text = input.slice(r.start, r.end);
    // 何枚ものシートにまたがる参照（Jan:Mar!A1）は、1枚のセルを動かしても変えない
    if (r.sheet !== undefined && input[r.start - 1] === ':') continue;
    const target = r.sheet ?? own;
    const inside = same(target, from.sheet) && r.r1 >= from.r1 && r.r2 <= from.r2 && r.c1 >= from.c1 && r.c2 <= from.c2;
    const body = text.replace(/(?:'(?:[^']|'')+'|[^\s'!:()+\-*/^&=<>,;"{}[\]%]+)!/g, '');
    const sheet = inside ? to.sheet : target;
    const next = inside ? shiftText(body, dr, dc) : body;
    const named = r.sheet !== undefined || !same(sheet, home);
    if (!inside && same(sheet, target) && named === (r.sheet !== undefined)) continue;
    out += input.slice(at, r.start) + (named ? sheetPrefix(sheet) : '') + next;
    at = r.end;
  }
  return out + input.slice(at);
}

/**
 * 重複する行を除いた、残す行の番号（元の順のまま。先に出てきた行を残す）
 * @param text セルの見えている文字
 */
export function uniqueRows(rows: number[], cols: number[], text: (r: number, c: number) => string): number[] {
  const seen = new Set<string>();
  return rows.filter((r) => {
    const key = JSON.stringify(cols.map((c) => text(r, c).toLowerCase()));
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

/** 1行の文字を区切りで分ける（"…" で囲んだ中の区切りは分けない） */
export function splitText(s: string, delims: string[], merge = false): string[] {
  const out: string[] = [];
  let cur = '';
  let quoted = false;
  let wasDelim = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '"' && (quoted || cur === '')) {
      if (quoted && s[i + 1] === '"') {
        cur += '"';
        i++;
      } else quoted = !quoted;
      wasDelim = false;
      continue;
    }
    if (!quoted && delims.includes(ch)) {
      if (!(merge && wasDelim)) {
        out.push(cur);
        cur = '';
      }
      wasDelim = true;
      continue;
    }
    cur += ch;
    wasDelim = false;
  }
  out.push(cur);
  return out;
}

/** オートSUM が足す範囲：上に続く数値、無ければ左に続く数値（間に空白があれば手前で止まる） */
export function sumRange(row: number, col: number, isNumber: (r: number, c: number) => boolean): Rect | null {
  let r = row - 1;
  while (r >= 1 && isNumber(r, col)) r--;
  if (r < row - 1) return { r1: r + 1, r2: row - 1, c1: col, c2: col };
  let c = col - 1;
  while (c >= 1 && isNumber(row, c)) c--;
  if (c < col - 1) return { r1: row, r2: row, c1: c + 1, c2: col - 1 };
  return null;
}
