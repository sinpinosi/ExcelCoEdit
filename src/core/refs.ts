/**
 * 入力中の数式から、セルの参照（A1・A1:B2・A:C・1:3、シート名付きも）を取り出す。
 * 入力中の数式を色分けして見せるために使う（F2 で数式を開いたときなど）。
 */
import { nameToCol } from './addr';

const MAX_ROW = 1048576;
const MAX_COL = 16384;

export interface FormulaRef {
  /** 入力の文字の中での位置（start は含む、end は含まない。シート名も含む） */
  start: number;
  end: number;
  /** シート名（書かれていなければ undefined） */
  sheet?: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  /** 同じ範囲を指す参照は同じ色にするための鍵 */
  key: string;
}

const CELL = String.raw`\$?[A-Za-z]{1,3}\$?\d{1,7}`;
// シート名：'…'（'' は ' の意味）か、記号を含まない名前
const SHEET = String.raw`(?:'((?:[^']|'')+)'|([^\s'!:()+\-*/^&=<>,;"{}\[\]%]+))!`;
// 範囲の後ろ側に同じシート名を書いた形（Sheet2!A1:Sheet2!B2）も1つの範囲として取る。3D 参照（Sheet1:Sheet3!A1）は扱わない
const SHEET2 = String.raw`(?:'(?:[^']|'')+'|[^\s'!:()+\-*/^&=<>,;"{}\[\]%]+)!`;
const REF = new RegExp(
  String.raw`(?<![A-Za-z0-9_.$\u0080-￿])(?:${SHEET})?` +
    String.raw`(?:(${CELL})(?::(?:${SHEET2})?(${CELL}))?|(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})|(\$?\d{1,7}):(\$?\d{1,7}))` +
    // 構造化参照（Tbl1[列]）の表の名前は参照ではない
    String.raw`(?![A-Za-z0-9_(!.\[\u0080-￿])`,
  'g',
);

function cell(s: string): { r: number; c: number } {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(s)!;
  return { r: Number(m[2]), c: nameToCol(m[1]) };
}

/** 数式（先頭の = を含む入力の文字）から参照を取り出す。= で始まらなければ空 */
export function findRefs(text: string): FormulaRef[] {
  if (!text.startsWith('=')) return [];
  const out: FormulaRef[] = [];
  // 文字列（"…"）の中は参照として見ない
  let i = 1;
  let seg = 1;
  // 他のブックの参照（[1]Sheet!A1）の Sheet!A1 が始まる位置。自分のブックの参照ではないので返さない
  const external = new Set<number>();
  const scan = (from: number, to: number) => {
    // 区切りの 1 文字（" か [）も含めて見る：REF の後ろの (?!…[) で表の名前を外すため（" や [ は参照の一部にならない）
    const part = text.slice(from, to + 1);
    REF.lastIndex = 0;
    for (let m = REF.exec(part); m; m = REF.exec(part)) {
      const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
      if (external.has(from + m.index) || (m[1] !== undefined && /^\[[1-9]\d*\]/.test(sheet))) continue;
      let r1: number, c1: number, r2: number, c2: number;
      if (m[3]) {
        const a = cell(m[3]);
        const b = m[4] ? cell(m[4]) : a;
        [r1, c1, r2, c2] = [a.r, a.c, b.r, b.c];
      } else if (m[5]) {
        [r1, c1, r2, c2] = [1, nameToCol(m[5].replace('$', '')), MAX_ROW, nameToCol(m[6].replace('$', ''))];
      } else {
        [r1, c1, r2, c2] = [Number(m[7].replace('$', '')), 1, Number(m[8].replace('$', '')), MAX_COL];
      }
      // 範囲は左上・右下に並べ直す。表の外を指すもの（XFE1・0:1 など）は参照ではない
      [r1, r2] = [Math.min(r1, r2), Math.max(r1, r2)];
      [c1, c2] = [Math.min(c1, c2), Math.max(c1, c2)];
      if (r1 < 1 || c1 < 1 || r2 > MAX_ROW || c2 > MAX_COL) continue;
      const key = `${(sheet ?? '').toLowerCase()}!${r1},${c1},${r2},${c2}`;
      out.push({ start: from + m.index, end: from + m.index + m[0].length, sheet, r1, c1, r2, c2, key });
    }
  };
  while (i < text.length) {
    if (text[i] === '"') {
      scan(seg, i);
      let j = i + 1;
      while (j < text.length) {
        if (text[j] === '"') {
          if (text[j + 1] === '"') {
            j += 2;
            continue;
          }
          break;
        }
        j++;
      }
      i = j + 1;
      seg = i;
      continue;
    }
    // シート名の '…' は参照の一部なので REF に任せるが、中の " を文字列の始まりと見ないように飛ばす
    if (text[i] === "'") {
      let j = i + 1;
      while (j < text.length) {
        if (text[j] === "'") {
          if (text[j + 1] === "'") {
            j += 2;
            continue;
          }
          break;
        }
        j++;
      }
      i = j + 1;
      continue;
    }
    // 構造化参照（Table1[@Q1]・Table1[[#This Row],[Q1]]）の […] の中も参照として見ない。
    // 入れ子を数え、' は次の 1 文字をそのまま使う印（列名の [ ] ' # を書くため）
    if (text[i] === '[') {
      scan(seg, i);
      let depth = 0;
      let j = i;
      while (j < text.length) {
        const ch = text[j];
        if (ch === "'") {
          j += 2;
          continue;
        }
        if (ch === '[') depth++;
        else if (ch === ']' && --depth === 0) break;
        j++;
      }
      if (/^\[[1-9]\d*\]$/.test(text.slice(i, j + 1)) && !/[A-Za-z0-9_.\u0080-￿]/.test(text[i - 1] ?? '')) {
        // [1]Sheet1:Sheet3!A1 の 3D 参照では Sheet3!A1 からも当たるので、! までの位置をすべて外部とする
        const s = /^[^\s'!()+\-*/^&=<>,;"{}[\]%]*!/.exec(text.slice(j + 1));
        for (let k = j + 1; k <= j + 1 + (s ? s[0].length - 1 : 0); k++) external.add(k);
      }
      i = j + 1;
      seg = i;
      continue;
    }
    i++;
  }
  scan(seg, text.length);
  return out;
}

/** 参照の色（同じ範囲は同じ色。Excel のように、出てきた順に色を割り当てる） */
export const REF_COLORS = ['#2f6fdb', '#d4403a', '#8b4fc9', '#23924a', '#c7761a', '#16939f', '#c43f96', '#6f7d16'];

/** 参照ごとの色の番号（同じ範囲を指す参照は同じ番号） */
export function refColors(refs: FormulaRef[]): number[] {
  const seen = new Map<string, number>();
  return refs.map((r) => {
    let n = seen.get(r.key);
    if (n === undefined) {
      n = seen.size % REF_COLORS.length;
      seen.set(r.key, n);
    }
    return n;
  });
}

/** 前にクリックで入れた参照（続けてクリック・ドラッグしたら、ここを置き換える） */
export interface PointedRef {
  start: number;
  end: number;
  text: string;
}

/**
 * 数式の入力中にセルをクリックしたとき、番地を入れる（置き換える）範囲。入れられない位置なら null。
 * - 直前にクリックで入れた参照の直後にカーソルがあれば、その参照を置き換える
 * - 直前の文字が = ( , 演算子 のときは、カーソルの位置（選んだ文字があればそこ）に入れる
 * - 文字列（"…"）の中や、番地・関数名の途中では入れない（Excel と同じく、そのときはクリックで確定する）
 */
export function pointSpan(text: string, selStart: number, selEnd: number, last?: PointedRef | null): { start: number; end: number } | null {
  if (!text.startsWith('=') || selStart < 1) return null;
  if (last && selStart === selEnd && selStart === last.end && text.slice(last.start, last.end) === last.text) return { start: last.start, end: last.end };
  // カーソルより前が文字列・シート名の '…' の中なら入れない
  let q: string | null = null;
  for (let i = 1; i < selStart; i++) {
    const ch = text[i];
    if (q) {
      if (ch === q) {
        if (text[i + 1] === q) i++;
        else q = null;
      }
    } else if (ch === '"' || ch === "'") q = ch;
  }
  if (q) return null;
  if (!/[=(,+\-*/^&<>:;\s]/.test(text[selStart - 1])) return null;
  // 後ろに番地・関数名・文字列がくっついているときも入れない
  const next = text[selEnd];
  if (next !== undefined && /[A-Za-z0-9_$.'"!(\u0080-￿]/.test(next)) return null;
  return { start: selStart, end: selEnd };
}

/**
 * F4：カーソルの所（か直前）の参照を A1 → $A$1 → A$1 → $A1 → A1 と変える。
 * 参照の上にカーソルが無ければ null
 */
export function cycleAbs(text: string, caret: number): { text: string; start: number; end: number } | null {
  const r = findRefs(text).find((x) => caret >= x.start && caret <= x.end);
  if (!r) return null;
  const ref = text.slice(r.start, r.end);
  const bang = ref.startsWith("'") ? ref.indexOf("'!", 1) + 2 : ref.indexOf('!') + 1;
  const body = ref.slice(bang);
  const first = /^(\$?)([A-Za-z]*)(\$?)(\d*)/.exec(body)!;
  const [c, w] = [!!first[1], first[2] ? !!first[3] : !!first[1]];
  let next: [boolean, boolean];
  // 列だけ・行だけの範囲は、$ の有り・無しの2通り
  if (!first[2] || !first[4]) next = [!c, !c];
  else next = !c && !w ? [true, true] : c && w ? [false, true] : w ? [true, false] : [false, false];
  const out = body
    .split(':')
    .map((p) => {
      const m = /^\$?([A-Za-z]*)\$?(\d*)$/.exec(p);
      return m ? (m[1] ? (next[0] ? '$' : '') + m[1] : '') + (m[2] ? (next[1] ? '$' : '') + m[2] : '') : p;
    })
    .join(':');
  const t = text.slice(0, r.start) + ref.slice(0, bang) + out + text.slice(r.end);
  return { text: t, start: r.start, end: r.start + bang + out.length };
}
