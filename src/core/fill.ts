/**
 * オートフィル（■のドラッグ・Ctrl+D・Ctrl+R）と、ツール内のコピー・貼り付けで使う計算。
 * - 数式は相対参照をずらす（$ 付きはそのまま）
 * - 日付は1日ずつ、数値は2つ以上あればその差ずつ、「第1回」のような末尾の数字は1ずつ増やす
 */
import { colToName, nameToCol } from './addr';
import { dateToSerial, serialToDate } from './format';
import { type Cell, cellToInput, isError, mapOutsideStrings, parseInput, stripXlfn } from './model';

const MAX_ROW = 1048576;
const MAX_COL = 16384;

/** 数式の参照を dRow 行・dCol 列ずらす。はみ出した参照は #REF! にする（先頭の = は付けない形で受け取り、返す） */
export function shiftFormula(f: string, dRow: number, dCol: number): string {
  if (!dRow && !dCol) return f;
  const row = (abs: string, n: string) => {
    if (abs) return abs + n;
    const r = Number(n) + dRow;
    return r < 1 || r > MAX_ROW ? null : String(r);
  };
  const col = (abs: string, name: string) => {
    if (abs) return abs + name.toUpperCase();
    const c = nameToCol(name) + dCol;
    return c < 1 || c > MAX_COL ? null : colToName(c);
  };
  return mapOutsideStrings(f, (part) =>
    part
      // A1・$A$1（A1:B2 は両端を1つずつ）。関数名 LOG10( やシート名 AB1! には当てない
      .replace(
        /(?<![A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(!])/g,
        (m, ca: string, cn: string, ra: string, rn: string) => {
          const c = col(ca, cn);
          const r = row(ra, rn);
          return c === null || r === null ? '#REF!' : c + r;
        },
      )
      // 範囲の片端だけがはみ出したら、範囲ごと #REF!（Excel と同じ）
      .replace(/#REF!:(?:\$?[A-Za-z]{1,3}\$?\d{1,7}|#REF!)|\$?[A-Za-z]{1,3}\$?\d{1,7}:#REF!/g, '#REF!')
      // 列まるごと（A:C）
      .replace(/(?<![A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(])/g, (m, a1: string, n1: string, a2: string, n2: string) => {
        const c1 = col(a1, n1);
        const c2 = col(a2, n2);
        return c1 === null || c2 === null ? '#REF!' : `${c1}:${c2}`;
      })
      // 行まるごと（1:3）
      .replace(/(?<![A-Za-z0-9_.$:])(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![A-Za-z0-9_.(:])/g, (m, a1: string, n1: string, a2: string, n2: string) => {
        const r1 = row(a1, n1);
        const r2 = row(a2, n2);
        return r1 === null || r2 === null ? '#REF!' : `${r1}:${r2}`;
      }),
  );
}

/** 時刻だけでない日付の表示形式か（cellToInput と同じ見方） */
export function isDateFmt(fmt: string | undefined): boolean {
  return !!fmt && /[ymd]/i.test(fmt.replace(/"[^"]*"/g, '')) && !/^\[?h/i.test(fmt);
}

/** 埋める先のセルに書く入力と表示形式 */
export interface FillOut {
  input: string;
  /** 元のセルの表示形式。元に無ければ undefined（書く側で、先に書式があれば標準に戻す） */
  fmt?: string;
}

/** 数字を含む文字列（"No.1"・"第1回"）。増やすのは最後の数字。head は数字の前後をまとめた見出し */
function textNum(v: unknown): { head: string; n: number; width: number } | null {
  if (typeof v !== 'string') return null;
  const m = /^(.*?)(\d+)$/.exec(v) ?? /^(\D*?)(\d+)(\D+)$/.exec(v);
  // 15桁を超える数字は増やすと桁落ちするので、増やさずに写す
  if (!m || m[2].length > 15) return null;
  return { head: m[1] + '\u0000' + (m[3] ?? ''), n: Number(m[2]), width: m[2].length };
}
function textNumOut(head: string, n: number, width: number): string {
  const [pre, post] = head.split('\u0000');
  const s = String(Math.abs(n));
  const out = pre + (s.length < width ? s.padStart(width, '0') : s) + post;
  // "001" や "1/2" のような文字列が、書くときに数値・日付・数式に化けないよう ' を付ける
  return typeof parseInput(out).v === 'string' ? out : "'" + out;
}

/** 最小二乗で引いた直線（Excel の連続データと同じ） */
function trend(ys: number[]): { a: number; b: number } {
  const n = ys.length;
  const mx = (n - 1) / 2;
  const my = ys.reduce((s, y) => s + y, 0) / n;
  let sxy = 0;
  let sxx = 0;
  ys.forEach((y, x) => {
    sxy += (x - mx) * (y - my);
    sxx += (x - mx) * (x - mx);
  });
  const b = sxx ? sxy / sxx : 0;
  return { a: my - b * mx, b };
}

/** 日付が月・年の単位で並んでいれば、その月数（同じ日付で月だけ・年だけ変わる） */
function monthStep(serials: number[]): number | null {
  const ds = serials.map((s) => serialToDate(s));
  if (ds.some((d) => d.getUTCDate() !== ds[0].getUTCDate())) return null;
  const months = ds.map((d) => d.getUTCFullYear() * 12 + d.getUTCMonth());
  const step = months[1] - months[0];
  if (!step || months.some((m, i) => m - months[0] !== step * i)) return null;
  return step;
}
function addMonths(serial: number, k: number): number {
  const d = serialToDate(Math.floor(serial));
  const m = d.getUTCFullYear() * 12 + d.getUTCMonth() + k;
  const y = Math.floor(m / 12);
  const mo = (m % 12) + 1;
  const last = new Date(Date.UTC(y, mo, 0)).getUTCDate();
  return dateToSerial(y, mo, Math.min(d.getUTCDate(), last)) + (serial - Math.floor(serial));
}

const num = (n: number) => String(Number(n.toPrecision(15)));

/**
 * 1列（または1行）分の元のセルから、埋める先 count 個の中身を作る。
 * back=true は上・左へ埋める（元の先頭の手前から、遠ざかる順に返す）。
 * 元のセルの位置から k 個先（back なら手前）のセルに、参照を k ずらした数式を置く。
 */
export function fillSeries(src: (Cell | undefined)[], count: number, back = false, along: 'row' | 'col' = 'row'): FillOut[] {
  const n = src.length;
  const out: FillOut[] = [];
  const vals = src.map((c) => (c && !c.f ? c.v : null));
  const plain = src.every((c) => c && !c.f && c.v !== null);
  const nums = plain && vals.every((v) => typeof v === 'number') ? (vals as number[]) : null;
  const dates = nums && src.every((c) => isDateFmt(c?.fmt));
  const fmt0 = src[0]?.fmt;

  // 全部が数値（日付を含む）のとき
  if (nums && (n >= 2 || dates)) {
    const ms = dates && n >= 2 ? monthStep(nums) : null;
    const { a, b } = n >= 2 ? trend(nums) : { a: nums[0], b: 1 };
    for (let k = 1; k <= count; k++) {
      const x = back ? -k : n - 1 + k;
      let v: number;
      if (ms) v = back ? addMonths(nums[0], -k * ms) : addMonths(nums[n - 1], k * ms);
      else v = a + b * x;
      out.push({ input: num(v), fmt: dates ? src[0]!.fmt : fmt0 });
    }
    return out;
  }

  // 全部が同じ見出しの「末尾が数字」の文字列で2つ以上なら、その差ずつ
  const tns = plain ? vals.map(textNum) : [];
  if (n >= 2 && tns.length && tns.every((t) => t && t.head === tns[0]!.head)) {
    const { a, b } = trend(tns.map((t) => t!.n));
    for (let k = 1; k <= count; k++) {
      const x = back ? -k : n - 1 + k;
      out.push({ input: textNumOut(tns[0]!.head, Math.round(a + b * x), tns[0]!.width), fmt: fmt0 });
    }
    return out;
  }

  // それ以外は元を繰り返す。「末尾が数字」の文字列は1回りごとに1ずつ、数式は参照をずらす
  for (let k = 1; k <= count; k++) {
    // 元のどのセルを写すか（back なら末尾から逆にたどる）
    const i = back ? (n - 1 - ((k - 1) % n)) : (k - 1) % n;
    const lap = Math.floor((k - 1) / n) + 1;
    const c = src[i];
    // 元のセルから埋める先までの距離（元の先頭を 0 とした位置の差。back は負）
    const d = (back ? -k : n - 1 + k) - i;
    if (!c) {
      out.push({ input: '' });
      continue;
    }
    if (c.f) {
      const f = shiftFormula(stripXlfn(c.f), along === 'row' ? d : 0, along === 'col' ? d : 0);
      out.push({ input: '=' + f, fmt: c.fmt });
      continue;
    }
    const t = textNum(c.v);
    if (t && n === 1) {
      out.push({ input: textNumOut(t.head, t.n + (back ? -k : k), t.width), fmt: c.fmt });
      continue;
    }
    if (t) {
      out.push({ input: textNumOut(t.head, t.n + (back ? -lap : lap), t.width), fmt: c.fmt });
      continue;
    }
    out.push({ input: isError(c.v) ? c.v.error : cellToInput(c), fmt: c.fmt });
  }
  return out;
}

/** セル1つを dRow 行・dCol 列先へ写すときの中身（数式は参照をずらす。空なら消して表示形式も標準に戻す） */
export function copyCell(c: Cell | undefined, dRow: number, dCol: number): FillOut {
  if (!c || (c.v === null && !c.f)) return { input: '', fmt: c?.fmt };
  if (c.f) return { input: '=' + shiftFormula(stripXlfn(c.f), dRow, dCol), fmt: c.fmt };
  return { input: isError(c.v) ? c.v.error : cellToInput(c), fmt: c.fmt };
}

/** Ctrl+D・Ctrl+R：値は増やさず、元を繰り返して写す（数式は参照をずらす） */
export function fillCopy(src: (Cell | undefined)[], count: number, back = false, along: 'row' | 'col' = 'row'): FillOut[] {
  const n = src.length;
  const out: FillOut[] = [];
  for (let k = 1; k <= count; k++) {
    const i = back ? n - 1 - ((k - 1) % n) : (k - 1) % n;
    const d = (back ? -k : n - 1 + k) - i;
    out.push(copyCell(src[i], along === 'row' ? d : 0, along === 'col' ? d : 0));
  }
  return out;
}
