/**
 * 数値の表示形式。fast-formula-parser 同梱の ssf を使い、日本の書式に向けた前処理を足す。
 * - "yyyy年m月d日" のように引用符なしの日本語・¥ を引用符で囲む
 * - aaa / aaaa（曜日）、g / gg / ggg / e / ee（和暦）を自前で埋める
 * - [$-411] などのロケール指定、[DBNum1] などは外す（[$¥-411] は ¥ にする）
 */
import ssfMod from 'fast-formula-parser/ssf/ssf.js';

const ssf: { format: (fmt: string, v: number) => string } = (ssfMod as any).default ?? ssfMod;

const DAY_MS = 86400000;
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

export function serialToDate(serial: number): Date {
  return new Date(EXCEL_EPOCH + Math.round(serial * DAY_MS));
}
export function dateToSerial(y: number, m: number, d: number): number {
  return (Date.UTC(y, m - 1, d) - EXCEL_EPOCH) / DAY_MS;
}
export function jsDateToSerial(dt: Date): number {
  // ExcelJS は日付を UTC として返す
  return (dt.getTime() - EXCEL_EPOCH) / DAY_MS;
}

const ERAS = [
  { start: Date.UTC(2019, 4, 1), y: 2019, g: 'R', gg: '令', ggg: '令和' },
  { start: Date.UTC(1989, 0, 8), y: 1989, g: 'H', gg: '平', ggg: '平成' },
  { start: Date.UTC(1926, 11, 25), y: 1926, g: 'S', gg: '昭', ggg: '昭和' },
  { start: Date.UTC(1912, 6, 30), y: 1912, g: 'T', gg: '大', ggg: '大正' },
  { start: Date.UTC(1868, 0, 25), y: 1868, g: 'M', gg: '明', ggg: '明治' },
];
const WEEK_SHORT = ['日', '月', '火', '水', '木', '金', '土'];

/** 日付・時刻の書式か（表示の判定用） */
export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt) return false;
  // 指数（0.00E+00）の E は和暦の年ではない
  const stripped = fmt.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').replace(/E[+-]/g, '');
  return /[ymdhsgae]/i.test(stripped) && !/^[#0.,%\s]*$/.test(stripped);
}

/** 日本向けの前処理をかけた書式で数値を文字列にする */
export function formatNumber(value: number, fmt: string | undefined): string {
  if (!fmt || /^general$/i.test(fmt) || fmt === '@') return formatGeneral(value);
  try {
    return ssf.format(prepareFormat(fmt, value), value);
  } catch {
    return formatGeneral(value);
  }
}

export function prepareFormat(fmt: string, value: number): string {
  let f = fmt.replace(/\[\$([^\]-]*)-[0-9A-Za-z-]+\]/g, (_m, sym: string) => (sym ? `"${sym}"` : ''));
  f = f.replace(/\[DBNum\d\]/gi, '');
  const dateFmt = isDateFormat(fmt);
  const dt = serialToDate(value);
  const era = ERAS.find((e) => dt.getTime() >= e.start) ?? ERAS[ERAS.length - 1];
  const eraYear = dt.getUTCFullYear() - era.y + 1;
  let out = '';
  let i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') {
      const j = f.indexOf('"', i + 1);
      const end = j < 0 ? f.length : j + 1;
      out += f.slice(i, end);
      i = end;
      continue;
    }
    if (ch === '\\') {
      out += f.slice(i, i + 2);
      i += 2;
      continue;
    }
    if (ch === '[') {
      const j = f.indexOf(']', i);
      const end = j < 0 ? f.length : j + 1;
      out += f.slice(i, end);
      i = end;
      continue;
    }
    // 曜日 aaaa / aaa
    if (f.startsWith('aaaa', i)) {
      out += `"${WEEK_SHORT[dt.getUTCDay()]}曜日"`;
      i += 4;
      continue;
    }
    if (f.startsWith('aaa', i)) {
      out += `"${WEEK_SHORT[dt.getUTCDay()]}"`;
      i += 3;
      continue;
    }
    // 和暦
    const gm = /^g{1,3}/.exec(f.slice(i));
    if (gm) {
      const n = gm[0].length;
      out += `"${n === 1 ? era.g : n === 2 ? era.gg : era.ggg}"`;
      i += n;
      continue;
    }
    const em = /^e{1,2}/.exec(f.slice(i));
    if (em) {
      const n = em[0].length;
      out += `"${n === 2 ? String(eraYear).padStart(2, '0') : String(eraYear)}"`;
      i += n;
      continue;
    }
    // 日付書式の "." は区切り文字として扱う（ssf は m.d を解釈できない）。秒の小数 ss.0 は除く
    if (dateFmt && ch === '.' && !/s$/i.test(out)) {
      out += '"."';
      i++;
      continue;
    }
    // ASCII 以外（年・月・日・円記号など）は引用符で囲む
    if (ch.charCodeAt(0) > 127) {
      let j = i;
      while (j < f.length && f[j].charCodeAt(0) > 127) j++;
      out += `"${f.slice(i, j)}"`;
      i = j;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

/** Excel の「標準」に近い表示（最大11文字程度） */
export function formatGeneral(v: number): string {
  if (!Number.isFinite(v)) return '#NUM!';
  const n = Number(v.toPrecision(15));
  if (n === 0) return '0';
  const abs = Math.abs(n);
  if (abs >= 1e11 || abs < 1e-9) {
    const [mant, exp] = n.toExponential(5).split('e');
    const m = mant.includes('.') ? mant.replace(/0+$/, '').replace(/\.$/, '') : mant;
    const e = Number(exp);
    return `${m}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
  }
  const intDigits = Math.max(1, Math.floor(Math.log10(abs)) + 1);
  const decimals = Math.max(0, 10 - intDigits);
  return String(Number(n.toFixed(decimals)));
}
