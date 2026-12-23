/** 表示形式の一覧と、小数点以下の桁の増減 */
export interface FmtPreset {
  id: string;
  name: string;
  fmt: string;
}
export const FMT_PRESETS: FmtPreset[] = [
  { id: 'general', name: '標準', fmt: 'General' },
  { id: 'number', name: '数値', fmt: '#,##0' },
  { id: 'currency', name: '通貨', fmt: '"¥"#,##0;[Red]"¥"-#,##0' },
  { id: 'accounting', name: '会計', fmt: '_ "¥"* #,##0_ ;_ "¥"* -#,##0_ ;_ "¥"* "-"_ ;_ @_ ' },
  { id: 'date', name: '短い日付', fmt: 'yyyy/m/d' },
  { id: 'longdate', name: '長い日付', fmt: 'yyyy"年"m"月"d"日"' },
  { id: 'weekday', name: '日付（曜日）', fmt: 'yyyy/m/d(aaa)' },
  { id: 'wareki', name: '日付（和暦）', fmt: '[$-411]ggge"年"m"月"d"日"' },
  { id: 'time', name: '時刻', fmt: 'h:mm:ss' },
  { id: 'percent', name: 'パーセント', fmt: '0%' },
  { id: 'fraction', name: '分数', fmt: '# ?/?' },
  { id: 'scientific', name: '指数', fmt: '0.00E+00' },
  { id: 'text', name: '文字列', fmt: '@' },
];

/** 引用符・[…]・\x の外だけに置換をかける */
function outside(fmt: string, fn: (s: string) => string): string {
  return fmt
    .split(/("[^"]*"|\[[^\]]*\]|\\.|_.|\*.)/)
    .map((p, i) => (i % 2 ? p : fn(p)))
    .join('');
}

const TOKEN = /"[^"]*"|\[[^\]]*\]|\\.|_.|\*./g;
/** 引用符・[…]・\x・_x・*x を除いた、形式の記号だけ */
const bareOf = (fmt: string) => fmt.replace(TOKEN, '');
/** ; で区切ったセクション（引用符などの中の ; では切らない） */
function sections(fmt: string): string[] {
  const out = [''];
  for (const t of fmt.match(/"[^"]*"|\[[^\]]*\]|\\.|_.|\*.|[^]/g) ?? []) {
    if (t === ';') out.push('');
    else out[out.length - 1] += t;
  }
  return out;
}

/** 表示形式として Excel が読めない書き方なら、その理由（読めない形式を保存すると、ファイルごと開けなくなる） */
export function fmtError(fmt: string): string | null {
  if ((fmt.replace(/\\./g, '').match(/"/g)?.length ?? 0) % 2) return '「"」が閉じていません';
  const bare = bareOf(fmt);
  if (/[\\_*]$/.test(bare)) return '「_」「*」「\\」の後には1文字が必要です';
  if (/[[\]]/.test(bare)) return '「[」と「]」が対になっていません';
  const ok = /^\[(?:black|blue|cyan|green|magenta|red|white|yellow|color ?([1-9]|[1-4]\d|5[0-6])|h+|m+|s+|dbnum[1-4]|\$[^\]]*|(?:<=|>=|<>|<|>|=)-?\d+(?:\.\d+)?)\]$/i;
  const bad = (fmt.match(TOKEN) ?? []).find((t) => t.startsWith('[') && !ok.test(t));
  if (bad) return `${bad} は使えません（色は [Red]・[Blue] のように英語で書きます）`;
  const secs = sections(fmt);
  if (secs.length > 4) return '「;」で区切れるのは4つまでです';
  if ((fmt.match(/\[[<>=][^\]]*\]/g)?.length ?? 0) > 2) return '条件（[>=100] など）は2つまでです';
  for (const [i, x] of secs.entries()) {
    const why = sectionError(x, i, secs.length);
    if (why) return why;
  }
  return null;
}

/** 1つのセクションの書き方の誤り。数値・日付時刻・文字列・標準のどれか1つの形でなければ、Excel は開けない */
function sectionError(sec: string, i: number, count: number): string | null {
  const marks = sec.match(TOKEN) ?? [];
  const many = (re: RegExp) => marks.filter((t) => re.test(t)).length > 1;
  if (many(/^\[[<>=]/)) return '条件は、1つの区切りに1つまでです';
  if (many(/^\[(black|blue|cyan|green|magenta|red|white|yellow|color)/i)) return '色は、1つの区切りに1つまでです';
  if (many(/^\[(h+|m+|s+)\]$/i)) return '[h]・[m]・[s] は、1つの区切りに1つまでです';
  // 経過時間の [h] は時刻の記号として見る
  const bare = sec.replace(TOKEN, (t) => /^\[(h+|m+|s+)\]$/i.exec(t)?.[1] ?? '').replace(/am\/pm|a\/p/gi, 'h');
  const quote = (w: string) => `文字「${w}」は "" で囲んでください（例：0"${w}"）`;
  const general = /general/i.test(bare);
  const rest = bare.replace(/general/i, '');
  const exp = rest.replace(/([0#?.])E[+-](?=[0#?])/i, '$1');
  const odd = /[a-z]+/i.exec(exp.replace(/[ymdhsgeabr]/gi, ''));
  if (odd) return quote(odd[0]);
  const date = /[ymdhsgeabr]/i.exec(exp);
  // 秒の小数（ss.000）は桁ではない
  const digits = /[0#?]/.test(date ? exp.replace(/s\.0{1,3}(?!0)/gi, 's') : exp);
  const text = exp.includes('@');
  if (date && (digits || general || text)) return quote(date[0]);
  if ([digits, general, text].filter(Boolean).length > 1) return '数値の桁（0・#）・@・General は、一緒に使えません';
  if (text && i < count - 1) return '「@」（文字列）は、最後の区切りにだけ書けます';
  if (i === 3 && (digits || date || general)) return '4つ目の区切りは文字列の形（@）だけです';
  if (digits && !date && exp.includes(':')) return '「:」は "" で囲んでください（例：0":"00）';
  if ((exp.match(/%/g)?.length ?? 0) > 1) return '「%」は1つまでです';
  if (/E[+-]/i.test(exp) && !date) return '「E+」の前後には桁（0）が必要です';
  if (!date && exp.includes('/') && !/^[^/]*[0#?][^/]*\/ *[0-9#?][^/]*$/.test(exp)) return '「/」は分数（# ?/?）か日付でだけ使えます';
  return null;
}

/** 小数点以下の桁を増やす（減らす）。数値の形でない表示形式（日付・文字列・分数）は null */
export function stepDecimals(fmt: string | undefined, by: 1 | -1, shown = ''): string | null {
  if (!fmt || /^general$/i.test(fmt)) {
    // 標準は、今見えている桁数から増減する
    const now = /\.(\d+)$/.exec(shown)?.[1].length ?? 0;
    const n = Math.max(0, now + by);
    return n ? '0.' + '0'.repeat(n) : '0';
  }
  // 数値の桁があるセクションだけを変える。文字列の @ のセクション（会計の4つ目）や "-" だけのセクションはそのまま
  const secs = sections(fmt).filter((x) => !bareOf(x).includes('@'));
  if (secs.some((x) => /[ymdhsgea/]/i.test(bareOf(x).replace(/E[+-]/gi, ''))) || !secs.some((x) => /[0#?]/.test(bareOf(x)))) return null;
  // セクション（正;負;0）ごとに同じだけ変える
  return outside(fmt, (s) =>
    s.replace(/([0#?](?:[0#?,]*[0#?])?)(\.[0#?]*)?/g, (m, int: string, dec: string | undefined, at: number) => {
      // 指数の E+00 の 00 は桁ではない
      if (/E[+-]$/i.test(s.slice(0, at))) return m;
      const d = dec ? dec.slice(1) : '';
      const next = by > 0 ? d + '0' : d.slice(0, -1);
      return int + (next ? '.' + next : '');
    }),
  );
}
