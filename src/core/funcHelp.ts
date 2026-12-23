/** 数式の入力候補に出す、関数の引数と説明（よく使うもの。ここに無い対応関数は名前だけを出す） */
const TEXT = `
SUM|数値1, [数値2], …|合計
AVERAGE|数値1, [数値2], …|平均
COUNT|値1, [値2], …|数値の入ったセルの数
COUNTA|値1, [値2], …|空でないセルの数
COUNTBLANK|範囲|空のセルの数
MAX|数値1, [数値2], …|最大値
MIN|数値1, [数値2], …|最小値
IF|条件, 真の場合, [偽の場合]|条件で値を分ける
IFS|条件1, 値1, [条件2, 値2], …|上から見て、最初に合った条件の値
IFERROR|値, エラーの場合の値|エラーなら別の値にする
IFNA|値, #N/A の場合の値|#N/A なら別の値にする
SWITCH|式, 値1, 結果1, …, [既定]|式の値ごとに結果を選ぶ
AND|条件1, [条件2], …|すべて真なら TRUE
OR|条件1, [条件2], …|どれかが真なら TRUE
NOT|条件|真偽を逆にする
XOR|条件1, [条件2], …|真の数が奇数なら TRUE
SUMIF|範囲, 条件, [合計範囲]|条件に合うものの合計
SUMIFS|合計範囲, 条件範囲1, 条件1, …|複数の条件に合うものの合計
COUNTIF|範囲, 条件|条件に合うセルの数
COUNTIFS|条件範囲1, 条件1, …|複数の条件に合うセルの数
AVERAGEIF|範囲, 条件, [平均範囲]|条件に合うものの平均
AVERAGEIFS|平均範囲, 条件範囲1, 条件1, …|複数の条件に合うものの平均
MAXIFS|最大範囲, 条件範囲1, 条件1, …|条件に合うものの最大値
MINIFS|最小範囲, 条件範囲1, 条件1, …|条件に合うものの最小値
SUMPRODUCT|配列1, [配列2], …|配列どうしを掛けた合計
SUBTOTAL|集計方法, 参照1, …|集計（1:平均 2:個数 3:空でない数 4:最大 5:最小 9:合計。100を足すと非表示の行を除く）
AGGREGATE|集計方法, オプション, 参照, [順位]|エラーや非表示の行を除いて集計
VLOOKUP|検索値, 範囲, 列番号, [検索方法]|左端の列で探し、右の列の値を返す（完全一致は FALSE）
HLOOKUP|検索値, 範囲, 行番号, [検索方法]|上端の行で探し、下の行の値を返す
XLOOKUP|検索値, 検索範囲, 戻り範囲, [見つからない場合], [一致モード], [検索モード]|探した位置の値を返す（Excel 2021 以降）
LOOKUP|検索値, 検査範囲, [対応範囲]|並んだ範囲から、以下で最大の値の位置を探す
INDEX|範囲, 行番号, [列番号]|範囲の中の位置の値
MATCH|検査値, 検査範囲, [照合の種類]|範囲の中の位置（完全一致は 0）
XMATCH|検査値, 検査範囲, [一致モード], [検索モード]|範囲の中の位置（Excel 2021 以降）
OFFSET|参照, 行数, 列数, [高さ], [幅]|ずらした位置の範囲
INDIRECT|参照文字列, [参照形式]|文字で書いた番地のセル
CHOOSE|番号, 値1, [値2], …|番号の順の値を選ぶ
ROW|[参照]|行番号
COLUMN|[参照]|列番号
ROWS|範囲|行数
COLUMNS|範囲|列数
ADDRESS|行番号, 列番号, [参照の種類], [参照形式], [シート名]|番地の文字
HYPERLINK|リンク先, [別名]|クリックで開けるリンク
FORMULATEXT|参照|セルの数式を文字にする
ROUND|数値, 桁数|四捨五入
ROUNDUP|数値, 桁数|切り上げ
ROUNDDOWN|数値, 桁数|切り捨て
INT|数値|小さい方の整数にする
TRUNC|数値, [桁数]|小数を切り捨てる
MOD|数値, 除数|割り算の余り
ABS|数値|絶対値
SIGN|数値|正なら 1、負なら -1、0 なら 0
POWER|数値, 指数|べき乗
SQRT|数値|平方根
CEILING|数値, 基準値|基準値の倍数に切り上げる
FLOOR|数値, 基準値|基準値の倍数に切り捨てる
MROUND|数値, 倍数|近い方の倍数に丸める
PRODUCT|数値1, [数値2], …|積
QUOTIENT|分子, 分母|割り算の整数の部分
RAND||0以上1未満の乱数
RANDBETWEEN|最小値, 最大値|整数の乱数
PI||円周率
LEFT|文字列, [文字数]|左から取り出す
RIGHT|文字列, [文字数]|右から取り出す
MID|文字列, 開始位置, 文字数|途中を取り出す
LEN|文字列|文字数
FIND|検索文字列, 対象, [開始位置]|文字の位置（大文字・小文字を区別）
SEARCH|検索文字列, 対象, [開始位置]|文字の位置（区別しない。* ? が使える）
SUBSTITUTE|文字列, 検索文字列, 置換文字列, [何番目]|文字を置き換える
REPLACE|文字列, 開始位置, 文字数, 置換文字列|位置で置き換える
CONCAT|文字列1, [文字列2], …|文字をつなげる
CONCATENATE|文字列1, [文字列2], …|文字をつなげる
TEXTJOIN|区切り, 空を無視, 文字列1, …|区切りを入れてつなげる
TEXTBEFORE|文字列, 区切り, [何番目]|区切りより前（Microsoft 365）
TEXTAFTER|文字列, 区切り, [何番目]|区切りより後（Microsoft 365）
TEXT|値, 表示形式|表示形式を付けた文字にする（例 "yyyy/m/d"）
VALUE|文字列|文字を数値にする
TRIM|文字列|余分な空白を消す
CLEAN|文字列|印刷できない文字を消す
UPPER|文字列|大文字にする
LOWER|文字列|小文字にする
PROPER|文字列|単語の先頭を大文字にする
ASC|文字列|全角を半角にする
JIS|文字列|半角を全角にする
REPT|文字列, 回数|文字を繰り返す
EXACT|文字列1, 文字列2|同じ文字か（大文字・小文字を区別）
CHAR|数値|文字コードの文字
CODE|文字列|先頭の文字コード
TODAY||今日の日付
NOW||今の日時
DATE|年, 月, 日|日付を作る
YEAR|日付|年
MONTH|日付|月
DAY|日付|日
HOUR|時刻|時
MINUTE|時刻|分
SECOND|時刻|秒
TIME|時, 分, 秒|時刻を作る
DATEVALUE|日付文字列|文字を日付にする
DATEDIF|開始日, 終了日, 単位|期間（単位は "Y" "M" "D" など）
DAYS|終了日, 開始日|日数
EDATE|開始日, 月|何か月後（前）の日付
EOMONTH|開始日, 月|何か月後（前）の月末
WEEKDAY|日付, [種類]|曜日の番号
WEEKNUM|日付, [週の基準]|年の何週目か
WORKDAY|開始日, 日数, [祝日]|何営業日後の日付
NETWORKDAYS|開始日, 終了日, [祝日]|営業日の数
LARGE|範囲, 順位|大きい方から何番目か
SMALL|範囲, 順位|小さい方から何番目か
RANK.EQ|数値, 範囲, [順序]|順位
RANK|数値, 範囲, [順序]|順位
MEDIAN|数値1, [数値2], …|中央値
MODE.SNGL|数値1, [数値2], …|一番多い値
STDEV.S|数値1, [数値2], …|標準偏差（標本）
STDEV.P|数値1, [数値2], …|標準偏差（全体）
VAR.S|数値1, [数値2], …|分散（標本）
VAR.P|数値1, [数値2], …|分散（全体）
PERCENTILE.INC|範囲, 率|百分位数
QUARTILE.INC|範囲, 位置|四分位数
CORREL|範囲1, 範囲2|相関係数
SLOPE|yの範囲, xの範囲|回帰直線の傾き
INTERCEPT|yの範囲, xの範囲|回帰直線の切片
PMT|利率, 期間, 現在価値, [将来価値], [支払期日]|毎回の支払額
FV|利率, 期間, 定期支払額, [現在価値], [支払期日]|将来価値
PV|利率, 期間, 定期支払額, [将来価値], [支払期日]|現在価値
NPER|利率, 定期支払額, 現在価値, [将来価値], [支払期日]|支払いの回数
RATE|期間, 定期支払額, 現在価値, [将来価値], [支払期日]|利率
NPV|割引率, 値1, [値2], …|正味現在価値
IRR|範囲, [推定値]|内部利益率
ISBLANK|値|空のセルか
ISNUMBER|値|数値か
ISTEXT|値|文字か
ISERROR|値|エラーか
ISNA|値|#N/A か
ISFORMULA|参照|数式のセルか
CONVERT|数値, 変換前の単位, 変換後の単位|単位を変える（例 "mi" → "km"）
`;

export interface FuncHelp {
  args: string;
  desc: string;
}
export const FUNC_HELP = new Map<string, FuncHelp>(
  TEXT.trim()
    .split('\n')
    .map((l) => {
      const [name, args, desc] = l.split('|');
      return [name, { args, desc }];
    }),
);

/** カーソルの前が、文字列・シート名の '…' の中か */
function inQuote(text: string, at: number): boolean {
  let q = '';
  for (let i = 1; i < at; i++) {
    const ch = text[i];
    if (q) {
      if (ch === q) q = '';
    } else if (ch === '"' || ch === "'") q = ch;
  }
  return !!q;
}

/** 数式の入力中、カーソルの前にある関数名（か名前）の書きかけ。無ければ null */
export function wordAt(text: string, caret: number): { start: number; word: string } | null {
  if (!text.startsWith('=') || inQuote(text, caret)) return null;
  const m = /(?:^=|[=(,+\-*/^&<>:;\s])([A-Za-z_\u0080-\uffff][A-Za-z0-9_.\u0080-\uffff]*)$/.exec(text.slice(0, caret));
  if (!m || /[A-Za-z0-9_.(!$\u0080-\uffff]/.test(text[caret] ?? '')) return null;
  return { start: caret - m[1].length, word: m[1] };
}

/** カーソルを囲んでいる関数の名前と、何番目の引数の中か（0 から） */
export function callAt(text: string, caret: number): { name: string; arg: number } | null {
  if (!text.startsWith('=')) return null;
  const stack: { name: string; arg: number }[] = [];
  let q = '';
  let braces = 0;
  for (let i = 1; i < caret; i++) {
    const ch = text[i];
    if (q) {
      if (ch === q) q = '';
    } else if (ch === '"' || ch === "'") q = ch;
    else if (ch === '{') braces++;
    else if (ch === '}') braces--;
    else if (ch === '(') stack.push({ name: /[A-Za-z][A-Za-z0-9.]*$/.exec(text.slice(0, i))?.[0].toUpperCase() ?? '', arg: 0 });
    else if (ch === ')') stack.pop();
    else if (ch === ',' && !braces && stack.length) stack[stack.length - 1].arg++;
  }
  for (let i = stack.length - 1; i >= 0; i--) if (stack[i].name) return stack[i];
  return null;
}
