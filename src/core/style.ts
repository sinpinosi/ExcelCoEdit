/**
 * ファイルのセルの書式（文字色・塗り・フォント・太字・斜体・下線・取り消し線・寄せ・折り返し）を、表示用に読み取る。
 * 表示だけに使い、共同編集の記録（ops）には入れない。ファイルへ書き戻すときは ExcelJS のブックの書式がそのまま残る。
 */
import type ExcelJS from 'exceljs';

export interface CellStyle {
  /** 文字色（#rrggbb） */
  color?: string;
  /** 塗り（#rrggbb） */
  fill?: string;
  font?: string;
  /** フォントの大きさ（pt。読み込み後は、ブックの既定の大きさを 11pt とした換算） */
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: 'single' | 'double';
  strike?: boolean;
  h?: 'left' | 'center' | 'right' | 'justify';
  v?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
}

/** 既定の Office テーマの色（テーマの番号の順：背景1・文字1・背景2・文字2・アクセント1〜6・リンク・表示済みリンク） */
const OFFICE_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];

/** 昔の形式の色番号（indexed）。64・65 はシステムの文字色・背景色（自動）なので色を付けない */
const INDEXED = (
  '000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF' +
  '000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF' +
  '800000008000000080808000800080008080C0C0C0808080' +
  '9999FF993366FFFFCCCCFFFF660066FF80800066CCCCCCFF' +
  '000080FF00FFFFFF0000FFFF8000808000000080800000FF' +
  '00CCFFCCFFFFCCFFCCFFFF9999CCFFFF99CCCC99FFFFCC99' +
  '3366FF33CCCC99CC00FFCC00FF9900FF6600666699969696' +
  '003366339966003300333300993300993366333399333333'
).match(/.{6}/g)!;

/**
 * ブックのテーマの色を読む（テーマが無い・読めないときは既定の Office テーマ）。
 * テーマの XML は dk1・lt1・dk2・lt2・accent1〜6・hlink・folHlink の順だが、Excel のテーマ番号は 0=lt1・1=dk1・2=lt2・3=dk2 と入れ替わる
 */
export function themeColors(book: ExcelJS.Workbook): string[] {
  const xml: string | undefined = (book as any)._themes?.theme1;
  if (!xml) return OFFICE_THEME;
  const scheme = /<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/.exec(xml)?.[0];
  if (!scheme) return OFFICE_THEME;
  const names = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const got = names.map((n) => {
    const m = new RegExp(`<a:${n}>([\\s\\S]*?)</a:${n}>`).exec(scheme)?.[1] ?? '';
    return /<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(m)?.[1] ?? /lastClr="([0-9A-Fa-f]{6})"/.exec(m)?.[1];
  });
  if (got.some((c) => !c)) return OFFICE_THEME;
  const c = got as string[];
  return [c[1], c[0], c[3], c[2], ...c.slice(4)];
}

/** 明るさの調整（tint）。負なら暗く、正なら白に近づける（Excel と同じく HSL の明るさを変える） */
function applyTint(hex: string, tint: number): string {
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let l = (max + min) / 2;
  const d = max - min;
  let h = 0;
  let s = 0;
  if (d) {
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue = (t: number) => {
    t = (t + 1) % 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const out = s ? [hue(h + 1 / 3), hue(h), hue(h - 1 / 3)] : [l, l, l];
  return out.map((x) => Math.round(Math.min(1, Math.max(0, x)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** ExcelJS の色を #rrggbb にする。自動・読めない色は undefined */
export function resolveColor(c: Partial<ExcelJS.Color> & { indexed?: number; tint?: number } | undefined, theme: string[]): string | undefined {
  if (!c) return undefined;
  let hex: string | undefined;
  if (typeof c.argb === 'string' && /^[0-9A-Fa-f]{6,8}$/.test(c.argb)) hex = c.argb.slice(-6).toUpperCase();
  else if (typeof c.theme === 'number') hex = theme[c.theme];
  else if (typeof c.indexed === 'number') hex = INDEXED[c.indexed];
  if (!hex) return undefined;
  if (typeof c.tint === 'number' && c.tint) hex = applyTint(hex, c.tint);
  return '#' + hex.toLowerCase();
}

/** a を rate の割合で b に混ぜた色 */
function mix(a: string, b: string, rate: number): string {
  const ch = (h: string, i: number) => parseInt(h.slice(1 + i * 2, 3 + i * 2), 16);
  return '#' + [0, 1, 2].map((i) => Math.round(ch(a, i) * rate + ch(b, i) * (1 - rate)).toString(16).padStart(2, '0')).join('');
}

/** ExcelJS のセルの書式を読む。何も付いていなければ undefined */
export function readStyle(cell: ExcelJS.Cell, theme: string[]): CellStyle | undefined {
  const out: CellStyle = {};
  const f = cell.font;
  if (f) {
    const color = resolveColor(f.color as any, theme);
    // 黒の文字（自動と同じ）は付けない
    if (color && color !== '#000000') out.color = color;
    if (f.name) out.font = f.name;
    if (typeof f.size === 'number' && f.size > 0) out.size = f.size;
    if (f.bold) out.bold = true;
    if (f.italic) out.italic = true;
    if (f.underline && f.underline !== 'none') out.underline = f.underline === 'double' || f.underline === 'doubleAccounting' ? 'double' : 'single';
    if (f.strike) out.strike = true;
  }
  const fill = cell.fill as any;
  if (fill?.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    // 網かけの模様は描かず、前景色を背景色（無ければ白）に薄く混ぜた色で塗る（濃い前景色で文字が読めなくならないように）
    const fg = resolveColor(fill.fgColor, theme);
    const bg = resolveColor(fill.bgColor, theme);
    const color = fill.pattern === 'solid' ? (fg ?? bg) : fg ? mix(fg, bg ?? '#ffffff', 0.25) : bg;
    if (color) out.fill = color;
  } else if (fill?.type === 'gradient' && fill.stops?.length) {
    const color = resolveColor(fill.stops[0].color, theme);
    if (color) out.fill = color;
  }
  const a = cell.alignment;
  if (a) {
    if (a.horizontal === 'left' || a.horizontal === 'right' || a.horizontal === 'justify') out.h = a.horizontal;
    else if (a.horizontal === 'center' || a.horizontal === 'centerContinuous') out.h = 'center';
    else if (a.horizontal === 'distributed') out.h = 'justify';
    if (a.vertical === 'top' || a.vertical === 'bottom') out.v = a.vertical;
    else if (a.vertical === 'middle' || a.vertical === 'distributed' || a.vertical === 'justify') out.v = 'middle';
    if (a.wrapText) out.wrap = true;
  }
  return Object.keys(out).length ? out : undefined;
}

/** 既定のフォントの大きさ（pt）。この大きさを画面の 13px にする */
export const BASE_FONT_PT = 11;
const BASE_PX = 13;

/**
 * 表示用の CSS（style 属性に足す文字列）。塗りと文字色は CSS 変数で渡し、
 * 編集中・未対応の関数・エラーなどの状態の色が上に出るようにする
 */
export function styleCss(s: CellStyle | undefined, merged: boolean): string {
  if (!s) return '';
  let css = '';
  if (s.fill) css += `--fill:${s.fill};`;
  if (s.color) css += `--fc:${s.color};`;
  if (s.font) css += `font-family:"${s.font.replace(/["\\;{}<>]/g, '')}",'Yu Gothic UI','Meiryo',system-ui,sans-serif;`;
  if (s.size && s.size !== BASE_FONT_PT) css += `font-size:${Math.round(((s.size * BASE_PX) / BASE_FONT_PT) * 10) / 10}px;`;
  if (s.bold) css += 'font-weight:700;';
  if (s.italic) css += 'font-style:italic;';
  const deco = [s.underline ? 'underline' : '', s.strike ? 'line-through' : ''].filter(Boolean).join(' ');
  if (deco) css += `text-decoration:${deco}${s.underline === 'double' ? ' double' : ''};`;
  if (s.wrap) css += 'white-space:normal;overflow-wrap:anywhere;';
  if (merged) {
    // 結合セルは flex で並べている
    const flex = { left: 'flex-start', center: 'center', right: 'flex-end', justify: 'flex-start' } as const;
    const vflex = { top: 'flex-start', middle: 'center', bottom: 'flex-end' } as const;
    if (s.h) css += `justify-content:${flex[s.h]};text-align:${s.h};`;
    if (s.v) css += `align-items:${vflex[s.v]};`;
  } else if (s.h) css += `text-align:${s.h};`;
  return css;
}
