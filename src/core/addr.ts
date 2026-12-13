/** セル番地 "B5" ⇔ 行・列（1始まり）の変換 */

export function colToName(col: number): string {
  let s = '';
  let n = col;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function nameToCol(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function toAddr(row: number, col: number): string {
  return colToName(col) + row;
}

export function parseAddr(addr: string): { row: number; col: number } {
  const m = /^([A-Za-z]+)(\d+)$/.exec(addr);
  if (!m) throw new Error(`セル番地が不正です: ${addr}`);
  return { row: Number(m[2]), col: nameToCol(m[1]) };
}
