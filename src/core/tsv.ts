/**
 * クリップボードのタブ区切り（Excel と同じ形）。
 * タブ・改行・" を含む値は " で囲み、中の " は2つ重ねる。
 */

export function toTsv(rows: string[][]): string {
  const q = (v: string) => (/[\t\n\r"]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
  return rows.map((r) => r.map(q).join('\t')).join('\r\n') + '\r\n';
}

export function parseTsv(text: string): string[][] {
  const s = text.replace(/\r\n?/g, '\n');
  const rows: string[][] = [];
  let row: string[] = [];
  let i = 0;
  while (i <= s.length) {
    let v = '';
    if (s[i] === '"') {
      // 囲みの終わりの " の後がタブ・改行・末尾でなければ、囲みではなく文字としての " とみなす
      let j = i + 1;
      let quoted = '';
      let closed = false;
      while (j < s.length) {
        if (s[j] === '"') {
          if (s[j + 1] === '"') {
            quoted += '"';
            j += 2;
            continue;
          }
          closed = j + 1 === s.length || s[j + 1] === '\t' || s[j + 1] === '\n';
          break;
        }
        quoted += s[j++];
      }
      if (closed) {
        v = quoted;
        i = j + 1;
      }
    }
    if (i < s.length && s[i] !== '\t' && s[i] !== '\n') {
      let j = i;
      while (j < s.length && s[j] !== '\t' && s[j] !== '\n') j++;
      v = s.slice(i, j);
      i = j;
    }
    row.push(v);
    if (i >= s.length) {
      rows.push(row);
      break;
    }
    if (s[i] === '\n') {
      rows.push(row);
      row = [];
      i++;
      // 末尾の改行の後に空の行を足さない
      if (i === s.length) break;
    } else i++;
  }
  return rows;
}
