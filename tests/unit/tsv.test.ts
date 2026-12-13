import { describe, expect, it } from 'vitest';
import { parseTsv, toTsv } from '../../src/core/tsv';

describe('タブ区切り', () => {
  it('行と列に分ける（末尾の改行は行を増やさない）', () => {
    expect(parseTsv('a\tb\r\nc\td\r\n')).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    expect(parseTsv('x')).toEqual([['x']]);
    expect(parseTsv('a\t\tb')).toEqual([['a', '', 'b']]);
  });

  it('" で囲んだ値の中のタブ・改行・" をそのまま読む', () => {
    expect(parseTsv('"1行目\n2行目"\t"a""b"\n')).toEqual([['1行目\n2行目', 'a"b']]);
  });

  it('囲みになっていない " は文字として残す', () => {
    expect(parseTsv('"abc\t5"cm')).toEqual([['"abc', '5"cm']]);
    expect(parseTsv('"a"b\tc')).toEqual([['"a"b', 'c']]);
  });

  it('書き出して読み直すと元に戻る', () => {
    const rows = [
      ['a', 'タブ\tあり', ''],
      ['改行\nあり', '"引用"', '3'],
    ];
    expect(parseTsv(toTsv(rows))).toEqual(rows);
  });
});
