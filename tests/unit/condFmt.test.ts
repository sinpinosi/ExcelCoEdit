import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseAddr } from '../../src/core/addr';
import { CondView } from '../../src/core/condFmt';
import { Engine } from '../../src/core/formula';
import { shiftWorkbook } from '../../src/core/structure';
import { readXlsx, writeXlsx } from '../../src/core/xlsxio';
import excel from './fixtures/cond-excel.json';

// Excel（COM）で作った条件付き書式と、Excel の DisplayFormat で測った見え方
const bytes = new Uint8Array(readFileSync('tests/unit/fixtures/cond.xlsx'));
const viewOf = (wb: Awaited<ReturnType<typeof readXlsx>>['wb']) => {
  const e = new Engine(wb);
  return new CondView(wb, wb.sheets[0], (s, r, c) => e.value(s, r, c).value, (s, r, c, f) => e.evaluate(s, r, c, f).value);
};

describe('条件付き書式', () => {
  it('見え方が Excel と同じになる（重複・上位・平均・文字・カラースケール・式）', async () => {
    const { wb } = await readXlsx('cond.xlsx', bytes);
    const view = viewOf(wb);
    for (const [a, [, bgr, pattern, fontBgr, bold, italic, strike]] of Object.entries(excel as unknown as Record<string, [unknown, string, number, string, boolean, boolean, boolean]>)) {
      const { row, col } = parseAddr(a);
      const s = view.look(row, col)?.style ?? {};
      const rgb = (x: string) => [x.slice(4), x.slice(2, 4), x.slice(0, 2)].map((h) => parseInt(h, 16));
      const mine = (x: string) => [1, 3, 5].map((i) => parseInt(x.slice(i, i + 2), 16));
      if (pattern === 1) {
        expect(s.fill, a).toBeDefined();
        mine(s.fill!).forEach((v, i) => expect(Math.abs(v - rgb(bgr)[i]), `${a} の塗り`).toBeLessThanOrEqual(1));
      } else expect(s.fill, a).toBeUndefined();
      expect(mine(s.color ?? '#000000'), `${a} の文字色`).toEqual(rgb(fontBgr));
      expect([!!s.bold, !!s.italic, !!s.strike], a).toEqual([bold, italic, strike]);
    }
    expect(view.look(1, 3)?.bar).toMatchObject({ from: 0 });
    expect(view.look(10, 3)?.bar?.to).toBe(1);
    expect(['E1', 'E5', 'E10'].map((a) => view.look(parseAddr(a).row, 5)?.icon?.color)).toEqual(['#d9534f', '#e8a90c', '#4caf50']);
  });

  it('保存しても、すべての種類・停止・データバーの拡張が残る', async () => {
    const want = await rules(bytes);
    let out: Uint8Array = bytes;
    for (let i = 0; i < 2; i++) {
      out = await writeXlsx(await readXlsx('cond.xlsx', out));
      expect(await rules(out)).toEqual(want);
    }
    // 保存を繰り返しても dxf が増え続けない
    expect(((await part(out, 'xl/styles.xml')).match(/<dxf>/g) ?? []).length).toBe(8);
    const { wb } = await readXlsx('cond.xlsx', out);
    expect(viewOf(wb).look(1, 1)?.style).toMatchObject({ fill: '#ffc79c', color: '#ff0000' });
  });

  it('行を挿入した後の先見せでも、範囲と式がずれる', async () => {
    const { wb } = await readXlsx('cond.xlsx', bytes);
    const v = viewOf(shiftWorkbook(wb, { sheet: wb.sheets[0].name, axis: 'row', at: 1, n: 2 }));
    expect(v.look(7, 4)?.style.strike).toBe(true);
    expect(v.look(6, 4)?.style.strike).toBeUndefined();
    expect(v.look(1, 1)).toBeUndefined();
  });
});

async function part(b: Uint8Array, name: string) {
  return (await JSZip.loadAsync(b)).file(name)!.async('string');
}
/** シートの条件付き書式（番号の付け替わる dxfId は除く） */
async function rules(b: Uint8Array) {
  const xml = await part(b, 'xl/worksheets/sheet1.xml');
  const main = [...xml.matchAll(/<conditionalFormatting\b[\s\S]*?<\/conditionalFormatting>/g)].map((m) => m[0].replace(/ dxfId="\d+"/g, ''));
  const ext = /<x14:conditionalFormattings>[\s\S]*?<\/x14:conditionalFormattings>/.exec(xml)?.[0];
  expect(main).toHaveLength(5);
  expect(ext).toBeDefined();
  return [...main, ext];
}
