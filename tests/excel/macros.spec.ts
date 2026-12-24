/**
 * マクロ付きブック（.xlsm）の互換チェック。
 * VBA・ボタン・メモのあるブックを Excel で作り（make-macro-base.mjs → make-macro-source.ps1）、ツールで編集・保存した後に
 * Excel で開いて、マクロが動くか・コード名とボタンが変わらないかを比べる（dump-macros.ps1）
 */
import { expect, test } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

/** テストを1件ずつ同時に流すときは、COMPAT_DIR で置き場を分ける（元ファイルの作成で同じ名前の一時ファイルを使うため） */
const DIR = process.env.COMPAT_DIR ?? 'tests/output/excel-compat';
const FILE = 'マクロ.xlsm';
const ps = (script: string, ...args: string[]) =>
  execFileSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', `scripts/excel-compat/${script}`, ...args], { encoding: 'utf8', timeout: 60_000 });
const dump = (name: string) => {
  ps('dump-macros.ps1', '-Path', join(DIR, `${name}.xlsm`), '-Out', join(DIR, `${name}.json`));
  return JSON.parse(readFileSync(join(DIR, `${name}.json`), 'utf8'));
};

test('マクロ付きのブックをツールで編集・保存しても、Excel でマクロとボタンが動く', async ({ page }) => {
  mkdirSync(DIR, { recursive: true });
  const src = join(DIR, 'macro-source.xlsm');
  execFileSync('node', ['scripts/excel-compat/make-macro-base.mjs', join(DIR, 'macro-base.xlsm')]);
  ps('make-macro-source.ps1', '-Base', join(DIR, 'macro-base.xlsm'), '-Out', src);
  const before = dump('macro-source');
  expect(before).toMatchObject({ open: true, vba: true, udf: '6', twice: 42, hello: 'clicked', whoAmI: '操作' });
  expect(before.controls).toHaveLength(6);
  expect(before.names).toHaveLength(3);
  expect(before.headers).toHaveLength(1);
  expect(before.headers[0]).not.toContain(':0x0');

  await page.goto('/coedit.html');
  const folder = 'compat-macro-' + Date.now();
  await page.evaluate(
    async ({ folder, b64, file }) => {
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle(folder, { create: true });
      const w = await (await dir.getFileHandle(file, { create: true })).createWritable();
      await w.write(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
      await w.close();
      await (window as any).coeditTest.openFolder(dir, file, '確認', { mode: 'save', autosaveMinutes: 0 });
    },
    { folder, b64: readFileSync(src).toString('base64'), file: FILE },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();
  // 読み取り専用にならず、マクロが止められうることを知らせる（閉じたら出ない）
  const banner = page.locator('[data-test=banner]');
  await expect(banner).toContainText('マクロ付きのファイル');
  await expect(banner).not.toContainText('読み取り専用');
  await page.locator('[data-test=macro-note-ok]').click();
  await expect(banner).toBeHidden();

  // チェックボックスのリンク先（D1）は切り取って動かせない
  const go = async (a: string) => {
    await page.locator('[data-test=addr]').click();
    await page.locator('[data-test=addr-input]').fill(a);
    await page.keyboard.press('Enter');
  };
  await go('D1');
  await page.keyboard.press('Control+x');
  await go('H5');
  await page.keyboard.press('Control+v');
  await expect(page.locator('body')).toContainText('シート「操作」のボタンなどが指すセルが含まれている');
  await page.keyboard.press('Escape');

  const res = await page.evaluate(async () => {
    const s = (window as any).coeditTest.session;
    // ボタンが指す「一覧」の上に2行足す。ボタンのあるシートでは断る
    const ok = await s.structure({ sheet: '一覧', axis: 'row', at: 1, n: 2 });
    const ng = await s.structure({ sheet: '操作', axis: 'row', at: 1, n: 1 });
    await s.commitMany([
      { pos: { sheet: '操作', row: 1, col: 2 }, input: '10' },
      { pos: { sheet: '操作', row: 1, col: 4 }, input: 'FALSE' }, // チェックボックスのリンク先
      { pos: { sheet: 'メモとボタン', row: 2, col: 1 }, input: '追加' },
    ]);
    return { ok, ng, save: await s.save() };
  });
  expect(res.ok.ok, JSON.stringify(res.ok)).toBe(true);
  expect(res.ng.ok).toBe(false);
  expect(res.save.ok, JSON.stringify(res.save)).toBe(true);
  const b64 = await page.evaluate(
    async ({ folder, file }) => {
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle(folder);
      const bytes = new Uint8Array(await (await (await dir.getFileHandle(file)).getFile()).arrayBuffer());
      let s = '';
      for (const x of bytes) s += String.fromCharCode(x);
      return btoa(s);
    },
    { folder, file: FILE },
  );
  writeFileSync(join(DIR, 'macro-saved.xlsm'), Buffer.from(b64, 'base64'));
  const after = dump('macro-saved');

  // 変わるのは、変えた値（B1 → 計算結果、D1 → チェック）と、行の挿入でずれる参照だけ
  const want = structuredClone(before);
  want.udf = '20';
  want.controls.find((c: any) => c.name === 'チェック1').value = -4146; // xlOff
  Object.assign(want.controls.find((c: any) => c.name === '選択1'), { link: '一覧!$C$5', list: '一覧!$A$4:$A$6' });
  want.names = ['隠し:=一覧!$A$3:False', '可変範囲:=OFFSET(一覧!$A$4,0,0,3,1):True', '税率:=0.1:True'];
  after.names.sort();
  want.names.sort();
  expect(after).toEqual(want);
});
