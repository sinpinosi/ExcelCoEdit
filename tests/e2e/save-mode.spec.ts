/**
 * save 方式（保存時に競合を確認）の画面テスト。
 * 2つのページで同じ .xlsx を開き、同じセルと別のセルを変えて、後から保存した側でマージ画面を出す。
 */
import { type Browser, type Page, expect, test } from '@playwright/test';
import { mkdirSync } from 'node:fs';
import { FILE, SHOTS, cell, checkXlsx, makeXlsx, readXlsxB64, setupFolder, typeInto } from './helpers';

let browser: Browser;
let a: Page;
let b: Page;
let folder: string;

async function joinSave(page: Page, name: string) {
  await page.evaluate(
    async ({ folder, name, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      await (window as any).coeditTest.openFolder(dir, file, name, { mode: 'save', autosaveMinutes: 0 });
    },
    { folder, name, file: FILE },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();
}

test.beforeAll(async ({ browser: br }) => {
  browser = br;
  mkdirSync(SHOTS, { recursive: true });
});

test.beforeEach(async ({ baseURL }) => {
  const ctx = await browser.newContext({ baseURL, viewport: { width: 1100, height: 650 }, locale: 'ja-JP' });
  a = await ctx.newPage();
  b = await ctx.newPage();
  await a.goto('/coedit.html');
  await b.goto('/coedit.html');
  folder = 'share-' + Math.random().toString(36).slice(2, 8);
  await setupFolder(a, folder, await makeXlsx());
  await joinSave(a, 'Aさん');
  await joinSave(b, 'Bさん');
});

test.afterEach(async () => {
  await a.context().close();
});

test('保存するまで相手には届かず、参加者も出ない', async () => {
  await typeInto(a, 'C2', '7');
  await expect(cell(a, 'D2')).toHaveText('840');
  await expect(a.locator('[data-test=status]')).toHaveText('未保存の変更 1 個');
  await b.waitForTimeout(2000);
  await expect(cell(b, 'C2')).toHaveText('3');
  await expect(a.locator('[data-test=peer]')).toHaveCount(0);
});

test('同じセルがぶつかったらマージ画面で選び、別のセルの変更は両方残る', async () => {
  // A が C2 を変えて Ctrl+S
  await typeInto(a, 'C2', '7');
  await a.keyboard.press('Control+s');
  await expect(a.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
  await expect(a.locator('[data-test=status]')).toHaveText('保存済み');

  // B は C2（ぶつかる）と C3（ぶつからない）を変えて Ctrl+S
  await typeInto(b, 'C2', '9');
  await typeInto(b, 'C3', '100');
  await expect(b.locator('[data-test=status]')).toHaveText('未保存の変更 2 個');
  await b.keyboard.press('Control+s');
  const dlg = b.locator('[data-test=merge-dialog]');
  await expect(dlg).toBeVisible({ timeout: 10000 });
  await expect(dlg.locator('tbody tr')).toHaveCount(1);
  await expect(dlg.locator('tbody tr')).toContainText('売上!C2');
  await expect(dlg.locator('tbody tr')).toContainText('9');
  await expect(dlg.locator('tbody tr')).toContainText('7');
  await b.screenshot({ path: `${SHOTS}/6_保存時のマージ画面.png` });

  // 自分（9）を選んで保存
  await dlg.locator('[data-test=merge-ok]').click();
  await expect(dlg).toBeHidden();
  await expect(b.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
  await expect(b.locator('[data-test=status]')).toHaveText('保存済み');
  await expect(cell(b, 'D4')).toHaveText(String(120 * 9 + 80 * 100));

  const x = checkXlsx(await readXlsxB64(b, folder));
  expect(x.C2).toBe(9);
  expect(x.D4.result).toBe(120 * 9 + 80 * 100);

  // A は何もせず Ctrl+S で、B の保存を読み込む
  await a.keyboard.press('Control+s');
  await expect(a.locator('[data-test=toast]')).toContainText('他の人の変更', { timeout: 10000 });
  await expect(cell(a, 'C2')).toHaveText('9');
  await expect(cell(a, 'C3')).toHaveText('100');
});

test('マージ画面で「やめる」と何も書かず、バナーで知らせる', async () => {
  await typeInto(a, 'C2', '7');
  await a.keyboard.press('Control+s');
  await expect(a.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });

  await typeInto(b, 'C2', '9');
  await b.keyboard.press('Control+s');
  const dlg = b.locator('[data-test=merge-dialog]');
  await expect(dlg).toBeVisible({ timeout: 10000 });
  await b.keyboard.press('Escape');
  await expect(dlg).toBeHidden();
  await expect(b.locator('[data-test=toast]')).toContainText('保存をやめました');
  await expect(b.locator('[data-test=banner]')).toBeVisible();
  await expect(cell(b, 'C2')).toHaveText('9');
  expect(checkXlsx(await readXlsxB64(b, folder)).C2).toBe(7);
});

test('行を挿入すると、他の人の未保存の変更は保存のときに新しい位置へ移る', async () => {
  await typeInto(b, 'C2', '7');
  await a.locator('.grid-layer .rh', { hasText: /^1$/ }).click({ button: 'right' });
  await a.locator('[data-test=head-item]', { hasText: '上に 1 行挿入' }).click();
  await expect(a.locator('[data-test=toast]')).toContainText('行を挿入しました', { timeout: 10000 });
  await expect(cell(a, 'A2')).toHaveText('商品');
  await b.keyboard.press('Control+s');
  await expect(b.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
  await expect(cell(b, 'C3')).toHaveText('7');
  await expect(cell(b, 'A2')).toHaveText('商品');
  const got = checkXlsx(await readXlsxB64(a, folder));
  expect(got.cells.A1).toBeNull();
  expect(got.cells.A2).toBe('商品');
  expect(got.cells.C3).toBe(7);
});

test('行を選んで Ctrl + ＋ で挿入、Ctrl + − で削除できる。結果はすぐ出て、待たずに入力でき、削除は Ctrl + Z で戻せる', async () => {
  await a.locator('.grid-layer .rh', { hasText: /^1$/ }).click();
  await a.keyboard.press('Control+NumpadAdd');
  // 書き終わるのを待たずに画面に出て、そのまま入力できる
  await expect(cell(a, 'A2')).toHaveText('商品', { timeout: 1000 });
  await typeInto(a, 'C1', '5');
  await expect(a.locator('[data-test=toast]')).toContainText('行を挿入しました', { timeout: 10000 });
  await expect(cell(a, 'C1')).toHaveText('5');
  await expect(cell(a, 'A2')).toHaveText('商品');
  // 「商品」の行を消して、元に戻す
  await a.locator('.grid-layer .rh', { hasText: /^2$/ }).click();
  a.once('dialog', (d) => void d.accept());
  await a.keyboard.press('Control+Minus');
  await expect(cell(a, 'A2')).not.toHaveText('商品', { timeout: 1000 });
  await expect(a.locator('[data-test=toast]')).toContainText('行を削除しました', { timeout: 10000 });
  await a.keyboard.press('Control+z');
  await expect(cell(a, 'A2')).toHaveText('商品', { timeout: 1000 });
  await expect(a.locator('[data-test=status]')).not.toContainText('挿入・削除しています', { timeout: 10000 });
  await a.keyboard.press('Control+s');
  await expect(a.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
  const got = checkXlsx(await readXlsxB64(a, folder));
  expect(got.cells.A2).toBe('商品');
  expect(got.cells.C1).toBe(5);
  // セルだけを選んでいるときは何もしない（ブラウザの縮小のまま）
  await cell(a, 'B3').click();
  await a.keyboard.press('Control+Minus');
  await expect(cell(a, 'A2')).toHaveText('商品');
});
