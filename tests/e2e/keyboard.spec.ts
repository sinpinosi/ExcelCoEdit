/**
 * キー操作の画面テスト。入力を確定・取り消した後も、表にフォーカスが残ってセル移動が続くこと。
 * （入力欄を隠すとフォーカスが body に移り、次の Enter・矢印キーがページのスクロールになっていた）
 */
import { type Page, expect, test } from '@playwright/test';
import { FILE, cell, makeXlsx, setupFolder } from './helpers';

async function open(page: Page) {
  await page.goto('/coedit.html');
  const folder = 'key-' + Math.random().toString(36).slice(2, 8);
  await setupFolder(page, folder, await makeXlsx());
  await page.evaluate(
    async ({ folder, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      await (window as any).coeditTest.openFolder(dir, file, 'Aさん', { mode: 'save' });
    },
    { folder, file: FILE },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();
}

const addr = (page: Page) => page.locator('.addr');

test('入力して Enter の後も、Enter と矢印キーでセルを移動できる', async ({ page }) => {
  await open(page);
  await cell(page, 'B2').click();
  await page.keyboard.type('5');
  await page.keyboard.press('Enter');
  await expect(addr(page)).toHaveText('B3');
  await expect(page.locator('[data-test=grid]')).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(addr(page)).toHaveText('B4');
  await page.keyboard.press('ArrowDown');
  await expect(addr(page)).toHaveText('B5');
  // 続けて入力もできる
  await page.keyboard.type('6');
  await page.keyboard.press('Enter');
  await expect(addr(page)).toHaveText('B6');
  await expect(cell(page, 'B5')).toHaveText('6');
});

test('Tab で確定・Esc で取り消した後も、表のキー操作が続く', async ({ page }) => {
  await open(page);
  await cell(page, 'B2').click();
  await page.keyboard.type('7');
  await page.keyboard.press('Tab');
  await expect(addr(page)).toHaveText('C2');
  await page.keyboard.press('Enter');
  await expect(addr(page)).toHaveText('C3');
  await page.keyboard.type('8');
  await page.keyboard.press('Escape');
  await expect(page.locator('[data-test=grid]')).toBeFocused();
  await page.keyboard.press('ArrowRight');
  await expect(addr(page)).toHaveText('D3');
});
