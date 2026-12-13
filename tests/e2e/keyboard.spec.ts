/**
 * キー操作の画面テスト。入力を確定・取り消した後も、表にフォーカスが残ってセル移動が続くこと。
 * （入力欄を隠すとフォーカスが body に移り、次の Enter・矢印キーがページのスクロールになっていた）
 */
import { type Page, expect, test } from '@playwright/test';
import { FILE, cell, makeXlsx, setupFolder } from './helpers';

async function open(page: Page, mode: 'save' | 'realtime' = 'save') {
  await page.goto('/coedit.html');
  const folder = 'key-' + Math.random().toString(36).slice(2, 8);
  await setupFolder(page, folder, await makeXlsx());
  await page.evaluate(
    async ({ folder, file, mode }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      await (window as any).coeditTest.openFolder(dir, file, 'Aさん', { mode });
    },
    { folder, file: FILE, mode },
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

test('Ctrl+矢印でデータの端・次のデータ・シートの端へ飛ぶ', async ({ page }) => {
  // 売上シートは A1:D4。B4・C4 は空
  await open(page);
  await cell(page, 'A1').click();
  await page.keyboard.press('Control+ArrowDown');
  await expect(addr(page)).toHaveText('A4');
  await page.keyboard.press('Control+ArrowDown');
  await expect(addr(page)).toHaveText('A1048576');
  await page.keyboard.press('Control+ArrowUp');
  await expect(addr(page)).toHaveText('A4');
  await page.keyboard.press('Control+ArrowRight');
  await expect(addr(page)).toHaveText('D4');
  await page.keyboard.press('Control+ArrowRight');
  await expect(addr(page)).toHaveText('XFD4');
  await page.keyboard.press('Control+Home');
  await expect(addr(page)).toHaveText('A1');
  await page.keyboard.press('Control+End');
  await expect(addr(page)).toHaveText('D4');
  await cell(page, 'B2').click();
  await page.keyboard.press('Control+ArrowDown');
  await expect(addr(page)).toHaveText('B3');
});

test('矢印キーでセルを移っても、セルの要素を作り直さない', async ({ page }) => {
  // 作り直すと Windows の Chrome でアクセシビリティ通知が要素の数だけ出て、矢印キーが重くなる
  await open(page);
  await cell(page, 'A1').click();
  await page.evaluate(() => {
    const w = window as unknown as { __seen: Map<string, Element> };
    w.__seen = new Map([...document.querySelectorAll('[data-addr]')].map((e) => [e.getAttribute('data-addr')!, e]));
  });
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowRight');
  await expect(addr(page)).toHaveText('B2');
  const replaced = await page.evaluate(() => {
    const w = window as unknown as { __seen: Map<string, Element> };
    return [...w.__seen].filter(([a, e]) => document.querySelector(`[data-addr="${a}"]`) !== e).length;
  });
  expect(replaced).toBe(0);
  await expect(page.locator('.my-sel')).toHaveCount(1);
  await expect(page.locator('.ch.on')).toHaveText('B');
  await expect(page.locator('.rh.on')).toHaveText('2');
});

test('realtime で入力して Enter を押すと、重なりの確認を待たずにすぐセルに出る', async ({ page }) => {
  await open(page, 'realtime');
  await cell(page, 'B2').click();
  await page.keyboard.type('42');
  await page.keyboard.press('Enter');
  // 確認（約1.5秒）の前に、確認待ちの印付きで出る
  await expect(cell(page, 'B2')).toHaveText('42', { timeout: 300 });
  await expect(cell(page, 'B2')).toHaveClass(/typed/, { timeout: 300 });
  // 確認が済むと印が消え、値は残る
  await expect(cell(page, 'B2')).not.toHaveClass(/typed/, { timeout: 5000 });
  await expect(cell(page, 'B2')).toHaveText('42');
});
