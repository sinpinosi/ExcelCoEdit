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

/* ---------- 範囲選択（2方式とも） ---------- */

/** 表にコピー・貼り付けのイベントを送る（本物のクリップボードを使わない） */
async function copyText(page: Page): Promise<string> {
  return page.evaluate(() => {
    const dt = new DataTransfer();
    document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent('copy', { clipboardData: dt, bubbles: true, cancelable: true }));
    return dt.getData('text/plain');
  });
}
async function pasteText(page: Page, text: string) {
  await page.evaluate((text) => {
    const dt = new DataTransfer();
    dt.setData('text/plain', text);
    document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }, text);
}

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] Shift+矢印で範囲を選び、Delete でまとめて消す`, async ({ page }) => {
    await open(page, mode);
    await cell(page, 'B2').click();
    await page.keyboard.press('Shift+ArrowDown');
    await page.keyboard.press('Shift+ArrowRight');
    await expect(page.locator('.my-range')).toHaveCount(1);
    await expect(page.locator('.ch.on')).toHaveText(['B', 'C']);
    await expect(page.locator('.rh.on')).toHaveText(['2', '3']);
    await page.keyboard.press('Delete');
    for (const a of ['B2', 'C2', 'B3', 'C3']) await expect(cell(page, a)).toHaveText('');
    await expect(cell(page, 'D2')).toHaveText('0');
    await expect(cell(page, 'A2')).toHaveText('りんご');
    // 範囲の中で Enter を押すと範囲の中を回る
    await page.keyboard.press('Enter');
    await expect(addr(page)).toHaveText('B3');
    await page.keyboard.press('Enter');
    await expect(addr(page)).toHaveText('C2');
    // 矢印キーで範囲が外れる
    await page.keyboard.press('ArrowDown');
    await expect(page.locator('.my-range')).toHaveCount(0);
  });

  test(`[${mode}] 範囲を選んだまま入力して Enter を押すと、範囲の中を回る`, async ({ page }) => {
    await open(page, mode);
    await cell(page, 'F2').click();
    await cell(page, 'G3').click({ modifiers: ['Shift'] });
    for (const v of ['1', '2', '3']) {
      await page.keyboard.type(v);
      await page.keyboard.press('Enter');
    }
    await expect(addr(page)).toHaveText('G3');
    await expect(page.locator('.my-range')).toHaveCount(1);
    await expect(cell(page, 'F2')).toHaveText('1');
    await expect(cell(page, 'F3')).toHaveText('2');
    await expect(cell(page, 'G2')).toHaveText('3');
  });

  test(`[${mode}] 列見出しのクリックで列を選び、値のある所までコピーする`, async ({ page }) => {
    await open(page, mode);
    await page.locator('.ch', { hasText: /^B$/ }).click();
    await expect(page.locator('.my-range')).toHaveCount(1);
    expect(await copyText(page)).toBe('単価\r\n120\r\n80\r\n\r\n');
    await cell(page, 'A1').click();
    await page.keyboard.press('Shift+ArrowRight');
    expect(await copyText(page)).toBe('商品\t単価\r\n');
    // 1セルだけなら改行を付けない
    await cell(page, 'A2').click();
    expect(await copyText(page)).toBe('りんご');
    // 選んだ範囲が空でも、範囲の大きさのままコピーする（貼り付け先を空白で上書きできる）
    await cell(page, 'F6').click();
    await cell(page, 'G7').click({ modifiers: ['Shift'] });
    expect(await copyText(page)).toBe('\t\r\n\t\r\n');
  });

  test(`[${mode}] 貼り付けは左上から置き、値1つなら選んだ範囲を埋める`, async ({ page }) => {
    await open(page, mode);
    await cell(page, 'A6').click();
    await pasteText(page, 'x\ty\r\n1\t2\r\n');
    await expect(cell(page, 'A6')).toHaveText('x');
    await expect(cell(page, 'B6')).toHaveText('y');
    await expect(cell(page, 'A7')).toHaveText('1');
    await expect(cell(page, 'B7')).toHaveText('2');
    // 貼った範囲が選ばれている
    await expect(page.locator('.rh.on')).toHaveText(['6', '7']);
    await cell(page, 'A9').click();
    await cell(page, 'B10').click({ modifiers: ['Shift'] });
    await pasteText(page, 'z');
    for (const a of ['A9', 'B9', 'A10', 'B10']) await expect(cell(page, a)).toHaveText('z');
    await expect(cell(page, 'C9')).toHaveText('');
  });
}

/* ---------- 元に戻す・やり直す（2方式とも） ---------- */

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] Ctrl+Z で入力・Delete・貼り付けを1操作ずつ戻し、Ctrl+Y でやり直す`, async ({ page }) => {
    await open(page, mode);
    await cell(page, 'C2').click();
    await page.keyboard.type('10');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'D2')).toHaveText('1200');
    // 範囲の Delete
    await cell(page, 'B2').click();
    await cell(page, 'C3').click({ modifiers: ['Shift'] });
    await page.keyboard.press('Delete');
    await expect(cell(page, 'B3')).toHaveText('');
    // 貼り付け
    await cell(page, 'A6').click();
    await pasteText(page, 'x\ty\r\n');
    await expect(cell(page, 'B6')).toHaveText('y');

    await page.keyboard.press('Control+z');
    await expect(cell(page, 'A6')).toHaveText('');
    await expect(cell(page, 'B6')).toHaveText('');
    await page.keyboard.press('Control+z');
    // Delete を戻すと、消した範囲が選ばれて値が戻る
    await expect(cell(page, 'B2')).toHaveText('120');
    await expect(cell(page, 'C3')).toHaveText('5');
    await expect(page.locator('.rh.on')).toHaveText(['2', '3']);
    await expect(cell(page, 'C2')).toHaveText('10');
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'C2')).toHaveText('3');
    await expect(cell(page, 'D2')).toHaveText('360');
    await page.keyboard.press('Control+z');
    await expect(page.locator('[data-test=toast]')).toHaveText('元に戻す操作はありません');

    await page.keyboard.press('Control+y');
    await expect(cell(page, 'C2')).toHaveText('10');
    await page.keyboard.press('Control+Shift+z');
    await expect(cell(page, 'B2')).toHaveText('');
    // 新しい操作をすると、やり直しの記録は消える
    await cell(page, 'E1').click();
    await page.keyboard.type('memo');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'E1')).toHaveText('memo');
    await page.keyboard.press('Control+y');
    await expect(page.locator('[data-test=toast]')).toHaveText('やり直す操作はありません');
    await expect(cell(page, 'A6')).toHaveText('');
  });
}
