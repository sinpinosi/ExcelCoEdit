/** 枠の固定・隠した行と列・条件付き書式・メモ・リンク・切り取りの画面テスト */
import { type Page, expect, test } from '@playwright/test';
import { FILE, SHOTS, cell, makeXlsx, setupFolder } from './helpers';

// ボタンが「…」に畳まれない幅
test.use({ viewport: { width: 1500, height: 650 } });
async function open(page: Page, mode: string) {
  await page.goto('/coedit.html');
  const folder = 'view-' + Math.random().toString(36).slice(2, 8);
  await setupFolder(page, folder, await makeXlsx('views'));
  await page.evaluate(
    async ({ folder, file, mode }) => {
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle(folder);
      await (window as any).coeditTest.openFolder(dir, file, 'Aさん', { mode });
    },
    { folder, file: FILE, mode },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();
}
const t = (page: Page, name: string) => page.locator(`[data-test=${name}]`);
const active = (page: Page) => page.evaluate(() => { const s = (window as any).coeditTest.editor.sel; return [s.row, s.col]; });
const scroll = (page: Page, top: number, left: number) => page.evaluate(([a, b]) => { const g = document.querySelector('[data-test=grid]')!; g.scrollTop = a; g.scrollLeft = b; }, [top, left]);

for (const mode of ['save', 'realtime']) {
  test(`[${mode}] 枠の固定：スクロールしても先頭が残り、クリック・入力・矢印の位置が合う`, async ({ page }) => {
    await open(page, mode);
    const grid = (await t(page, 'grid').boundingBox())!;
    await scroll(page, 600, 500);
    await expect(cell(page, 'A1')).toBeInViewport();
    const a1 = (await cell(page, 'A1').boundingBox())!;
    expect(Math.round(a1.x - grid.x)).toBe(46);
    expect(Math.round(a1.y - grid.y)).toBe(22);
    await page.screenshot({ path: `${SHOTS}/freeze-${mode}.png` });
    // 固定した行のセルは、横のスクロールに合わせて動く
    const h = (await cell(page, 'J1').boundingBox())!;
    const v = (await cell(page, 'J30').boundingBox())!;
    expect(h.x).toBe(v.x);
    await cell(page, 'A30').click();
    expect(await active(page)).toEqual([30, 1]);
    await cell(page, 'J1').click();
    expect(await active(page)).toEqual([1, 10]);
    await page.keyboard.type('fixed');
    const box = (await t(page, 'cell-input').boundingBox())!;
    expect(Math.abs(box.x - h.x)).toBeLessThan(3);
    expect(Math.abs(box.y - h.y)).toBeLessThan(3);
    await page.keyboard.press('Enter');
    await expect(cell(page, 'J1')).toHaveText('fixed');
    // 固定した行から下へ動くと、その下の行が見える所まで戻る
    await expect(cell(page, 'J2')).toBeInViewport();
    expect(await active(page)).toEqual([2, 10]);
    // 解除して、別の所で固定し直す
    await t(page, 'fmt-freeze').click();
    await expect(page.locator('.pane')).toHaveCount(0);
    await scroll(page, 0, 0);
    await cell(page, 'C4').click();
    await t(page, 'fmt-freeze').click();
    await scroll(page, 900, 0);
    await expect(cell(page, 'B3')).toBeInViewport();
    await expect(cell(page, 'B4')).toHaveCount(0);
  });

  test(`[${mode}] 隠した行・列：出さず、矢印で飛ばし、見出しのメニューで出し入れする`, async ({ page }) => {
    await open(page, mode);
    await expect(cell(page, 'B4')).toBeVisible();
    await expect(cell(page, 'B5')).toHaveCount(0);
    await expect(cell(page, 'D2')).toHaveCount(0);
    await cell(page, 'C4').click();
    await page.keyboard.press('ArrowDown');
    expect(await active(page)).toEqual([6, 3]);
    await page.keyboard.press('ArrowRight');
    expect(await active(page)).toEqual([6, 5]);
    await page.keyboard.press('ArrowUp');
    expect(await active(page)).toEqual([4, 5]);
    const head = (n: string) => page.locator('.grid-layer .rh', { hasText: new RegExp(`^${n}$`) });
    await head('6').click({ button: 'right' });
    await t(page, 'head-item').filter({ hasText: '隠れた行を表示' }).click();
    await expect(cell(page, 'B5')).toHaveText('502');
    await head('7').click({ button: 'right' });
    await t(page, 'head-item').filter({ hasText: '行 7 を隠す' }).click();
    await expect(cell(page, 'B7')).toHaveCount(0);
    // 隠した行は、上に挿入してもずれず、消して戻してもまた隠れる
    await head('3').click({ button: 'right' });
    await t(page, 'head-item').filter({ hasText: '上に 1 行挿入' }).click();
    await expect(cell(page, 'B9')).toHaveText('802');
    await expect(cell(page, 'B8')).toHaveCount(0);
    page.on('dialog', (d) => d.accept());
    await cell(page, 'A7').click();
    await head('7').click();
    await head('9').click({ modifiers: ['Shift'] });
    await head('8').count().then((n) => expect(n).toBe(0));
    await page.keyboard.press('Control+-');
    await expect(cell(page, 'B7')).toHaveText('902');
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'B9')).toHaveText('802');
    await expect(cell(page, 'B8')).toHaveCount(0);
  });

  test(`[${mode}] 条件付き書式は値に合わせて変わり、メモとリンクが見える`, async ({ page }) => {
    await open(page, mode);
    const pink = 'rgb(255, 199, 206)';
    await expect(cell(page, 'C8')).toHaveCSS('background-color', pink);
    await expect(cell(page, 'C3')).not.toHaveCSS('background-color', pink);
    await expect(cell(page, 'E10')).toHaveCSS('background-image', /linear-gradient/);
    await cell(page, 'C3').click();
    await page.keyboard.type('999');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'C3')).toHaveCSS('background-color', pink);
    await expect(cell(page, 'B3')).toHaveClass(/note/);
    await expect(cell(page, 'B3')).toHaveAttribute('title', /確認してください/);
    await page.screenshot({ path: `${SHOTS}/cond-${mode}.png` });
    await expect(cell(page, 'B4')).toHaveAttribute('title', /6行目の説明/);
    await cell(page, 'B4').click({ modifiers: ['Control'] });
    expect(await active(page)).toEqual([6, 2]);
  });

  test(`[${mode}] 切り取った後に行を挿入したら、別のセルは動かさない。会計の桁と Ctrl+Enter の改行`, async ({ page }) => {
    await open(page, mode);
    await cell(page, 'B6').click();
    const text = await page.evaluate(() => {
      const dt = new DataTransfer();
      document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent('cut', { clipboardData: dt, bubbles: true, cancelable: true }));
      return dt.getData('text/plain');
    });
    await page.locator('.grid-layer .rh', { hasText: /^3$/ }).click({ button: 'right' });
    await t(page, 'head-item').filter({ hasText: '上に 1 行挿入' }).click();
    await expect(cell(page, 'B7')).toHaveText('602');
    await cell(page, 'G2').click();
    await page.evaluate((text) => {
      const dt = new DataTransfer();
      dt.setData('text/plain', text);
      document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    }, text);
    await expect(cell(page, 'G2')).toHaveText('602');
    await expect(cell(page, 'B7')).toHaveText('602');
    await cell(page, 'G8').click();
    await cell(page, 'G9').click({ modifiers: ['Shift'] });
    await page.keyboard.type('aa');
    await page.keyboard.press('Alt+Enter');
    await page.keyboard.type('bb');
    const before = (await cell(page, 'G9').boundingBox())!.height;
    await page.keyboard.press('Control+Enter');
    await expect.poll(async () => (await cell(page, 'G9').boundingBox())!.height).toBeGreaterThan(before + 5);
  });

  test(`[${mode}] 列全体が文字列なら、空のセルを写した先に打った 004 も文字のまま`, async ({ page }) => {
    await open(page, mode);
    // W3（空）を W4 へコピーしてから 004 と打つ
    await scroll(page, 0, 900);
    await cell(page, 'W3').click();
    const copied = await page.evaluate(() => {
      const dt = new DataTransfer();
      document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent('copy', { clipboardData: dt, bubbles: true, cancelable: true }));
      return dt.getData('text/plain');
    });
    await cell(page, 'W4').click();
    await page.evaluate((text) => {
      const dt = new DataTransfer();
      dt.setData('text/plain', text);
      document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    }, copied);
    await expect(cell(page, 'W4')).toHaveText('');
    await cell(page, 'W4').click();
    await page.keyboard.type('004');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'W4')).toHaveText('004');
    await expect.poll(() => page.evaluate(() => (window as any).coeditTest.session.workbook.sheets[0].get(4, 23))).toEqual({ v: '004', fmt: '@' });
  });
}
