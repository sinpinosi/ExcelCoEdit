/** 表示形式・合計・関数の候補・貼り付けの形・右クリックの道具の画面テスト（売上シート：A 品名、B 単価、C 数量、D =B*C） */
import { type Page, expect, test } from '@playwright/test';
import { FILE, cell, makeXlsx, setupFolder } from './helpers';

// ボタンが「…」に畳まれない幅
test.use({ viewport: { width: 1500, height: 650 } });
const MODES = ['save', 'realtime'] as const;
async function open(page: Page, mode: 'save' | 'realtime') {
  await page.goto('/coedit.html');
  const folder = 'tool-' + Math.random().toString(36).slice(2, 8);
  await setupFolder(page, folder, await makeXlsx());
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
const bar = (page: Page) => t(page, 'formula-bar');
async function enter(page: Page, a: string, text: string) {
  await cell(page, a).click();
  await page.keyboard.type(text);
  await page.keyboard.press('Enter');
}
async function clip(page: Page, kind: 'copy' | 'cut') {
  return page.evaluate((kind) => {
    const dt = new DataTransfer();
    document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent(kind, { clipboardData: dt, bubbles: true, cancelable: true }));
    return dt.getData('text/plain');
  }, kind);
}
async function paste(page: Page, text: string) {
  await page.evaluate((text) => {
    const dt = new DataTransfer();
    dt.setData('text/plain', text);
    document.querySelector('[data-test=grid]')!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }, text);
}
async function menu(page: Page, a: string, id: string) {
  await cell(page, a).click({ button: 'right' });
  await t(page, `menu-${id}`).click();
}
async function drag(page: Page, a: string, b: string) {
  await cell(page, a).click();
  await cell(page, b).click({ modifiers: ['Shift'] });
}

for (const mode of MODES) {
  test(`[${mode}] 表示形式：一覧・桁・Ctrl+1 と、文字列にしたセルの 001`, async ({ page }) => {
    await open(page, mode);
    await enter(page, 'F1', '1234.5');
    await cell(page, 'F1').click();
    await t(page, 'fmt-comma').click();
    await expect(cell(page, 'F1')).toHaveText('1,235');
    await t(page, 'fmt-dec-up').click();
    await expect(cell(page, 'F1')).toHaveText('1,234.5');
    await expect(bar(page)).toHaveValue('1234.5');
    await page.keyboard.press('Control+Shift+Digit5');
    await expect(cell(page, 'F1')).toHaveText('123450%');
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'F1')).toHaveText('1,234.5');
    await page.keyboard.press('Control+1');
    await t(page, 'fd-fmt').fill('0.0"円"');
    await expect(t(page, 'fd-preview')).toHaveText('1234.5円');
    await t(page, 'fd-indent').fill('2');
    await t(page, 'tool-ok').click();
    await expect(cell(page, 'F1')).toHaveText('1234.5円');
    await expect(cell(page, 'F1')).toHaveCSS('padding-left', '22px');
    await cell(page, 'G1').click();
    await t(page, 'fmt-num').selectOption('@');
    await enter(page, 'G1', '001');
    await expect(cell(page, 'G1')).toHaveText('001');
  });

  test(`[${mode}] 合計の表示・オートSUM・Ctrl+Enter`, async ({ page }) => {
    await open(page, mode);
    await enter(page, 'F1', '10');
    await enter(page, 'F2', '20');
    await enter(page, 'F3', '60');
    await drag(page, 'F1', 'F3');
    await expect(t(page, 'sums')).toContainText('平均: 30');
    await expect(t(page, 'sums')).toContainText('合計: 90');
    await cell(page, 'F4').click();
    await expect(t(page, 'sums')).toHaveText('');
    await page.keyboard.press('Alt+=');
    await expect(t(page, 'cell-input')).toHaveValue('=SUM(F1:F3)');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'F4')).toHaveText('90');
    await drag(page, 'G1', 'G3');
    await page.keyboard.type('=F1*2');
    await page.keyboard.press('Control+Enter');
    await expect(cell(page, 'G3')).toHaveText('120');
    await cell(page, 'G2').click();
    await expect(bar(page)).toHaveValue('=F2*2');
  });

  test(`[${mode}] 関数の候補・引数の説明・F4・矢印での確定`, async ({ page }) => {
    await open(page, mode);
    await cell(page, 'F1').click();
    await page.keyboard.type('=vlo');
    await expect(t(page, 'fn-item').first()).toContainText('VLOOKUP');
    await page.keyboard.press('Tab');
    await expect(t(page, 'cell-input')).toHaveValue('=VLOOKUP(');
    await expect(t(page, 'fn-args')).toBeVisible();
    await page.keyboard.press('Escape');
    await page.keyboard.type('=B2');
    await page.keyboard.press('F4');
    await expect(t(page, 'cell-input')).toHaveValue('=$B$2');
    await page.keyboard.press('F4');
    await expect(t(page, 'cell-input')).toHaveValue('=B$2');
    await page.keyboard.press('Enter');
    await expect(t(page, 'fn-tip')).toBeHidden();
    await cell(page, 'G1').click();
    await page.keyboard.type('7');
    await page.keyboard.press('ArrowRight');
    await expect(t(page, 'addr')).toHaveText('H1');
    await expect(cell(page, 'G1')).toHaveText('7');
  });

  test(`[${mode}] 切り取って貼ると、数式の参照がついてくる`, async ({ page }) => {
    await open(page, mode);
    const d2 = await cell(page, 'D2').textContent();
    await drag(page, 'B2', 'B3');
    const text = await clip(page, 'cut');
    await expect(page.locator('.clip-box.cut')).toHaveCount(1);
    await cell(page, 'F5').click();
    await paste(page, text);
    await expect(cell(page, 'B2')).toHaveText('');
    await expect(page.locator('.clip-box')).toHaveCount(0);
    await cell(page, 'D2').click();
    await expect(bar(page)).toHaveValue('=F5*C2');
    await expect(cell(page, 'D2')).toHaveText(d2!);
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'F5')).toHaveText('');
    await cell(page, 'D2').click();
    await expect(bar(page)).toHaveValue('=B2*C2');
  });

  test(`[${mode}] 値だけ・行と列の入れ替えの貼り付け`, async ({ page }) => {
    await open(page, mode);
    await drag(page, 'D2', 'D3');
    const want = [await cell(page, 'D2').textContent(), await cell(page, 'D3').textContent()];
    await clip(page, 'copy');
    await menu(page, 'F1', 'paste-values');
    await expect(cell(page, 'F2')).toHaveText(want[1]!);
    await expect(bar(page)).toHaveValue(want[0]!);
    await menu(page, 'F5', 'paste-transpose');
    await expect(cell(page, 'G5')).toHaveText(want[1]!);
    await expect(cell(page, 'F6')).toHaveText('');
  });

  test(`[${mode}] セルの中の改行・番地への移動・重複の削除・区切り位置・リンク`, async ({ page }) => {
    await open(page, mode);
    await cell(page, 'F1').click();
    await page.keyboard.type('up');
    await page.keyboard.press('Alt+Enter');
    await page.keyboard.type('down');
    await page.keyboard.press('Enter');
    await expect.poll(() => cell(page, 'F1').evaluate((e) => (e as HTMLElement).textContent)).toBe('up\ndown');
    await expect.poll(async () => (await cell(page, 'F1').boundingBox())!.height).toBeGreaterThan(30);
    // F2 で開いてそのまま確定しても改行が残る
    await cell(page, 'F1').click();
    await page.keyboard.press('F2');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'F1')).toHaveText(/up\s+down/);

    await t(page, 'addr').click();
    await t(page, 'addr-input').fill('H2:H5');
    await page.keyboard.press('Enter');
    await expect(t(page, 'addr')).toHaveText('H2');
    for (const v of ['a,1', 'b,2', 'a,1', 'c,3']) {
      await page.keyboard.type(v);
      await page.keyboard.press('Enter');
    }
    await expect(cell(page, 'H5')).toHaveText('c,3');
    await cell(page, 'H3').click({ button: 'right' });
    await t(page, 'menu-dedupe').click();
    await t(page, 'dup-header').uncheck();
    await t(page, 'tool-ok').click();
    await expect(cell(page, 'H4')).toHaveText('c,3');
    await expect(cell(page, 'H5')).toHaveText('');
    await drag(page, 'H2', 'H4');
    await cell(page, 'H3').click({ button: 'right' });
    await t(page, 'menu-split').click();
    await t(page, 'tool-ok').click();
    await expect(cell(page, 'H4')).toHaveText('c');
    await expect(cell(page, 'I4')).toHaveText('3');

    await cell(page, 'J1').click();
    await page.keyboard.press('Control+k');
    await t(page, 'link-url').fill('https://example.com/');
    await t(page, 'link-text').fill('例');
    await t(page, 'tool-ok').click();
    await expect(cell(page, 'J1')).toHaveText('例');
  });
}
