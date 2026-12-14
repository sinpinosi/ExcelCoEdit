/**
 * キー操作の画面テスト。入力を確定・取り消した後も、表にフォーカスが残ってセル移動が続くこと。
 * （入力欄を隠すとフォーカスが body に移り、次の Enter・矢印キーがページのスクロールになっていた）
 */
import { type Page, expect, test } from '@playwright/test';
import { FILE, cell, checkXlsx, makeXlsx, readXlsxB64, setupFolder } from './helpers';

async function open(page: Page, mode: 'save' | 'realtime' = 'save') {
  await page.goto('/coedit.html');
  const folder = 'key-' + Math.random().toString(36).slice(2, 8);
  await setupFolder(page, folder, await makeXlsx());
  await join(page, folder, mode, 'Aさん');
  return folder;
}

/** 置いてあるフォルダのファイルを開く（2人目は goto の後にこれだけ呼ぶ） */
async function join(page: Page, folder: string, mode: 'save' | 'realtime', name: string) {
  await page.evaluate(
    async ({ folder, file, mode, name }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      await (window as any).coeditTest.openFolder(dir, file, name, { mode });
    },
    { folder, file: FILE, mode, name },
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

/* ---------- オートフィル・Ctrl+D・ツール内の貼り付け（2方式とも） ---------- */

async function enter(page: Page, a: string, v: string) {
  await cell(page, a).click();
  await page.keyboard.type(v);
  await page.keyboard.press('Enter');
  await expect(cell(page, a)).not.toHaveText('');
}
async function dragHandleTo(page: Page, a: string) {
  const h = (await page.locator('.fill-handle').boundingBox())!;
  const t = (await cell(page, a).boundingBox())!;
  await page.mouse.move(h.x + h.width / 2, h.y + h.height / 2);
  await page.mouse.down();
  await page.mouse.move(t.x + t.width / 2, t.y + t.height / 2, { steps: 5 });
  await expect(page.locator('.fill-preview')).toHaveCount(1);
  await page.mouse.up();
  await expect(page.locator('.fill-preview')).toHaveCount(0);
}
const bar = (page: Page) => page.locator('[data-test=formula-bar]');

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] ■のドラッグで連続データ、ダブルクリックで隣の列の所まで埋める`, async ({ page }) => {
    await open(page, mode);
    await enter(page, 'F1', '1');
    await enter(page, 'F2', '3');
    await cell(page, 'F1').click();
    await page.keyboard.press('Shift+ArrowDown');
    await dragHandleTo(page, 'F5');
    await expect(cell(page, 'F3')).toHaveText('5');
    await expect(cell(page, 'F5')).toHaveText('9');
    await expect(page.locator('.rh.on')).toHaveText(['1', '2', '3', '4', '5']);
    // 日付は1日ずつ
    await enter(page, 'G1', '2026/1/30');
    await cell(page, 'G1').click();
    await dragHandleTo(page, 'G3');
    await expect(cell(page, 'G3')).toHaveText(/2026\/2\/1|2026-02-01/);
    // 数式は参照をずらす
    await cell(page, 'D3').click();
    await dragHandleTo(page, 'E3');
    await cell(page, 'E3').click();
    await expect(bar(page)).toHaveValue('=C3*D3');
    // ダブルクリック：左の列（D）にデータが続く所（4行目）まで
    await enter(page, 'E1', 'No.1');
    await cell(page, 'E1').click();
    await page.locator('.fill-handle').dblclick();
    await expect(cell(page, 'E2')).toHaveText('No.2');
    await expect(cell(page, 'E4')).toHaveText('No.4');
    await expect(cell(page, 'E5')).toHaveText('');
    // 1回の Ctrl+Z でまとめて戻る
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'E2')).toHaveText('');
    await expect(cell(page, 'E4')).toHaveText('');
    await expect(cell(page, 'E3')).not.toHaveText('');
  });

  test(`[${mode}] Ctrl+D で数式をずらして写し、ツール内のコピーは数式のまま貼る`, async ({ page }) => {
    await open(page, mode);
    await enter(page, 'E2', '=D2*2');
    await cell(page, 'E2').click();
    await page.keyboard.press('Shift+ArrowDown');
    await page.keyboard.press('Control+d');
    await expect(cell(page, 'E3')).toHaveText('800');
    await cell(page, 'E3').click();
    await expect(bar(page)).toHaveValue('=D3*2');
    // 1つだけ選んで Ctrl+D は上のセルを写す
    await cell(page, 'E4').click();
    await page.keyboard.press('Control+d');
    await expect(cell(page, 'E4')).toHaveText(String((360 + 400) * 2));
    // ツール内でコピーした数式は、貼った場所に合わせてずれる
    await cell(page, 'D2').click();
    const t = await copyText(page);
    expect(t).toBe('360');
    await cell(page, 'D6').click();
    await pasteText(page, t);
    await expect(cell(page, 'D6')).toHaveText('0');
    await expect(bar(page)).toHaveValue('=B6*C6');
    // 外から来た文字は値のまま
    await cell(page, 'D7').click();
    await pasteText(page, '361');
    await expect(bar(page)).toHaveValue('361');
  });
}

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] F2 で数式を開くと、参照を色の枠と色の文字で見せる。入力中の Ctrl+R で再読み込みしない`, async ({ page }) => {
    await open(page, mode);
    // 売上シートの D2 は =B2*C2
    await cell(page, 'D2').click();
    await page.keyboard.press('F2');
    const boxes = page.locator('.ref-box');
    await expect(boxes).toHaveCount(2);
    const colors = await boxes.evaluateAll((els) => els.map((e) => getComputedStyle(e).borderTopColor));
    expect(colors[0]).not.toBe(colors[1]);
    await expect(page.locator('[data-test=cell-input]')).toHaveClass(/\bhl\b/);
    await expect(page.locator('[data-test=cell-hl] span span')).toHaveText(['B2', 'C2']);
    // 入力を足すと枠も増える。入力中の Ctrl+R・Ctrl+D はブラウザに渡さない
    await page.keyboard.type('+A1');
    await expect(boxes).toHaveCount(3);
    let reloaded = false;
    page.once('load', () => (reloaded = true));
    await page.keyboard.press('Control+r');
    await page.waitForTimeout(300);
    expect(reloaded).toBe(false);
    await expect(page.locator('[data-test=cell-input]')).toHaveValue('=B2*C2+A1');
    // 取り消すと枠も消える
    await page.keyboard.press('Escape');
    await expect(boxes).toHaveCount(0);
    await expect(page.locator('[data-test=cell-hl]')).toBeHidden();
  });
}

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] 数式の入力中にセルをクリック・ドラッグすると番地が入り、続けてクリックすると置き換わる`, async ({ page }) => {
    await open(page, mode);
    const input = page.locator('[data-test=cell-input]');
    // F2 で開いて演算子を打ってからクリック
    await cell(page, 'D2').click();
    await page.keyboard.press('F2');
    await page.keyboard.type('+');
    await cell(page, 'B3').click();
    await expect(input).toHaveValue('=B2*C2+B3');
    await expect(input).toBeFocused();
    await expect(page.locator('.ref-box')).toHaveCount(3);
    await cell(page, 'C3').click();
    await expect(input).toHaveValue('=B2*C2+C3');
    // Enter で確定すると、元のセルの下へ移る
    await page.keyboard.press('Enter');
    await expect(addr(page)).toHaveText('D3');
    await cell(page, 'D2').click();
    await expect(bar(page)).toHaveValue('=B2*C2+C3');
    // ドラッグで範囲
    await cell(page, 'F1').click();
    await page.keyboard.type('=SUM(');
    const a = (await cell(page, 'B2').boundingBox())!;
    const b = (await cell(page, 'C4').boundingBox())!;
    await page.mouse.move(a.x + a.width / 2, a.y + a.height / 2);
    await page.mouse.down();
    await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 5 });
    await page.mouse.up();
    await expect(input).toHaveValue('=SUM(B2:C4');
    await page.keyboard.type(')');
    await page.keyboard.press('Enter');
    await cell(page, 'F1').click();
    await expect(bar(page)).toHaveValue('=SUM(B2:C4)');
    // 番地の直後など入れられない位置では、クリックで確定してそのセルへ移る
    await cell(page, 'F2').click();
    await page.keyboard.type('=A1');
    await cell(page, 'B5').click();
    await expect(addr(page)).toHaveText('B5');
    await expect(input).toBeHidden();
    await cell(page, 'F2').click();
    await expect(bar(page)).toHaveValue('=A1');
    // 数式バーから入力しているときも入る
    await cell(page, 'F3').click();
    await bar(page).click();
    await bar(page).fill('=');
    await cell(page, 'B2').click();
    await expect(bar(page)).toHaveValue('=B2');
    await expect(bar(page)).toBeFocused();
    await page.keyboard.press('Enter');
    await cell(page, 'F3').click();
    await expect(bar(page)).toHaveValue('=B2');
  });
}

/* ---------- 書式（ツールバー・書式のコピー。2方式とも） ---------- */

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] ツールバーと Ctrl+B で書式を変え、書式のコピーで貼り、Ctrl+Z で戻す`, async ({ page }) => {
    await open(page, mode);
    const st = async (a: string) => (await cell(page, a).getAttribute('style')) ?? '';
    // Ctrl+B で太字。ボタンも押された状態になる
    await cell(page, 'B2').click();
    await page.keyboard.press('Control+b');
    await expect(cell(page, 'B2')).toHaveAttribute('style', /font-weight:700/);
    await expect(page.locator('[data-test=fmt-bold]')).toHaveClass(/\bon\b/);
    await expect(page.locator('[data-test=grid]')).toBeFocused();
    // 範囲に斜体と塗り
    await cell(page, 'C3').click({ modifiers: ['Shift'] });
    await page.locator('[data-test=fmt-italic]').click();
    for (const a of ['B2', 'C2', 'B3', 'C3']) await expect(cell(page, a)).toHaveAttribute('style', /font-style:italic/);
    await page.locator('[data-test=fmt-fill-menu]').click();
    await expect(page.locator('[data-test=palette]')).toBeVisible();
    await page.locator('[data-test=palette] button[data-c="#ff0000"]').click();
    await expect(page.locator('[data-test=palette]')).toBeHidden();
    for (const a of ['B2', 'C2', 'B3', 'C3']) await expect(cell(page, a)).toHaveAttribute('style', /--fill:#ff0000/);
    await expect.poll(() => st('B4')).not.toMatch(/--fill/);
    // 塗りのボタン本体は最後の色で塗る
    await cell(page, 'A4').click();
    await page.locator('[data-test=fmt-fill]').click();
    await expect(cell(page, 'A4')).toHaveAttribute('style', /--fill:#ff0000/);
    // 書式のコピー：B2 の書式を E6 に貼る。貼ったらはけは終わる
    await cell(page, 'B2').click();
    await page.locator('[data-test=fmt-painter]').click();
    await expect(page.locator('[data-test=fmt-painter]')).toHaveClass(/\bon\b/);
    await cell(page, 'E6').click();
    await expect(cell(page, 'E6')).toHaveAttribute('style', /font-weight:700/);
    await expect(cell(page, 'E6')).toHaveAttribute('style', /--fill:#ff0000/);
    await expect(page.locator('[data-test=fmt-painter]')).not.toHaveClass(/\bon\b/);
    // 値は変わらない
    await expect(cell(page, 'B2')).toHaveText('120');
    // Ctrl+Z で書式の貼り付け・塗りを戻す
    await page.keyboard.press('Control+z');
    await expect.poll(() => st('E6')).not.toMatch(/--fill|font-weight/);
    await page.keyboard.press('Control+z');
    await expect.poll(() => st('A4')).not.toMatch(/--fill/);
    await expect(cell(page, 'B2')).toHaveAttribute('style', /--fill:#ff0000/);
    // Esc ではけをやめる
    await page.locator('[data-test=fmt-painter]').click();
    await page.keyboard.press('Escape');
    await expect(page.locator('[data-test=fmt-painter]')).not.toHaveClass(/\bon\b/);
  });
}

/* ---------- 列の幅（見出しの境目のドラッグ・ダブルクリック。2方式とも） ---------- */

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] 見出しの境目で列の幅を変え、ダブルクリックで中身に合わせ、Ctrl+Z で戻し、保存に入る`, async ({ page }) => {
    const folder = await open(page, mode);
    // 売上シートの幅：A=14（103px）・B=10（75px）・C=10（75px）・D=12（89px）・E は標準（72px）
    const head = (c: string) => page.locator('.grid-layer .ch', { hasText: new RegExp(`^${c}$`) });
    const width = (c: string) => head(c).evaluate((el) => Math.round(el.getBoundingClientRect().width));
    const border = async (c: string) => {
      const b = (await head(c).boundingBox())!;
      return { x: b.x + b.width - 1, y: b.y + b.height / 2 };
    };
    const drag = async (c: string, dx: number) => {
      const p = await border(c);
      await page.mouse.move(p.x, p.y);
      await page.mouse.down();
      await page.mouse.move(p.x + dx / 2, p.y, { steps: 3 });
      await expect(page.locator('.col-guide')).toBeVisible();
      await page.mouse.move(p.x + dx, p.y, { steps: 3 });
      await page.mouse.up();
      await expect(page.locator('.col-guide')).toHaveCount(0);
    };
    expect(await width('A')).toBe(103);

    // ドラッグで広げる。選択は変わらない
    await cell(page, 'B2').click();
    await drag('A', 40);
    await expect.poll(() => width('A')).toBe(143);
    await expect(addr(page)).toHaveText('B2');
    // Ctrl+Z で戻し、Ctrl+Y でやり直す
    await page.keyboard.press('Control+z');
    await expect.poll(() => width('A')).toBe(103);
    await page.keyboard.press('Control+y');
    await expect.poll(() => width('A')).toBe(143);

    // B・C 列をまるごと選んで C の境目を動かすと、両方の幅が変わる
    await head('B').click();
    await head('C').click({ modifiers: ['Shift'] });
    await drag('C', 20);
    await expect.poll(() => width('B')).toBe(95);
    await expect.poll(() => width('C')).toBe(95);

    // 中身の無い列はダブルクリックで標準の幅に戻る
    await cell(page, 'H2').click();
    await drag('E', 30);
    await expect.poll(() => width('E')).toBe(102);
    let p = await border('E');
    await page.mouse.dblclick(p.x, p.y);
    await expect.poll(() => width('E')).toBe(72);
    // 中身のある列は、いちばん長い中身に合わせて狭まる（D 列は「金額」・360・400・760）
    p = await border('D');
    await page.mouse.dblclick(p.x, p.y);
    await expect.poll(() => width('D')).toBeLessThan(60);
    expect(await width('D')).toBeGreaterThan(25);
    // 中身は欠けずに見えている
    for (const a of ['D1', 'D2', 'D4']) {
      const over = await cell(page, a).evaluate((el) => el.scrollWidth - el.clientWidth);
      expect(over).toBeLessThanOrEqual(0);
    }

    if (mode === 'realtime') {
      // 相手の画面にも届く
      const b = await page.context().newPage();
      await b.goto('/coedit.html');
      await join(b, folder, mode, 'Bさん');
      const wb = (c: string) => b.locator('.grid-layer .ch', { hasText: new RegExp(`^${c}$`) }).evaluate((el) => Math.round(el.getBoundingClientRect().width));
      await expect.poll(() => wb('A'), { timeout: 8000 }).toBe(143);
      await expect.poll(() => wb('C')).toBe(95);
      await b.close();
    } else {
      await expect(page.locator('[data-test=status]')).toHaveText(/未保存の変更 \d+ 個/);
    }

    // 保存すると .xlsx の列の幅になる
    await page.keyboard.press('Control+s');
    await expect(page.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
    const r = checkXlsx(await readXlsxB64(page, folder));
    expect(r.widths[0]).toBeCloseTo(138 / 7, 1);
    expect(r.widths[1]).toBeCloseTo(90 / 7, 1);
    expect(r.widths[2]).toBeCloseTo(90 / 7, 1);
    expect(r.widths[3]).toBeLessThan(8);
  });
}

/* ---------- 行の高さ（見出しの境目のドラッグ・ダブルクリック。2方式とも） ---------- */

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] 行見出しの境目で行の高さを変え、ダブルクリックで中身に合わせ、Ctrl+Z で戻し、保存に入る`, async ({ page }) => {
    const folder = await open(page, mode);
    // 標準の高さは 22px
    const head = (r: number) => page.locator('.grid-layer .rh', { hasText: new RegExp(`^${r}$`) });
    const height = (r: number) => head(r).evaluate((el) => Math.round(el.getBoundingClientRect().height));
    const border = async (r: number) => {
      const b = (await head(r).boundingBox())!;
      return { x: b.x + b.width / 2, y: b.y + b.height - 1 };
    };
    const drag = async (r: number, dy: number) => {
      const p = await border(r);
      await page.mouse.move(p.x, p.y);
      await page.mouse.down();
      await page.mouse.move(p.x, p.y + dy / 2, { steps: 3 });
      await expect(page.locator('.row-guide')).toBeVisible();
      await page.mouse.move(p.x, p.y + dy, { steps: 3 });
      await page.mouse.up();
      await expect(page.locator('.row-guide')).toHaveCount(0);
    };
    expect(await height(2)).toBe(22);

    // ドラッグで高くする。選択は変わらず、セルも同じ高さになる
    await cell(page, 'B2').click();
    await drag(2, 20);
    await expect.poll(() => height(2)).toBe(42);
    await expect(addr(page)).toHaveText('B2');
    expect(await cell(page, 'A2').evaluate((el) => Math.round(el.getBoundingClientRect().height))).toBeGreaterThanOrEqual(41);
    // 下の行のセルも一緒にずれる
    const y3 = await cell(page, 'A3').evaluate((el) => Math.round(el.getBoundingClientRect().top));
    const h3 = await head(3).evaluate((el) => Math.round(el.getBoundingClientRect().top));
    expect(Math.abs(y3 - h3)).toBeLessThanOrEqual(1);
    // Ctrl+Z で戻し、Ctrl+Y でやり直す
    await page.keyboard.press('Control+z');
    await expect.poll(() => height(2)).toBe(22);
    await page.keyboard.press('Control+y');
    await expect.poll(() => height(2)).toBe(42);

    // 3・4 行をまるごと選んで 4 の境目を動かすと、両方の高さが変わる
    await head(3).click();
    await head(4).click({ modifiers: ['Shift'] });
    await drag(4, 10);
    await expect.poll(() => height(3)).toBe(32);
    await expect.poll(() => height(4)).toBe(32);

    // 中身の無い行・標準の高さで入る行は、ダブルクリックで標準の高さに戻る
    await cell(page, 'H2').click();
    await drag(6, 30);
    await expect.poll(() => height(6)).toBe(52);
    let p = await border(6);
    await page.mouse.dblclick(p.x, p.y);
    await expect.poll(() => height(6)).toBe(22);

    if (mode === 'realtime') {
      // 相手の画面にも届く
      const b = await page.context().newPage();
      await b.goto('/coedit.html');
      await join(b, folder, mode, 'Bさん');
      const hb = (r: number) => b.locator('.grid-layer .rh', { hasText: new RegExp(`^${r}$`) }).evaluate((el) => Math.round(el.getBoundingClientRect().height));
      await expect.poll(() => hb(2), { timeout: 8000 }).toBe(42);
      await expect.poll(() => hb(4)).toBe(32);
      await b.close();
    } else {
      await expect(page.locator('[data-test=status]')).toHaveText(/未保存の変更 \d+ 個/);
    }

    // 保存すると .xlsx の行の高さになる（pt = px × 0.75）
    await page.keyboard.press('Control+s');
    await expect(page.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
    const r = checkXlsx(await readXlsxB64(page, folder));
    expect(r.heights[1]).toBeCloseTo(31.5, 1);
    expect(r.heights[2]).toBeCloseTo(24, 1);
    expect(r.heights[3]).toBeCloseTo(24, 1);
    expect(r.heights[0]).toBeNull();
    expect(r.heights[5]).toBeNull();
    p = await border(2);
    await page.mouse.dblclick(p.x, p.y);
    await expect.poll(() => height(2)).toBe(22);
  });
}

/* ---------- セルの結合（ツールバーのボタン。2方式とも） ---------- */

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] 範囲を結合し、左上以外の値を消す。Ctrl+Z で戻し、結合したセルで押すと解除する`, async ({ page }) => {
    const folder = await open(page, mode);
    const btn = page.locator('[data-test=fmt-merge]');
    const size = (a: string) => cell(page, a).evaluate((el) => [Math.round(el.getBoundingClientRect().width), Math.round(el.getBoundingClientRect().height)]);
    const [w1] = await size('A2');
    const [w2] = await size('B2');

    // 1セルだけなら案内だけ出す
    await cell(page, 'A2').click();
    await btn.click();
    await expect(page.locator('[data-test=toast]')).toContainText('2つ以上のセル');

    // A2:B3 を結合する。値が消える確認を出す
    await cell(page, 'B3').click({ modifiers: ['Shift'] });
    let asked = '';
    page.once('dialog', (d) => {
      asked = d.message();
      void d.accept();
    });
    await btn.click();
    await expect(cell(page, 'B2')).toHaveCount(0);
    expect(asked).toContain('左上のセルの値だけが残り');
    const [mw, mh] = await size('A2');
    expect(Math.abs(mw - (w1 + w2))).toBeLessThanOrEqual(1);
    expect(mh).toBeGreaterThanOrEqual(43);
    await expect(cell(page, 'A2')).toHaveText('りんご');
    await expect(btn).toHaveClass(/\bon\b/);
    await expect(addr(page)).toHaveText('A2');

    // Ctrl+Z で結合を戻し、消した値も戻る。Ctrl+Y でもう一度結合する
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'B2')).toHaveText('120');
    await expect(cell(page, 'A3')).toHaveText('みかん');
    await page.keyboard.press('Control+y');
    await expect(cell(page, 'B2')).toHaveCount(0);
    await expect(cell(page, 'A2')).toHaveText('りんご');

    if (mode === 'realtime') {
      const b = await page.context().newPage();
      await b.goto('/coedit.html');
      await join(b, folder, mode, 'Bさん');
      await expect(cell(b, 'A2')).toHaveText('りんご');
      await expect(cell(b, 'B2')).toHaveCount(0, { timeout: 8000 });
      await b.close();
    } else {
      await expect(page.locator('[data-test=status]')).toHaveText(/未保存の変更 \d+ 個/);
    }

    await page.keyboard.press('Control+s');
    await expect(page.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
    let r = checkXlsx(await readXlsxB64(page, folder));
    expect(r.merges).toEqual(['A2:B3']);
    expect(r.vals[0]).toBe('りんご');

    // 結合したセルを選んで押すと解除する。消えた値は戻らない
    await cell(page, 'A2').click();
    await btn.click();
    await expect(cell(page, 'B2')).toHaveText('');
    await expect(btn).not.toHaveClass(/\bon\b/);
    await page.keyboard.press('Control+s');
    await expect(page.locator('[data-test=toast]').last()).toContainText('保存しました', { timeout: 10000 });
    await expect.poll(async () => checkXlsx(await readXlsxB64(page, folder)).merges).toEqual([]);
    r = checkXlsx(await readXlsxB64(page, folder));
    expect(r.vals).toEqual(['りんご', null, null, null]);
  });
}

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] フィルターで値を選んで行を隠し、自分の画面だけ変わる。解除で戻る`, async ({ page }) => {
    const folder = await open(page, mode);
    const btn = page.locator('[data-test=fmt-filter]');
    const rh = (n: number) => page.locator('.rh', { hasText: new RegExp(`^${n}$`) });

    // 表の中のセルで Ctrl+Shift+L を押すと、見出しの行に ▼ が出る
    await cell(page, 'B3').click();
    await page.keyboard.press('Control+Shift+L');
    await expect(page.locator('.flt-btn')).toHaveCount(4);
    await expect(btn).toHaveClass(/\bon\b/);

    // A 列の一覧から「みかん」を外して OK
    await page.locator('.flt-btn[data-col="1"]').click();
    const menu = page.locator('[data-test=flt-menu]');
    await expect(menu).toBeVisible();
    await expect(menu.locator('.vals label')).toHaveText(['みかん', 'りんご', '合計'].sort((a, b) => a.localeCompare(b, 'ja')));
    await menu.locator('.vals label', { hasText: 'みかん' }).locator('input').uncheck();
    await menu.locator('[data-test=flt-ok]').click();
    await expect(menu).toBeHidden();
    await expect(cell(page, 'A3')).toHaveCount(0);
    await expect(rh(3)).toHaveCount(0);
    await expect(rh(2)).toHaveClass(/\bflt\b/);
    await expect(page.locator('.flt-btn[data-col="1"]')).toHaveClass(/\bon\b/);

    // 矢印キーは隠した行を飛ばす
    await cell(page, 'A2').click();
    await page.keyboard.press('ArrowDown');
    await expect(addr(page)).toHaveText('A4');

    // ほかの人の画面と .xlsx には影響しない
    if (mode === 'realtime') {
      const b = await page.context().newPage();
      await b.goto('/coedit.html');
      await join(b, folder, mode, 'Bさん');
      await expect(cell(b, 'A3')).toHaveText('みかん');
      await expect(b.locator('.flt-btn')).toHaveCount(0);
      await b.close();
    }
    await expect(page.locator('[data-test=status]')).not.toHaveText(/未保存/);

    // もう一度押すと解除して、隠した行が戻る
    await btn.click();
    await expect(page.locator('.flt-btn')).toHaveCount(0);
    await expect(cell(page, 'A3')).toHaveText('みかん');
    await expect(rh(2)).not.toHaveClass(/\bflt\b/);

    // Ctrl+Z で解除の前（絞り込んだ状態）、もう一度で絞り込みの前、さらにフィルターの前へ戻る。Ctrl+Y で進む
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'A3')).toHaveCount(0);
    await expect(page.locator('.flt-btn[data-col="1"]')).toHaveClass(/\bon\b/);
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'A3')).toHaveText('みかん');
    await expect(page.locator('.flt-btn')).toHaveCount(4);
    await page.keyboard.press('Control+z');
    await expect(page.locator('.flt-btn')).toHaveCount(0);
    await page.keyboard.press('Control+y');
    await page.keyboard.press('Control+y');
    await expect(cell(page, 'A3')).toHaveCount(0);
    await expect(page.locator('[data-test=status]')).not.toHaveText(/未保存/);
  });
}

/** A 列の値の、降順の並び（画面の並べ替えと同じ比べ方） */
const DESC = ['りんご', 'みかん', '合計'].sort((a, b) => b.localeCompare(a, 'ja', { numeric: true, sensitivity: 'base' }));
const PRICE: Record<string, number | null> = { りんご: 120, みかん: 80, 合計: null };

for (const mode of ['save', 'realtime'] as const) {
  test(`[${mode}] 並べ替えは .xlsx に残り、Ctrl+Z で元の順に戻る。色で並べ替えもできる`, async ({ page }) => {
    const folder = await open(page, mode);
    const menu = page.locator('[data-test=flt-menu]');
    await cell(page, 'A2').click();
    await page.keyboard.press('Control+Shift+L');
    await page.locator('.flt-btn[data-col="1"]').click();
    await menu.locator('[data-test=sort-desc]').click();
    await expect(menu).toBeHidden();
    for (let i = 0; i < 3; i++) {
      await expect(cell(page, `A${i + 2}`)).toHaveText(DESC[i]);
      await expect(cell(page, `B${i + 2}`)).toHaveText(PRICE[DESC[i]] === null ? '' : String(PRICE[DESC[i]]));
    }
    await page.keyboard.press('Control+s');
    await expect(page.locator('[data-test=toast]').last()).toContainText('保存しました', { timeout: 10000 });
    await expect
      .poll(async () => checkXlsx(await readXlsxB64(page, folder)).vals)
      .toEqual([DESC[0], PRICE[DESC[0]], DESC[1], PRICE[DESC[1]]]);

    // Ctrl+Z で元の順へ
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'A2')).toHaveText('りんご');
    await expect(cell(page, 'A3')).toHaveText('みかん');
    await expect(cell(page, 'A4')).toHaveText('合計');
    await expect(cell(page, 'B2')).toHaveText('120');

    // A3 を赤く塗って「色で並べ替え」→ みかんが一番上
    await cell(page, 'A3').click();
    await page.locator('[data-test=fmt-fill-menu]').click();
    await page.locator('[data-test=palette] button[data-c="#ff0000"]').click();
    await page.locator('.flt-btn[data-col="1"]').click();
    await menu.locator('[data-test=sort-color]').click();
    await menu.locator('[data-test=sort-fill-0]').click();
    await expect(cell(page, 'A2')).toHaveText('みかん');
    await expect(cell(page, 'A2')).toHaveAttribute('style', /--fill:#ff0000/);
    await expect(cell(page, 'A3')).toHaveText('りんご');
    await expect(cell(page, 'A3')).not.toHaveAttribute('style', /--fill/);
    await expect(cell(page, 'B2')).toHaveText('80');
  });

  test(`[${mode}] テキスト・数値フィルター、検索欄、色フィルターで行を隠す`, async ({ page }) => {
    await open(page, mode);
    const menu = page.locator('[data-test=flt-menu]');
    const fbtn = (c: number) => page.locator(`.flt-btn[data-col="${c}"]`);
    await cell(page, 'A2').click();
    await page.keyboard.press('Control+Shift+L');

    // テキストフィルター：「ん」を含む → 合計の行が隠れる
    await fbtn(1).click();
    await menu.locator('[data-test=flt-custom]').click();
    await menu.locator('[data-test=flt-op1]').selectOption('has');
    await menu.locator('[data-test=flt-v1]').fill('ん');
    await menu.locator('[data-test=flt-custom-ok]').click();
    await expect(menu).toBeHidden();
    await expect(cell(page, 'A4')).toHaveCount(0);
    await expect(cell(page, 'A2')).toHaveText('りんご');
    await expect(cell(page, 'A3')).toHaveText('みかん');
    await expect(fbtn(1)).toHaveClass(/\bon\b/);

    // 検索欄：「りん」で一覧を絞って OK → りんごだけ残る
    await fbtn(1).click();
    await expect(menu.locator('.fh')).toContainText('テキストフィルターで絞り込み中');
    await menu.locator('[data-test=flt-search]').fill('りん');
    await expect(menu.locator('.vals label:visible')).toHaveText(['りんご']);
    await menu.locator('[data-test=flt-ok]').click();
    await expect(cell(page, 'A3')).toHaveCount(0);
    await expect(cell(page, 'A4')).toHaveCount(0);
    await expect(cell(page, 'A2')).toHaveText('りんご');

    // 絞り込みをやめる → 全部戻る
    await fbtn(1).click();
    await menu.locator('[data-test=flt-clear]').click();
    await expect(cell(page, 'A3')).toHaveText('みかん');
    await expect(cell(page, 'A4')).toHaveText('合計');
    await expect(fbtn(1)).not.toHaveClass(/\bon\b/);

    // 数値フィルター（単価の列）：100 より大きい → りんごだけ。空白は入らない
    await fbtn(2).click();
    await expect(menu.locator('[data-test=sort-asc]')).toHaveText('小さい順で並べ替え');
    await menu.locator('[data-test=flt-custom]').click();
    await menu.locator('[data-test=flt-op1]').selectOption('gt');
    await menu.locator('[data-test=flt-v1]').fill('100');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'A3')).toHaveCount(0);
    await expect(cell(page, 'A4')).toHaveCount(0);
    await expect(cell(page, 'A2')).toHaveText('りんご');
    await fbtn(2).click();
    await menu.locator('[data-test=flt-clear]').click();
    await expect(cell(page, 'A3')).toHaveText('みかん');

    // 色フィルター：塗りの無い列では押せない。A3 を赤く塗ると選べて、赤の行だけ残る
    await fbtn(1).click();
    await expect(menu.locator('[data-test=flt-color]')).toBeDisabled();
    await page.keyboard.press('Escape');
    await expect(menu).toBeHidden();
    await cell(page, 'A3').click();
    await expect(addr(page)).toHaveText('A3');
    await page.locator('[data-test=fmt-fill-menu]').click();
    await page.locator('[data-test=palette] button[data-c="#ff0000"]').click();
    await fbtn(1).click();
    await menu.locator('[data-test=flt-color]').click();
    await expect(menu.locator('[data-test^=flt-fill-]')).toHaveCount(2);
    await menu.locator('[data-test=flt-fill-0]').click();
    await expect(cell(page, 'A2')).toHaveCount(0);
    await expect(cell(page, 'A4')).toHaveCount(0);
    await expect(cell(page, 'A3')).toHaveText('みかん');

    // Ctrl+Z で色フィルターの前へ
    await page.keyboard.press('Control+z');
    await expect(cell(page, 'A2')).toHaveText('りんご');
    await expect(cell(page, 'A3')).toHaveAttribute('style', /--fill:#ff0000/);
  });
}
