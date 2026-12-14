/**
 * 2人同時の画面テスト（realtime 方式）。
 * 同じブラウザの2つのページ（別タブ扱いで参加IDが別）に、同じ OPFS のフォルダを「共有フォルダ」として渡す。
 */
import { type Browser, type Page, expect, test } from '@playwright/test';
import { mkdirSync } from 'node:fs';
import { FILE, SHOTS, cell, checkXlsx, makeXlsx, setupFolder, typeInto } from './helpers';

async function join(page: Page, folder: string, name: string) {
  await page.evaluate(
    async ({ folder, name, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      await (window as any).coeditTest.openFolder(dir, file, name, { mode: 'realtime' });
    },
    { folder, name, file: FILE },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();
}

let browser: Browser;
let a: Page;
let b: Page;
let folder: string;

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
  await join(a, folder, 'Aさん');
  await join(b, folder, 'Bさん');
  // お互いが見えるまで待つ
  await expect(a.locator('[data-test=peer]', { hasText: 'Bさん' })).toBeVisible({ timeout: 5000 });
  await expect(b.locator('[data-test=peer]', { hasText: 'Aさん' })).toBeVisible({ timeout: 5000 });
});

test.afterEach(async () => {
  await a.context().close();
});

test('数式が計算されて表示される', async () => {
  await expect(cell(a, 'D2')).toHaveText('360');
  await expect(cell(a, 'D4')).toHaveText('760');
  await expect(cell(b, 'D4')).toHaveText('760');
});

test('A の選択枠が B の画面に名前付きで出る', async () => {
  await cell(a, 'C3').click();
  const tag = b.locator('.peer-sel[data-peer="Aさん"]');
  await expect(tag).toBeVisible({ timeout: 3000 });
  await expect(tag).toContainText('Aさん');
  // 枠の位置が C3 のセルと重なる（最初は開いたときの A1 にあるので、動くのを待つ）
  await expect
    .poll(
      async () => {
        // 1秒ごとに描き直すので、取る瞬間に要素が入れ替わっていたら次の回で取り直す
        const t = await tag.boundingBox().catch(() => null);
        const c = await cell(b, 'C3').boundingBox().catch(() => null);
        if (!t || !c) return 999;
        return Math.max(Math.abs(t.x - c.x), Math.abs(t.y - c.y));
      },
      { timeout: 3000 },
    )
    .toBeLessThan(3);
  await b.screenshot({ path: `${SHOTS}/1_相手の選択枠.png` });
});

test('A の入力が2秒以内に B に出て、B の数式も計算し直される（逆向きも）', async () => {
  await typeInto(a, 'C2', '10');
  await expect(cell(a, 'C2')).toHaveText('10', { timeout: 4000 });
  // A の画面には確認待ちの間から出るので、書き終えて（印が消えて）から計る
  await expect(cell(a, 'C2')).not.toHaveClass(/typed/, { timeout: 4000 });
  const t0 = Date.now();
  await expect(cell(b, 'C2')).toHaveText('10', { timeout: 2500 });
  const lag = Date.now() - t0;
  console.log(`A→B の反映：${lag}ms`);
  expect(lag).toBeLessThan(2000);
  await expect(cell(b, 'D2')).toHaveText('1200');
  await expect(cell(b, 'D4')).toHaveText('1600');

  // 逆向き：文字列の連結
  await typeInto(b, 'A6', '="合計は"&D4&"円"');
  await expect(cell(b, 'A6')).toHaveText('合計は1600円', { timeout: 4000 });
  await expect(cell(b, 'A6')).not.toHaveClass(/typed/, { timeout: 4000 });
  const t1 = Date.now();
  await expect(cell(a, 'A6')).toHaveText('合計は1600円', { timeout: 2500 });
  console.log(`B→A の反映：${Date.now() - t1}ms`);
  // 確定したら鍵が外れ、Enter で選択は1つ下（A7）へ動くだけ（2マス動かない）
  await expect(cell(a, 'A6')).not.toHaveAttribute('data-locked-by', /.*/, { timeout: 2500 });
  await expect(b.locator('[data-test=addr]')).toHaveText('A7');
  await a.screenshot({ path: `${SHOTS}/2_相手の入力が反映.png` });
});

test('A が編集中のセルは B が入力できず、A が確定すると入力できる', async () => {
  await cell(a, 'B2').dblclick();
  await expect(a.locator('[data-test=cell-input]')).toBeVisible();
  await expect(a.locator('[data-test=cell-input]')).not.toHaveClass(/pending/, { timeout: 4000 });

  // B の画面では鍵の印が付く
  await expect(cell(b, 'B2')).toHaveAttribute('data-locked-by', 'Aさん', { timeout: 3000 });
  await b.screenshot({ path: `${SHOTS}/3_編集中のセル.png` });
  await cell(b, 'B2').dblclick();
  await expect(b.locator('[data-test=toast]')).toContainText('Aさん さんが編集中');
  await expect(b.locator('[data-test=cell-input]')).toBeHidden();
  // 文字を打っても入らない
  await b.keyboard.type('9');
  await expect(b.locator('[data-test=cell-input]')).toBeHidden();
  // Delete も効かない
  await b.keyboard.press('Delete');
  await expect(cell(b, 'B2')).toHaveText('120');

  // A が確定 → ロックが外れる
  await a.keyboard.press('Control+A');
  await a.keyboard.type('150');
  await a.keyboard.press('Enter');
  await expect(cell(b, 'B2')).toHaveText('150', { timeout: 4000 });
  await expect(cell(b, 'B2')).not.toHaveAttribute('data-locked-by', /.*/, { timeout: 3000 });
  await typeInto(b, 'B2', '200');
  await expect(cell(a, 'B2')).toHaveText('200', { timeout: 6000 });
});

test('2人が同じセルをほぼ同時にダブルクリックしたら、片方だけが編集できる', async () => {
  await Promise.all([cell(a, 'C3').dblclick(), cell(b, 'C3').dblclick()]);
  // 確認（約1.5秒）が終わるまで待つ
  await a.waitForTimeout(3000);
  const aOpen = await a.locator('[data-test=cell-input]').isVisible();
  const bOpen = await b.locator('[data-test=cell-input]').isVisible();
  console.log(`同時の取り合い：A=${aOpen} B=${bOpen}`);
  expect(Number(aOpen) + Number(bOpen)).toBe(1);
  const loser = aOpen ? b : a;
  await expect(loser.locator('[data-test=toast]')).toContainText('先に編集を始めた');
  await loser.screenshot({ path: `${SHOTS}/4_同時編集の負けた側.png` });
});

test('A のページを閉じると A の表示とロックが消える', async () => {
  await cell(a, 'A3').dblclick();
  await expect(a.locator('[data-test=cell-input]')).not.toHaveClass(/pending/, { timeout: 4000 });
  await expect(cell(b, 'A3')).toHaveAttribute('data-locked-by', 'Aさん', { timeout: 3000 });
  const t0 = Date.now();
  await a.close();
  await expect(b.locator('[data-test=peer]', { hasText: 'Aさん' })).toHaveCount(0, { timeout: 13000 });
  await expect(cell(b, 'A3')).not.toHaveAttribute('data-locked-by', /.*/);
  console.log(`閉じてから消えるまで：${Date.now() - t0}ms`);
  // 日本語は keydown なしで入るので、Backspace（中身を消して編集）で始めてから打つ
  await cell(b, 'A3').click();
  await b.keyboard.press('Backspace');
  await b.keyboard.type('ぶどう');
  await b.keyboard.press('Enter');
  await expect(cell(b, 'A3')).toHaveText('ぶどう', { timeout: 4000 });
});

test('保存で控えができ、.xlsx が更新される', async () => {
  await typeInto(a, 'C2', '7');
  await expect(cell(a, 'D4')).toHaveText('1240', { timeout: 4000 });
  await expect(a.locator('[data-test=status]')).toHaveText('未保存の変更あり', { timeout: 7000 });
  await a.locator('[data-test=save]').click();
  await expect(a.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
  await expect(a.locator('[data-test=status]')).toHaveText('保存済み');
  // B も他の人の保存を取り込んで「保存済み」になる
  await expect(b.locator('[data-test=status]')).toHaveText('保存済み', { timeout: 8000 });

  const r = await a.evaluate(
    async ({ folder, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      const work = await dir.getDirectoryHandle(file + '.coedit');
      const backup = await work.getDirectoryHandle('backup');
      const names: string[] = [];
      for await (const [n] of (backup as any).entries()) names.push(n);
      const f = await (await dir.getFileHandle(file)).getFile();
      const bytes = new Uint8Array(await f.arrayBuffer());
      let s = '';
      for (const x of bytes) s += String.fromCharCode(x);
      return { backups: names, b64: btoa(s) };
    },
    { folder, file: FILE },
  );
  expect(r.backups.length).toBe(1);
  const x = checkXlsx(r.b64);
  expect(x.C2).toBe(7);
  expect(x.D4.formula).toBe('SUM(D2:D3)');
  expect(x.D4.result).toBe(1240);
  expect(x.bold).toBe(true);
  expect(x.merged).toBe(true);
  await a.screenshot({ path: `${SHOTS}/5_保存後.png` });
});

test('Ctrl+Z は自分の操作だけを戻し、後から B が書き換えたセルは戻さない', async () => {
  await typeInto(a, 'C2', '10');
  await expect(cell(b, 'C2')).toHaveText('10', { timeout: 4000 });
  await typeInto(b, 'C2', '20');
  await expect(cell(a, 'C2')).toHaveText('20', { timeout: 4000 });
  await a.keyboard.press('Control+z');
  await expect(a.locator('[data-test=toast]')).toContainText('他の人が後から変更した部分（1 セル）');
  await expect(cell(a, 'C2')).toHaveText('20');
  await expect(cell(b, 'C2')).toHaveText('20');

  // 自分だけが触ったセルは戻り、B にも伝わる
  await typeInto(a, 'C3', '7');
  await expect(cell(b, 'C3')).toHaveText('7', { timeout: 4000 });
  await a.keyboard.press('Control+z');
  await expect(cell(a, 'C3')).toHaveText('5');
  await expect(cell(b, 'C3')).toHaveText('5', { timeout: 4000 });

  // B が後から太字にしただけなら、A の入力は戻せて、B の太字は残る
  await typeInto(a, 'F2', 'x');
  await expect(cell(b, 'F2')).toHaveText('x', { timeout: 4000 });
  await cell(b, 'F2').click();
  await b.keyboard.press('Control+b');
  await expect(cell(a, 'F2')).toHaveCSS('font-weight', '700', { timeout: 4000 });
  await a.keyboard.press('Control+z');
  await expect(cell(a, 'F2')).toHaveText('');
  await expect(cell(a, 'F2')).toHaveCSS('font-weight', '700');
  await expect(cell(b, 'F2')).toHaveText('', { timeout: 4000 });
  await expect(cell(b, 'F2')).toHaveCSS('font-weight', '700');
});

test('B が表の中のセルを編集中なら、A の並べ替えは止まる', async () => {
  await cell(b, 'A3').dblclick();
  await expect(b.locator('[data-test=cell-input]')).not.toHaveClass(/pending/, { timeout: 4000 });
  await expect(cell(a, 'A3')).toHaveAttribute('data-locked-by', 'Bさん', { timeout: 3000 });

  await cell(a, 'A2').click();
  await a.keyboard.press('Control+Shift+L');
  await a.locator('.flt-btn[data-col="1"]').click();
  await a.locator('[data-test=flt-menu] [data-test=sort-asc]').click();
  await expect(a.locator('[data-test=toast]').last()).toContainText('ほかの人が編集中のため、並べ替えませんでした');
  await expect(cell(a, 'A2')).toHaveText('りんご');
  await expect(cell(a, 'A3')).toHaveText('みかん');
  await expect(cell(b, 'A2')).toHaveText('りんご');
});
