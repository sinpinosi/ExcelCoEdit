/**
 * 2人同時の画面テスト（realtime 方式）。
 * 同じブラウザの2つのページ（別タブ扱いで参加IDが別）に、同じ OPFS のフォルダを「共有フォルダ」として渡す。
 */
import { type Browser, type Page, expect, test } from '@playwright/test';
import { mkdirSync } from 'node:fs';
import { FILE, SHOTS, cell, checkXlsx, makeXlsx, readXlsxB64, setupFolder, typeInto } from './helpers';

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

test('図形を描いて文字を入れ、動かす・元に戻す・消すが B に届き、保存で .xlsx に残る', async () => {
  // 挿入の一覧から四角形を選び、C6 から E9 までドラッグして描く
  await a.locator('[data-test=fmt-shape]').click();
  await a.locator('[data-test=shape-rect]').click();
  const from = (await cell(a, 'C6').boundingBox())!;
  const to = (await cell(a, 'E9').boundingBox())!;
  await a.mouse.move(from.x + 5, from.y + 5);
  await a.mouse.down();
  await a.mouse.move(to.x + 20, to.y + 10, { steps: 5 });
  await a.mouse.up();
  const sa = a.locator('.shape');
  const sb = b.locator('.shape');
  await expect(sa).toHaveCount(1);
  await expect(sa).toHaveClass(/\bon\b/);
  await expect(sb).toHaveCount(1, { timeout: 4000 });

  // 選んだまま文字を打つと、図形の文字になる
  // （Playwright の type は日本語を keydown なしで送るので英字で打つ。実際の IME は Process の keydown で始まる）
  await a.keyboard.type('Memo');
  await expect(a.locator('[data-test=shape-edit]')).toBeVisible();
  await a.keyboard.press('Escape');
  await expect(sb.locator('.shape-text')).toHaveText('Memo', { timeout: 4000 });

  // ドラッグで右下へ動かす
  const before = (await sb.boundingBox())!;
  const box = (await sa.boundingBox())!;
  await a.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await a.mouse.down();
  await a.mouse.move(box.x + box.width / 2 + 60, box.y + box.height / 2 + 40, { steps: 5 });
  await a.mouse.up();
  await expect.poll(async () => Math.round((await sb.boundingBox())!.x - before.x), { timeout: 4000 }).toBeGreaterThan(40);

  // Ctrl+Z で動かす前の位置に戻る
  await a.keyboard.press('Control+z');
  await expect.poll(async () => Math.round((await sb.boundingBox())!.x - before.x), { timeout: 4000 }).toBe(0);

  // 保存すると drawing の XML に図形と文字が入る
  await a.locator('[data-test=save]').click();
  await expect(a.locator('[data-test=toast]')).toContainText('保存しました', { timeout: 10000 });
  const x = checkXlsx(await readXlsxB64(a, folder));
  expect(x.drawings.length).toBe(1);
  expect(x.drawings[0]).toContain('prst="rect"');
  expect(x.drawings[0]).toContain('Memo');
  await a.screenshot({ path: `${SHOTS}/図形.png` });

  // Delete で消すと B からも消える
  await sa.click();
  await a.keyboard.press('Delete');
  await expect(sa).toHaveCount(0);
  await expect(sb).toHaveCount(0, { timeout: 4000 });
});

test('図形をコピー・貼り付け・Ctrl+D・Ctrl+ドラッグで複製し、Ctrl+X で切り取れる', async () => {
  await a.locator('[data-test=fmt-shape]').click();
  await a.locator('[data-test=shape-rect]').click();
  const c = (await cell(a, 'C6').boundingBox())!;
  await a.mouse.click(c.x + 5, c.y + 5);
  const sa = a.locator('.shape');
  const sb = b.locator('.shape');
  await expect(sa).toHaveCount(1);
  await a.keyboard.type('Dup');
  await a.keyboard.press('Escape');
  await expect(sa.locator('.shape-text')).toHaveText('Dup');
  const box0 = (await sa.first().boundingBox())!;

  // Ctrl+C → Ctrl+V：Excel と同じく、コピー元から 16px（12pt）× 回数だけ右下に貼られ、貼った方が選ばれる
  await a.keyboard.press('Control+c');
  await a.keyboard.press('Control+v');
  await expect(sa).toHaveCount(2);
  const pasted = a.locator('.shape.on');
  const p1 = (await pasted.boundingBox())!;
  expect(Math.round(p1.x - box0.x)).toBe(16);
  expect(Math.round(p1.y - box0.y)).toBe(16);
  expect(Math.round(p1.width)).toBe(Math.round(box0.width));
  await expect(pasted.locator('.shape-text')).toHaveText('Dup');
  // コピー元を選び直して貼っても、回数は続く
  await sa.first().click({ position: { x: 5, y: 5 } });
  expect(await a.locator('.shape.on').boundingBox()).toEqual(box0);
  await a.keyboard.press('Control+v');
  await expect(sa).toHaveCount(3);
  const p2 = (await a.locator('.shape.on').boundingBox())!;
  expect(Math.round(p2.x - box0.x)).toBe(32);
  expect(Math.round(p2.y - box0.y)).toBe(32);

  // Ctrl+D：選んでいる図形から少しずらして複製する
  await a.keyboard.press('Control+d');
  await expect(sa).toHaveCount(4);
  const d = (await a.locator('.shape.on').boundingBox())!;
  expect(Math.round(d.x - p2.x)).toBe(16);
  expect(Math.round(d.y - p2.y)).toBe(16);

  // Ctrl を押しながらドラッグ：元の図形は残り、離した所に複製される
  await a.mouse.move(d.x + d.width / 2, d.y + d.height / 2);
  await a.keyboard.down('Control');
  await a.mouse.down();
  await a.mouse.move(d.x + d.width / 2 + 150, d.y + d.height / 2, { steps: 5 });
  await a.mouse.up();
  await a.keyboard.up('Control');
  await expect(sa).toHaveCount(5);
  // 複製は先に描かれ、書き終わってから選ばれる。選ばれるのを待つ
  await expect.poll(async () => Math.round((await a.locator('.shape.on').boundingBox())!.x - d.x)).toBe(150);
  const g = (await a.locator('.shape.on').boundingBox())!;
  expect(Math.round(g.y - d.y)).toBe(0);
  await expect(sb).toHaveCount(5, { timeout: 4000 });

  // 関係ない図形（Ctrl+ドラッグで増やしたもの）を選んで貼ると、その図形の左上に貼られる
  await a.keyboard.press('Control+v');
  await expect(sa).toHaveCount(6);
  const q = (await a.locator('.shape.on').boundingBox())!;
  expect(Math.round(q.x - g.x)).toBe(0);
  expect(Math.round(q.y - g.y)).toBe(0);

  // Ctrl+X：選んでいる図形を消す。貼るとまた出る
  await a.keyboard.press('Control+x');
  await expect(sa).toHaveCount(5);
  await expect(sb).toHaveCount(5, { timeout: 4000 });
  await a.keyboard.press('Control+v');
  await expect(sa).toHaveCount(6);

  // セルを選んで貼ると、そのセルの左上に貼られる
  await cell(a, 'E10').click();
  await a.keyboard.press('Control+v');
  await expect(sa).toHaveCount(7);
  const e10 = (await cell(a, 'E10').boundingBox())!;
  const p = (await a.locator('.shape.on').boundingBox())!;
  expect(Math.abs(p.x - e10.x)).toBeLessThanOrEqual(1);
  expect(Math.abs(p.y - e10.y)).toBeLessThanOrEqual(1);

  // 貼り付けは Ctrl+Z で戻せる
  await a.keyboard.press('Control+z');
  await expect(sa).toHaveCount(6);
  await a.keyboard.press('Control+z');
  await expect(sa).toHaveCount(5);
});

test('罫線のボタンで格子・枠なしを引くと B の画面にも出て、Ctrl+Z で戻る', async () => {
  await cell(a, 'B2').click();
  await cell(a, 'C3').click({ modifiers: ['Shift'] });
  await a.locator('[data-test=fmt-border-menu]').click();
  await a.locator('[data-test=border-all]').click();
  const bottomOf = (p: Page, addr: string) => cell(p, addr).evaluate((e) => getComputedStyle(e).borderBottomStyle + ' ' + getComputedStyle(e).borderBottomColor);
  await expect.poll(() => bottomOf(b, 'C3'), { timeout: 4000 }).toBe('solid rgb(0, 0, 0)');
  // 上の行（B1）の下の辺にも線が出る
  await expect.poll(() => bottomOf(b, 'B1'), { timeout: 4000 }).toBe('solid rgb(0, 0, 0)');
  // 主ボタンは最後に選んだ格子になっている
  await expect(a.locator('[data-test=fmt-border]')).toHaveAttribute('title', '罫線：格子');
  await cell(a, 'F6').click();
  await a.screenshot({ path: `${SHOTS}/罫線_格子.png` });
  await cell(a, 'B2').click();
  await cell(a, 'C3').click({ modifiers: ['Shift'] });
  await a.keyboard.press('Control+z');
  await expect.poll(() => bottomOf(b, 'C3'), { timeout: 4000 }).not.toBe('solid rgb(0, 0, 0)');
  await a.locator('[data-test=fmt-border]').click();
  await expect.poll(() => bottomOf(b, 'C3'), { timeout: 4000 }).toBe('solid rgb(0, 0, 0)');
  await a.locator('[data-test=fmt-border-menu]').click();
  await a.locator('[data-test=border-none]').click();
  await expect.poll(() => bottomOf(b, 'C3'), { timeout: 4000 }).not.toBe('solid rgb(0, 0, 0)');
});

test('結合セルに外枠を引いて解除しても、外周の線が残り、Ctrl+Z で結合に戻る', async () => {
  await cell(a, 'H2').click();
  await cell(a, 'I3').click({ modifiers: ['Shift'] });
  await a.locator('[data-test=fmt-merge]').click();
  await a.locator('[data-test=fmt-border-menu]').click();
  await a.locator('[data-test=border-outside]').click();
  // 解除する
  await a.locator('[data-test=fmt-merge]').click();
  const K = 'solid rgb(0, 0, 0)';
  const side = (p: Page, addr: string, s: 'Bottom' | 'Right') => cell(p, addr).evaluate((e, s) => {
      const cs = getComputedStyle(e);
      return cs[`border${s}Style` as 'borderBottomStyle'] + ' ' + cs[`border${s}Color` as 'borderBottomColor'];
    }, s);
  await expect.poll(() => side(b, 'I3', 'Bottom'), { timeout: 4000 }).toBe(K);
  await expect.poll(() => side(b, 'H3', 'Bottom'), { timeout: 4000 }).toBe(K);
  await expect.poll(() => side(b, 'I2', 'Right'), { timeout: 4000 }).toBe(K);
  // 左上のセルの下の辺には線が無い
  await expect.poll(() => side(b, 'H2', 'Bottom'), { timeout: 4000 }).not.toBe(K);
  // 元に戻すと結合に戻り、やり直すとまた外周に線が付く
  await a.keyboard.press('Control+z');
  await expect(a.locator('[data-test=fmt-merge]')).toHaveClass(/on/);
  await a.keyboard.press('Control+y');
  await expect.poll(() => side(b, 'I3', 'Bottom'), { timeout: 4000 }).toBe(K);
});

test('入力規則：別シートの範囲を一覧にすると B の画面にも ▼ が出て、選んだ値が入り、一覧に無い値は止まり、保存される', async () => {
  // 「メモ」シートの A1:A2（担当・結合したセル）をマスタにする
  await cell(a, 'B6').click();
  await cell(a, 'B8').click({ modifiers: ['Shift'] });
  await a.locator('[data-test=fmt-valid]').click();
  const dlg = a.locator('[data-test=dv-dialog]');
  await expect(dlg).toBeVisible();
  await dlg.locator('[data-test=dv-sheet]').selectOption('メモ');
  await dlg.locator('[data-test=dv-range]').fill('A1:A2');
  await dlg.locator('[data-test=dv-ok]').click();
  await expect(dlg).toBeHidden();
  await expect(a.locator('[data-test=fmt-valid]')).toHaveClass(/on/);

  // B の画面：B7 を選ぶと ▼ が出て、Alt+↓ で一覧が開く
  await cell(b, 'B7').click();
  await expect(b.locator('.dv-btn')).toBeVisible({ timeout: 4000 });
  await b.keyboard.press('Alt+ArrowDown');
  const items = b.locator('[data-test=dv-item]');
  await expect(items).toHaveText(['担当', '結合したセル']);
  await b.keyboard.press('ArrowDown');
  await b.keyboard.press('Enter');
  await expect(cell(a, 'B7')).toHaveText('結合したセル', { timeout: 4000 });

  // ▼ を押して選ぶ
  await cell(a, 'B6').click();
  await a.locator('.dv-btn').click();
  await a.locator('[data-test=dv-item]', { hasText: '担当' }).click();
  await expect(cell(b, 'B6')).toHaveText('担当', { timeout: 4000 });
  await a.screenshot({ path: `${SHOTS}/入力規則_一覧.png` });

  // 一覧に無い値は入らない
  await cell(a, 'B8').click();
  await a.keyboard.type('xyz');
  await a.keyboard.press('Enter');
  await expect(a.locator('[data-test=toast]').last()).toContainText('一覧にありません');
  await a.keyboard.press('Escape');
  await expect(cell(b, 'B8')).toHaveText('');

  // 選んでいない範囲（D7）には ▼ が出ない
  await cell(a, 'D7').click();
  await expect(a.locator('.dv-btn')).toHaveCount(0);

  // 保存すると、別シート参照の規則が書かれる
  await a.locator('[data-test=save]').click();
  await expect(a.locator('[data-test=toast]').last()).toContainText('保存しました', { timeout: 10000 });
  const x = checkXlsx(await readXlsxB64(a, folder));
  expect(x.validations.join('\n')).toContain('B6:B8');
  expect(x.validations.join('\n')).toMatch(/メモ!\$A\$1:\$A\$2/);

  // 規則を外すのも Ctrl+Z で戻せる
  await cell(a, 'B6').click();
  await a.locator('[data-test=fmt-valid]').click();
  await a.locator('[data-test=dv-clear]').click();
  await expect(a.locator('.dv-btn')).toHaveCount(0);
  await cell(b, 'B6').click();
  await expect(b.locator('.dv-btn')).toHaveCount(0, { timeout: 4000 });
  await a.keyboard.press('Control+z');
  await expect(a.locator('.dv-btn')).toBeVisible();
});

test('検索・置換：Ctrl+F で次へ移り図形も選び、別シートへ移り、Ctrl+H のすべて置換が B に届いて Ctrl+Z 1回で戻る', async () => {
  // C6 に文字、図形にも文字を入れる
  await typeInto(a, 'C6', 'memo2');
  // 確定の確認（1.5 秒ほど）を待たずに続ける。検索はその確定を待ってから探す
  await a.locator('[data-test=fmt-shape]').click();
  await a.locator('[data-test=shape-rect]').click();
  const c = (await cell(a, 'E8').boundingBox())!;
  await a.mouse.click(c.x + 5, c.y + 5);
  await expect(a.locator('.shape')).toHaveCount(1);
  await a.keyboard.type('Memo');
  await a.keyboard.press('Escape');
  await expect(b.locator('.shape .shape-text')).toHaveText('Memo', { timeout: 4000 });

  // Ctrl+F：次を検索で C6 → 図形 → C6 と回る
  await cell(a, 'A1').click();
  await a.keyboard.press('Control+f');
  const panel = a.locator('[data-test=find-panel]');
  await expect(panel).toBeVisible();
  await expect(panel.locator('[data-test=find-with]')).toBeHidden();
  await panel.locator('[data-test=find-query]').fill('memo');
  await a.keyboard.press('Enter');
  await expect(panel.locator('[data-test=find-msg]')).toHaveText('1 / 2 件目');
  await expect(a.locator('[data-test=addr]')).toHaveText('C6');
  await a.keyboard.press('Enter');
  await expect(a.locator('.shape')).toHaveClass(/\bon\b/);
  await a.keyboard.press('Enter');
  await expect(a.locator('[data-test=addr]')).toHaveText('C6');
  await expect(a.locator('.shape')).not.toHaveClass(/\bon\b/);
  // 前を検索は図形へ戻る
  await a.keyboard.press('Shift+Enter');
  await expect(a.locator('.shape')).toHaveClass(/\bon\b/);

  // すべて検索の一覧
  await panel.locator('[data-test=find-all]').click();
  await expect(panel.locator('[data-test=find-item]')).toHaveCount(2);

  // 別シートの文字：シートだけなら見つからず、ブックなら メモ に移る
  await panel.locator('[data-test=find-query]').fill('担当');
  await panel.locator('[data-test=find-next]').click();
  await expect(panel.locator('[data-test=find-msg]')).toHaveText('一致するものは見つかりませんでした');
  await panel.locator('[data-test=find-scope]').selectOption('book');
  await panel.locator('[data-test=find-next]').click();
  await expect(a.locator('[data-test=tabs] .tab.on')).toHaveText('メモ');
  await expect(a.locator('[data-test=addr]')).toHaveText('A1');
  await a.screenshot({ path: `${SHOTS}/検索.png` });

  // Ctrl+H：置換タブに切り替わり、すべて置換がセルと図形の両方に効く
  await a.keyboard.press('Control+h');
  await expect(panel.locator('[data-test=find-with]')).toBeVisible();
  await panel.locator('[data-test=find-query]').fill('memo');
  await panel.locator('[data-test=find-with]').fill('Note');
  await panel.locator('[data-test=find-replace-all]').click();
  await expect(panel.locator('[data-test=find-msg]')).toHaveText('2 件を置換しました');
  await expect(cell(b, 'C6')).toHaveText('Note2', { timeout: 4000 });
  await expect(b.locator('.shape .shape-text')).toHaveText('Note', { timeout: 4000 });

  // Esc で閉じて Ctrl+Z 1回で、セルも図形も戻る
  await a.keyboard.press('Escape');
  await expect(panel).toBeHidden();
  await a.keyboard.press('Control+z');
  await expect(cell(b, 'C6')).toHaveText('memo2', { timeout: 4000 });
  await expect(b.locator('.shape .shape-text')).toHaveText('Memo', { timeout: 4000 });
});

test('行見出しの右クリックで行を挿入・列を削除すると、相手の画面とファイルにも反映される', async () => {
  // A が行 3 の上に 1 行挿入
  await a.locator('.grid-layer .rh', { hasText: /^3$/ }).click({ button: 'right' });
  await a.locator('[data-test=head-item]', { hasText: '上に 1 行挿入' }).click();
  await expect(a.locator('[data-test=toast]')).toContainText('行を挿入しました', { timeout: 10000 });
  await expect(cell(a, 'A4')).toHaveText('みかん');
  await expect(cell(a, 'D5')).toHaveText('760');
  // 自分の挿入では、選んでいた行（挿入した空の行）のまま
  await expect(a.locator('.rh.on')).toHaveText('3');
  await expect(cell(b, 'A4')).toHaveText('みかん', { timeout: 10000 });
  await expect(b.locator('[data-test=toast]')).toContainText('他の人が行・列を挿入・削除しました');
  await a.screenshot({ path: `${SHOTS}/struct-insert-row.png` });
  // B が列 B を削除（確認に OK）
  b.once('dialog', (d) => void d.accept());
  await b.locator('.grid-layer .ch', { hasText: /^B$/ }).click({ button: 'right' });
  await b.locator('[data-test=head-item]', { hasText: '列 B を削除' }).click();
  await expect(b.locator('[data-test=toast]')).toContainText('列を削除しました', { timeout: 10000 });
  await expect(cell(b, 'B2')).toHaveText('3');
  await expect(cell(a, 'B2')).toHaveText('3', { timeout: 10000 });
  const got = checkXlsx(await readXlsxB64(a, folder));
  expect(got.cells.A4).toBe('みかん');
  expect(got.cells.B2).toBe(3);
});
