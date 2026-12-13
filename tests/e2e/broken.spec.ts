/**
 * 壊れた .xlsx の画面テスト。開くときに読めなければ、読める控えから戻すかを聞き、戻したら開ける。
 * 壊れたファイルは控えのフォルダに残す。
 */
import { type Page, expect, test } from '@playwright/test';
import { FILE, cell, makeXlsx } from './helpers';

/** .xlsx を途中で切ったものに、控えのフォルダに正しい控えを置く */
async function setupBroken(page: Page, folder: string, b64: string) {
  await page.evaluate(
    async ({ folder, b64, file }) => {
      const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
      const put = async (d: FileSystemDirectoryHandle, name: string, data: Uint8Array) => {
        const w = await (await d.getFileHandle(name, { create: true })).createWritable();
        await w.write(data as unknown as BufferSource);
        await w.close();
      };
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder, { create: true });
      await put(dir, file, bytes.slice(0, 300));
      const work = await dir.getDirectoryHandle(file + '.coedit', { create: true });
      const backup = await work.getDirectoryHandle('backup', { create: true });
      await put(backup, file.replace('.xlsx', '_20270101-090000.xlsx'), bytes);
    },
    { folder, b64, file: FILE },
  );
}

const openIn = (page: Page, folder: string, mode: 'save' | 'realtime') =>
  page.evaluate(
    async ({ folder, file, mode }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      try {
        await (window as any).coeditTest.openFolder(dir, file, 'Aさん', { mode });
        return 'opened';
      } catch (e) {
        return String((e as Error).name);
      }
    },
    { folder, file: FILE, mode },
  );

const backupNames = (page: Page, folder: string) =>
  page.evaluate(
    async ({ folder, file }) => {
      const root = await navigator.storage.getDirectory();
      const backup = await (await (await root.getDirectoryHandle(folder)).getDirectoryHandle(file + '.coedit')).getDirectoryHandle('backup');
      const out: string[] = [];
      for await (const [n] of (backup as any).entries()) out.push(n);
      return out.sort();
    },
    { folder, file: FILE },
  );

for (const mode of ['save', 'realtime'] as const) {
  test(`${mode} 方式：壊れた .xlsx は、了承すると控えから戻して開ける`, async ({ page }) => {
    await page.goto('/coedit.html');
    const folder = 'broken-' + Math.random().toString(36).slice(2, 8);
    await setupBroken(page, folder, await makeXlsx());
    const asked: string[] = [];
    page.on('dialog', (d) => {
      asked.push(d.message());
      void d.accept();
    });
    expect(await openIn(page, folder, mode)).toBe('opened');
    expect(asked).toHaveLength(1);
    expect(asked[0]).toContain('壊れていて読めません');
    expect(asked[0]).toContain('_20270101-090000.xlsx');
    await expect(page.locator('[data-test=grid]')).toBeVisible();
    await expect(cell(page, 'A1')).not.toHaveText('');
    const names = await backupNames(page, folder);
    expect(names.some((n) => n.includes('_壊れた_'))).toBe(true);
  });
}

test('戻すのを断ったら開かず、ファイルはそのまま', async ({ page }) => {
  await page.goto('/coedit.html');
  const folder = 'broken-' + Math.random().toString(36).slice(2, 8);
  await setupBroken(page, folder, await makeXlsx());
  page.on('dialog', (d) => void d.dismiss());
  expect(await openIn(page, folder, 'save')).toBe('BrokenXlsxError');
  await expect(page.locator('.error.box')).toContainText('壊れていて読めません');
  expect((await backupNames(page, folder)).some((n) => n.includes('_壊れた_'))).toBe(false);
});
