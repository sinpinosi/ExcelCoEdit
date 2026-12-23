/**
 * 画面テストの共通部品。
 * 同じブラウザの2つのページ（別タブ扱いで参加IDが別）に、同じ OPFS のフォルダを「共有フォルダ」として渡す。
 */
import { type Page } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join as pjoin } from 'node:path';

// E2E の画面写真（流すたびに書き直す）。ユーザーに見せる物だけ testimage/ へコピーする
export const SHOTS = 'tests/output/e2e-shots';
export const FILE = '売上.xlsx';

const HELPER = 'tests/e2e/xlsx-helper.mjs';
const tmp = (n: string) => pjoin(tmpdir(), `coedit-e2e-${process.pid}-${n}`);

export async function makeXlsx(kind: 'make' | 'views' = 'make'): Promise<string> {
  const f = tmp('in.xlsx');
  execFileSync('node', [HELPER, kind, f]);
  return readFileSync(f).toString('base64');
}

export function checkXlsx(b64: string) {
  const f = tmp('out.xlsx');
  writeFileSync(f, Buffer.from(b64, 'base64'));
  return JSON.parse(execFileSync('node', [HELPER, 'check', f], { encoding: 'utf8' }));
}

/** OPFS に共有フォルダを作って .xlsx を置く */
export async function setupFolder(page: Page, folder: string, b64: string) {
  await page.evaluate(
    async ({ folder, b64, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder, { create: true });
      const fh = await dir.getFileHandle(file, { create: true });
      const w = await fh.createWritable();
      await w.write(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
      await w.close();
    },
    { folder, b64, file: FILE },
  );
}

/** 共有フォルダの .xlsx を base64 で読む */
export async function readXlsxB64(page: Page, folder: string): Promise<string> {
  return page.evaluate(
    async ({ folder, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder);
      const f = await (await dir.getFileHandle(file)).getFile();
      const bytes = new Uint8Array(await f.arrayBuffer());
      let s = '';
      for (const x of bytes) s += String.fromCharCode(x);
      return btoa(s);
    },
    { folder, file: FILE },
  );
}

export const cell = (page: Page, addr: string) => page.locator(`.grid-layer [data-addr="${addr}"]`);

/** セルを選んで入力し Enter */
export async function typeInto(page: Page, addr: string, text: string) {
  await cell(page, addr).click();
  await page.keyboard.type(text);
  await page.keyboard.press('Enter');
}
