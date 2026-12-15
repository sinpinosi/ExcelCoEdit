/**
 * Excel との互換チェック（npm run test:excel）。Excel が入った Windows でだけ動く。
 * Excel で作った元ファイルをツールで開いて編集・保存し、Excel で開けるか・何が残るかを比べる。
 */
import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: 'tests/excel',
  outputDir: 'tests/output/excel',
  timeout: 300_000,
  workers: 1,
  use: {
    baseURL: 'http://localhost:4173/',
    browserName: 'chromium',
    viewport: { width: 1100, height: 650 },
    locale: 'ja-JP',
  },
  webServer: {
    command: 'npx vite preview --port 4173 --strictPort',
    url: 'http://localhost:4173/coedit.html',
    reuseExistingServer: true,
  },
});
