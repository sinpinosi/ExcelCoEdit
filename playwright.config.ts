import { defineConfig } from '@playwright/test';

// E2E_PORT を渡すと、別のフォルダのビルドを別のポートで確かめられる（前のビルドのテストを流している間など）
const port = process.env.E2E_PORT ?? '4173';

export default defineConfig({
  testDir: 'tests/e2e',
  outputDir: `tests/output/e2e${port === '4173' ? '' : port}`,
  timeout: 90_000,
  workers: 1,
  use: {
    baseURL: `http://localhost:${port}/`,
    browserName: 'chromium',
    viewport: { width: 1100, height: 650 },
    locale: 'ja-JP',
  },
  webServer: {
    command: `npx vite preview --port ${port} --strictPort`,
    url: `http://localhost:${port}/coedit.html`,
    // 確認用に動かしている 4173 のサーバーを使い回す（dist はその都度読まれる）
    reuseExistingServer: true,
  },
});
