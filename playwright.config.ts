import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: 'tests/e2e',
  outputDir: 'tests/output/e2e',
  timeout: 90_000,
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
    reuseExistingServer: false,
  },
});
