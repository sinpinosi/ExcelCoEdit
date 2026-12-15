# ExcelCoEdit

ファイルサーバ上の .xlsx をブラウザで共同編集するツール（配布物は dist/coedit.html の1ファイル）。

- **ユーザーに使用感の確認を求めるときは、画面を開いてファイルを読み込んだ状態まで用意する**（ユーザーは軽く操作するだけ）。`npx vite build` → `npx vite preview --port 4173 --strictPort` を起動 → Playwright MCP で `http://localhost:4173/coedit.html` を開き、trial/ の .xlsx を OPFS に置いて `window.coeditTest.openFolder(dir, ファイル名, 名前)` で開く。**save と realtime の2方式をそれぞれ別タブで開く**（`scripts/open-check.js` を browser_run_code_unsafe の filename に渡すと、OPFS の `確認_save`・`確認_realtime` に置いて2タブで開く）。確認が済むまでブラウザとサーバーは閉じない
- vitest・tsc は PowerShell から実行する（Git Bash から実行すると、ドライブ文字の違い（C: / c:）で全テストが `Cannot read properties of undefined (reading 'config')` になる）
- **保存に関わる機能を足したら Excel 互換チェック（`npm run test:excel`）も流す**。Excel（COM）で作った元ファイルをツールで編集・保存し、Excel で開けるか・編集していない所が変わらないかを比べる。わざと許す違いは tests/excel/compat.spec.ts の ALLOWED に理由と一緒に書く。4173 の確認用サーバーが動いていれば使い回す
