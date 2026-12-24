/**
 * Excel との互換チェック。
 * 1. Excel（COM）で、Excel の機能を盛り込んだ元ファイルを作る（scripts/excel-compat/make-source.ps1）
 * 2. ツールで開き、値・数式・書式・列幅・行高・結合・図形を変えて保存する
 * 3. 元と保存後を Excel で開いて JSON にし（dump.ps1）、違いを比べる（compare.mjs）
 * 違いの一覧は tests/output/excel-compat/report.md に書く。
 * 編集した所以外で違いが出たら失敗にする（わざと許すものは ALLOWED に理由と一緒に書く）。
 */
import { expect, test } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
// @ts-expect-error 型の無い .mjs
import { diffDumps } from '../../scripts/excel-compat/compare.mjs';

/** テストを1件ずつ同時に流すときは、COMPAT_DIR で置き場を分ける（元ファイルの作成で同じ名前の一時ファイルを使うため） */
const DIR = process.env.COMPAT_DIR ?? 'tests/output/excel-compat';
const FILE = '互換.xlsx';
const ps = (script: string, ...args: string[]) =>
  execFileSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', `scripts/excel-compat/${script}`, ...args], {
    encoding: 'utf8',
    timeout: 240_000,
  });
const dump = (xlsx: string, json: string) => {
  ps('dump.ps1', '-Path', xlsx, '-Out', json);
  return JSON.parse(readFileSync(json, 'utf8'));
};

/** ツールで変えたので違って当然の所（パスの先頭一致） */
const EDITED = [
  'sheets[データ].cells.B2', // 数量を変えた
  'sheets[データ].cells.D2', // ↑の計算結果
  'sheets[データ].cells.D6',
  'sheets[データ].cells.B13', // ↑の B2 を見る、リンク付きの数式
  'sheets[データ].cells.F2',
  'sheets[データ].cells.B3', // 太字・塗り
  'sheets[データ].cells.A9', // 新しい文字
  'sheets[データ].cells.D9', // 新しい数式
  'sheets[データ].cells.E9', // Excel 2019 の関数（_xlfn. 付きで書く）
  'sheets[データ].cells.F9', // 表示形式と字下げ
  'sheets[データ].cells.I3', // 他のブックの値の控え＋B2（下で値を確かめる）
  'sheets[データ].colWidths', // B 列の幅
  'sheets[データ].rowHeights', // 3 行目の高さ
  'sheets[データ].merges', // A11:B11 を結合
  'sheets[データ].shapes[四角1]', // 動かした
  'sheets[データ].validations', // G5 にプルダウンを足した（下で中身を確かめる）
  'sheets[取込].cells.F1', // Power Query のテーブルの見出しを書き換えた
];
/** 編集していないのに変わるが、許すもの（理由も書く） */
const MOVED_BY_SIZE = 'B 列の幅・3 行目の高さを変えたため。セル基準の位置（anchor）は元のままで、Excel で同じ操作をしても同じく動く';
const ALLOWED: { path: string; why: string }[] = [
  // ファイルには無い。E9 の TEXTJOIN を読んだ Excel が、開いている間だけ内部に持つ名前
  { path: 'names[_xlfn.TEXTJOIN]', why: 'E9 の関数のために Excel が内部で作る名前（ファイルには書いていない）' },
  { path: 'sheets[データ].shapes[吹き出し1].left', why: MOVED_BY_SIZE },
  { path: 'sheets[データ].shapes[吹き出し1].top', why: MOVED_BY_SIZE },
  { path: 'sheets[データ].shapes[線1].left', why: MOVED_BY_SIZE },
  { path: 'sheets[データ].shapes[線1].top', why: MOVED_BY_SIZE },
  { path: 'sheets[データ].shapes[楕円1].left', why: MOVED_BY_SIZE },
  { path: 'sheets[データ].shapes[楕円1].h', why: `${MOVED_BY_SIZE}（3 行目をまたぐので高さが伸びる）` },
  { path: 'sheets[データ].shapes[画像1].left', why: MOVED_BY_SIZE },
  { path: 'sheets[データ].shapes[画像1].top', why: MOVED_BY_SIZE },
  // メモの吹き出し（vml）は元のまま書き戻す。A2 のメモは B 列・3 行目をまたぐので大きさが、J15 のメモは右下にあるので位置が変わる
  { path: 'sheets[データ].shapes[Comment 1].w', why: `${MOVED_BY_SIZE}（メモの吹き出しが B 列をまたぐ）` },
  { path: 'sheets[データ].shapes[Comment 1].h', why: `${MOVED_BY_SIZE}（メモの吹き出しが 3 行目をまたぐ）` },
  { path: 'sheets[データ].shapes[Comment 2].left', why: MOVED_BY_SIZE },
  { path: 'sheets[データ].shapes[Comment 2].top', why: MOVED_BY_SIZE },
];

test('Excel で作ったファイルをツールで編集・保存しても Excel で開け、機能が残る', async ({ page }) => {
  mkdirSync(DIR, { recursive: true });
  const src = join(DIR, 'source.xlsx');
  const out = join(DIR, 'saved.xlsx');
  ps('make-source.ps1', '-Out', src);
  const before = dump(src, join(DIR, 'source.json'));
  expect(before.open).toBe(true);

  await page.goto('/coedit.html');
  const folder = 'compat-' + Date.now();
  await page.evaluate(
    async ({ folder, b64, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder, { create: true });
      const w = await (await dir.getFileHandle(file, { create: true })).createWritable();
      await w.write(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
      await w.close();
      await (window as any).coeditTest.openFolder(dir, file, '確認', { mode: 'save', autosaveMinutes: 0 });
    },
    { folder, b64: readFileSync(src).toString('base64'), file: FILE },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();

  const res = await page.evaluate(async () => {
    const t = (window as any).coeditTest;
    const s = t.session;
    const sheet = 'データ';
    await s.commitMany([
      { pos: { sheet, row: 2, col: 2 }, input: '10' },
      { pos: { sheet, row: 3, col: 2 }, style: { bold: true, fill: '#ffff00' } },
      { pos: { sheet, row: 9, col: 1 }, input: '追加した行' },
      { pos: { sheet, row: 9, col: 4 }, input: '=D6*2' },
      { pos: { sheet, row: 9, col: 5 }, input: '=TEXTJOIN("-",TRUE,"a","b")' },
      { pos: { sheet, row: 9, col: 6 }, input: '1234.5', fmt: '#,##0.00', style: { h: 'left', indent: 2 } },
      { pos: { sheet: '取込', row: 1, col: 6 }, input: '個数' },
    ]);
    await s.setColWidths([{ sheet, col: 2, width: 12 }]);
    await s.setRowHeights([{ sheet, row: 3, height: 30 }]);
    await s.setMerges([{ sheet, range: 'A11:B11', on: true }]);
    // ピボットテーブル（単価表!A8:B13）の中は編集させない（値が変わらないことは保存後の比較で見る）
    const blocked: string[] = [];
    const toast = s.onBlocked;
    s.onBlocked = (msg: string) => { blocked.push(msg); toast(msg); };
    await s.commit({ sheet: '単価表', row: 9, col: 2 }, '999');
    // 別シート（単価表）をマスタにしたプルダウンを、ツールで作る
    await s.setValidations([{ sheet, vid: '{12345678-1234-1234-1234-123456789ABC}', rule: { id: '{12345678-1234-1234-1234-123456789ABC}', sqref: 'G5', type: 'list', formula: '単価表!$A$1:$A$4', strict: true } }]);
    const shapes = s.workbook.sheet(sheet).shapes as any[];
    const rect = shapes.find((x) => x.kind === 'rect');
    if (!rect) return { error: '四角が読めていない: ' + JSON.stringify(shapes.map((x) => x.kind)) };
    const moved = { ...rect, from: { ...rect.from, row: rect.from.row + 1 }, to: { ...rect.to, row: rect.to.row + 1 } };
    const added = { ...rect, id: 'c123456789', raw: undefined, rawSig: undefined, text: '足した', from: { ...rect.from, row: 16 }, to: { ...rect.to, row: 18 } };
    await s.setShapes([
      { sheet, id: rect.id, shape: moved },
      { sheet, id: added.id, shape: added },
    ]);
    return { save: await s.save(), kinds: shapes.map((x) => x.kind), blocked };
  });
  expect(res.error).toBeUndefined();
  expect(res.save.ok, JSON.stringify(res.save)).toBe(true);
  expect(res.blocked).toEqual(['ピボットテーブル「品名別」の中は編集できません（Excel で行ってください）']);

  const b64 = await page.evaluate(
    async ({ folder, file }) => {
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle(folder);
      const bytes = new Uint8Array(await (await (await dir.getFileHandle(file)).getFile()).arrayBuffer());
      let s = '';
      for (const x of bytes) s += String.fromCharCode(x);
      return btoa(s);
    },
    { folder, file: FILE },
  );
  writeFileSync(out, Buffer.from(b64, 'base64'));
  const after = dump(out, join(DIR, 'saved.json'));

  const diffs = diffDumps(before, after) as { path: string; before: unknown; after: unknown }[];
  // 足した図形（名前はツールが付けるので、元に無い名前の図形）
  const srcShapes = new Set(before.sheets.flatMap((s: any) => (s.shapes ?? []).map((x: any) => `sheets[${s.name}].shapes[${x.name}]`)));
  const isAdded = (p: string) => /^sheets\[[^\]]+\]\.shapes\[[^\]]+\]/.test(p) && !srcShapes.has(p.match(/^sheets\[[^\]]+\]\.shapes\[[^\]]+\]/)![0]) && diffs.find((d) => d.path === p)?.before === undefined;
  const kind = (p: string) =>
    EDITED.some((e) => p.startsWith(e)) || isAdded(p) ? '編集した所' : ALLOWED.find((a) => p.startsWith(a.path))?.why ?? '★想定外';
  const lines = [
    '# Excel 互換チェックの結果',
    '',
    `- 保存後のファイルを Excel で開けた: ${after.open ? 'はい' : `いいえ（${after.error}）`}`,
    `- ツールが編集できる図形として読んだもの: ${res.kinds.join(', ')}`,
    '',
    '| 区分 | 場所 | 元 | 保存後 |',
    '|---|---|---|---|',
    ...diffs.map((d) => `| ${kind(d.path)} | ${d.path} | ${JSON.stringify(d.before) ?? ''} | ${JSON.stringify(d.after) ?? ''} |`),
  ];
  writeFileSync(join(DIR, 'report.md'), lines.join('\n') + '\n');

  expect(after.open, after.error).toBe(true);
  const unexpected = diffs.filter((d) => kind(d.path) === '★想定外').map((d) => d.path);
  expect(unexpected, `想定外の違い（${DIR}/report.md）`).toEqual([]);
  // ピボットテーブルは位置・元のデータごと残る（中身の違いは上の比較で見ている）
  const pivotsOf = (d: any) => d.sheets.find((s: any) => s.name === '単価表').pivots;
  expect(pivotsOf(before)).toHaveLength(1);
  expect(pivotsOf(after)).toEqual(pivotsOf(before));
  // スライサー・タイムライン（テーブル・ピボットにつながる）が残る
  expect(before.slicers).toHaveLength(3);
  expect(after.slicers).toEqual(before.slicers);
  // クエリ・接続：接続・Power Query・外部データの範囲が残る（見出しを書き換えたテーブルも）
  expect(before.connections).toHaveLength(2);
  expect(after.connections).toEqual(before.connections);
  expect(before.queries).toHaveLength(1);
  expect(after.queries).toEqual(before.queries);
  const qOf = (d: any) => d.sheets.find((s: any) => s.name === '取込');
  expect(qOf(before).queryTables).toHaveLength(1);
  expect(qOf(before).tableQueries).toHaveLength(1);
  expect(qOf(after).queryTables).toEqual(qOf(before).queryTables);
  expect(qOf(after).tableQueries).toEqual(qOf(before).tableQueries);
  // 入力規則：元の規則はそのまま残り、足した G5 は別シートを参照するリストとして Excel に読める
  const vBefore: string[] = before.sheets.find((s: any) => s.name === 'データ').validations;
  const vAfter: string[] = after.sheets.find((s: any) => s.name === 'データ').validations;
  expect(vBefore.some((v) => v.startsWith('G4:3:=単価表!'))).toBe(true);
  expect(vAfter).toEqual(expect.arrayContaining(vBefore));
  expect(vAfter).toContain('G5:3:=単価表!$A$1:$A$4');
  // Excel 2019 の関数・表示形式が Excel で読める
  const cellsAfter = after.sheets.find((s: any) => s.name === 'データ').cells;
  expect(cellsAfter.E9.text).toBe('a-b');
  expect(cellsAfter.F9.fmt).toBe('#,##0.00');
  // 他のブックへのリンク：リンク元が無くても保存でき、リンク・名前の定義が残り、控えの値で計算し直す
  expect(before.links).toEqual(['リンク元.xlsx']);
  expect(after.links).toEqual(before.links);
  expect(after.names.filter((n: any) => n.name.startsWith('外部'))).toEqual(before.names.filter((n: any) => n.name.startsWith('外部')));
  const i3 = after.sheets.find((s: any) => s.name === 'データ').cells.I3;
  expect(i3.text).toBe(String(100 + 200 + Number(after.sheets.find((s: any) => s.name === 'データ').cells.B2.text)));
});

/**
 * 行・列の挿入・削除。単価表（データ!C 列の VLOOKUP・G4 の入力規則・名前・テーブル 区分表 が絡む）で、
 * Excel（COM）が同じ操作をした結果（struct-ops.ps1）とツールの結果を比べる。
 * データシートはメモがあるのでツールは断る（それも確かめる）
 */
const STRUCT_OPS = [
  { axis: 'row', at: 1, n: 2 }, // 先頭に 2 行（参照・テーブル・入力規則のマスタが下へずれる）
  { axis: 'row', at: 4, n: -1 }, // 元の 2 行目（みかん・テーブルの 甲）を削除（参照範囲・テーブルが縮む）
  { axis: 'col', at: 1, n: 1 }, // 先頭に 1 列（VLOOKUP の範囲が右へ）
  { axis: 'col', at: 4, n: -1 }, // 元の C 列（空）を削除（テーブルが左へ）
] as const;

test('行・列の挿入・削除が Excel で同じ操作をした結果と同じになる', async ({ page }) => {
  mkdirSync(DIR, { recursive: true });
  const src = join(DIR, 'struct-source.xlsx');
  const expected = join(DIR, 'struct-excel.xlsx');
  const out = join(DIR, 'struct-saved.xlsx');
  ps('make-source.ps1', '-Out', src);
  ps('struct-ops.ps1', '-Path', src, '-Out', expected, '-Ops', STRUCT_OPS.map((o) => `${o.axis}:${o.at}:${o.n}`).join(','));
  const want = dump(expected, join(DIR, 'struct-excel.json'));
  expect(want.open).toBe(true);

  await page.goto('/coedit.html');
  const folder = 'compat-struct-' + Date.now();
  await page.evaluate(
    async ({ folder, b64, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder, { create: true });
      const w = await (await dir.getFileHandle(file, { create: true })).createWritable();
      await w.write(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
      await w.close();
      await (window as any).coeditTest.openFolder(dir, file, '確認', { mode: 'save', autosaveMinutes: 0 });
    },
    { folder, b64: readFileSync(src).toString('base64'), file: FILE },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();

  const res = await page.evaluate(async (ops) => {
    const s = (window as any).coeditTest.session;
    const refused = await s.structure({ sheet: 'データ', axis: 'row', at: 1, n: 1 });
    const results = [];
    for (const o of ops) results.push(await s.structure({ sheet: '単価表', ...o }));
    return { refused, results };
  }, STRUCT_OPS as unknown as { axis: string; at: number; n: number }[]);
  expect(res.refused.ok).toBe(false);
  for (const r of res.results) expect(r.ok, JSON.stringify(r)).toBe(true);

  const b64 = await page.evaluate(
    async ({ folder, file }) => {
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle(folder);
      const bytes = new Uint8Array(await (await (await dir.getFileHandle(file)).getFile()).arrayBuffer());
      let s = '';
      for (const x of bytes) s += String.fromCharCode(x);
      return btoa(s);
    },
    { folder, file: FILE },
  );
  writeFileSync(out, Buffer.from(b64, 'base64'));
  const got = dump(out, join(DIR, 'struct-saved.json'));

  const diffs = diffDumps(want, got) as { path: string; before: unknown; after: unknown }[];
  const why = (p: string) => STRUCT_ALLOWED.find((a) => p.startsWith(a.path))?.why ?? '★想定外';
  writeFileSync(
    join(DIR, 'struct-report.md'),
    [
      '# 行・列の挿入・削除の互換チェック',
      '',
      `- 操作（単価表）: ${STRUCT_OPS.map((o) => `${o.axis} ${o.at} ${o.n > 0 ? '挿入' : '削除'} ${Math.abs(o.n)}`).join(' → ')}`,
      `- ツールの結果を Excel で開けた: ${got.open ? 'はい' : `いいえ（${got.error}）`}`,
      '',
      '| 区分 | 場所 | Excel で操作 | ツールで操作 |',
      '|---|---|---|---|',
      ...diffs.map((d) => `| ${why(d.path)} | ${d.path} | ${JSON.stringify(d.before) ?? ''} | ${JSON.stringify(d.after) ?? ''} |`),
    ].join('\n') + '\n',
  );
  expect(got.open, got.error).toBe(true);
  expect(diffs.filter((d) => why(d.path) === '★想定外').map((d) => d.path), `想定外の違い（${DIR}/struct-report.md）`).toEqual([]);
});

/** Excel と違うが許すもの（理由も書く） */
const STRUCT_ALLOWED: { path: string; why: string }[] = [
];

/**
 * 読み取り専用になるファイル（条件付き書式付きのピボットと、そのピボットグラフのグラフシート）から、帯のボタンで「その部分を除いた別名のファイル」を作る。
 * 作ったファイルが Excel で修復なしに開け、除いた部品のほかは元と変わらないかを確かめる
 */
const REMOVED_ALLOWED: { path: string; why: string }[] = [
  { path: 'order', why: 'ピボットグラフのグラフシート（数量グラフ）を除いたため' },
  { path: 'chartsheets[数量グラフ]', why: 'ピボットグラフのグラフシートを除いたため' },
  { path: 'sheets[集計].pivots', why: '書き戻せない（条件付き書式付きの）ピボットテーブルを除いたため' },
  { path: 'sheets[単価表].pivots', why: 'ピボットテーブルを除くときは、キャッシュを共有しうるのでブックのピボットをすべて除くため' },
  { path: 'slicers', why: '書き戻せないピボットのスライサーがあるので、ブックのスライサー・タイムラインをすべて除いたため' },
  { path: 'sheets[集計].shapes[集計スライサー]', why: 'スライサーを除いたため' },
  { path: 'sheets[単価表].shapes[区分スライサー]', why: 'スライサーを除いたため' },
  { path: 'sheets[単価表].shapes[品名スライサー]', why: 'スライサーを除いたため' },
  { path: 'sheets[単価表].shapes[日付タイムライン]', why: 'タイムラインを除いたため' },
  { path: 'names[スライサー_', why: 'スライサーのキャッシュを除いたので、その名前（#N/A）も除いたため' },
  { path: 'names[NativeTimeline_', why: 'タイムラインのキャッシュを除いたので、その名前（#N/A）も除いたため' },
];

test('読み取り専用の部品を除いた別名のファイルが Excel で開け、ほかは元のまま', async ({ page }) => {
  mkdirSync(DIR, { recursive: true });
  const src = join(DIR, 'ro-source.xlsx');
  const out = join(DIR, 'ro-removed.xlsx');
  const RO_FILE = '読み取り専用.xlsx';
  ps('make-readonly-source.ps1', '-Out', src);
  const before = dump(src, join(DIR, 'ro-source.json'));
  expect(before.open).toBe(true);

  await page.goto('/coedit.html');
  const folder = 'compat-ro-' + Date.now();
  await page.evaluate(
    async ({ folder, b64, file }) => {
      const root = await navigator.storage.getDirectory();
      const dir = await root.getDirectoryHandle(folder, { create: true });
      const w = await (await dir.getFileHandle(file, { create: true })).createWritable();
      await w.write(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
      await w.close();
      await (window as any).coeditTest.openFolder(dir, file, '確認', { mode: 'save', autosaveMinutes: 0 });
    },
    { folder, b64: readFileSync(src).toString('base64'), file: RO_FILE },
  );
  await expect(page.locator('[data-test=grid]')).toBeVisible();
  // 帯に箇所（シート名と名前）が出る
  const banner = page.locator('[data-test=remove-parts]').locator('xpath=..');
  await expect(banner).toContainText('グラフシート「数量グラフ」');
  // シートの上のグラフ・ふつうのグラフシートは部品ごと書き戻せるので、読み取り専用の理由にならない
  await expect(banner).not.toContainText('金額グラフ');
  await expect(banner).not.toContainText('単価の推移');
  await expect(banner).toContainText('シート「集計」のピボットテーブル「品名別」（条件付き書式付き）');
  // 書き戻せるピボットも、ピボットを除くときは一緒に除くので帯に出る
  await expect(banner).toContainText('シート「単価表」のピボットテーブル「品名別」');
  // 書き戻せないピボットのスライサーがあれば、ブックのスライサー・タイムラインをすべて除く
  await expect(banner).toContainText('シート「集計」のスライサー「集計スライサー」');
  await expect(banner).toContainText('シート「単価表」のタイムライン「日付タイムライン」');

  page.once('dialog', (d) => void d.accept());
  await page.locator('[data-test=remove-parts]').click();
  const newName = '読み取り専用（除去版）.xlsx';
  await expect.poll(() => page.evaluate(() => (window as any).coeditTest.session?.fileName)).toBe(newName);
  await expect(page.locator('[data-test=grid]')).toBeVisible();
  const reasons = await page.evaluate(() => (window as any).coeditTest.session.readOnlyReasons);
  expect(reasons).toEqual([]);

  const b64 = await page.evaluate(
    async ({ folder, file }) => {
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle(folder);
      const bytes = new Uint8Array(await (await (await dir.getFileHandle(file)).getFile()).arrayBuffer());
      let s = '';
      for (const x of bytes) s += String.fromCharCode(x);
      return btoa(s);
    },
    { folder, file: newName },
  );
  writeFileSync(out, Buffer.from(b64, 'base64'));
  const after = dump(out, join(DIR, 'ro-removed.json'));

  const diffs = diffDumps(before, after) as { path: string; before: unknown; after: unknown }[];
  const why = (p: string) => REMOVED_ALLOWED.find((a) => p.startsWith(a.path))?.why ?? '★想定外';
  writeFileSync(
    join(DIR, 'ro-report.md'),
    [
      '# 読み取り専用の部品を除いたファイルの互換チェック',
      '',
      `- 除いたファイルを Excel で開けた: ${after.open ? 'はい' : `いいえ（${after.error}）`}`,
      '',
      '| 区分 | 場所 | 元 | 除いた後 |',
      '|---|---|---|---|',
      ...diffs.map((d) => `| ${why(d.path)} | ${d.path} | ${JSON.stringify(d.before) ?? ''} | ${JSON.stringify(d.after) ?? ''} |`),
    ].join('\n') + '\n',
  );
  expect(after.open, after.error).toBe(true);
  expect(diffs.filter((d) => why(d.path) === '★想定外').map((d) => d.path), `想定外の違い（${DIR}/ro-report.md）`).toEqual([]);
  // シートの上のグラフは残り、ピボットが出していた値はセルとして残る
  expect(after.sheets.find((s: any) => s.name === 'データ').shapes.some((x: any) => x.name === '金額グラフ')).toBe(true);
  expect(after.sheets.find((s: any) => s.name === '集計').cells).toEqual(before.sheets.find((s: any) => s.name === '集計').cells);
  expect(after.links).toEqual(before.links);
  // ふつうのグラフシートは残り、ピボットグラフのグラフシートだけ消える
  expect(after.order).toEqual(before.order.filter((n: string) => n !== '数量グラフ'));
  expect(after.chartsheets.map((c: any) => c.name)).toEqual(['単価の推移']);
});
