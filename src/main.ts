/**
 * 開始画面：名前の入力 → フォルダの選択 → .xlsx の選択 → 編集画面。
 * 「対応状況チェック」もここから開く。
 */
import './style.css';
import { type Config, loadConfig } from './config';
import { FsaDir } from './core/fs';
import { MergeSession } from './core/mergeSession';
import { Session, type Timing, findGoodBackup, restoreBackup } from './core/session';
import { BrokenXlsxError } from './core/xlsxio';
import { renderCheck } from './ui/check';
import { Editor } from './ui/editor';
import { classifyEntry, errText, installErrorHandlers, log, logEnv, logText, onLog } from './ui/diag';
import { loadFolder, loadName, saveFolder, saveName, tabId } from './ui/store';

const app = document.getElementById('app')!;
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

let current: { session: Session; editor: Editor } | null = null;
const config = loadConfig();

function timingOf(c: Config): Timing {
  return {
    pollMs: c.pollSeconds * 1000,
    presenceMs: c.presenceSeconds * 1000,
    autosaveMs: c.autosaveMinutes * 60 * 1000,
    backupGapMs: c.backupMinutes * 60 * 1000,
    keepBackups: c.keepBackups,
  };
}

/** 開始画面の「保存」の説明（方式と間隔に合わせる） */
function saveNote(c: Config): string {
  const auto = c.autosaveMinutes > 0 ? `未保存の変更は ${c.autosaveMinutes} 分ごとに自動で保存します。` : '自動保存はしません。';
  if (c.mode === 'save')
    return `<b>「保存」か Ctrl+S で保存します。</b>${auto}<br>保存するときに他の人の変更を取り込み、同じセルを変えていたらどちらを残すか選べます。<br>保存しないまま閉じると変更は消えます。編集中のファイルを Excel で開いて保存しないでください。`;
  return `<b>編集はすぐ他の人の画面に出ます。</b>${auto}<br>編集中のファイルを Excel で開いて保存しないでください（変更がぶつかります）。`;
}

type PermHandle = FileSystemDirectoryHandle & {
  queryPermission?(o: { mode: 'readwrite' }): Promise<PermissionState>;
  requestPermission?(o: { mode: 'readwrite' }): Promise<PermissionState>;
};

async function ensurePermission(h: PermHandle, ask: boolean): Promise<boolean> {
  if (!h.queryPermission) return true;
  const now = await h.queryPermission({ mode: 'readwrite' });
  log(`書き込みの許可（いま）: ${now}`);
  if (now === 'granted') return true;
  if (!ask || !h.requestPermission) return false;
  const asked = await h.requestPermission({ mode: 'readwrite' });
  log(`書き込みの許可（求めた結果）: ${asked}`);
  return asked === 'granted';
}

type Listing = { names: string[]; skipped: { name: string; reason: string }[] };

async function listXlsx(h: FileSystemDirectoryHandle): Promise<Listing> {
  const names: string[] = [];
  const skipped: Listing['skipped'] = [];
  log(`「${h.name}」の中を読みます`);
  for await (const [name, entry] of (h as any).entries() as AsyncIterable<[string, FileSystemHandle]>) {
    const r = classifyEntry(name, entry.kind);
    if (r === 'ok') names.push(name);
    else skipped.push({ name, reason: r });
  }
  log(`読み終わり: .xlsx/.xlsm ${names.length} 件、それ以外 ${skipped.length} 件`);
  for (const s of skipped.slice(0, 30)) log(`  出さない: ${s.name}（${s.reason}）`);
  if (skipped.length > 30) log(`  …ほか ${skipped.length - 30} 件`);
  return { names: names.sort((a, b) => a.localeCompare(b, 'ja')), skipped };
}

// 細い線のアイコン（色は currentColor）
const ICON_FOLDER =
  '<svg class="ico" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"><path d="M3.5 6.5h5.5l2 2h9.5v10h-17z"/></svg>';
const ICON_SHEET =
  '<svg class="ico sheet" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.2"><rect x="4.5" y="3.5" width="15" height="17"/><path d="M4.5 9h15M4.5 14.5h15M10 3.5v17"/></svg>';

function showStart(message = '') {
  const supported = 'showDirectoryPicker' in window;
  app.innerHTML = `
    <div class="start-page">
      <div class="start">
        <header class="start-head">
          <h1>Excel 共同編集</h1>
          <p class="lead">共有フォルダの .xlsx を、みんなで同時に編集できます。</p>
        </header>
        ${message ? `<p class="error box">${esc(message)}</p>` : ''}
        ${supported ? '' : '<p class="error box">このブラウザではフォルダを開けません。パソコン版の Chrome か Edge で開いてください。</p>'}
        <section class="step">
          <div class="step-no">01</div>
          <div class="step-body">
            <label class="step-title" for="coedit-name">あなたの名前</label>
            <p class="hint">ほかの人の画面に、あなたが選んでいるセルと一緒に表示されます</p>
            <input id="coedit-name" class="name" data-test="name" maxlength="20" placeholder="例：山田" value="${esc(loadName())}" />
          </div>
        </section>
        <section class="step">
          <div class="step-no">02</div>
          <div class="step-body">
            <div class="step-title">ファイルを開く</div>
            <p class="hint">.xlsx が入っているフォルダを選ぶと、ファイルの一覧が出ます</p>
            <div class="buttons">
              <button class="reuse primary" data-test="reuse-folder" hidden></button>
              <button class="pick primary" data-test="pick-folder" ${supported ? '' : 'disabled'}>${ICON_FOLDER}フォルダを選ぶ</button>
            </div>
            <div class="files" data-test="files"></div>
          </div>
        </section>
        <p class="note" data-test="save-note">${saveNote(config)}</p>
        <details class="check-box"><summary>このツールで計算できるか調べる</summary><div class="check"></div></details>
        <details class="check-box diag" data-test="diag"><summary>記録（うまく動かないときは、これをコピーして伝えてください）</summary><button class="copy-log">コピー</button><pre class="log" data-test="log"></pre></details>
      </div>
    </div>`;
  renderCheck(app.querySelector<HTMLElement>('.check')!);
  const nameInput = app.querySelector<HTMLInputElement>('.name')!;
  const files = app.querySelector<HTMLElement>('.files')!;
  const reuse = app.querySelector<HTMLButtonElement>('.reuse')!;
  const pick = app.querySelector<HTMLButtonElement>('.pick')!;
  nameInput.addEventListener('input', () => nameInput.classList.remove('need'));

  const diag = app.querySelector<HTMLDetailsElement>('.diag')!;
  const logPre = app.querySelector<HTMLElement>('.log')!;
  const drawLog = () => {
    logPre.textContent = logText();
  };
  drawLog();
  const offLog = onLog(() => (logPre.isConnected ? drawLog() : offLog()));
  app.querySelector<HTMLButtonElement>('.copy-log')!.addEventListener('click', async (ev) => {
    const b = ev.currentTarget as HTMLButtonElement;
    try {
      await navigator.clipboard.writeText(logText());
      b.textContent = 'コピーしました';
    } catch {
      // コピーできない環境では、選択して Ctrl+C してもらう
      getSelection()?.selectAllChildren(logPre);
      b.textContent = '選択しました。Ctrl+C でコピーしてください';
    }
  });
  /** エラーを一覧の場所に出し、記録にも残して開いておく */
  const showError = (prefix: string, e: unknown) => {
    const t = errText(e);
    log(`エラー: ${prefix}${t}`);
    if ((e as Error)?.stack) log(String((e as Error).stack));
    files.innerHTML = `<p class="error box">${esc(prefix + t)}<br><small>下の「記録」をコピーして伝えてください。</small></p>`;
    diag.open = true;
  };

  // 一覧を出したあとは「別のフォルダを選ぶ」だけを控えめに残す
  const setPickSecondary = () => {
    pick.classList.remove('primary');
    pick.innerHTML = `${ICON_FOLDER}別のフォルダを選ぶ`;
  };

  const getName = () => {
    const n = nameInput.value.trim();
    if (!n) {
      nameInput.focus();
      nameInput.classList.add('need');
      return null;
    }
    saveName(n);
    return n;
  };

  const showFiles = async (h: FileSystemDirectoryHandle) => {
    const { names, skipped } = await listXlsx(h);
    reuse.hidden = true;
    setPickSecondary();
    const head = `<div class="folder-name">${ICON_FOLDER}${esc(h.name)}<span class="count">${names.length} 件</span></div>`;
    if (!names.length) {
      const items = skipped
        .slice(0, 30)
        .map((s) => `<li>${esc(s.name)} <span class="hint">… ${esc(s.reason)}</span></li>`)
        .join('');
      const more = skipped.length > 30 ? `<li class="hint">…ほか ${skipped.length - 30} 件</li>` : '';
      const found = skipped.length
        ? `<p class="hint">このフォルダで見つかったもの（${skipped.length} 件。一覧に出さない理由つき）</p><ul class="skipped" data-test="skipped">${items}${more}</ul>`
        : '<p class="hint">このフォルダの中は空に見えます（ファイルもフォルダも見つかりませんでした）。</p>';
      files.innerHTML = `${head}<p class="empty">このフォルダに .xlsx がありません。</p>${found}`;
      diag.open = true;
      return;
    }
    files.innerHTML = `${head}<ul class="file-list">${names
      .map(
        (n) =>
          `<li><button class="file-btn" data-file="${esc(n)}" data-test="file">${ICON_SHEET}<span class="fname">${esc(n)}</span><span class="go">開く</span></button></li>`,
      )
      .join('')}</ul>`;
    for (const b of files.querySelectorAll<HTMLButtonElement>('.file-btn')) {
      b.addEventListener('click', () => {
        const name = getName();
        if (name) void openFile(h, b.dataset.file!, name);
      });
    }
  };

  pick.addEventListener('click', async () => {
    log('「フォルダを選ぶ」を押しました');
    let h: FileSystemDirectoryHandle;
    try {
      h = (await (window as any).showDirectoryPicker({ mode: 'readwrite', id: 'coedit' })) as FileSystemDirectoryHandle;
      log(`選んだフォルダ: ${h.name}`);
    } catch (e) {
      // 取り消しは記録だけ（Chrome が開けないフォルダを止めたときも、取り消し扱いになることがある）
      if ((e as DOMException).name === 'AbortError') log(`フォルダの選択が取り消されました（${errText(e)}）`);
      else showError('フォルダを選べませんでした：', e);
      return;
    }
    try {
      if (!(await ensurePermission(h, true))) {
        log('書き込みが許可されませんでした');
        files.innerHTML = '<p class="error box">フォルダへの書き込みが許可されませんでした。</p>';
        diag.open = true;
        return;
      }
      await saveFolder(h);
      await showFiles(h);
    } catch (e) {
      showError(`「${h.name}」を読めませんでした：`, e);
    }
  });

  // 前回のフォルダ（許可はクリックのときに求める）
  void loadFolder().then((h) => {
    if (!h) return;
    reuse.hidden = false;
    reuse.innerHTML = `${ICON_FOLDER}前回の「${esc(h.name)}」を開く`;
    setPickSecondary();
    reuse.addEventListener('click', async () => {
      log(`前回のフォルダ「${h.name}」を開きます`);
      try {
        if (!(await ensurePermission(h, true))) {
          files.innerHTML = '<p class="error box">フォルダへの書き込みが許可されませんでした。「別のフォルダを選ぶ」から選び直してください。</p>';
          return;
        }
        await showFiles(h);
      } catch (e) {
        showError('前回のフォルダを開けませんでした（「別のフォルダを選ぶ」から選び直してください）：', e);
      }
    });
  });
}

async function openFile(h: FileSystemDirectoryHandle, fileName: string, name: string, c: Config = config) {
  log(`「${fileName}」を開きます（方式: ${c.mode}）`);
  app.innerHTML = `<div class="loading">「${esc(fileName)}」を読み込んでいます…</div>`;
  try {
    const opts = { dir: new FsaDir(h), fileName, id: tabId(), name, timing: timingOf(c) };
    const session = c.mode === 'save' ? new MergeSession(opts) : new Session(opts);
    await session.open();
    session.start();
    const editor = new Editor(app, session, (other) => {
      // 読み取り専用の部品を除いた別名のファイルを開く（今のファイルの印を消してから）
      editor.dispose();
      current = null;
      void session.leave().finally(() => openFile(h, other, name, c).catch(() => {}));
    });
    current = { session, editor };
    document.title = `${fileName} - Excel 共同編集`;
    (app.querySelector('.grid-wrap') as HTMLElement).focus();
    return session;
  } catch (e) {
    log(`「${fileName}」を開けませんでした: ${errText(e)}`);
    if ((e as Error)?.stack) log(String((e as Error).stack));
    // 書き込みの途中で失敗したなどで壊れている：読める控えがあれば、戻すかを聞く
    if (e instanceof BrokenXlsxError) {
      const dir = new FsaDir(h);
      const good = await findGoodBackup(dir, fileName).catch(() => null);
      if (good) {
        const when = new Date(good.lastModified).toLocaleString('ja-JP');
        const msg = `${fileName} が壊れていて読めません（このツールで読めないだけのこともあります）。\n${when} の控え（${good.name}）から戻しますか？\n（今のファイルは控えのフォルダに残します。控えの後に保存された変更は入りません）`;
        if (confirm(msg)) {
          try {
            await restoreBackup(dir, fileName, good.name, good.brokenHash);
          } catch (e2) {
            showStart(`控えから戻せませんでした：${String((e2 as Error).message ?? e2)}`);
            throw e2;
          }
          // 開き直しの失敗は、開き直した側で画面に出す
          return await openFile(h, fileName, name, c);
        }
      } else {
        showStart(`開けませんでした：${e.message}。読める控えもありません`);
        throw e;
      }
    }
    showStart(`開けませんでした：${String((e as Error).message ?? e)}`);
    throw e;
  }
}

// 閉じるときは自分の印を消す（届かなくても10秒で他の人の画面から消える）
window.addEventListener('pagehide', () => {
  if (current) void current.session.leave();
});
window.addEventListener('beforeunload', (e) => {
  const s = current?.session;
  // save 方式の未保存の変更は、この画面の中にしか無い
  // 行・列の挿入・削除を待つ間の変更は、まだどこにも書いていない
  if (s?.editing || current?.editor.isEditing || s?.structPending || (s instanceof MergeSession && s.unsavedCount > 0)) e.preventDefault();
});

// 画面テスト用：フォルダの選択画面を通さずに開く
(window as any).coeditTest = {
  openFolder: (h: FileSystemDirectoryHandle, fileName: string, name: string, c?: Partial<Config>) =>
    openFile(h, fileName, name, { ...config, ...c }),
  config,
  get session() {
    return current?.session;
  },
  get editor() {
    return current?.editor;
  },
};

installErrorHandlers();
logEnv();
log(`設定: 方式 ${config.mode}（coedit.config.js ${(window as any).COEDIT_CONFIG ? 'あり' : 'なし'}）`);
showStart();
