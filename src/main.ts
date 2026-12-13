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
  if ((await h.queryPermission({ mode: 'readwrite' })) === 'granted') return true;
  if (!ask || !h.requestPermission) return false;
  return (await h.requestPermission({ mode: 'readwrite' })) === 'granted';
}

async function listXlsx(h: FileSystemDirectoryHandle): Promise<string[]> {
  const names: string[] = [];
  for await (const [name, entry] of (h as any).entries() as AsyncIterable<[string, FileSystemHandle]>) {
    if (entry.kind === 'file' && /\.(xlsx|xlsm)$/i.test(name) && !name.startsWith('~$')) names.push(name);
  }
  return names.sort((a, b) => a.localeCompare(b, 'ja'));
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
      </div>
    </div>`;
  renderCheck(app.querySelector<HTMLElement>('.check')!);
  const nameInput = app.querySelector<HTMLInputElement>('.name')!;
  const files = app.querySelector<HTMLElement>('.files')!;
  const reuse = app.querySelector<HTMLButtonElement>('.reuse')!;
  const pick = app.querySelector<HTMLButtonElement>('.pick')!;
  nameInput.addEventListener('input', () => nameInput.classList.remove('need'));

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
    const names = await listXlsx(h);
    reuse.hidden = true;
    setPickSecondary();
    const head = `<div class="folder-name">${ICON_FOLDER}${esc(h.name)}<span class="count">${names.length} 件</span></div>`;
    if (!names.length) {
      files.innerHTML = `${head}<p class="empty">このフォルダに .xlsx がありません。</p>`;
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
    try {
      const h = (await (window as any).showDirectoryPicker({ mode: 'readwrite', id: 'coedit' })) as FileSystemDirectoryHandle;
      if (!(await ensurePermission(h, true))) {
        files.innerHTML = '<p class="error box">フォルダへの書き込みが許可されませんでした。</p>';
        return;
      }
      await saveFolder(h);
      await showFiles(h);
    } catch (e) {
      if ((e as DOMException).name !== 'AbortError') files.innerHTML = `<p class="error box">${esc(String((e as Error).message ?? e))}</p>`;
    }
  });

  // 前回のフォルダ（許可はクリックのときに求める）
  void loadFolder().then((h) => {
    if (!h) return;
    reuse.hidden = false;
    reuse.innerHTML = `${ICON_FOLDER}前回の「${esc(h.name)}」を開く`;
    setPickSecondary();
    reuse.addEventListener('click', async () => {
      try {
        if (!(await ensurePermission(h, true))) {
          files.innerHTML = '<p class="error box">フォルダへの書き込みが許可されませんでした。「別のフォルダを選ぶ」から選び直してください。</p>';
          return;
        }
        await showFiles(h);
      } catch (e) {
        files.innerHTML = `<p class="error box">前回のフォルダを開けませんでした（${esc(String((e as Error).message ?? e))}）。「別のフォルダを選ぶ」から選び直してください。</p>`;
      }
    });
  });
}

async function openFile(h: FileSystemDirectoryHandle, fileName: string, name: string, c: Config = config) {
  app.innerHTML = `<div class="loading">「${esc(fileName)}」を読み込んでいます…</div>`;
  try {
    const opts = { dir: new FsaDir(h), fileName, id: tabId(), name, timing: timingOf(c) };
    const session = c.mode === 'save' ? new MergeSession(opts) : new Session(opts);
    await session.open();
    session.start();
    const editor = new Editor(app, session);
    current = { session, editor };
    document.title = `${fileName} - Excel 共同編集`;
    (app.querySelector('.grid-wrap') as HTMLElement).focus();
    return session;
  } catch (e) {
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
  if (s?.editing || current?.editor.isEditing || (s instanceof MergeSession && s.unsavedCount > 0)) e.preventDefault();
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

showStart();
