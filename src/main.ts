/**
 * 開始画面：名前の入力 → フォルダの選択 → .xlsx の選択 → 編集画面。
 * 「対応状況チェック」もここから開く。
 */
import './style.css';
import { FsaDir } from './core/fs';
import { Session } from './core/session';
import { renderCheck } from './ui/check';
import { Editor } from './ui/editor';
import { loadFolder, loadName, saveFolder, saveName, tabId } from './ui/store';

const app = document.getElementById('app')!;
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

let current: { session: Session; editor: Editor } | null = null;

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

function showStart(message = '') {
  const supported = 'showDirectoryPicker' in window;
  app.innerHTML = `
    <div class="start">
      <h1>Excel 共同編集</h1>
      ${message ? `<p class="error">${esc(message)}</p>` : ''}
      ${supported ? '' : '<p class="error">このブラウザではフォルダを開けません。パソコン版の Chrome か Edge で開いてください。</p>'}
      <label>あなたの名前（他の人の画面に表示されます）<br><input class="name" data-test="name" maxlength="20" value="${esc(loadName())}" /></label>
      <div class="buttons">
        <button class="pick" data-test="pick-folder" ${supported ? '' : 'disabled'}>フォルダを選ぶ</button>
        <button class="reuse" data-test="reuse-folder" hidden></button>
      </div>
      <div class="files" data-test="files"></div>
      <details class="check-box"><summary>対応状況チェック（使われている関数を調べる）</summary><div class="check"></div></details>
      <details class="rules"><summary>使うときの決まり</summary>
        <ul>
          <li>編集はこのツールからだけ行ってください。Excel で直接開いて保存すると、このツールの変更とぶつかります。</li>
          <li>入力した内容はすぐ他の人に届きますが、.xlsx に書き込まれるのは「保存」を押したときと、自動保存のとき（手が止まって1分後。編集が続いていても5分ごと）です。</li>
          <li>保存の前の .xlsx は、同じフォルダの「（ファイル名）.coedit/backup」に控えとして残ります（最大20個。「保存」を押したときは毎回、自動保存では30分に1個）。</li>
        </ul>
      </details>
    </div>`;
  renderCheck(app.querySelector<HTMLElement>('.check')!);
  const nameInput = app.querySelector<HTMLInputElement>('.name')!;
  const files = app.querySelector<HTMLElement>('.files')!;
  const reuse = app.querySelector<HTMLButtonElement>('.reuse')!;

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
    if (!names.length) {
      files.innerHTML = `<p>「${esc(h.name)}」に .xlsx がありません。</p>`;
      return;
    }
    files.innerHTML = `<p>「${esc(h.name)}」の中のファイル：</p><ul>${names
      .map((n) => `<li><button class="file-btn" data-file="${esc(n)}" data-test="file">${esc(n)}</button></li>`)
      .join('')}</ul>`;
    for (const b of files.querySelectorAll<HTMLButtonElement>('.file-btn')) {
      b.addEventListener('click', () => {
        const name = getName();
        if (name) void openFile(h, b.dataset.file!, name);
      });
    }
  };

  app.querySelector('.pick')!.addEventListener('click', async () => {
    try {
      const h = (await (window as any).showDirectoryPicker({ mode: 'readwrite', id: 'coedit' })) as FileSystemDirectoryHandle;
      if (!(await ensurePermission(h, true))) {
        files.innerHTML = '<p class="error">フォルダへの書き込みが許可されませんでした。</p>';
        return;
      }
      await saveFolder(h);
      await showFiles(h);
    } catch (e) {
      if ((e as DOMException).name !== 'AbortError') files.innerHTML = `<p class="error">${esc(String((e as Error).message ?? e))}</p>`;
    }
  });

  // 前回のフォルダ（許可はクリックのときに求める）
  void loadFolder().then((h) => {
    if (!h) return;
    reuse.hidden = false;
    reuse.textContent = `前回のフォルダ「${h.name}」を開く`;
    reuse.addEventListener('click', async () => {
      try {
        if (!(await ensurePermission(h, true))) {
          files.innerHTML = '<p class="error">フォルダへの書き込みが許可されませんでした。「フォルダを選ぶ」から選び直してください。</p>';
          return;
        }
        await showFiles(h);
      } catch (e) {
        files.innerHTML = `<p class="error">前回のフォルダを開けませんでした（${esc(String((e as Error).message ?? e))}）。「フォルダを選ぶ」から選び直してください。</p>`;
      }
    });
  });
}

async function openFile(h: FileSystemDirectoryHandle, fileName: string, name: string, opts: { intervalMs?: number } = {}) {
  app.innerHTML = `<div class="loading">「${esc(fileName)}」を読み込んでいます…</div>`;
  try {
    const session = new Session({ dir: new FsaDir(h), fileName, id: tabId(), name });
    await session.open();
    session.start(opts.intervalMs ?? 1000);
    const editor = new Editor(app, session);
    current = { session, editor };
    document.title = `${fileName} - Excel 共同編集`;
    (app.querySelector('.grid-wrap') as HTMLElement).focus();
    return session;
  } catch (e) {
    showStart(`開けませんでした：${String((e as Error).message ?? e)}`);
    throw e;
  }
}

// 閉じるときは自分の印を消す（届かなくても10秒で他の人の画面から消える）
window.addEventListener('pagehide', () => {
  if (current) void current.session.leave();
});
window.addEventListener('beforeunload', (e) => {
  if (current?.session.editing) e.preventDefault();
});

// 画面テスト用：フォルダの選択画面を通さずに開く
(window as any).coeditTest = {
  openFolder: (h: FileSystemDirectoryHandle, fileName: string, name: string) => openFile(h, fileName, name),
  get session() {
    return current?.session;
  },
  get editor() {
    return current?.editor;
  },
};

showStart();
