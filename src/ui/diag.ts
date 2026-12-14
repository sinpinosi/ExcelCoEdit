/**
 * 不具合を調べるための記録。開始画面の「記録」に出し、コピーして報告してもらう。
 * 予期しないエラー（拾い漏れた例外・Promise の失敗）は画面の上に赤い帯で出す。
 */

const lines: string[] = [];
const listeners = new Set<() => void>();
const MAX = 300;

const stamp = () => new Date().toLocaleTimeString('ja-JP', { hour12: false });

export function log(msg: string) {
  lines.push(`${stamp()} ${msg}`);
  if (lines.length > MAX) lines.splice(0, lines.length - MAX);
  console.info('[coedit]', msg);
  for (const f of listeners) f();
}

export const logText = () => lines.join('\n');

export function onLog(f: () => void) {
  listeners.add(f);
  return () => listeners.delete(f);
}

/** エラーを「名前: 内容」の1行にする（DOMException は name に種類が入る） */
export function errText(e: unknown): string {
  if (e && typeof e === 'object' && 'message' in e) {
    const name = (e as { name?: string }).name;
    const msg = String((e as { message?: string }).message ?? '');
    return name && name !== 'Error' ? `${name}: ${msg}` : msg || String(name ?? e);
  }
  return String(e);
}

/** フォルダの中の1件を一覧に出すか。出さないときはその理由を返す */
export function classifyEntry(name: string, kind: string): 'ok' | string {
  if (kind !== 'file') return 'フォルダ（中は見ない）';
  if (name.startsWith('~$')) return 'Excel の作業用の一時ファイル';
  if (/\.(xlsx|xlsm)$/i.test(name)) return 'ok';
  if (/\.xls$/i.test(name)) return '.xls（古い形式。.xlsx で保存し直すと開ける）';
  if (/\.(xlsb|csv)$/i.test(name)) return '対応していない形式';
  return 'Excel のファイルではない';
}

/** 起動時の環境を記録する */
export function logEnv() {
  log(`開いた場所: ${location.href}`);
  log(`ブラウザ: ${navigator.userAgent}`);
  log(`フォルダを開く機能: ${'showDirectoryPicker' in window ? 'あり' : 'なし'} / isSecureContext: ${window.isSecureContext}`);
}

function showFatal(text: string) {
  let bar = document.getElementById('coedit-fatal');
  if (!bar) {
    bar = document.createElement('div');
    bar.id = 'coedit-fatal';
    bar.setAttribute('data-test', 'fatal');
    bar.style.cssText =
      'position:fixed;left:0;right:0;top:0;z-index:9999;padding:8px 12px;background:#9b3a2e;color:#fff;font:13px/1.6 sans-serif;white-space:pre-wrap;max-height:40vh;overflow:auto';
    const close = document.createElement('button');
    close.textContent = '×';
    close.style.cssText = 'float:right;background:none;border:0;color:#fff;font-size:16px;cursor:pointer';
    close.onclick = () => bar!.remove();
    bar.append(close, document.createElement('div'));
    document.body.append(bar);
  }
  const body = bar.lastElementChild!;
  body.textContent = `${body.textContent ? `${body.textContent}\n` : ''}予期しないエラー：${text}`;
}

/** 拾い漏れたエラーを記録し、画面にも出す */
export function installErrorHandlers() {
  window.addEventListener('error', (ev) => {
    const where = ev.filename ? `（${ev.filename.split('/').pop()}:${ev.lineno}）` : '';
    const t = `${ev.error ? errText(ev.error) : ev.message}${where}`;
    log(`エラー: ${t}`);
    if (ev.error?.stack) log(String(ev.error.stack));
    showFatal(t);
  });
  window.addEventListener('unhandledrejection', (ev) => {
    const t = errText(ev.reason);
    log(`エラー（Promise）: ${t}`);
    if (ev.reason?.stack) log(String(ev.reason.stack));
    showFatal(t);
  });
}
