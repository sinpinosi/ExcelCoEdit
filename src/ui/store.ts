/** 前回選んだフォルダのハンドルと名前を覚えておく（IndexedDB / localStorage） */

const DB = 'excel-coedit';
const STORE = 'handles';

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function saveFolder(h: FileSystemDirectoryHandle) {
  try {
    const db = await openDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).put(h, 'folder');
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    // 覚えられなくても次回選び直せばよい
  }
}

export async function loadFolder(): Promise<FileSystemDirectoryHandle | null> {
  try {
    const db = await openDb();
    return await new Promise((resolve) => {
      const req = db.transaction(STORE).objectStore(STORE).get('folder');
      req.onsuccess = () => resolve((req.result as FileSystemDirectoryHandle) ?? null);
      req.onerror = () => resolve(null);
    });
  } catch {
    return null;
  }
}

const get = (k: string) => {
  try {
    return localStorage.getItem(k);
  } catch {
    return null;
  }
};
const set = (k: string, v: string) => {
  try {
    localStorage.setItem(k, v);
  } catch {
    // 保存できない環境では毎回入力
  }
};

export const loadName = () => get('coedit-name') ?? '';
export const saveName = (n: string) => set('coedit-name', n);

/**
 * 参加ID（ページを読み込むたびに新しく作る）。
 * sessionStorage に残すと、タブを複製したときに2つのタブが同じ ID になり、ops と presence を取り合う。
 */
export function tabId(): string {
  return Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4);
}
