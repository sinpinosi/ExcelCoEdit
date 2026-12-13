/**
 * フォルダの読み書きの抽象化。
 * 本番は File System Access API（FileSystemDirectoryHandle）、単体テストはメモリ上の偽フォルダを使う。
 * OPFS（navigator.storage.getDirectory()）も FileSystemDirectoryHandle なので、画面テストでは OPFS を渡す。
 */

export interface FileInfo {
  bytes: Uint8Array;
  lastModified: number;
}

export interface Dir {
  readonly name: string;
  getDir(name: string, create?: boolean): Promise<Dir>;
  /** ファイルが無ければ null */
  read(name: string): Promise<FileInfo | null>;
  /** 指定位置から後ろだけ読む（追記型ログの差分読み込み用）。size は読んだ時点のファイルサイズ */
  readFrom(name: string, offset: number): Promise<{ bytes: Uint8Array; size: number } | null>;
  write(name: string, bytes: Uint8Array): Promise<void>;
  append(name: string, bytes: Uint8Array): Promise<void>;
  lastModified(name: string): Promise<number | null>;
  /** ファイルの大きさ（無ければ null） */
  size(name: string): Promise<number | null>;
  list(): Promise<{ name: string; kind: 'file' | 'directory' }[]>;
  remove(name: string): Promise<void>;
}

const enc = new TextEncoder();
const dec = new TextDecoder();
export const toBytes = (s: string) => enc.encode(s);
export const toText = (b: Uint8Array) => dec.decode(b);

/* ---------- File System Access API ---------- */

export class FsaDir implements Dir {
  constructor(private readonly h: FileSystemDirectoryHandle) {}
  get name() {
    return this.h.name;
  }
  get handle() {
    return this.h;
  }
  async getDir(name: string, create = true): Promise<Dir> {
    return new FsaDir(await this.h.getDirectoryHandle(name, { create }));
  }
  private async file(name: string): Promise<File | null> {
    try {
      const fh = await this.h.getFileHandle(name);
      return await fh.getFile();
    } catch (e) {
      if (e instanceof DOMException && e.name === 'NotFoundError') return null;
      throw e;
    }
  }
  async read(name: string): Promise<FileInfo | null> {
    const f = await this.file(name);
    if (!f) return null;
    return { bytes: new Uint8Array(await f.arrayBuffer()), lastModified: f.lastModified };
  }
  async readFrom(name: string, offset: number) {
    const f = await this.file(name);
    if (!f) return null;
    if (f.size <= offset) return { bytes: new Uint8Array(0), size: f.size };
    return { bytes: new Uint8Array(await f.slice(offset).arrayBuffer()), size: f.size };
  }
  async write(name: string, bytes: Uint8Array) {
    const fh = await this.h.getFileHandle(name, { create: true });
    const w = await fh.createWritable({ keepExistingData: false });
    await w.write(bytes as unknown as BufferSource);
    await w.close();
  }
  async append(name: string, bytes: Uint8Array) {
    const fh = await this.h.getFileHandle(name, { create: true });
    const size = (await fh.getFile()).size;
    const w = await fh.createWritable({ keepExistingData: true });
    await w.seek(size);
    await w.write(bytes as unknown as BufferSource);
    await w.close();
  }
  async lastModified(name: string) {
    const f = await this.file(name);
    return f ? f.lastModified : null;
  }
  async size(name: string) {
    const f = await this.file(name);
    return f ? f.size : null;
  }
  async list() {
    const out: { name: string; kind: 'file' | 'directory' }[] = [];
    for await (const [name, h] of this.h.entries()) out.push({ name, kind: h.kind });
    return out;
  }
  async remove(name: string) {
    try {
      await this.h.removeEntry(name);
    } catch (e) {
      if (e instanceof DOMException && e.name === 'NotFoundError') return;
      throw e;
    }
  }
}

/* ---------- メモリ上の偽フォルダ（単体テスト用） ---------- */

export class MemDir implements Dir {
  files = new Map<string, FileInfo>();
  dirs = new Map<string, MemDir>();
  constructor(
    readonly name: string,
    private readonly clock: () => number = () => Date.now(),
  ) {}
  async getDir(name: string, create = true): Promise<Dir> {
    let d = this.dirs.get(name);
    if (!d) {
      if (!create) throw new DOMException('not found', 'NotFoundError');
      d = new MemDir(name, this.clock);
      this.dirs.set(name, d);
    }
    return d;
  }
  async read(name: string) {
    const f = this.files.get(name);
    return f ? { bytes: f.bytes.slice(), lastModified: f.lastModified } : null;
  }
  async readFrom(name: string, offset: number) {
    const f = this.files.get(name);
    if (!f) return null;
    return { bytes: f.bytes.slice(offset), size: f.bytes.length };
  }
  async write(name: string, bytes: Uint8Array) {
    this.files.set(name, { bytes: bytes.slice(), lastModified: this.clock() });
  }
  async append(name: string, bytes: Uint8Array) {
    const old = this.files.get(name)?.bytes ?? new Uint8Array(0);
    const nb = new Uint8Array(old.length + bytes.length);
    nb.set(old);
    nb.set(bytes, old.length);
    this.files.set(name, { bytes: nb, lastModified: this.clock() });
  }
  async lastModified(name: string) {
    return this.files.get(name)?.lastModified ?? null;
  }
  async size(name: string) {
    return this.files.get(name)?.bytes.length ?? null;
  }
  async list() {
    return [
      ...[...this.files.keys()].map((name) => ({ name, kind: 'file' as const })),
      ...[...this.dirs.keys()].map((name) => ({ name, kind: 'directory' as const })),
    ];
  }
  async remove(name: string) {
    this.files.delete(name);
    this.dirs.delete(name);
  }
}
