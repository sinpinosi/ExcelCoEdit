import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import { MemDir, toBytes, toText } from '../../src/core/fs';
import { linkAlive, sheetContent } from '../../src/core/links';
import { MergeSession } from '../../src/core/mergeSession';
import { Sheet } from '../../src/core/model';
import { LOCK_LOST, STRUCT_CHAINED, Session, lockWaitMs, plainOp, shiftRecord } from '../../src/core/session';
import type { StructOp } from '../../src/core/structure';
import { readXlsx } from '../../src/core/xlsxio';

/** 行・列の挿入・削除（realtime 方式） */

async function sampleXlsx(): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = 1;
  ws.getCell('A2').value = 2;
  ws.getCell('A3').value = 3;
  ws.getCell('B1').value = { formula: 'SUM(A1:A3)', result: 6 };
  return new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

const yieldNow = async () => {
  for (let i = 0; i < 5; i++) await Promise.resolve();
};

async function setup(names: string[]) {
  const t = { now: 1_800_000_000_000 };
  const root = new MemDir('share', () => t.now);
  await root.write('売上.xlsx', await sampleXlsx());
  const mk = (n: string) =>
    new Session({
      dir: root,
      fileName: '売上.xlsx',
      id: n,
      name: n.toUpperCase(),
      now: () => t.now,
      sleep: async (ms) => {
        await yieldNow();
        t.now += ms;
        await yieldNow();
      },
    });
  const sessions: Session[] = [];
  for (const n of names) {
    const s = mk(n);
    await s.open();
    sessions.push(s);
  }
  for (const s of sessions) await s.tick();
  return { t, root, sessions, mk };
}

const val = (s: Session | MergeSession, row: number, col: number) => s.engine.value(s.workbook.sheet('S')!, row, col).value;
const P = (row: number, col: number) => ({ sheet: 'S', row, col });
const ins = (at: number, n = 1, axis: 'row' | 'col' = 'row'): StructOp => ({ sheet: 'S', axis, at, n });
const del = (at: number, n = 1, axis: 'row' | 'col' = 'row'): StructOp => ({ sheet: 'S', axis, at, n: -n });

/** 確認の読み込みで自分の印を見せた直後に、他の人（c）の印へ替える（相手の書き込みが確認の待ちより遅れて届いた） */
async function stealAfterConfirm(root: MemDir) {
  const work = (await root.getDir('売上.xlsx.coedit')) as MemDir;
  const read = work.read.bind(work);
  let n = 0;
  work.read = async (name: string) => {
    const f = await read(name);
    if (name === 'save.lock' && f && ++n === 1) await work.write('save.lock', toBytes(JSON.stringify({ id: 'c', name: 'C', token: 'c-token' })));
    return f;
  };
  return work;
}

describe('行・列の挿入・削除（realtime）', () => {
  it('挿入すると自分も相手も読み直し、保存前の編集も新しい位置に残る', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.commit(P(2, 1), '20');
    await b.tick();
    const got: (StructOp[] | null)[] = [];
    a.onStruct = (ops) => got.push(ops);
    b.onStruct = (ops) => got.push(ops);
    const r = await a.structure(ins(1));
    expect(r.ok).toBe(true);
    expect(val(a, 2, 1)).toBe(1);
    expect(val(a, 3, 1)).toBe(20);
    expect(val(a, 2, 2)).toBe(24);
    await b.tick();
    expect(val(b, 3, 1)).toBe(20);
    expect(val(b, 2, 2)).toBe(24);
    expect(got).toEqual([[], [ins(1)]]);
    // 履歴と state が残る
    const work = await root.getDir('売上.xlsx.coedit');
    expect(JSON.parse(toText((await work.read('struct.json'))!.bytes)).map(plainOp)).toEqual([ins(1)]);
    expect(JSON.parse(toText((await work.read('state.json'))!.bytes)).ep).toBe(1);
  });

  it('読み直す前に古い位置で書いた編集は、付け替えて当てる（消えた行の編集は捨てる）', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await a.structure(del(2));
    // b はまだ読み直していない（A3 は今の A2、A2 は消えた行）
    await b.commit(P(3, 1), '30');
    await b.commit(P(2, 1), '消えた');
    await b.commit(P(1, 3), '=A3*10');
    await b.tick();
    await a.tick();
    for (const s of [a, b]) {
      expect(val(s, 2, 1)).toBe(30);
      expect(val(s, 3, 1)).toBeNull();
      expect(val(s, 1, 3)).toBe(300);
      expect(s.workbook.sheet('S')!.get(1, 3)?.f).toBe('A2*10');
    }
  });

  it('読み直す前に保存しようとしても、外の変更とはみなさない', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.structure(ins(1, 2));
    await b.commit(P(1, 1), '先頭');
    const r = await b.save();
    expect(r.ok).toBe(true);
    const wb = (await readXlsx('売上.xlsx', (await root.read('売上.xlsx'))!.bytes)).wb;
    expect(wb.sheet('S')!.get(1, 1)).toBeUndefined();
    expect(wb.sheet('S')!.get(3, 1)?.v).toBe('先頭'); // 古い A1 は今の A3
    expect(wb.sheet('S')!.get(3, 2)?.f).toBe('SUM(A3:A5)');
  });

  it('後から開いた人も、書き戻されていない古い位置の編集を付け替えて当てる', async () => {
    const { sessions: [a, b], mk } = await setup(['a', 'b']);
    await b.commit(P(3, 1), 'b の編集');
    await a.structure(ins(1, 1, 'col'));
    const c = mk('c');
    await c.open();
    expect(val(c, 3, 2)).toBe('b の編集');
    expect(c.workbook.sheet('S')!.get(1, 3)?.f).toBe('SUM(B1:B3)');
  });

  it('できない操作は文言を返し、何も書かない', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    const before = (await root.read('売上.xlsx'))!.bytes;
    const r = await a.structure({ sheet: 'X', axis: 'row', at: 1, n: 1 });
    expect(r.ok).toBe(false);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(before);
    expect(await (await root.getDir('売上.xlsx.coedit')).read('struct.json')).toBeNull();
  });

  it('読み直す前に古い位置で変えた列幅は、付け替えて当てる', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await a.structure(ins(1, 1, 'col'));
    // b はまだ読み直していない（古い B 列は今の C 列）
    await b.setColWidths([{ sheet: 'S', col: 2, width: 30 }]);
    await b.tick();
    await a.tick();
    for (const s of [a, b]) {
      expect(s.workbook.sheet('S')!.colWidths.get(3)).toBe(30);
      expect(s.workbook.sheet('S')!.colWidths.get(2)).toBeUndefined();
    }
  });

  it('選んだ後で他の人の行・列の操作が入ったら、当てずに知らせる', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.structure(ins(1));
    const r = await b.structure(ins(1));
    expect(r.ok).toBe(false);
    expect(!r.ok && r.detail).toMatch(/位置が変わりました/);
    const work = await root.getDir('売上.xlsx.coedit');
    expect(JSON.parse(toText((await work.read('struct.json'))!.bytes)).map(plainOp)).toEqual([ins(1)]);
    // 取り込んだ後なら当てられる
    expect((await b.structure(ins(1))).ok).toBe(true);
  });

  it('確認の後で他の人の印に替わっていたら、.xlsx も履歴も書かずに止める', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    const before = (await root.read('売上.xlsx'))!.bytes;
    const work = await stealAfterConfirm(root);
    await expect(a.structure(ins(1))).rejects.toThrow(LOCK_LOST);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(before);
    expect(await work.read('struct.json')).toBeNull();
    expect(JSON.parse(toText((await work.read('save.lock'))!.bytes)).token).toBe('c-token');
    // 先に見せていた結果は、画面が片付ける（endPreview の後に届いた結果は捨てる）
    a.endPreview();
    await new Promise((res) => setTimeout(res, 50));
    expect(a.endPreview()).toBe(false);
    expect(val(a, 1, 1)).toBe(1);
  });

  it('履歴を書く間に他の人の印に替わったら、.xlsx は書かない', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    const before = (await root.read('売上.xlsx'))!.bytes;
    const work = (await root.getDir('売上.xlsx.coedit')) as MemDir;
    const write = work.write.bind(work);
    work.write = async (name: string, bytes: Uint8Array) => {
      await write(name, bytes);
      if (name === 'struct.json') await write('save.lock', toBytes(JSON.stringify({ id: 'c', name: 'C', token: 'c-token' })));
    };
    await expect(a.structure(ins(1))).rejects.toThrow(LOCK_LOST);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(before);
    expect(JSON.parse(toText((await work.read('state.json'))!.bytes)).ep ?? 0).toBe(0);
  });

  it('ロックの確認を待つ間に、挿入の結果を先に見せる（手元のブックは書き終わるまで変えない）', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    const gates: (() => void)[] = [];
    (a as any).sleep = (ms: number) => new Promise<void>((r) => gates.push(() => { t.now += ms; r(); }));
    let shown = 0;
    a.onPreview = () => shown++;
    const p = a.structure(ins(1));
    while (!gates.length || !shown) await new Promise((res) => setTimeout(res, 0));
    expect(a.workbook.sheet('S')!.get(2, 1)?.v).toBe(1);
    expect(a.viewEngine.value(a.workbook.sheet('S')!, 2, 2).value).toBe(6);
    expect(a.engine.value(a.loaded.wb.sheet('S')!, 1, 1).value).toBe(1);
    expect((await fileSheet(root)).get(1, 1)?.v).toBe(1);
    gates.shift()!();
    expect((await p).ok).toBe(true);
    expect(shown).toBe(1);
    expect(a.endPreview()).toBe(false);
    expect(val(a, 2, 1)).toBe(1);
  });

  it('続けて2回挿入しても、すぐ画面に出て順に書く。待つ間の入力は、見えていた位置のまま書く', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    const got: (StructOp[] | null)[] = [];
    a.onStruct = (ops) => got.push(ops);
    let shown = 0;
    a.onPreview = () => shown++;
    const p1 = a.structure(ins(1));
    const p2 = a.structure(ins(1));
    expect(shown).toBe(2);
    expect(a.structPending).toBe(true);
    expect(a.workbook.sheet('S')!.get(3, 1)?.v).toBe(1);
    await a.commit(P(1, 1), '先頭');
    await a.setRowHeights([{ sheet: 'S', row: 4, height: 30 }]);
    expect(a.workbook.sheet('S')!.get(1, 1)?.v).toBe('先頭');
    expect((await p1).ok).toBe(true);
    expect((await p2).ok).toBe(true);
    expect(a.structPending).toBe(false);
    expect(got).toEqual([[]]);
    expect(val(a, 1, 1)).toBe('先頭');
    expect(val(a, 3, 1)).toBe(1);
    expect(a.workbook.sheet('S')!.get(3, 2)?.f).toBe('SUM(A3:A5)');
    expect(a.workbook.sheet('S')!.rowHeights.get(4)).toBe(30);
    const work = await root.getDir('売上.xlsx.coedit');
    expect(JSON.parse(toText((await work.read('struct.json'))!.bytes)).map(plainOp)).toEqual([ins(1), ins(1)]);
    expect((await fileSheet(root)).get(3, 1)?.v).toBe(1);
  });

  it('挿入と挿入の間の入力は、後の挿入の分もずらして書く', async () => {
    const { sessions: [a] } = await setup(['a']);
    const p1 = a.structure(ins(1));
    await a.commit(P(1, 1), '一つ目の後');
    const p2 = a.structure(ins(1));
    expect(a.workbook.sheet('S')!.get(2, 1)?.v).toBe('一つ目の後');
    await Promise.all([p1, p2]);
    expect(val(a, 2, 1)).toBe('一つ目の後');
    expect(val(a, 1, 1)).toBeNull();
    expect(val(a, 3, 1)).toBe(1);
  });

  it('先の操作ができなければ続く操作もやめ、画面を戻す。待つ間の入力は位置を戻して書き、消えた行の分は知らせる', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await a.structure(ins(1));
    // b はまだ読み直していない：b の操作は位置が変わったので断られる
    const got: (StructOp[] | null)[] = [];
    b.onStruct = (ops) => got.push(ops);
    const blocked: string[] = [];
    b.onBlocked = (m) => blocked.push(m);
    const p1 = b.structure(ins(1));
    const p2 = b.structure(ins(1));
    await b.commit(P(1, 1), '消える');
    await b.commit(P(3, 1), '残る'); // 見えている A3 は、元の A1
    const r1 = await p1;
    const r2 = await p2;
    expect(r1.ok).toBe(false);
    expect(!r1.ok && r1.detail).toMatch(/位置が変わりました/);
    expect(r2).toEqual(STRUCT_CHAINED);
    // 画面の位置 → 自分の2件を戻す → a の挿入を当てる
    expect(got).toEqual([[del(1), del(1), ins(1)]]);
    expect(blocked.some((m) => /1 件/.test(m))).toBe(true);
    expect(val(b, 2, 1)).toBe('残る');
    expect(val(b, 1, 1)).toBeNull();
    await a.tick();
    expect(val(a, 2, 1)).toBe('残る');
  });
});

/* ---------- save 方式 ---------- */

async function setupSave(names: string[], bytes?: Uint8Array) {
  const t = { now: 1_800_000_000_000 };
  const root = new MemDir('share', () => t.now);
  await root.write('売上.xlsx', bytes ?? (await sampleXlsx()));
  const mk = (n: string) =>
    new MergeSession({
      dir: root,
      fileName: '売上.xlsx',
      id: n,
      name: n.toUpperCase(),
      now: () => t.now,
      sleep: async (ms) => {
        t.now += ms;
      },
    });
  const sessions: MergeSession[] = [];
  for (const n of names) {
    const s = mk(n);
    await s.open();
    sessions.push(s);
  }
  return { t, root, sessions, mk };
}

const fileSheet = async (root: MemDir) => (await readXlsx('売上.xlsx', (await root.read('売上.xlsx'))!.bytes)).wb.sheet('S')!;

describe('行・列の挿入・削除（save）', () => {
  it('リンク付きのセルを消した後に行がずれても、元に戻せばリンクも戻る', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A2').value = { text: '開く', hyperlink: 'https://example.com/' };
    const { sessions: [a] } = await setupSave(['a'], new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer));
    await a.commit(P(2, 1), '');
    // 相手の行の挿入を取り込むときの付け替え
    await (a as unknown as { shiftLocal(ops: StructOp[]): Promise<void> }).shiftLocal([ins(1)]);
    const sh = () => a.workbook.sheet('S')!;
    const alive = () => linkAlive(sh().links.get(Sheet.key(3, 1))!, sheetContent(sh()));
    expect(alive()).toBe(false);
    await a.commit(P(3, 1), '開く');
    expect(alive()).toBe(true);
  });

  it('挿入すると .xlsx に書き、他の人は保存のときに自分の変更を新しい位置へ移してから合わせる', async () => {
    const { root, sessions: [a, b] } = await setupSave(['a', 'b']);
    const got: (StructOp[] | null)[] = [];
    a.onStruct = (ops) => got.push(ops);
    b.onStruct = (ops) => got.push(ops);
    await b.commit(P(2, 1), '20');
    await b.commit(P(1, 3), '=A3*10');
    const r = await a.structure(ins(1));
    expect(r.ok).toBe(true);
    expect(got).toEqual([[]]);
    expect(val(a, 2, 1)).toBe(1);
    expect(a.workbook.sheet('S')!.get(2, 2)?.f).toBe('SUM(A2:A4)');
    const work = await root.getDir('売上.xlsx.coedit');
    const recs = JSON.parse(toText((await work.read('struct.json'))!.bytes));
    expect(recs.map(plainOp)).toEqual([ins(1)]);
    expect(typeof recs[0].before).toBe('string');
    expect(typeof recs[0].after).toBe('string');
    expect((await b.save()).ok).toBe(true);
    expect(got).toEqual([[], [ins(1)]]);
    const sh = await fileSheet(root);
    expect(sh.get(3, 1)?.v).toBe(20);
    expect(sh.get(2, 3)?.f).toBe('A4*10');
    expect(sh.get(2, 2)?.f).toBe('SUM(A2:A4)');
    expect(sh.get(1, 1)).toBeUndefined();
    expect(val(b, 3, 1)).toBe(20);
  });

  it('消えた行の変更は捨て、残った行の変更だけを書く', async () => {
    const { root, sessions: [a, b] } = await setupSave(['a', 'b']);
    await b.commit(P(2, 1), '消えた');
    await b.commit(P(3, 1), '30');
    await a.structure(del(2));
    const r = await b.save();
    expect(r.ok).toBe(true);
    const sh = await fileSheet(root);
    expect(sh.get(2, 1)?.v).toBe(30);
    expect(sh.get(3, 1)).toBeUndefined();
    expect(sh.get(1, 2)?.f).toBe('SUM(A1:A2)');
    expect(b.unsavedCount).toBe(0);
  });

  it('未保存の変更があれば先に保存してから挿入する', async () => {
    const { root, sessions: [a] } = await setupSave(['a']);
    await a.commit(P(1, 1), '100');
    expect((await a.structure(ins(1, 1, 'col'))).ok).toBe(true);
    expect(a.unsavedCount).toBe(0);
    const sh = await fileSheet(root);
    expect(sh.get(1, 2)?.v).toBe(100);
    expect(sh.get(1, 3)?.f).toBe('SUM(B1:B3)');
  });

  it('挿入の後で別の人が保存していても、さらに古い人の変更は付け替える', async () => {
    const { root, sessions: [a, b, c] } = await setupSave(['a', 'b', 'c']);
    await c.commit(P(3, 1), 'c の編集');
    await a.structure(ins(1, 2));
    await b.commit(P(1, 1), 'b の編集');
    expect((await b.save()).ok).toBe(true);
    expect((await c.save()).ok).toBe(true);
    const sh = await fileSheet(root);
    expect(sh.get(3, 1)?.v).toBe('b の編集'); // b は読み直す前に古い A1 へ書いたので、今の A3
    expect(sh.get(5, 1)?.v).toBe('c の編集');
  });

  it('挿入の後で開いた人は付け替えない', async () => {
    const { root, sessions: [a], mk } = await setupSave(['a']);
    await a.structure(ins(1));
    const c = mk('c');
    await c.open();
    await c.commit(P(1, 1), '先頭');
    const other = mk('d');
    await other.open();
    await other.commit(P(4, 1), '末尾');
    expect((await other.save()).ok).toBe(true);
    expect((await c.save()).ok).toBe(true);
    const sh = await fileSheet(root);
    expect(sh.get(1, 1)?.v).toBe('先頭');
    expect(sh.get(4, 1)?.v).toBe('末尾');
  });

  it('列の幅・結合の変更も付け替える', async () => {
    const { root, sessions: [a, b] } = await setupSave(['a', 'b']);
    await b.setColWidths([{ sheet: 'S', col: 2, width: 30 }]);
    await b.setMerges([{ sheet: 'S', range: 'C1:D1', on: true }]);
    await a.structure(ins(1, 1, 'col'));
    expect((await b.save()).ok).toBe(true);
    const sh = await fileSheet(root);
    expect(sh.colWidths.get(3)).toBe(30);
    expect(sh.colWidths.get(2)).toBeUndefined();
    expect(sh.merges).toEqual(['D1:E1']);
  });

  it('できない操作は文言を返し、何も書かない', async () => {
    const { root, sessions: [a] } = await setupSave(['a']);
    const before = (await root.read('売上.xlsx'))!.bytes;
    const r = await a.structure({ sheet: 'X', axis: 'row', at: 1, n: 1 });
    expect(r.ok).toBe(false);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(before);
  });

  it('選んだ後で他の人の行・列の操作が入ったら、当てずに知らせる', async () => {
    const { root, sessions: [a, b] } = await setupSave(['a', 'b']);
    await a.structure(ins(1));
    const r = await b.structure(ins(1));
    expect(r.ok).toBe(false);
    expect(!r.ok && r.detail).toMatch(/位置が変わりました/);
    const work = await root.getDir('売上.xlsx.coedit');
    expect(JSON.parse(toText((await work.read('struct.json'))!.bytes)).map(plainOp)).toEqual([ins(1)]);
    expect((await b.structure(ins(1))).ok).toBe(true);
    expect((await fileSheet(root)).get(3, 1)?.v).toBe(1);
  });

  it('未保存の変更があっても、ロックの確認の待ちは1回で済む（読み書きが速ければ 0.5 秒）', async () => {
    const { t, root, sessions: [a] } = await setupSave(['a']);
    await a.commit(P(1, 1), '100');
    const t0 = t.now;
    expect((await a.structure(ins(1))).ok).toBe(true);
    expect(t.now - t0).toBe(500);
    expect(a.unsavedCount).toBe(0);
    const sh = await fileSheet(root);
    expect(sh.get(2, 1)?.v).toBe(100);
    expect(await (await root.getDir('売上.xlsx.coedit')).read('save.lock')).toBeNull();
  });

  it('先に保存するときにぶつかったら、選んでいる間はロックを外し、選んだ後に取り直して挿入する', async () => {
    const { root, sessions: [a, b] } = await setupSave(['a', 'b']);
    await a.commit(P(1, 1), '100');
    await b.commit(P(1, 1), '200');
    expect((await b.save()).ok).toBe(true);
    const work = await root.getDir('売上.xlsx.coedit');
    let asked = 0;
    a.resolveConflicts = async (cs) => {
      asked++;
      expect(await work.read('save.lock')).toBeNull();
      return new Map(cs.map((x) => [x.key, 'mine'] as const));
    };
    expect((await a.structure(ins(1))).ok).toBe(true);
    expect(asked).toBe(1);
    expect((await fileSheet(root)).get(2, 1)?.v).toBe(100);
    expect(await work.read('save.lock')).toBeNull();
  });

  it('選んでいる間に他の人がロックを取ったら、書かずに busy を返す', async () => {
    const { t, root, sessions: [a, b] } = await setupSave(['a', 'b']);
    await a.commit(P(1, 1), '100');
    await b.commit(P(1, 1), '200');
    expect((await b.save()).ok).toBe(true);
    const work = await root.getDir('売上.xlsx.coedit');
    a.resolveConflicts = async (cs) => {
      // 長く選んでいる間に、他の人がロックを取った
      t.now += 61000;
      await work.write('save.lock', toBytes(JSON.stringify({ id: 'c', name: 'C', token: 'c-token' })));
      return new Map(cs.map((x) => [x.key, 'mine'] as const));
    };
    const r = await a.structure(ins(1));
    expect(r.ok).toBe(false);
    expect(!r.ok && r.reason).toBe('busy');
    const sh = await fileSheet(root);
    expect(sh.get(1, 1)?.v).toBe(200);
    expect(JSON.parse(toText((await work.read('save.lock'))!.bytes)).token).toBe('c-token');
  });

  it('できない操作は文言を返して画面を戻し、ロックを片付ける。次の操作は通る', async () => {
    const t = { now: 1_800_000_000_000 };
    const root = new MemDir('share', () => t.now);
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    wb.addWorksheet('N').getCell('A2').note = 'メモ';
    await root.write('売上.xlsx', new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer));
    const a = new MergeSession({ dir: root, fileName: '売上.xlsx', id: 'a', name: 'A', now: () => t.now, sleep: async (ms) => void (t.now += ms) });
    await a.open();
    const got: (StructOp[] | null)[] = [];
    a.onStruct = (ops) => got.push(ops);
    const r = await a.structure({ ...del(2), sheet: 'N' });
    expect(r.ok).toBe(false);
    expect(!r.ok && r.detail).toMatch(/メモ/);
    // 画面は元に戻す（先に見せた削除を逆の挿入で戻す）
    expect(got).toEqual([[{ sheet: 'N', axis: 'row', at: 2, n: 1 }]]);
    expect(a.endPreview()).toBe(false);
    expect(a.workbook.sheet('N')!.get(2, 1)).toBeUndefined();
    const work = await root.getDir('売上.xlsx.coedit');
    expect(await work.read('save.lock')).toBeNull();
    expect((await a.structure(ins(1))).ok).toBe(true);
    expect(await work.read('save.lock')).toBeNull();
  });

  it('確認の後で他の人の印に替わっていたら、.xlsx も履歴も書かずに止める', async () => {
    const { root, sessions: [a] } = await setupSave(['a']);
    const before = (await root.read('売上.xlsx'))!.bytes;
    const work = await stealAfterConfirm(root);
    await expect(a.structure(ins(1))).rejects.toThrow(LOCK_LOST);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(before);
    expect(await work.read('struct.json')).toBeNull();
    expect(JSON.parse(toText((await work.read('save.lock'))!.bytes)).token).toBe('c-token');
  });

  it('保存でも、確認の後で他の人の印に替わっていたら書かない', async () => {
    const { root, sessions: [a] } = await setupSave(['a']);
    await a.commit(P(1, 1), '100');
    const before = (await root.read('売上.xlsx'))!.bytes;
    await stealAfterConfirm(root);
    await expect(a.save()).rejects.toThrow(LOCK_LOST);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(before);
    expect(a.unsavedCount).toBe(1);
  });

  it('ロックの確認を待つ間に、挿入の結果を先に見せる', async () => {
    const { t, root, mk } = await setupSave([]);
    const gates: (() => void)[] = [];
    const a = mk('a');
    (a as any).sleep = (ms: number) => new Promise<void>((r) => gates.push(() => { t.now += ms; r(); }));
    await a.open();
    let shown = 0;
    a.onPreview = () => shown++;
    const p = a.structure(ins(1));
    while (!gates.length || !shown) await new Promise((res) => setTimeout(res, 0));
    expect(a.workbook.sheet('S')!.get(2, 1)?.v).toBe(1);
    expect((await fileSheet(root)).get(1, 1)?.v).toBe(1);
    gates.shift()!();
    expect((await p).ok).toBe(true);
    expect(a.endPreview()).toBe(false);
    expect(val(a, 2, 1)).toBe(1);
  });

  it('続けて2回挿入しても順に書き、待つ間の変更は未保存として残す', async () => {
    const { root, sessions: [a] } = await setupSave(['a']);
    const p1 = a.structure(ins(1));
    const p2 = a.structure(ins(1, 1, 'col'));
    await a.commit(P(1, 1), '左上');
    await a.setColWidths([{ sheet: 'S', col: 2, width: 20 }]);
    expect(a.workbook.sheet('S')!.get(2, 2)?.v).toBe(1);
    expect((await p1).ok).toBe(true);
    expect((await p2).ok).toBe(true);
    expect(val(a, 1, 1)).toBe('左上');
    expect(val(a, 2, 2)).toBe(1);
    expect(a.workbook.sheet('S')!.colWidths.get(2)).toBe(20);
    expect(a.unsavedCount).toBe(2);
    expect((await fileSheet(root)).get(1, 1)).toBeUndefined();
    expect((await a.save()).ok).toBe(true);
    const sh = await fileSheet(root);
    expect(sh.get(1, 1)?.v).toBe('左上');
    expect(sh.get(2, 2)?.v).toBe(1);
  });

  it('当てられない操作は先に見せない', async () => {
    const { sessions: [a] } = await setupSave(['a']);
    let shown = 0;
    a.onPreview = () => shown++;
    const r = await a.structure({ sheet: 'X', axis: 'row', at: 1, n: 1 });
    expect(r.ok).toBe(false);
    expect(shown).toBe(0);
    expect(a.endPreview()).toBe(false);
  });

  it('struct.json が壊れていたら、空とみなして履歴を消さずに止める', async () => {
    const { root, sessions: [a, b] } = await setupSave(['a', 'b']);
    await a.structure(ins(1));
    const work = await root.getDir('売上.xlsx.coedit');
    await work.write('struct.json', new TextEncoder().encode('[{"sheet":'));
    const before = (await root.read('売上.xlsx'))!.bytes;
    await expect(b.structure(ins(1))).rejects.toThrow(/struct\.json/);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(before);
    expect(toText((await work.read('struct.json'))!.bytes)).toBe('[{"sheet":');
  });
});

describe('記録の付け替え（shiftRecord）', () => {
  const op = (axis: 'row' | 'col', at: number, n: number): StructOp => ({ sheet: 'S', axis, at, n });
  it('列幅は行の操作で消えない。行の高さは列の操作で消えない', () => {
    expect(shiftRecord({ sheet: 'S', col: 3, width: 20 }, [op('row', 1, -1)])).toEqual({ sheet: 'S', col: 3, width: 20 });
    expect(shiftRecord({ sheet: 'S', row: 3, height: 20 }, [op('col', 1, -1)])).toEqual({ sheet: 'S', row: 3, height: 20 });
    expect(shiftRecord({ sheet: 'S', col: 3, width: 20 }, [op('col', 1, -1)])).toEqual({ sheet: 'S', col: 2, width: 20 });
    expect(shiftRecord({ sheet: 'S', col: 3, width: 20 }, [op('col', 3, -1)])).toBeNull();
  });
});

describe('ロックの確認の待ち（lockWaitMs）', () => {
  it('読み書きにかかった時間の3倍。最短 0.5 秒、confirmMs を超えない', () => {
    expect(lockWaitMs(0, 1500)).toBe(500);
    expect(lockWaitMs(200, 1500)).toBe(600);
    expect(lockWaitMs(1000, 1500)).toBe(1500);
    expect(lockWaitMs(100, 300)).toBe(300);
  });
});
