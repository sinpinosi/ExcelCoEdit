import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { MemDir, toBytes } from '../../src/core/fs';
import { Session } from '../../src/core/session';
import { readXlsx } from '../../src/core/xlsxio';

/** みんなで共有する「ファイルサーバの時計」 */
function world() {
  const t = { now: 1_800_000_000_000 };
  const root = new MemDir('share', () => t.now);
  return { t, root };
}

/** a1: Excel で A1 を書き換えた .xlsx を作るとき（中身が違わないと外の変更とみなされない） */
async function sampleXlsx(a1 = 1): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = a1;
  ws.getCell('A2').value = 2;
  ws.getCell('B1').value = { formula: 'A1+A2', result: 3 };
  ws.getCell('C1').value = '見出し';
  ws.getCell('C1').font = { bold: true };
  return new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

const yieldNow = async () => {
  for (let i = 0; i < 5; i++) await Promise.resolve();
};

async function setup(names: string[], opts: { skews?: number[] } = {}) {
  const w = world();
  await w.root.write('売上.xlsx', await sampleXlsx());
  const sessions: Session[] = [];
  for (const [i, n] of names.entries()) {
    const skew = opts.skews?.[i] ?? 0;
    const s = new Session({
      dir: w.root,
      fileName: '売上.xlsx',
      id: n,
      name: n.toUpperCase(),
      now: () => w.t.now + skew,
      sleep: async (ms) => {
        // 待っている間に他の人も動けるよう、時計を進めつつ処理を譲る
        await yieldNow();
        w.t.now += ms;
        await yieldNow();
      },
    });
    await s.open();
    sessions.push(s);
  }
  for (const s of sessions) await s.tick();
  return { ...w, sessions };
}

const val = (s: Session, row: number, col: number) => s.engine.value(s.workbook.sheet('S')!, row, col).value;
const P = (row: number, col: number) => ({ sheet: 'S', row, col });

describe('共同編集のセッション', () => {
  it('入力が相手に届き、数式も相手の画面で計算し直される', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    expect(val(b, 1, 2)).toBe(3);
    const changed: unknown[] = [];
    b.onCells = (c) => changed.push(...c);
    await a.commit(P(1, 1), '10');
    await b.tick();
    expect(val(b, 1, 1)).toBe(10);
    expect(val(b, 1, 2)).toBe(12);
    expect(changed).toEqual([P(1, 1)]);
    // 逆向き。文字列の連結
    await b.commit(P(3, 1), '=C1&"："&B1');
    await a.tick();
    expect(val(a, 3, 1)).toBe('見出し：12');
  });

  it('同じセルへの編集は時刻が後の方が残る（両方の画面で同じ結果）', async () => {
    const { t, sessions: [a, b] } = await setup(['a', 'b']);
    await a.commit(P(5, 1), 'Aの値');
    t.now += 10;
    await b.commit(P(5, 1), 'Bの値');
    // a が b の編集より古い時刻の編集を後から読み込んでも、b が残る
    await a.tick();
    await b.tick();
    expect(val(a, 5, 1)).toBe('Bの値');
    expect(val(b, 5, 1)).toBe('Bの値');
  });

  it('時刻が同じなら参加IDの順で決まる', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await Promise.all([a.commit(P(6, 1), 'A'), b.commit(P(6, 1), 'B')]);
    await a.tick();
    await b.tick();
    expect(val(a, 6, 1)).toBe('B');
    expect(val(b, 6, 1)).toBe('B');
  });

  it('PC の時計がずれていても、ファイルサーバの時計で比べる', async () => {
    // b の時計は 1分遅れている
    const { t, sessions: [a, b] } = await setup(['a', 'b'], { skews: [0, -60_000] });
    expect(Math.abs(b.serverNow() - t.now)).toBeLessThan(5);
    await a.commit(P(7, 1), '先');
    t.now += 100;
    await b.commit(P(7, 1), '後');
    await a.tick();
    expect(val(a, 7, 1)).toBe('後');
  });

  it('途中まで書かれた行は、続きが届いてから当てる', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    const ops = await (await root.getDir('売上.xlsx.coedit')).getDir('ops');
    const line = JSON.stringify({ sheet: 'S', row: 8, col: 1, ts: 1, user: 'x', seq: 1, input: '途中' }) + '\n';
    await ops.append('x.jsonl', toBytes(line.slice(0, 20)));
    await a.tick();
    expect(val(a, 8, 1)).toBe(null);
    await ops.append('x.jsonl', toBytes(line.slice(20)));
    await a.tick();
    expect(val(a, 8, 1)).toBe('途中');
  });

  it('選択位置が相手に見え、10秒以上更新が無い人は消える', async () => {
    const { t, sessions: [a, b] } = await setup(['a', 'b']);
    a.setSelection(P(2, 3));
    await a.tick();
    await b.tick();
    expect(b.others()).toMatchObject([{ id: 'a', name: 'A', sel: P(2, 3) }]);
    // a が居なくなった（tick しない）
    t.now += 11_000;
    await b.tick();
    expect(b.others()).toEqual([]);
  });

  it('ページを閉じると、すぐ一覧から消える', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    expect(b.others().length).toBe(1);
    await a.leave();
    await b.tick();
    expect(b.others()).toEqual([]);
  });

  it('相手が編集中のセルは編集を始められず、確定すると始められる', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    expect(await a.beginEdit(P(1, 1))).toBe(true);
    await b.tick();
    expect(b.lockedBy(P(1, 1))?.id).toBe('a');
    expect(await b.beginEdit(P(1, 1))).toBe(false);
    // 別のセルなら編集できる
    expect(await b.beginEdit(P(2, 1))).toBe(true);
    await a.commit(P(1, 1), '5');
    await a.tick();
    await b.tick();
    expect(b.lockedBy(P(1, 1))).toBeUndefined();
    expect(val(b, 1, 1)).toBe(5);
    b.endEdit();
    expect(await b.beginEdit(P(1, 1))).toBe(true);
  });

  it('2人がほぼ同時に同じセルの編集を始めたら、片方だけが編集できる', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    const [ra, rb] = await Promise.all([a.beginEdit(P(4, 4)), b.beginEdit(P(4, 4))]);
    expect([ra, rb].filter(Boolean).length).toBe(1);
    // 時刻が同じなら ID が小さい a が勝つ
    expect(ra).toBe(true);
  });

  it('先に取った人が居れば、時刻の後の人は引き下がる', async () => {
    const { t, sessions: [a, b] } = await setup(['a', 'b']);
    // b が先（時刻が早い）、ID は a の方が小さい
    const pb = b.beginEdit(P(4, 5));
    await yieldNow();
    t.now += 200;
    const pa = a.beginEdit(P(4, 5));
    const [rb, ra] = await Promise.all([pb, pa]);
    expect(rb).toBe(true);
    expect(ra).toBe(false);
  });

  it('編集したまま居なくなった人のロックは、10秒で外れる', async () => {
    const { t, sessions: [a, b] } = await setup(['a', 'b']);
    expect(await a.beginEdit(P(1, 1))).toBe(true);
    await b.tick();
    expect(b.lockedBy(P(1, 1))).toBeDefined();
    t.now += 11_000;
    await b.tick();
    expect(b.lockedBy(P(1, 1))).toBeUndefined();
    expect(await b.beginEdit(P(1, 1))).toBe(true);
  });

  it('保存すると控えができ、.xlsx に書き戻される。後から開いた人は保存済みの編集を二重に当てない', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.commit(P(1, 1), '100');
    await b.tick();
    expect(await b.hasUnsaved()).toBe(true);
    const r = await b.save();
    expect(r.ok).toBe(true);
    const backups = await (await (await root.getDir('売上.xlsx.coedit')).getDir('backup')).list();
    expect(backups.map((e) => e.name)).toEqual([(r as { backup: string }).backup]);
    expect(await a.hasUnsaved()).toBe(false);
    expect((await a.save()).ok).toBe(false);

    const book = new ExcelJS.Workbook();
    await book.xlsx.load((await root.read('売上.xlsx'))!.bytes.slice().buffer as ArrayBuffer);
    const ws = book.getWorksheet('S')!;
    expect(ws.getCell('A1').value).toBe(100);
    expect(ws.getCell('B1').value).toEqual({ formula: 'A1+A2', result: 102 });
    expect(ws.getCell('C1').font?.bold).toBe(true);

    // 保存後に開いた c は、外からの変更とは見なさない
    const c = new Session({ dir: root, fileName: '売上.xlsx', id: 'c', name: 'C', sleep: async () => {} });
    await c.open();
    expect(c.externalChange).toBe(false);
    expect(val(c, 1, 2)).toBe(102);
    // a は保存した人とは別だが、次の読み込みで基準を合わせ、続けて保存できる
    await a.tick();
    await a.commit(P(2, 1), '3');
    expect((await a.save()).ok).toBe(true);
  });

  it('.xlsx がツールの外で変更されていたら書き戻さない（確かめた上での上書きはできる）', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    await a.commit(P(1, 1), '9');
    t.now += 1000;
    await root.write('売上.xlsx', await sampleXlsx(50));
    const r = await a.save();
    expect(r).toMatchObject({ ok: false, reason: 'conflict' });
    expect(a.externalChange).toBe(true);
    expect((await a.save(true)).ok).toBe(true);
  });

  it('Excel で変更した後に開いた人は、古いブックのまま保存した人に合わせず、上書きもしない', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    await a.commit(P(1, 1), '9');
    t.now += 1000;
    await root.write('売上.xlsx', await sampleXlsx(50)); // Excel で直接保存された
    const c = new Session({ dir: root, fileName: '売上.xlsx', id: 'c', name: 'C', now: () => t.now, sleep: async () => {} });
    await c.open();
    expect(c.externalChange).toBe(true);
    // a が確かめた上で上書きする（a の手元は Excel の変更を含まない）
    t.now += 1000;
    expect((await a.save(true)).ok).toBe(true);
    await c.tick();
    expect(c.externalChange).toBe(true);
    await c.commit(P(2, 1), '4');
    expect(await c.save()).toMatchObject({ ok: false, reason: 'conflict' });
  });

  it('Excel での変更が同じ更新時刻でも、中身で気づいて書き戻さない（後から開いた人も気づく）', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    await a.commit(P(1, 1), '9');
    // ファイルサーバの時刻の粒度の中で、Excel が別の中身を保存した（更新時刻は変わらない）
    const old = root.files.get('売上.xlsx')!;
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A1').value = 100;
    const changed = new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
    root.files.set('売上.xlsx', { bytes: changed, lastModified: old.lastModified });
    expect(await a.save()).toMatchObject({ ok: false, reason: 'conflict' });
    expect(a.externalChange).toBe(true);
    const c = new Session({ dir: root, fileName: '売上.xlsx', id: 'c', name: 'C', now: () => old.lastModified, sleep: async () => {} });
    await c.open();
    expect(c.externalChange).toBe(true);
  });

  it('更新時刻だけ変わって中身が同じなら、外の変更とみなさない', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    await a.commit(P(1, 1), '9');
    t.now += 1000;
    const f = root.files.get('売上.xlsx')!;
    await root.write('売上.xlsx', f.bytes); // コピーし直しなどで更新時刻だけ進んだ
    expect((await a.save()).ok).toBe(true);
  });

  it('指紋の無い古い記録（state.json）でも開いて保存でき、保存後は指紋が残る', async () => {
    const { t, root } = await setup([]);
    const lm = root.files.get('売上.xlsx')!.lastModified;
    const work = await root.getDir('売上.xlsx.coedit');
    await work.write('state.json', toBytes(JSON.stringify({ xlsxModified: lm, base: lm, offsets: {}, savedBy: '', savedAt: 0 })));
    const a = new Session({ dir: root, fileName: '売上.xlsx', id: 'a', name: 'A', now: () => t.now, sleep: async () => {} });
    await a.open();
    expect(a.externalChange).toBe(false);
    await a.commit(P(1, 1), '9');
    t.now += 1000;
    expect((await a.save()).ok).toBe(true);
    const st = JSON.parse(new TextDecoder().decode((await work.read('state.json'))!.bytes));
    expect(st.xlsxHash).toMatch(/^\d+:[0-9a-f]{16}$/);
    expect(st.baseHash).toMatch(/^\d+:[0-9a-f]{16}$/);
  });

  it('他の人の保存を取り込んだ後、同じ更新時刻のまま Excel で差し替えられたら書き戻さない', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.commit(P(1, 1), '5');
    expect((await a.save()).ok).toBe(true);
    await b.tick();
    expect(b.externalChange).toBe(false);
    const old = root.files.get('売上.xlsx')!;
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A1').value = 100;
    root.files.set('売上.xlsx', { bytes: new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer), lastModified: old.lastModified });
    await b.commit(P(2, 1), '6');
    expect(await b.save()).toMatchObject({ ok: false, reason: 'conflict' });
  });

  it('古い版の人が指紋の無い記録で保存しても、それを取り込んで続けて保存できる', async () => {
    const { t, root, sessions: [b] } = await setup(['b']);
    const work = await root.getDir('売上.xlsx.coedit');
    const base = root.files.get('売上.xlsx')!.lastModified;
    // 古い版の人が、同じ元のブックに編集を当てて保存した
    t.now += 1000;
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('S').getCell('A1').value = 7;
    await root.write('売上.xlsx', new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer));
    const lm = root.files.get('売上.xlsx')!.lastModified;
    await work.write('state.json', toBytes(JSON.stringify({ xlsxModified: lm, base, offsets: {}, savedBy: 'old', savedAt: lm })));
    await b.tick();
    expect(b.externalChange).toBe(false);
    await b.commit(P(2, 1), '6');
    t.now += 1000;
    expect((await b.save()).ok).toBe(true);
  });

  it('同じ元から作った人の保存は取り込み、続けて保存できる', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await a.commit(P(1, 1), '5');
    await b.tick();
    expect((await a.save()).ok).toBe(true);
    await b.tick();
    expect(b.externalChange).toBe(false);
    await b.commit(P(2, 1), '6');
    expect((await b.save()).ok).toBe(true);
  });

  it('Enter で続けて入力しても、前のセルの確認は続く（取り消したときだけ諦める）', async () => {
    const { sessions: [a] } = await setup(['a']);
    const first = a.beginEdit(P(1, 1));
    a.endEdit(); // 確定して次のセルへ
    const second = a.beginEdit(P(2, 1));
    expect(await first).toBe(true);
    expect(await second).toBe(true);
    const third = a.beginEdit(P(3, 1));
    a.endEdit(true); // Esc
    expect(await third).toBe(false);
  });

  it('速く続けて確定しても、すべての入力が相手に届く', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await Promise.all([a.commit(P(1, 1), '10'), a.tick(), a.commit(P(2, 1), '20'), a.tick(), a.commit(P(3, 1), '30')]);
    await b.tick();
    expect([val(b, 1, 1), val(b, 2, 1), val(b, 3, 1)]).toEqual([10, 20, 30]);
    expect(val(b, 1, 2)).toBe(30);
  });

  it('他の人のファイルの壊れた値・細工した値は使わない', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    const work = await root.getDir('売上.xlsx.coedit');
    await (await work.getDir('presence')).write(
      'x.json',
      toBytes(JSON.stringify({ name: 'X', color: 'red;background:url(//evil)', sel: { sheet: 'S', row: 'x', col: 1 }, editing: null })),
    );
    await (await work.getDir('ops')).write(
      'x.jsonl',
      toBytes(
        [
          { sheet: 'S', row: 2000000, col: 1, ts: 1, user: 'x', seq: 1, input: '1' },
          { sheet: 'S', row: 1, col: 1, ts: 9e15, user: 'x', seq: 2, input: { evil: true } },
          // 遠い先の時刻（以後のすべての編集に勝ってしまう）・整数でない seq
          { sheet: 'S', row: 2, col: 1, ts: 9e15, user: 'x', seq: 3, input: '8' },
          { sheet: 'S', row: 2, col: 1, ts: t.now, user: 'x', seq: 1.5, input: '9' },
          { sheet: 'S', row: 2, col: 1, ts: t.now, user: 'x', seq: 4, input: '7' },
        ]
          .map((o) => JSON.stringify(o))
          .join('\n') + '\n',
      ),
    );
    await a.tick();
    const x = a.others().find((p) => p.id === 'x')!;
    expect(x.color).toMatch(/^#[0-9a-f]{6}$/i);
    expect(x.sel).toBeNull();
    expect(val(a, 1, 1)).toBe(1);
    expect(val(a, 2, 1)).toBe(7);
  });

  it('開いている途中で他の人が保存しても、保存後の .xlsx と記録の組で開く', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    await a.commit(P(1, 1), '100');
    // c が .xlsx を読んだ直後に a が保存する
    let done = false;
    const dir = Object.create(root) as MemDir;
    dir.read = async (name: string) => {
      const f = await root.read(name);
      if (name === '売上.xlsx' && !done) {
        done = true;
        expect((await a.save()).ok).toBe(true);
      }
      return f;
    };
    const c = new Session({ dir, fileName: '売上.xlsx', id: 'c', name: 'C', sleep: async () => {} });
    await c.open();
    expect(c.externalChange).toBe(false);
    expect(val(c, 1, 2)).toBe(102);
    expect(await c.hasUnsaved()).toBe(false);
  });

  it('保存の途中（.xlsx は新しく、記録はまだ古い）に開いても、外の変更と取り違えない', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    const work = await root.getDir('売上.xlsx.coedit');
    const oldState = (await work.read('state.json'))!.bytes;
    await a.commit(P(1, 1), '100');
    t.now += 1000;
    expect((await a.save()).ok).toBe(true);
    const newState = (await work.read('state.json'))!.bytes;
    // 記録を書く前の状態に戻す
    await work.write('state.json', oldState);
    const open = (restoreAt: number) => {
      let n = 0;
      return new Session({
        dir: root,
        fileName: '売上.xlsx',
        id: 'c' + restoreAt,
        name: 'C',
        now: () => t.now,
        sleep: async () => {
          if (++n === restoreAt) await work.write('state.json', newState);
        },
      });
    };
    // 少し待つ間に記録が書かれた
    const c1 = open(1);
    await c1.open();
    expect(c1.externalChange).toBe(false);
    // 開く間には書かれず、開いた後で書かれた
    await work.write('state.json', oldState);
    const c2 = open(99);
    await c2.open();
    expect(c2.externalChange).toBe(true);
    await work.write('state.json', newState);
    await c2.tick();
    expect(c2.externalChange).toBe(false);
  });

  it('前の追記が行の途中で途切れていても、次の入力は相手に届く', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    const ops = await (await root.getDir('売上.xlsx.coedit')).getDir('ops');
    await ops.append('a.jsonl', toBytes('{"sheet":"S'));
    await a.commit(P(2, 1), '8');
    await b.tick();
    expect(val(b, 2, 1)).toBe(8);
    await a.tick();
    expect((await b.save()).ok).toBe(true);
    expect(await a.hasUnsaved()).toBe(false);
  });

  it('確定の直後に同じセルの編集を始め直しても、新しい編集の印は消さない', async () => {
    const { sessions: [a] } = await setup(['a']);
    expect(await a.beginEdit(P(1, 1))).toBe(true);
    const first = a.editing!.since;
    const cm = a.commit(P(1, 1), '5', first);
    const again = a.beginEdit(P(1, 1));
    await cm;
    expect(a.editing).toMatchObject({ row: 1, col: 1 });
    expect(a.editing!.since).not.toBe(first);
    expect(await again).toBe(true);
  });

  it('文字の途中で切れた行も化けずに読む', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    const ops = await (await root.getDir('売上.xlsx.coedit')).getDir('ops');
    const line = toBytes(JSON.stringify({ sheet: 'S', row: 2, col: 1, ts: 1, user: 'x', seq: 1, input: 'あいう' }) + '\n');
    const cut = line.indexOf(0xe3) + 1; // 「あ」の1バイト目の後
    await ops.write('x.jsonl', line.slice(0, cut));
    await a.tick();
    await ops.append('x.jsonl', line.slice(cut));
    await a.tick();
    expect(val(a, 2, 1)).toBe('あいう');
  });

  it('他の人が保存中なら保存しない', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await a.commit(P(1, 1), '1');
    const [ra, rb] = await Promise.all([a.save(), b.save()]);
    expect([ra.ok, rb.ok].filter(Boolean).length).toBe(1);
    expect([ra, rb].find((r) => !r.ok)).toMatchObject({ reason: 'busy' });
  });

  it('読み取り専用のファイル（書き戻せないマクロ）は保存しない', async () => {
    const w = world();
    const zip = await JSZip.loadAsync(await sampleXlsx());
    zip.file('xl/vbaProject.bin', new Uint8Array([1])); // どこからも指されていない
    await w.root.write('m.xlsm', await zip.generateAsync({ type: 'uint8array' }));
    const s = new Session({ dir: w.root, fileName: 'm.xlsm', id: 'a', name: 'A', now: () => w.t.now, sleep: async () => {} });
    await s.open();
    await s.commit(P(1, 1), '1');
    expect(await s.save()).toMatchObject({ ok: false, reason: 'readonly' });
  });
});

describe('自動保存', () => {
  const backups = async (root: MemDir) => (await (await (await root.getDir('売上.xlsx.coedit')).getDir('backup')).list()).length;

  it('未保存の変更があれば書き戻し、無ければ何もしない（間隔はタイマーが決める）', async () => {
    const { root, sessions: [a] } = await setup(['a']);
    expect(await a.autoSave()).toBeNull();
    await a.commit(P(1, 1), '5');
    expect(await a.autoSave()).toMatchObject({ ok: true });
    expect(await a.hasUnsaved()).toBe(false);
    expect(await backups(root)).toBe(1); // 初めての書き戻しなので控えを作る
    expect(await a.autoSave()).toBeNull(); // 変更が無ければ何もしない
  });

  it('自動保存の間隔は設定の autosaveMs で、0 なら動かない', async () => {
    const w = world();
    await w.root.write('売上.xlsx', await sampleXlsx());
    const mk = (autosaveMs: number) => new Session({ dir: w.root, fileName: '売上.xlsx', id: 'a', name: 'A', now: () => w.t.now, sleep: async () => {}, timing: { autosaveMs } });
    const calls: number[] = [];
    const orig = globalThis.setInterval;
    (globalThis as any).setInterval = (fn: () => void, ms: number) => {
      calls.push(ms);
      return orig(() => {}, 1e9);
    };
    try {
      const s1 = mk(10 * 60_000);
      s1.start();
      s1.stop();
      const s0 = mk(0);
      s0.start();
      s0.stop();
    } finally {
      globalThis.setInterval = orig;
    }
    // s1: 読み書き（1秒）と自動保存（10分）、s0: 読み書きだけ
    expect(calls).toEqual([1000, 600_000, 1000]);
  });

  it('自動保存の控えは30分おき、手で保存したときは毎回作る', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    const autoAfterEdit = async (v: string) => {
      await a.commit(P(1, 1), v);
      return a.autoSave();
    };
    expect(await autoAfterEdit('1')).toMatchObject({ ok: true });
    expect(await backups(root)).toBe(1);
    t.now += 1_000; // 控えの名前は秒まで。同じ秒にしない
    expect(await autoAfterEdit('2')).toMatchObject({ ok: true, backup: '' });
    expect(await backups(root)).toBe(1);
    t.now += 30 * 60_000;
    expect(await autoAfterEdit('3')).toMatchObject({ ok: true });
    expect(await backups(root)).toBe(2);
    t.now += 1_000;
    await a.commit(P(1, 1), '4');
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await backups(root)).toBe(3);
  });
  it('.xlsx が外で変更されているときは、気づいた後は自動で書き戻そうとしない', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    await a.commit(P(1, 1), '5');
    t.now += 1_000;
    await root.write('売上.xlsx', await sampleXlsx(50)); // Excel で直接保存された
    t.now += 60_000;
    // 最初の1回で外の変更に気づき、その後は利用者が上書きを選ぶまで試さない
    expect(await a.autoSave()).toMatchObject({ ok: false, reason: 'conflict' });
    expect(a.externalChange).toBe(true);
    t.now += 60_000;
    expect(await a.autoSave()).toBeNull();
  });

  it('時計が1時間進んだ人の編集も、自動保存で書き戻す', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b'], { skews: [0, 3_600_000] });
    await b.commit(P(1, 1), '5');
    await a.tick();
    expect(await a.autoSave()).toMatchObject({ ok: true });
  });

  it('控えのフォルダにある別のファイルは、控えとして数えず消さない', async () => {
    const { t, root, sessions: [a] } = await setup(['a']);
    const bdir = await (await root.getDir('売上.xlsx.coedit')).getDir('backup');
    await a.commit(P(1, 1), '1');
    t.now += 60_000;
    expect(await a.autoSave()).toMatchObject({ ok: true });
    t.now += 29 * 60_000;
    await bdir.write('売上_メモ.xlsx', toBytes('x')); // 新しい日付の別のファイル
    t.now += 2 * 60_000;
    await a.commit(P(1, 1), '2');
    t.now += 60_000;
    const r = await a.autoSave();
    expect(r).toMatchObject({ ok: true });
    expect(r && r.ok && r.backup).toBeTruthy(); // 前の控えから30分たったので作る
    expect((await bdir.list()).map((e) => e.name)).toContain('売上_メモ.xlsx');
  });
});

describe('書式の共同編集（realtime 方式）', () => {
  const style = (s: Session, row: number, col: number) => s.workbook.sheet('S')!.style(row, col);

  it('書式の変更が相手に届き、保存すると .xlsx に書き戻される（他のセルには漏れない）', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.commitMany([{ pos: P(5, 1), style: { bold: true, fill: '#ff0000', color: '#0000ff', size: 16, h: 'center' } }]);
    await b.tick();
    expect(style(b, 5, 1)).toEqual({ bold: true, fill: '#ff0000', color: '#0000ff', size: 16, h: 'center' });
    // 書式だけのセルは値のセルにならない
    expect(b.workbook.sheet('S')!.get(5, 1)).toBeUndefined();
    expect((await b.save()).ok).toBe(true);
    const book = new ExcelJS.Workbook();
    await book.xlsx.load((await root.read('売上.xlsx'))!.bytes.slice().buffer as ArrayBuffer);
    const ws = book.getWorksheet('S')!;
    const a5 = ws.getCell('A5');
    expect(a5.font?.bold).toBe(true);
    expect(a5.font?.size).toBe(16);
    expect(a5.font?.color?.argb).toBe('FF0000FF');
    expect((a5.fill as ExcelJS.FillPattern).fgColor?.argb).toBe('FFFF0000');
    expect(a5.alignment?.horizontal).toBe('center');
    // 元からあった書式は残り、触っていないセルに書式は付かない
    expect(ws.getCell('C1').font?.bold).toBe(true);
    for (const addr of ['A1', 'A2', 'A4', 'A6', 'B5']) {
      const c = ws.getCell(addr);
      expect(c.font?.bold, addr).toBeFalsy();
      expect((c.fill as ExcelJS.FillPattern | undefined)?.fgColor, addr).toBeUndefined();
    }
  });

  it('値と書式、書式の違う項目は両方残る。同じ項目は後の方が残る', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await a.commit(P(1, 1), '7');
    await b.commitMany([{ pos: P(1, 1), style: { bold: true, fill: '#00ff00' } }]);
    await a.commitMany([{ pos: P(1, 1), style: { italic: true } }]);
    await b.commitMany([{ pos: P(1, 1), style: { fill: '#ffff00' } }]);
    await a.tick();
    await b.tick();
    for (const s of [a, b]) {
      expect(val(s, 1, 1)).toBe(7);
      expect(style(s, 1, 1)).toEqual({ bold: true, italic: true, fill: '#ffff00' });
    }
    // null で項目を消す（塗りなし・太字の解除）
    await a.commitMany([{ pos: P(1, 1), style: { fill: null, bold: false } }]);
    await b.tick();
    expect(style(b, 1, 1)).toEqual({ italic: true });
  });

  it('表示形式だけを変えても、相手が同じときに打った値は残る（記録が届く順番によらない）', async () => {
    const { sessions: [a, b], t } = await setup(['a', 'b']);
    await b.commit(P(1, 1), '200');
    t.now += 10;
    // a にはまだ 200 が届いていない
    await a.commitMany([{ pos: P(1, 1), fmt: '0%' }]);
    for (const s of [a, b, a]) await s.tick();
    for (const s of [a, b]) expect(s.workbook.sheet('S')!.get(1, 1)).toEqual({ v: 200, fmt: '0%' });
    // 後から表示形式を変えた記録が先に届いても、古い入力の表示形式には戻らない
    await b.commitMany([{ pos: P(2, 1), input: '7', fmt: '0.00' }]);
    t.now += 10;
    await a.commitMany([{ pos: P(2, 1), fmt: '#,##0' }]);
    for (const s of [a, b, a]) await s.tick();
    for (const s of [a, b]) expect(s.workbook.sheet('S')!.get(2, 1)).toEqual({ v: 7, fmt: '#,##0' });
  });
  it('文字列（@）のセルに打った 001 は、後から開いた人の画面でも 001 のまま', async () => {
    const { sessions: [z, a], root, t } = await setup(['z', 'a']);
    await z.commitMany([{ pos: P(3, 1), fmt: '@' }]);
    await a.tick();
    t.now += 10;
    await a.commit(P(3, 1), '001');
    const late = new Session({ dir: root, fileName: '売上.xlsx', id: 'm', name: 'M', now: () => t.now, sleep: async (ms) => void (t.now += ms) });
    await late.open();
    await late.tick();
    await z.tick();
    for (const s of [z, a, late]) expect(s.workbook.sheet('S')!.get(3, 1)).toEqual({ v: '001', fmt: '@' });
  });
  it('日付を打った表示形式は、同じころの古い「標準」に負けない', async () => {
    const { sessions: [a, b], t } = await setup(['a', 'b']);
    await b.commitMany([{ pos: P(8, 1), input: '5', fmt: 'General' }]);
    t.now += 10;
    await a.commit(P(8, 1), '2024/1/2');
    for (const s of [a, b, a]) await s.tick();
    for (const s of [a, b]) expect(s.workbook.sheet('S')!.get(8, 1)).toEqual({ v: 45293, fmt: 'yyyy/m/d' });
  });
  it('列全体の表示形式：指定の無いセルは従い、標準と決めたセルは従わず、戻した後も同じ', async () => {
    const { sessions: [a] } = await setup(['a']);
    const sh = a.workbook.sheet('S')!;
    sh.colFmts.set(6, '@');
    sh.set(3, 6, { v: 5, fmt: 'General' });
    await a.commit(P(3, 6), '6');
    expect(sh.get(3, 6)).toEqual({ v: 6, fmt: 'General' });
    for (let i = 0; i < 2; i++) {
      await a.commit(P(6, 6), '001');
      expect(sh.get(6, 6)).toEqual({ v: '001', fmt: '@' });
      // 元に戻す（画面は sheet.fmt で前の表示形式を控える）
      await a.commitMany([{ pos: P(6, 6), input: '', fmt: '@' }]);
    }
    await a.commitMany([{ pos: P(7, 6), fmt: 'General' }]);
    await a.commit(P(7, 6), '7');
    expect(sh.get(7, 6)).toEqual({ v: 7, fmt: 'General' });
    // 標準と決めたセルに日付を打つと、日付の形になる
    await a.commit(P(7, 6), '2024/1/2');
    expect(sh.get(7, 6)).toEqual({ v: 45293, fmt: 'yyyy/m/d' });
  });
  it('壊れた書式の指示は書かない', async () => {
    const { sessions: [a, b] } = await setup(['a', 'b']);
    await a.commitMany([{ pos: P(5, 1), style: { color: 'red' } as never }]);
    // 読めない書式（新しい版が足した項目など）が付いていても、値は受け付ける
    await a.commitMany([{ pos: P(6, 1), input: '3', style: { glow: true } as never }]);
    await b.tick();
    expect(style(b, 5, 1)).toBeUndefined();
    expect(val(b, 6, 1)).toBe(3);
    expect(style(b, 6, 1)).toBeUndefined();
  });
});

describe('列の幅（realtime 方式）', () => {
  const width = (s: Session, col: number) => s.workbook.sheet('S')!.colWidths.get(col);

  it('幅の変更が相手に届き、同じ列は後から変えた人の幅になる。保存すると .xlsx に残る', async () => {
    const { root, t, sessions: [a, b] } = await setup(['a', 'b']);
    let cols = 0;
    b.onCols = () => cols++;
    await a.setColWidths([
      { sheet: 'S', col: 1, width: 20 },
      { sheet: 'S', col: 2, width: 15 },
    ]);
    expect(width(a, 1)).toBe(20);
    await b.tick();
    expect(width(b, 1)).toBe(20);
    expect(width(b, 2)).toBe(15);
    expect(cols).toBe(1);
    t.now += 1000;
    await b.setColWidths([{ sheet: 'S', col: 1, width: 30 }]);
    await a.tick();
    expect(width(a, 1)).toBe(30);
    // 標準の幅に戻す
    await a.setColWidths([{ sheet: 'S', col: 2, width: undefined }]);
    await b.tick();
    expect(width(b, 2)).toBeUndefined();
    expect(await a.hasUnsaved()).toBe(true);
    expect((await a.save()).ok).toBe(true);
    const f = (await root.read('売上.xlsx'))!;
    const sh = (await readXlsx('売上.xlsx', f.bytes)).wb.sheet('S')!;
    expect(sh.colWidths.get(1)).toBe(30);
    expect(sh.colWidths.get(2)).toBeUndefined();
    // 保存後に開いた人は、保存済みの幅の記録を二重に当てない
    const c = new Session({ dir: root, fileName: '売上.xlsx', id: 'c', name: 'C', sleep: async () => {} });
    await c.open();
    expect(width(c, 1)).toBe(30);
    expect(await c.hasUnsaved()).toBe(false);
  });

  it('範囲外の幅・無いシートは書かない。列幅の記録は、セルの記録として読まれない', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.setColWidths([
      { sheet: 'S', col: 1, width: 0 },
      { sheet: 'S', col: 1, width: 300 },
      { sheet: 'S', col: 0, width: 10 },
    ]);
    expect(width(a, 1)).toBeUndefined();
    await a.setColWidths([{ sheet: 'S', col: 3, width: 12 }]);
    await b.tick();
    expect(width(b, 3)).toBe(12);
    // 記録の行に row が無い（古い版の validPos で捨てられる）
    const ops = await (await (await root.getDir('売上.xlsx.coedit')).getDir('ops')).read('a.jsonl');
    const lines = new TextDecoder().decode(ops!.bytes).trim().split('\n').map((l) => JSON.parse(l));
    expect(lines).toEqual([expect.objectContaining({ sheet: 'S', col: 3, width: 12 })]);
    expect(lines[0].row).toBeUndefined();
    expect(val(b, 1, 3)).toBe('見出し');
  });
});

describe('行の高さ（realtime 方式）', () => {
  const height = (s: Session, row: number) => s.workbook.sheet('S')!.rowHeights.get(row);

  it('高さの変更が相手に届き、同じ行は後から変えた人の高さになる。保存すると .xlsx に残る', async () => {
    const { root, t, sessions: [a, b] } = await setup(['a', 'b']);
    let rows = 0;
    b.onRows = () => rows++;
    await a.setRowHeights([
      { sheet: 'S', row: 1, height: 30 },
      { sheet: 'S', row: 2, height: 45 },
    ]);
    expect(height(a, 1)).toBe(30);
    await b.tick();
    expect(height(b, 1)).toBe(30);
    expect(height(b, 2)).toBe(45);
    expect(rows).toBe(1);
    t.now += 1000;
    await b.setRowHeights([{ sheet: 'S', row: 1, height: 60 }]);
    await a.tick();
    expect(height(a, 1)).toBe(60);
    await a.setRowHeights([{ sheet: 'S', row: 2, height: undefined }]);
    await b.tick();
    expect(height(b, 2)).toBeUndefined();
    expect(await a.hasUnsaved()).toBe(true);
    expect((await a.save()).ok).toBe(true);
    const f = (await root.read('売上.xlsx'))!;
    const sh = (await readXlsx('売上.xlsx', f.bytes)).wb.sheet('S')!;
    expect(sh.rowHeights.get(1)).toBe(60);
    expect(sh.rowHeights.get(2)).toBeUndefined();
    const c = new Session({ dir: root, fileName: '売上.xlsx', id: 'c', name: 'C', sleep: async () => {} });
    await c.open();
    expect(height(c, 1)).toBe(60);
    expect(await c.hasUnsaved()).toBe(false);
  });

  it('範囲外の高さは書かない。行の高さの記録は、セル・列の記録として読まれない', async () => {
    const { root, sessions: [a, b] } = await setup(['a', 'b']);
    await a.setRowHeights([
      { sheet: 'S', row: 1, height: 0 },
      { sheet: 'S', row: 1, height: 500 },
      { sheet: 'S', row: 0, height: 20 },
    ]);
    expect(height(a, 1)).toBeUndefined();
    await a.setRowHeights([{ sheet: 'S', row: 3, height: 33 }]);
    await b.tick();
    expect(height(b, 3)).toBe(33);
    expect(b.workbook.sheet('S')!.colWidths.size).toBe(0);
    const ops = await (await (await root.getDir('売上.xlsx.coedit')).getDir('ops')).read('a.jsonl');
    const lines = new TextDecoder().decode(ops!.bytes).trim().split(String.fromCharCode(10)).map((l) => JSON.parse(l));
    expect(lines).toEqual([expect.objectContaining({ sheet: 'S', row: 3, height: 33 })]);
    expect(lines[0].col).toBeUndefined();
    expect(val(b, 1, 3)).toBe('見出し');
  });
});

describe('セルの結合（realtime 方式）', () => {
  const merges = (s: Session) => s.workbook.sheet('S')!.merges;

  it('結合・解除が相手に届き、保存すると .xlsx に残る。左上以外の値は書かない', async () => {
    const { root, t, sessions: [a, b] } = await setup(['a', 'b']);
    let n = 0;
    b.onMerges = () => n++;
    await a.commit(P(3, 1), '左上');
    await a.setMerges([{ sheet: 'S', range: 'b4:a3', on: true }]);
    expect(merges(a)).toEqual(['A3:B4']);
    await b.tick();
    expect(merges(b)).toEqual(['A3:B4']);
    expect(n).toBe(1);
    expect((await a.save()).ok).toBe(true);
    let sh = (await readXlsx('売上.xlsx', (await root.read('売上.xlsx'))!.bytes)).wb.sheet('S')!;
    expect(sh.merges).toEqual(['A3:B4']);
    expect(sh.get(3, 1)?.v).toBe('左上');
    t.now += 1000;
    await b.setMerges([{ sheet: 'S', range: 'A3:B4', on: false }]);
    await a.tick();
    expect(merges(a)).toEqual([]);
    expect((await b.save()).ok).toBe(true);
    sh = (await readXlsx('売上.xlsx', (await root.read('売上.xlsx'))!.bytes)).wb.sheet('S')!;
    expect(sh.merges).toEqual([]);
    expect(sh.get(3, 1)?.v).toBe('左上');
    const c = new Session({ dir: root, fileName: '売上.xlsx', id: 'c', name: 'C', sleep: async () => {} });
    await c.open();
    expect(await c.hasUnsaved()).toBe(false);
  });

  it('重なる結合を2人がしたら、後から結合した方が残る。1セルや読めない範囲は書かない', async () => {
    const { root, t, sessions: [a, b] } = await setup(['a', 'b']);
    await a.setMerges([{ sheet: 'S', range: 'A5:B6', on: true }]);
    t.now += 1000;
    await b.setMerges([{ sheet: 'S', range: 'B6:C7', on: true }]);
    await a.tick();
    await b.tick();
    expect(merges(a)).toEqual(['B6:C7']);
    expect(merges(b)).toEqual(['B6:C7']);
    await b.setMerges([
      { sheet: 'S', range: 'A1:A1', on: true },
      { sheet: 'S', range: 'xx', on: true },
    ]);
    const ops = await (await (await root.getDir('売上.xlsx.coedit')).getDir('ops')).read('b.jsonl');
    const lines = new TextDecoder().decode(ops!.bytes).trim().split(String.fromCharCode(10)).map((l) => JSON.parse(l));
    expect(lines).toEqual([expect.objectContaining({ sheet: 'S', range: 'B6:C7', on: true })]);
    expect(lines[0].row).toBeUndefined();
    expect(val(b, 1, 3)).toBe('見出し');
  });
});

describe('入力規則（realtime 方式）', () => {
  const rules = (s: Session) => s.workbook.sheet('S')!.validations.map((v) => [v.id, v.sqref, v.formula, !!v.strict]);
  const R1 = '{11111111-1111-4111-8111-111111111111}';

  it('規則の追加・変更・削除が相手に届き、保存すると .xlsx に残る', async () => {
    const { root, t, sessions: [a, b] } = await setup(['a', 'b']);
    let n = 0;
    b.onRules = () => n++;
    await a.setValidations([{ sheet: 'S', vid: R1, rule: { id: R1, sqref: 'd2:d5', type: 'list', formula: '"はい,いいえ"', strict: true } }]);
    expect(rules(a)).toEqual([[R1, 'D2:D5', '"はい,いいえ"', true]]);
    await b.tick();
    expect(rules(b)).toEqual([[R1, 'D2:D5', '"はい,いいえ"', true]]);
    expect(n).toBe(1);
    expect((await a.save()).ok).toBe(true);
    let sh = (await readXlsx('売上.xlsx', (await root.read('売上.xlsx'))!.bytes)).wb.sheet('S')!;
    expect(sh.validations.map((v) => v.sqref)).toEqual(['D2:D5']);
    t.now += 1000;
    await b.setValidations([{ sheet: 'S', vid: R1, rule: null }]);
    await a.tick();
    expect(rules(a)).toEqual([]);
    expect((await b.save()).ok).toBe(true);
    sh = (await readXlsx('売上.xlsx', (await root.read('売上.xlsx'))!.bytes)).wb.sheet('S')!;
    expect(sh.validations).toEqual([]);
  });

  it('同じ規則は後から変えた人の中身になる。壊れた規則は書かず、記録はセルの記録として読まれない', async () => {
    const { root, t, sessions: [a, b] } = await setup(['a', 'b']);
    await a.setValidations([{ sheet: 'S', vid: R1, rule: { id: R1, sqref: 'A5', type: 'list', formula: '"a"' } }]);
    t.now += 1000;
    await b.setValidations([{ sheet: 'S', vid: R1, rule: { id: R1, sqref: 'A6', type: 'list', formula: '"b"' } }]);
    await a.tick();
    await b.tick();
    expect(rules(a)).toEqual([[R1, 'A6', '"b"', false]]);
    expect(rules(b)).toEqual([[R1, 'A6', '"b"', false]]);
    await b.setValidations([
      { sheet: 'S', vid: 'bad id', rule: null },
      { sheet: 'S', vid: 'n1', rule: { id: 'n1', sqref: '', type: 'list' } },
    ]);
    const ops = await (await (await root.getDir('売上.xlsx.coedit')).getDir('ops')).read('b.jsonl');
    const lines = new TextDecoder().decode(ops!.bytes).trim().split('\n').map((l) => JSON.parse(l));
    expect(lines).toHaveLength(1);
    expect(lines[0]).toMatchObject({ sheet: 'S', vid: R1, rule: { sqref: 'A6', type: 'list', formula: '"b"' } });
    expect(lines[0].id).toBeUndefined();
    expect(lines[0].row).toBeUndefined();
    expect(val(b, 1, 3)).toBe('見出し');
  });
});
