import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { parseConfig } from '../../src/config';
import { MemDir } from '../../src/core/fs';
import { type Change, cellKey, contentHash, keepMineCell, mergeStyle, planMerge } from '../../src/core/merge';
import { MergeSession } from '../../src/core/mergeSession';
import { Session, findGoodBackup, restoreBackup } from '../../src/core/session';
import { BrokenXlsxError, readXlsx } from '../../src/core/xlsxio';

const P = (row: number, col: number) => ({ sheet: 'S', row, col });
const ch = (row: number, base: string, mine: string, theirs: string | null): Change => ({ key: cellKey(P(row, 1)), pos: P(row, 1), base, mine, theirs });

describe('planMerge（3方向の比較）', () => {
  it('相手が触っていない・同じ値・シートが無い・ぶつかった、に分ける', () => {
    const plan = planMerge([ch(1, 'a', 'b', 'a'), ch(2, 'a', 'b', 'b'), ch(3, 'a', 'b', null), ch(4, 'a', 'b', 'c')]);
    expect(plan.keepMine.map((c) => c.pos.row)).toEqual([1]);
    expect(plan.dropMine.map((c) => c.pos.row)).toEqual([2, 3]);
    expect(plan.conflicts.map((c) => c.pos.row)).toEqual([4]);
  });

  it('選んだときと相手の値が同じなら選んだとおりにし、変わっていたら聞き直す', () => {
    const c = ch(4, 'a', 'b', 'c');
    expect(planMerge([c], new Map([[c.key, { choice: 'theirs', theirs: 'c' }]])).dropMine).toHaveLength(1);
    expect(planMerge([c], new Map([[c.key, { choice: 'mine', theirs: 'c' }]])).keepMine).toHaveLength(1);
    expect(planMerge([c], new Map([[c.key, { choice: 'mine', theirs: 'x' }]])).conflicts).toHaveLength(1);
  });
});

/* ---------- save 方式のセッション ---------- */

async function sampleXlsx(): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = 1;
  ws.getCell('A2').value = 2;
  ws.getCell('B1').value = { formula: 'A1+A2', result: 3 };
  return new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

/** 呼んだメソッドの名前を log に残す MemDir */
function counted(d: MemDir, log: string[]): MemDir {
  return new Proxy(d, {
    get(target, prop, recv) {
      const v = Reflect.get(target, prop, recv);
      if (typeof v !== 'function') return v;
      return (...args: unknown[]) => {
        // 作らずに覗く getDir は読むだけなので分けて残す
        log.push(prop === 'getDir' && args[1] === false ? 'peekDir' : String(prop));
        const r = v.apply(target, args);
        // getDir で返るフォルダも数える
        return prop === 'getDir' ? (r as Promise<MemDir>).then((x) => counted(x, log)) : r;
      };
    },
  });
}

async function setupSave(n = 2) {
  const t = { now: 1_800_000_000_000 };
  const root = new MemDir('share', () => t.now);
  await root.write('売上.xlsx', await sampleXlsx());
  const logs: string[][] = [];
  const sessions: MergeSession[] = [];
  for (let i = 0; i < n; i++) {
    const log: string[] = [];
    logs.push(log);
    const s = new MergeSession({
      dir: counted(root, log),
      fileName: '売上.xlsx',
      id: 'u' + i,
      name: 'U' + i,
      now: () => t.now,
      sleep: async (ms) => {
        t.now += ms;
      },
    });
    await s.open();
    sessions.push(s);
  }
  // 保存のたびに .xlsx の更新時刻が変わるよう、時計を進める
  const later = () => (t.now += 2000);
  return { t, root, sessions, logs, later };
}

const val = (s: Session, row: number, col: number) => s.engine.value(s.workbook.sheet('S')!, row, col).value;
const fileVal = async (root: MemDir, addr: string) => {
  const f = await root.read('売上.xlsx');
  const l = await readXlsx('売上.xlsx', f!.bytes);
  const m = /^([A-Z])(\d+)$/.exec(addr)!;
  return l.wb.sheet('S')!.get(Number(m[2]), m[1].charCodeAt(0) - 64)?.v ?? null;
};

describe('save 方式（MergeSession）', () => {
  it('開いて編集している間はファイルサーバに何も書かない', async () => {
    const { sessions: [a], logs } = await setupSave(1);
    a.start();
    await a.commit(P(1, 1), '10');
    await a.tick();
    a.stop();
    expect(logs[0].filter((x) => /write|append|remove|getDir/.test(x))).toEqual([]);
    expect(val(a, 1, 2)).toBe(12);
    expect(await a.hasUnsaved()).toBe(true);
  });

  it('元の値に戻したら未保存でなくなる', async () => {
    const { sessions: [a] } = await setupSave(1);
    await a.commit(P(1, 1), '10');
    await a.commit(P(1, 1), '1');
    expect(await a.hasUnsaved()).toBe(false);
  });

  it('外で変わっていなければ、そのまま書く', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await a.commit(P(1, 1), '10');
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe(10);
    expect(await fileVal(root, 'B1')).toBe(12); // 数式の結果も書き直す
    expect(await a.hasUnsaved()).toBe(false);
  });

  it('別のセルの変更は両方残り、相手の変更が画面に出る', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.commit(P(1, 1), '10');
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    let reloaded = 0;
    b.onReload = () => reloaded++;
    await b.commit(P(2, 1), '20');
    const r = await b.save();
    expect(r).toMatchObject({ ok: true, pulled: 1 });
    expect(reloaded).toBe(1);
    expect(val(b, 1, 1)).toBe(10);
    expect(val(b, 1, 2)).toBe(30);
    expect(await fileVal(root, 'A1')).toBe(10);
    expect(await fileVal(root, 'A2')).toBe(20);
  });

  it('変更が無いときの保存は、読み直すだけで書かない', async () => {
    const { root, sessions: [a, b], logs, later } = await setupSave();
    await a.commit(P(1, 1), '10');
    await a.save();
    later();
    logs[1].length = 0;
    expect(await b.save()).toMatchObject({ ok: false, reason: 'nothing', pulled: 1 });
    expect(val(b, 1, 1)).toBe(10);
    expect(logs[1].filter((x) => /write|append|remove/.test(x))).toEqual([]);
    expect(await root.read('売上.xlsx.coedit/save.lock').catch(() => null)).toBeFalsy();
  });

  it('同じセルを違う値にしていたら選ばせる（相手を選ぶ／自分を選ぶ）', async () => {
    const { root, sessions: [a, b, c], later } = await setupSave(3);
    await a.commit(P(1, 1), 'A');
    await a.save();
    later();
    // b は相手を選ぶ
    await b.commit(P(1, 1), 'B');
    await b.commit(P(2, 1), 'B2');
    const seen: string[] = [];
    b.resolveConflicts = async (cs) => {
      seen.push(...cs.map((x) => `${x.mineText}/${x.theirsText}`));
      return new Map(cs.map((x) => [x.key, 'theirs'] as const));
    };
    expect(await b.save()).toMatchObject({ ok: true });
    expect(seen).toEqual(['B/A']);
    expect(val(b, 1, 1)).toBe('A');
    expect(await fileVal(root, 'A1')).toBe('A');
    expect(await fileVal(root, 'A2')).toBe('B2');
    later();
    // c は自分を選ぶ
    await c.commit(P(1, 1), 'C');
    c.resolveConflicts = async (cs) => new Map(cs.map((x) => [x.key, 'mine'] as const));
    expect(await c.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe('C');
    expect(await fileVal(root, 'A2')).toBe('B2');
  });

  it('選ぶのをやめたら何も書かず、変更は手元に残る', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.commit(P(1, 1), 'A');
    await a.save();
    later();
    await b.commit(P(1, 1), 'B');
    b.resolveConflicts = async () => null;
    expect(await b.save()).toMatchObject({ ok: false, reason: 'cancelled' });
    expect(await fileVal(root, 'A1')).toBe('A');
    expect(val(b, 1, 1)).toBe('B');
    expect(await b.hasUnsaved()).toBe(true);
    expect(b.needsMerge).toBe(true);
  });

  it('自動保存でぶつかったら選ばせずに止め、手で保存するまで自動保存しない', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.commit(P(1, 1), 'A');
    await a.save();
    later();
    await b.commit(P(1, 1), 'B');
    let asked = 0;
    b.resolveConflicts = async (cs) => {
      asked++;
      return new Map(cs.map((x) => [x.key, 'mine'] as const));
    };
    expect(await b.autoSave()).toMatchObject({ ok: false, reason: 'conflict' });
    expect(asked).toBe(0);
    expect(b.needsMerge).toBe(true);
    expect(await b.autoSave()).toBeNull();
    expect(await b.save()).toMatchObject({ ok: true });
    expect(asked).toBe(1);
    expect(b.needsMerge).toBe(false);
    expect(await fileVal(root, 'A1')).toBe('B');
  });

  it('選んでいる間に別の人が保存したら、もう一度比べる', async () => {
    const { root, sessions: [a, b, c], later } = await setupSave(3);
    await a.commit(P(1, 1), 'A');
    await a.save();
    later();
    await b.commit(P(1, 1), 'B');
    await c.commit(P(1, 1), 'C');
    let round = 0;
    b.resolveConflicts = async (cs) => {
      round++;
      if (round === 1) {
        // 選んでいる間に c が保存した
        later();
        c.resolveConflicts = async (x) => new Map(x.map((y) => [y.key, 'mine'] as const));
        expect(await c.save()).toMatchObject({ ok: true });
        later();
      }
      expect(cs[0].theirsText).toBe(round === 1 ? 'A' : 'C');
      return new Map(cs.map((x) => [x.key, 'mine'] as const));
    };
    expect(await b.save()).toMatchObject({ ok: true });
    expect(round).toBe(2);
    expect(await fileVal(root, 'A1')).toBe('B');
  });

  it('他の人が保存中なら busy を返す', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await a.commit(P(1, 1), '10');
    const work = await root.getDir('売上.xlsx.coedit');
    await work.write('save.lock', new TextEncoder().encode(JSON.stringify({ id: 'x', name: 'X', token: 't' })));
    expect(await a.save()).toMatchObject({ ok: false, reason: 'busy', detail: 'X' });
  });

  it('書いている間に入力した値は、未保存のまま残る', async () => {
    const t = { now: 1_800_000_000_000 };
    const root = new MemDir('share', () => t.now);
    await root.write('売上.xlsx', await sampleXlsx());
    let s!: MergeSession;
    let typed = false;
    const dir = new Proxy(root, {
      get(target, prop, recv) {
        const v = Reflect.get(target, prop, recv);
        if (prop === 'write')
          return (name: string, bytes: Uint8Array) => {
            // .xlsx を書く瞬間に、同じセルへ次の値を入力した
            if (name === '売上.xlsx' && !typed) {
              typed = true;
              void s.commit(P(1, 1), '99');
            }
            return target.write(name, bytes);
          };
        return typeof v === 'function' ? v.bind(target) : v;
      },
    });
    s = new MergeSession({ dir, fileName: '売上.xlsx', id: 'u', name: 'U', now: () => t.now, sleep: async (ms) => void (t.now += ms) });
    await s.open();
    await s.commit(P(1, 1), '10');
    expect(await s.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe(10);
    expect(val(s, 1, 1)).toBe(99);
    expect(s.unsavedCount).toBe(1);
    t.now += 2000;
    expect(await s.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe(99);
    expect(s.unsavedCount).toBe(0);
  });

  it('変更なしの保存で読み直している間に入力したら、消さずに書く', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.commit(P(1, 1), '10');
    await a.save();
    later();
    // b が .xlsx を読んでいる途中で A2 に入力した
    const orig = root.read.bind(root);
    let typed = false;
    root.read = async (name: string) => {
      const r = await orig(name);
      if (name === '売上.xlsx' && !typed) {
        typed = true;
        void b.commit(P(2, 1), '20');
      }
      return r;
    };
    expect(await b.save()).toMatchObject({ ok: true });
    expect(val(b, 1, 1)).toBe(10);
    expect(val(b, 2, 1)).toBe(20);
    expect(await fileVal(root, 'A1')).toBe(10);
    expect(await fileVal(root, 'A2')).toBe(20);
  });

  it('外でグラフシートが足されたブックには書かない', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    await a.commit(P(1, 1), '10');
    later();
    const zip = await JSZip.loadAsync(await sampleXlsx());
    // 部品が欠けたグラフシート（書き戻せないので読み取り専用になる）
    const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
    zip.file('xl/_rels/workbook.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>'));
    const wbXml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', wbXml.replace('</sheets>', '<sheet name="グラフ1" sheetId="99" r:id="rId77"/></sheets>'));
    const withChart = await zip.generateAsync({ type: 'uint8array' });
    await root.write('売上.xlsx', withChart);
    expect(await a.save()).toMatchObject({ ok: false, reason: 'readonly' });
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(withChart);
    expect(a.unsavedCount).toBe(1);
    // 手で保存し直すまで、自動保存で何度もロックを取りに行かない
    expect(a.blockedReason).not.toBe('');
    expect(await a.autoSave()).toBeNull();
  });

  it('書き込みに失敗した後で元に戻したセルは、別の保存で書かれない', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    const orig = root.write.bind(root);
    let fail = true;
    root.write = async (name: string, bytes: Uint8Array) => {
      if (name === '売上.xlsx' && fail) {
        fail = false;
        throw new Error('ネットワークが切れた');
      }
      return orig(name, bytes);
    };
    await a.commit(P(1, 1), '10');
    await expect(a.save()).rejects.toThrow('ネットワークが切れた');
    await a.commit(P(1, 1), '1'); // 元に戻した
    await a.commit(P(2, 1), '20');
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe(1);
    expect(await fileVal(root, 'A2')).toBe(20);
  });

  it('保存の途中は自動保存せず、続けて押した保存は前の保存を待つ', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.commit(P(1, 1), 'A');
    await a.save();
    later();
    await b.commit(P(1, 1), 'B');
    let auto: unknown = 'not called';
    b.resolveConflicts = async (cs) => {
      // 選んでいる間に自動保存の時刻が来た
      auto = await b.autoSave();
      return new Map(cs.map((x) => [x.key, 'mine'] as const));
    };
    const p1 = b.save();
    await b.commit(P(2, 1), 'B2');
    const p2 = b.save();
    expect(await p1).toMatchObject({ ok: true });
    expect(auto).toBeNull();
    expect(await p2).not.toMatchObject({ reason: 'busy' });
    expect(await fileVal(root, 'A1')).toBe('B');
    expect(await fileVal(root, 'A2')).toBe('B2');
    expect(b.unsavedCount).toBe(0);
  });
});

/** 外（Excel など）で .xlsx を書き換える */
async function editOutside(root: MemDir, fn: (ws: ExcelJS.Worksheet) => void) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load((await root.read('売上.xlsx'))!.bytes as unknown as ArrayBuffer);
  fn(wb.getWorksheet('S')!);
  await root.write('売上.xlsx', new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer));
}
const fileFmt = async (root: MemDir, row: number, col: number) => {
  const l = await readXlsx('売上.xlsx', (await root.read('売上.xlsx'))!.bytes);
  return l.wb.sheet('S')!.get(row, col)?.fmt;
};

describe('save 方式：変更の見分け方と表示形式', () => {
  it('更新時刻が同じでも、中身が変わっていれば相手の変更を取り込む', async () => {
    const { root, sessions: [a, b] } = await setupSave();
    const opened = (await root.read('売上.xlsx'))!.lastModified;
    await a.commit(P(1, 1), '10');
    expect(await a.save()).toMatchObject({ ok: true });
    // ファイルサーバの時刻の粒度が粗く、a が書いた後も更新時刻が b の開いたときと同じだった
    root.files.get('売上.xlsx')!.lastModified = opened;
    await b.commit(P(2, 1), '20');
    expect(await b.save()).toMatchObject({ ok: true, pulled: 1 });
    expect(await fileVal(root, 'A1')).toBe(10);
    expect(await fileVal(root, 'A2')).toBe(20);
  });

  it('更新時刻だけ変わって中身が同じなら、読み直さない', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    let reloaded = 0;
    a.onReload = () => reloaded++;
    later();
    await root.write('売上.xlsx', (await root.read('売上.xlsx'))!.bytes);
    expect(await a.save()).toMatchObject({ reason: 'nothing', pulled: 0 });
    await a.commit(P(1, 1), '10');
    expect(await a.save()).toMatchObject({ ok: true, pulled: 0 });
    expect(reloaded).toBe(0);
  });

  it('相手が表示形式だけ変えたセルに自分の値を書いても、相手の表示形式が残る', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    later();
    await editOutside(root, (ws) => (ws.getCell('A2').numFmt = '0.0'));
    expect(await a.save()).toMatchObject({ reason: 'nothing' }); // 読み直して A2 の形式が 0.0 になる
    later();
    await editOutside(root, (ws) => (ws.getCell('A2').numFmt = '#,##0.00'));
    await a.commit(P(2, 1), '1234');
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A2')).toBe(1234);
    expect(await fileFmt(root, 2, 1)).toBe('#,##0.00');
  });

  it('自分が付けた表示形式（日付）は、自分のものを残す', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    later();
    await editOutside(root, (ws) => {
      ws.getCell('C1').numFmt = '0.00';
      ws.getCell('A1').value = 1; // 中身を変えるため、同じ値でも書き直す
    });
    await a.commit(P(1, 3), '2026/1/2');
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileFmt(root, 1, 3)).toBe('yyyy/m/d');
  });
});

describe('save 方式：表示形式（レビューの指摘）', () => {
  it('相手が付けた表示形式で自分の値の見え方が変わるなら、標準に戻して書く', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    later();
    await editOutside(root, (ws) => (ws.getCell('A2').numFmt = 'yyyy/m/d'));
    await a.commit(P(2, 1), '100');
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A2')).toBe(100);
    expect(await fileFmt(root, 2, 1)).toBeUndefined(); // 標準（1900/4/9 と出ない）
  });

  it('入力の文字列が同じで表示形式だけ変えたセルも、他の人が保存した後に書く', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    await a.commit(P(2, 1), '1900/1/1'); // シリアル値 2 ＝ A2 の値のまま、表示形式だけ日付になる
    expect(a.unsavedCount).toBe(1);
    later();
    await editOutside(root, (ws) => (ws.getCell('A1').value = 11));
    expect(await a.save()).toMatchObject({ ok: true, pulled: 1 });
    expect(await fileVal(root, 'A2')).toBe(2);
    expect(await fileFmt(root, 2, 1)).toBe('yyyy/m/d');
    expect(await fileVal(root, 'A1')).toBe(11);
  });
});

describe('keepMineCell', () => {
  it('自分が形式を変えていなければ相手の形式、見え方が変わるなら自分の形式', () => {
    expect(keepMineCell({ v: 5 }, undefined, '0.00')).toEqual({ v: 5, fmt: '0.00' });
    expect(keepMineCell({ v: 5, fmt: '0.0' }, '0.0', undefined)).toEqual({ v: 5 });
    // 0.5 を % にすると入力が「50%」に変わる → 自分の形式のまま
    expect(keepMineCell({ v: 0.5 }, undefined, '0%')).toEqual({ v: 0.5, fmt: 'General' });
    // 自分が日付の形式を付けた → 自分のもの
    expect(keepMineCell({ v: 46024, fmt: 'yyyy/m/d' }, undefined, '0.00')).toEqual({ v: 46024, fmt: 'yyyy/m/d' });
    expect(keepMineCell(undefined, undefined, '0.00')).toEqual({ v: null, fmt: '0.00' });
  });
});

describe('壊れた .xlsx', () => {
  /** 書き込みが途中で止まったファイル（zip の後ろが欠けている） */
  const truncated = async () => (await sampleXlsx()).slice(0, 300);
  const backupDir = async (root: MemDir) => (await root.getDir('売上.xlsx.coedit')).getDir('backup');

  it('空・途中で切れたファイルは BrokenXlsxError、.xls は今までどおりの案内', async () => {
    await expect(readXlsx('a.xlsx', new Uint8Array())).rejects.toBeInstanceOf(BrokenXlsxError);
    await expect(readXlsx('a.xlsx', await truncated())).rejects.toBeInstanceOf(BrokenXlsxError);
    const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0, 0, 0, 0]);
    await expect(readXlsx('a.xls', ole)).rejects.toThrow('古い形式');
  });

  it('読める控えのうち新しいものを選び、戻すときは壊れたファイルを控えのフォルダに残す', async () => {
    const { root } = await setupSave(0);
    expect(await findGoodBackup(root, '売上.xlsx')).toBeNull(); // 控えのフォルダが無い
    const bdir = await backupDir(root);
    const good = await sampleXlsx();
    await bdir.write('売上_20270101-090000.xlsx', good);
    await bdir.write('売上_20270101-100000.xlsx', await truncated()); // 壊れたものの控え
    await bdir.write('売上_メモ.xlsx', good); // 別のファイル
    const broken = await truncated();
    await root.write('売上.xlsx', broken);
    const found = await findGoodBackup(root, '売上.xlsx');
    expect(found?.name).toBe('売上_20270101-090000.xlsx');
    // 聞いている間に誰かが書き直したら戻さない
    await root.write('売上.xlsx', good);
    await expect(restoreBackup(root, '売上.xlsx', found!.name, found!.brokenHash)).rejects.toThrow('書き直された');
    await root.write('売上.xlsx', broken);
    const kept = await restoreBackup(root, '売上.xlsx', found!.name, found!.brokenHash, new Date(2027, 0, 2, 3, 4, 5));
    expect(kept).toMatch(/^売上_壊れた_20270102-030405-[0-9a-z]+\.xlsx$/);
    expect((await bdir.read(kept))!.bytes).toEqual(broken);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(good);
    // 残した壊れたファイルは控えとして数えない（次に戻すときに選ばれない）
    expect((await findGoodBackup(root, '売上.xlsx'))?.name).toBe('売上_20270101-090000.xlsx');
  });

  it('save 方式：自動保存では上書きせず止め、手で保存したら確かめてから上書きする', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    await a.commit(P(1, 1), '10');
    later();
    const broken = await truncated();
    await root.write('売上.xlsx', broken);

    expect(await a.save(false, true)).toMatchObject({ ok: false, reason: 'readonly' });
    expect(a.blockedReason).toContain('壊れていて');
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(broken);

    const asked: string[] = [];
    a.confirmBroken = async (d) => (asked.push(d), false);
    expect(await a.save()).toMatchObject({ ok: false, reason: 'cancelled' });
    expect(asked).toHaveLength(1);
    expect((await root.read('売上.xlsx'))!.bytes).toEqual(broken);
    // 断ったら自動保存は止めたまま
    expect(a.blockedReason).toContain('壊れていて');
    // 聞いている間はロックを持たない
    expect(await (await root.getDir('売上.xlsx.coedit')).read('save.lock')).toBeNull();

    a.confirmBroken = async () => true;
    const r = await a.save();
    expect(r).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe(10);
    expect(await fileVal(root, 'A2')).toBe(2);
    expect(a.blockedReason).toBe('');
    // 壊れたファイルは控えに残る
    const bdir = await backupDir(root);
    expect((await bdir.read((r as { backup: string }).backup))!.bytes).toEqual(broken);
  });

  it('save 方式：壊れたファイルへの上書きが失敗しても、元に戻したセルは後で書かれない', async () => {
    const { root, sessions: [a], later } = await setupSave(1);
    later();
    await root.write('売上.xlsx', await truncated());
    const orig = root.write.bind(root);
    let fail = true;
    root.write = async (name: string, bytes: Uint8Array) => {
      if (name === '売上.xlsx' && fail) {
        fail = false;
        throw new Error('ネットワークが切れた');
      }
      return orig(name, bytes);
    };
    a.confirmBroken = async () => true;
    await a.commit(P(1, 1), '10');
    await expect(a.save()).rejects.toThrow('ネットワークが切れた');
    await a.commit(P(1, 1), '1'); // 元に戻した
    await a.commit(P(2, 1), '20');
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe(1);
    expect(await fileVal(root, 'A2')).toBe(20);
  });

  it('save 方式：書くものが無いときに壊れていたら、画面はそのままで知らせる', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await root.write('売上.xlsx', await truncated());
    expect(await a.save()).toMatchObject({ ok: false, reason: 'readonly' });
    expect(val(a, 1, 2)).toBe(3);
  });
});

describe('contentHash', () => {
  it('1バイト違えば別の指紋になる', () => {
    const x = new Uint8Array([1, 2, 3, 4]);
    expect(contentHash(x)).toBe(contentHash(x.slice()));
    expect(contentHash(x)).not.toBe(contentHash(new Uint8Array([1, 2, 3, 5])));
  });
});

describe('設定', () => {
  it('自動保存の間隔は 0（しない）か1分以上', () => {
    expect(parseConfig({ autosaveMinutes: 0 }).autosaveMinutes).toBe(0);
    expect(parseConfig({ autosaveMinutes: 0.1 }).autosaveMinutes).toBe(5);
    expect(parseConfig({ autosaveMinutes: 10 }).autosaveMinutes).toBe(10);
  });
});

describe('書式の保存（save 方式）', () => {
  const fileStyle = async (root: MemDir, row: number, col: number) => {
    const f = await root.read('売上.xlsx');
    return (await readXlsx('売上.xlsx', f!.bytes)).wb.sheet('S')!.style(row, col);
  };

  it('mergeStyle は項目ごとに、自分が変えた項目は自分の、それ以外は相手のものにする', () => {
    expect(mergeStyle({ bold: true }, { bold: true, fill: '#ff0000' }, { italic: true })).toEqual({ fill: '#ff0000', italic: true });
    expect(mergeStyle(undefined, { fill: '#ff0000' }, { fill: '#00ff00', bold: true })).toEqual({ fill: '#ff0000', bold: true });
    expect(mergeStyle({ fill: '#ff0000' }, undefined, { fill: '#ff0000', bold: true })).toEqual({ bold: true });
  });

  it('書式だけの変更は相手の値の変更とぶつからず、両方残る', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.commit(P(1, 1), '10');
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    await b.commitMany([{ pos: P(1, 1), style: { bold: true } }]);
    b.resolveConflicts = async () => {
      throw new Error('聞かないはず');
    };
    expect(await b.save()).toMatchObject({ ok: true });
    expect(await fileVal(root, 'A1')).toBe(10);
    expect(await fileStyle(root, 1, 1)).toEqual({ bold: true });
    expect(val(b, 1, 1)).toBe(10);
  });

  it('同じセルの書式の違う項目は両方残り、同じ項目は後から保存した人のものになる（選ばせない）', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.commitMany([{ pos: P(2, 1), style: { fill: '#ff0000', italic: true } }]);
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    await b.commitMany([{ pos: P(2, 1), style: { fill: '#00ff00', bold: true } }]);
    expect(await b.save()).toMatchObject({ ok: true });
    expect(await fileStyle(root, 2, 1)).toEqual({ fill: '#00ff00', bold: true, italic: true });
    expect(b.workbook.sheet('S')!.style(2, 1)).toEqual({ fill: '#00ff00', bold: true, italic: true });
    // 他のセルには付かない
    expect(await fileStyle(root, 1, 1)).toBeUndefined();
    expect(await fileStyle(root, 3, 1)).toBeUndefined();
  });

  it('書式を元に戻したら未保存でなくなる', async () => {
    const { sessions: [a] } = await setupSave(1);
    await a.commitMany([{ pos: P(1, 1), style: { bold: true } }]);
    expect(await a.hasUnsaved()).toBe(true);
    await a.commitMany([{ pos: P(1, 1), style: { bold: null } }]);
    expect(await a.hasUnsaved()).toBe(false);
  });
});

describe('列の幅（save 方式）', () => {
  const fileWidth = async (root: MemDir, col: number) => {
    const f = await root.read('売上.xlsx');
    return (await readXlsx('売上.xlsx', f!.bytes)).wb.sheet('S')!.colWidths.get(col);
  };
  const width = (s: Session, col: number) => s.workbook.sheet('S')!.colWidths.get(col);

  it('幅だけ変えても未保存になり、保存すると書く。元の幅に戻したら未保存でなくなる', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await a.setColWidths([{ sheet: 'S', col: 1, width: 20 }]);
    expect(a.unsavedCount).toBe(1);
    await a.setColWidths([{ sheet: 'S', col: 1, width: undefined }]);
    expect(await a.hasUnsaved()).toBe(false);
    await a.setColWidths([{ sheet: 'S', col: 2, width: 14 }]);
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileWidth(root, 2)).toBe(14);
    expect(await a.hasUnsaved()).toBe(false);
  });

  it('別の列の幅は両方残り、同じ列は後から保存した人の幅になる。セルの変更とも合わせる', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.setColWidths([
      { sheet: 'S', col: 1, width: 20 },
      { sheet: 'S', col: 2, width: 25 },
    ]);
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    b.resolveConflicts = async () => {
      throw new Error('聞かないはず');
    };
    await b.setColWidths([
      { sheet: 'S', col: 2, width: 30 },
      { sheet: 'S', col: 3, width: 12 },
    ]);
    await b.commit(P(2, 1), '20');
    expect(await b.save()).toMatchObject({ ok: true });
    expect(await fileWidth(root, 1)).toBe(20);
    expect(await fileWidth(root, 2)).toBe(30);
    expect(await fileWidth(root, 3)).toBe(12);
    expect(await fileVal(root, 'A2')).toBe(20);
    expect(width(b, 1)).toBe(20);
    expect(await b.hasUnsaved()).toBe(false);
  });

  it('相手と同じ幅にしていたら書くものは無く、相手の変更を読み直すだけ', async () => {
    const { sessions: [a, b], later } = await setupSave();
    await a.setColWidths([{ sheet: 'S', col: 1, width: 20 }]);
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    await b.setColWidths([{ sheet: 'S', col: 1, width: 20 }]);
    expect(await b.save()).toMatchObject({ ok: false, reason: 'nothing' });
    expect(await b.hasUnsaved()).toBe(false);
  });

  it('書いている間に変えた幅は、未保存のまま残る', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await a.setColWidths([{ sheet: 'S', col: 1, width: 20 }]);
    const orig = root.write.bind(root);
    let once = false;
    root.write = async (name, bytes) => {
      if (name === '売上.xlsx' && !once) {
        once = true;
        await a.setColWidths([{ sheet: 'S', col: 1, width: 40 }]);
      }
      return orig(name, bytes);
    };
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileWidth(root, 1)).toBe(20);
    expect(await a.hasUnsaved()).toBe(true);
    root.write = orig;
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileWidth(root, 1)).toBe(40);
  });
});

describe('行の高さ（save 方式）', () => {
  const fileHeight = async (root: MemDir, row: number) => {
    const f = await root.read('売上.xlsx');
    return (await readXlsx('売上.xlsx', f!.bytes)).wb.sheet('S')!.rowHeights.get(row);
  };
  const height = (s: Session, row: number) => s.workbook.sheet('S')!.rowHeights.get(row);

  it('高さだけ変えても未保存になり、保存すると書く。元の高さに戻したら未保存でなくなる', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await a.setRowHeights([{ sheet: 'S', row: 1, height: 30 }]);
    expect(a.unsavedCount).toBe(1);
    await a.setRowHeights([{ sheet: 'S', row: 1, height: undefined }]);
    expect(await a.hasUnsaved()).toBe(false);
    await a.setRowHeights([{ sheet: 'S', row: 2, height: 45 }]);
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileHeight(root, 2)).toBe(45);
    expect(await a.hasUnsaved()).toBe(false);
  });

  it('別の行の高さは両方残り、同じ行は後から保存した人の高さになる。セルの変更・列の幅とも合わせる', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.setRowHeights([
      { sheet: 'S', row: 1, height: 30 },
      { sheet: 'S', row: 2, height: 40 },
    ]);
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    b.resolveConflicts = async () => {
      throw new Error('聞かないはず');
    };
    await b.setRowHeights([
      { sheet: 'S', row: 2, height: 50 },
      { sheet: 'S', row: 3, height: 20 },
    ]);
    await b.setColWidths([{ sheet: 'S', col: 1, width: 20 }]);
    await b.commit(P(2, 1), '20');
    expect(await b.save()).toMatchObject({ ok: true });
    expect(await fileHeight(root, 1)).toBe(30);
    expect(await fileHeight(root, 2)).toBe(50);
    expect(await fileHeight(root, 3)).toBe(20);
    expect(await fileVal(root, 'A2')).toBe(20);
    expect(height(b, 1)).toBe(30);
    expect(await b.hasUnsaved()).toBe(false);
  });

  it('範囲外の高さは書かない', async () => {
    const { sessions: [a] } = await setupSave(1);
    await a.setRowHeights([
      { sheet: 'S', row: 1, height: 0 },
      { sheet: 'S', row: 1, height: 500 },
      { sheet: 'S', row: 0, height: 20 },
    ]);
    expect(height(a, 1)).toBeUndefined();
    expect(await a.hasUnsaved()).toBe(false);
  });
});

describe('セルの結合（save 方式）', () => {
  const fileMerges = async (root: MemDir) => {
    const f = await root.read('売上.xlsx');
    return (await readXlsx('売上.xlsx', f!.bytes)).wb.sheet('S')!.merges;
  };

  it('結合だけでも未保存になり、保存すると書く。解除して元に戻したら未保存でなくなる', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await a.setMerges([{ sheet: 'S', range: 'A5:B6', on: true }]);
    expect(a.unsavedCount).toBe(1);
    await a.setMerges([{ sheet: 'S', range: 'A5:B6', on: false }]);
    expect(await a.hasUnsaved()).toBe(false);
    await a.setMerges([{ sheet: 'S', range: 'C5:D5', on: true }]);
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileMerges(root)).toEqual(['C5:D5']);
    expect(await a.hasUnsaved()).toBe(false);
    await a.setMerges([{ sheet: 'S', range: 'C5:D5', on: false }]);
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileMerges(root)).toEqual([]);
  });

  it('別の範囲の結合は両方残り、重なる結合は後から保存した人の方になる。セルの変更とも合わせる', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.setMerges([
      { sheet: 'S', range: 'A5:B6', on: true },
      { sheet: 'S', range: 'E1:F1', on: true },
    ]);
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    b.resolveConflicts = async () => {
      throw new Error('聞かないはず');
    };
    await b.setMerges([
      { sheet: 'S', range: 'B6:C7', on: true },
      { sheet: 'S', range: 'A9:A10', on: true },
    ]);
    await b.commit(P(2, 1), '20');
    expect(await b.save()).toMatchObject({ ok: true });
    expect((await fileMerges(root)).sort()).toEqual(['A9:A10', 'B6:C7', 'E1:F1']);
    expect(await fileVal(root, 'A2')).toBe(20);
    expect(b.workbook.sheet('S')!.merges.sort()).toEqual(['A9:A10', 'B6:C7', 'E1:F1']);
    expect(await b.hasUnsaved()).toBe(false);
  });

  it('相手が結合した中に入る自分の値は、書かずに知らせる。その結合を自分が外していれば書く', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.setMerges([{ sheet: 'S', range: 'E1:F1', on: true }]);
    await a.commit(P(1, 5), '左上');
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    const blocked: string[] = [];
    b.onBlocked = (m) => blocked.push(m);
    await b.commit(P(1, 6), 'z');
    await b.commit(P(2, 1), '20');
    expect(await b.save()).toMatchObject({ ok: true });
    expect(blocked).toEqual(['F1 は、ほかの人がセルを結合したため、入力した「z」を保存できませんでした']);
    expect([await fileVal(root, 'E1'), await fileVal(root, 'A2')]).toEqual(['左上', 20]);
    expect(await b.hasUnsaved()).toBe(false);
    // 結合を外してから入れた値は書く（a が別のセルを保存した後でも）
    later();
    await a.commit(P(3, 1), '30');
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    await b.setMerges([{ sheet: 'S', range: 'E1:F1', on: false }]);
    await b.commit(P(1, 6), 'y');
    expect(await b.save()).toMatchObject({ ok: true });
    expect([await fileVal(root, 'E1'), await fileVal(root, 'F1'), await fileVal(root, 'A3')]).toEqual(['左上', 'y', 30]);
  });

  it('相手と同じ結合をしていたら書くものは無い', async () => {
    const { sessions: [a, b], later } = await setupSave();
    await a.setMerges([{ sheet: 'S', range: 'A5:B6', on: true }]);
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    await b.setMerges([{ sheet: 'S', range: 'A5:B6', on: true }]);
    expect(await b.save()).toMatchObject({ ok: false, reason: 'nothing' });
    expect(await b.hasUnsaved()).toBe(false);
  });
});

describe('入力規則（save 方式）', () => {
  const R1 = '{11111111-1111-4111-8111-111111111111}';
  const R2 = '{22222222-2222-4222-8222-222222222222}';
  const fileRules = async (root: MemDir) => {
    const f = await root.read('売上.xlsx');
    return (await readXlsx('売上.xlsx', f!.bytes)).wb.sheet('S')!.validations.map((v) => [v.id, v.sqref, v.formula]);
  };

  it('規則だけでも未保存になり、保存すると書く。元に戻したら未保存でなくなる', async () => {
    const { root, sessions: [a] } = await setupSave(1);
    await a.setValidations([{ sheet: 'S', vid: R1, rule: { id: R1, sqref: 'A5', type: 'list', formula: '"a"' } }]);
    expect(a.unsavedCount).toBe(1);
    await a.setValidations([{ sheet: 'S', vid: R1, rule: null }]);
    expect(await a.hasUnsaved()).toBe(false);
    await a.setValidations([{ sheet: 'S', vid: R1, rule: { id: R1, sqref: 'A5', type: 'list', formula: '"a"' } }]);
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileRules(root)).toEqual([[R1, 'A5', '"a"']]);
    expect(await a.hasUnsaved()).toBe(false);
  });

  it('別の規則は両方残り、同じ規則は後から保存した人の中身になる', async () => {
    const { root, sessions: [a, b], later } = await setupSave();
    await a.setValidations([{ sheet: 'S', vid: R1, rule: { id: R1, sqref: 'A5', type: 'list', formula: '"a"' } }]);
    expect(await a.save()).toMatchObject({ ok: true });
    later();
    b.resolveConflicts = async () => {
      throw new Error('聞かないはず');
    };
    await b.setValidations([{ sheet: 'S', vid: R2, rule: { id: R2, sqref: 'B5', type: 'list', formula: '"b"' } }]);
    await b.commit(P(2, 1), '20');
    expect(await b.save()).toMatchObject({ ok: true });
    expect(await fileRules(root)).toEqual([[R1, 'A5', '"a"'], [R2, 'B5', '"b"']]);
    expect(await fileVal(root, 'A2')).toBe(20);
    later();
    await a.setValidations([{ sheet: 'S', vid: R2, rule: { id: R2, sqref: 'B6', type: 'list', formula: '"c"' } }]);
    expect(await a.save()).toMatchObject({ ok: true });
    expect(await fileRules(root)).toEqual([[R1, 'A5', '"a"'], [R2, 'B6', '"c"']]);
    expect(await a.hasUnsaved()).toBe(false);
  });
});

describe('表示形式だけの変更', () => {
  it('相手が値を変えていても、値の衝突にしない', () => {
    const c = (x: object) => ({ key: 'k', pos: { sheet: 'S', row: 1, col: 1 }, base: '1', mine: '1', theirs: '2', ...x });
    expect(planMerge([c({ mineFmt: '#,##0' })])).toMatchObject({ conflicts: [], keepMine: [], fmtOnly: [{ key: 'k' }] });
    // % は入力の文字も変わる
    expect(planMerge([c({ mine: '100%', mineFmt: '0%' })])).toMatchObject({ conflicts: [], fmtOnly: [{ key: 'k' }] });
    expect(planMerge([c({ mine: '3', theirs: '100%', theirsFmt: '0%' })])).toMatchObject({ conflicts: [], keepMine: [{ key: 'k' }] });
    expect(planMerge([c({ mine: '3' })])).toMatchObject({ conflicts: [{ key: 'k' }] });
  });
});
