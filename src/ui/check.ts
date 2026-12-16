/** 対応状況チェック：.xlsx で使われている関数を「関数名・使用セル数・対応の可否」で一覧にする */
import { toAddr } from '../core/addr';
import { supportedFunctions } from '../core/formula';
import { functionNames } from '../core/model';
import { canRemoveAll } from '../core/readonlyParts';
import { inspect, readXlsx } from '../core/xlsxio';

export interface FunctionUsage {
  name: string;
  count: number;
  supported: boolean;
  /** 使っているセルの例（最大3つ） */
  examples: string[];
}

export async function checkFunctions(fileName: string, bytes: Uint8Array) {
  const info = inspect(fileName, bytes);
  if (info.error) return { error: info.error, readOnlyReasons: [], usages: [] as FunctionUsage[], formulaCells: 0 };
  // 外部リンクの部品の欠けなどは開いて初めて分かるので、readXlsx の理由を出す（開いたときと同じにする）
  const { wb, readOnlyReasons, issues = [] } = await readXlsx(fileName, bytes);
  const supported = supportedFunctions();
  const map = new Map<string, FunctionUsage>();
  let formulaCells = 0;
  for (const sh of wb.sheets) {
    for (const [r, c, cell] of sh.entries()) {
      if (!cell.f) continue;
      formulaCells++;
      for (const n of functionNames(cell.f)) {
        const u = map.get(n) ?? { name: n, count: 0, supported: supported.has(n), examples: [] };
        u.count++;
        if (u.examples.length < 3) u.examples.push(`${sh.name}!${toAddr(r, c)}`);
        map.set(n, u);
      }
    }
  }
  const usages = [...map.values()].sort((a, b) => Number(a.supported) - Number(b.supported) || b.count - a.count);
  return { readOnlyReasons, removable: canRemoveAll(issues), usages, formulaCells };
}

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export function renderCheck(root: HTMLElement) {
  root.innerHTML = `
    <p>.xlsx を選ぶと、使っている関数に対応しているかを表示します（ファイルは変わりません）。</p>
    <input type="file" accept=".xlsx,.xlsm" data-test="check-file" />
    <div class="check-result" data-test="check-result"></div>`;
  const input = root.querySelector('input')!;
  const out = root.querySelector<HTMLElement>('.check-result')!;
  input.addEventListener('change', async () => {
    const f = input.files?.[0];
    if (!f) return;
    out.textContent = '読み込み中…';
    try {
      const r = await checkFunctions(f.name, new Uint8Array(await f.arrayBuffer()));
      if (r.error) {
        out.innerHTML = `<p class="error">${esc(r.error)}</p>`;
        return;
      }
      const ng = r.usages.filter((u) => !u.supported);
      out.innerHTML = `
        <p>数式のセル：${r.formulaCells} 個 ／ 関数：${r.usages.length} 種類（未対応 <b>${ng.length}</b> 種類）</p>
        ${r.readOnlyReasons.length ? `<p class="warn">このファイルは書き戻せません（読み取り専用で開きます）：<br>${r.readOnlyReasons.map(esc).join('<br>')}${r.removable ? '<br>（開いた画面の「この部分を除いた別名のファイルを作って開く」で、この部分を除いたファイルを作れます）' : ''}</p>` : ''}
        ${ng.length ? '<p class="warn">未対応の関数のセルは、ファイルに保存されていた値を表示します（参照先を変えても計算し直されません）。</p>' : ''}
        <table class="check-table">
          <thead><tr><th>関数名</th><th>使用セル数</th><th>対応</th><th>使っているセル（例）</th></tr></thead>
          <tbody>${r.usages
            .map(
              (u) =>
                `<tr class="${u.supported ? '' : 'ng'}"><td>${esc(u.name)}</td><td class="num">${u.count}</td><td>${u.supported ? '○' : '×'}</td><td>${esc(u.examples.join('、'))}</td></tr>`,
            )
            .join('')}</tbody>
        </table>`;
    } catch (e) {
      out.innerHTML = `<p class="error">読み込めませんでした：${esc(String((e as Error).message ?? e))}</p>`;
    }
  });
}
