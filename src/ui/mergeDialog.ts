/**
 * save 方式で、他の人と同じセルを違う値にしていたときに、セルごとに「自分」か「相手」かを選ぶ画面。
 * 「この内容で保存」で選んだものを返し、「やめる」・Esc なら null。
 */
import { toAddr } from '../core/addr';
import type { Choice } from '../core/merge';
import type { Conflict } from '../core/mergeSession';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);
const shown = (s: string) => (s === '' ? '<span class="empty-val">（空）</span>' : esc(s));

export function chooseConflicts(conflicts: Conflict[]): Promise<Map<string, Choice> | null> {
  return new Promise((resolve) => {
    const back = document.createElement('div');
    back.className = 'merge-back';
    back.innerHTML = `
      <div class="merge-dialog" role="dialog" aria-modal="true" aria-labelledby="merge-title" data-test="merge-dialog">
        <h2 id="merge-title">他の人と同じセルを変えています</h2>
        <p class="hint">あなたが開いてから、他の人が同じセルを保存しました。残す値をセルごとに選んでください。ほかのセルの変更は、両方とも残ります。</p>
        <div class="merge-all">
          <button type="button" data-all="mine" data-test="merge-all-mine">全部自分の値にする</button>
          <button type="button" data-all="theirs" data-test="merge-all-theirs">全部相手の値にする</button>
        </div>
        <div class="merge-scroll">
          <table class="merge-table">
            <thead><tr><th>セル</th><th>自分の値</th><th>相手（保存済み）の値</th></tr></thead>
            <tbody>${conflicts
              .map(
                (c, i) => `<tr data-i="${i}">
                  <th>${esc(c.pos.sheet)}!${toAddr(c.pos.row, c.pos.col)}</th>
                  <td><label><input type="radio" name="m${i}" value="mine" checked data-test="merge-mine" /> ${shown(c.mineText)}</label></td>
                  <td><label><input type="radio" name="m${i}" value="theirs" data-test="merge-theirs" /> ${shown(c.theirsText)}</label></td>
                </tr>`,
              )
              .join('')}</tbody>
          </table>
        </div>
        <div class="merge-actions">
          <button type="button" class="cancel" data-test="merge-cancel">やめる（保存しない）</button>
          <button type="button" class="ok primary" data-test="merge-ok">この内容で保存</button>
        </div>
      </div>`;
    document.body.append(back);
    // 後ろの表へのキー入力・クリックを止める
    const app = document.getElementById('app');
    app?.setAttribute('inert', '');
    const prevFocus = document.activeElement as HTMLElement | null;

    const close = (r: Map<string, Choice> | null) => {
      document.removeEventListener('keydown', onKey, true);
      back.remove();
      app?.removeAttribute('inert');
      prevFocus?.focus();
      resolve(r);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        close(null);
      }
    };
    document.addEventListener('keydown', onKey, true);

    for (const b of back.querySelectorAll<HTMLButtonElement>('[data-all]'))
      b.addEventListener('click', () => {
        for (const r of back.querySelectorAll<HTMLInputElement>(`input[value="${b.dataset.all}"]`)) r.checked = true;
      });
    back.querySelector('.cancel')!.addEventListener('click', () => close(null));
    back.querySelector('.ok')!.addEventListener('click', () => {
      const out = new Map<string, Choice>();
      for (const tr of back.querySelectorAll<HTMLTableRowElement>('tbody tr')) {
        const v = tr.querySelector<HTMLInputElement>('input:checked')?.value;
        out.set(conflicts[Number(tr.dataset.i)].key, v === 'theirs' ? 'theirs' : 'mine');
      }
      close(out);
    });
    back.querySelector<HTMLButtonElement>('.ok')!.focus();
  });
}
