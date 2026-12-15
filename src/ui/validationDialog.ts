/**
 * 入力規則（プルダウン）を付ける画面。リストの元は「別シートなどのセル範囲（マスタ）」か「直接入力」。
 * 「OK」で式と strict を返し、「規則を外す」で 'clear'、「やめる」・Esc なら null。
 */
import { colToName } from '../core/addr';
import { type Validation, listSource, refFormula } from '../core/validation';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export type RuleAnswer = { formula: string; strict: boolean } | 'clear' | null;

/** 直接入力の式（"a,b"）を項目の並びにする */
function literalText(f: string): string | null {
  const m = /^"([\s\S]*)"$/.exec(f.trim());
  return m ? m[1].replace(/""/g, '"') : null;
}

/**
 * @param target 規則を付ける範囲の文字（見出しに出すだけ）
 * @param cur    範囲に今かかっている規則（無ければ undefined）
 * @param sheets 選べるシートの名前
 * @param curSheet 今のシート
 */
export function editRule(target: string, cur: Validation | undefined, sheets: string[], curSheet: string): Promise<RuleAnswer> {
  return new Promise((resolve) => {
    // 初期値：今の規則がリストなら、その元を出す。無ければマスタのシート（今のシート以外の最初）
    const lit = cur?.type === 'list' && cur.formula ? literalText(cur.formula) : null;
    const src = cur?.type === 'list' && cur.formula && lit === null ? listSource(cur.formula, curSheet) : null;
    const mode = lit !== null ? 'list' : 'ref';
    const firstSheet = src?.sheet ?? sheets.find((s) => s !== curSheet) ?? curSheet;
    const rangeInit = src
      ? src.rect.r2 >= 1048576
        ? `${colToName(src.rect.c1)}:${colToName(src.rect.c2)}`
        : `${colToName(src.rect.c1)}${src.rect.r1}:${colToName(src.rect.c2)}${src.rect.r2}`
      : '';
    const other = cur && !(cur.type === 'list' && (lit !== null || src))
      ? `<p class="hint warn" data-test="dv-other">この範囲には、ここでは編集できない入力規則（${esc(cur.type === 'list' ? '式で決まるリスト' : cur.type)}）があります。OK でリストに置き換えます。</p>`
      : '';
    const back = document.createElement('div');
    back.className = 'merge-back';
    back.innerHTML = `
      <div class="merge-dialog dv-dialog" role="dialog" aria-modal="true" aria-labelledby="dv-title" data-test="dv-dialog">
        <h2 id="dv-title">入力規則（プルダウン）：${esc(target)}</h2>
        <p class="hint">セルを選ぶと ▼ が出て、一覧から選んで入力できます（Alt+↓ でも開きます）。</p>
        ${other}
        <label class="dv-opt"><input type="radio" name="dv-mode" value="ref" data-test="dv-mode-ref" ${mode === 'ref' ? 'checked' : ''} /> セル範囲の値を一覧にする（別シートのマスタなど）</label>
        <div class="dv-sub" data-sub="ref">
          <label>シート <select data-test="dv-sheet">${sheets.map((s) => `<option value="${esc(s)}" ${s === firstSheet ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select></label>
          <label>範囲 <input type="text" data-test="dv-range" placeholder="例: A2:A20 または A:A" value="${esc(rangeInit)}" spellcheck="false" autocomplete="off" /></label>
          <p class="hint">範囲の空でないセルの値が、上から順に一覧に出ます。マスタの値を変えると一覧も変わります。</p>
        </div>
        <label class="dv-opt"><input type="radio" name="dv-mode" value="list" data-test="dv-mode-list" ${mode === 'list' ? 'checked' : ''} /> 項目を直接入力する</label>
        <div class="dv-sub" data-sub="list">
          <input type="text" data-test="dv-items" placeholder="例: 未着手,作業中,完了（カンマ区切り）" value="${esc(lit ?? '')}" spellcheck="false" autocomplete="off" />
        </div>
        <label class="dv-opt"><input type="checkbox" data-test="dv-strict" ${!cur || cur.strict ? 'checked' : ''} /> 一覧に無い値は入力できないようにする</label>
        <p class="hint err" data-test="dv-error" hidden></p>
        <div class="merge-actions">
          <button type="button" class="clear" data-test="dv-clear" ${cur ? '' : 'disabled'}>規則を外す</button>
          <span class="spacer-flex"></span>
          <button type="button" class="cancel" data-test="dv-cancel">やめる</button>
          <button type="button" class="ok primary" data-test="dv-ok">OK</button>
        </div>
      </div>`;
    document.body.append(back);
    const app = document.getElementById('app');
    app?.setAttribute('inert', '');
    const prevFocus = document.activeElement as HTMLElement | null;
    const q = <T extends HTMLElement>(t: string) => back.querySelector(`[data-test="${t}"]`) as T;
    const err = q<HTMLElement>('dv-error');

    const close = (r: RuleAnswer) => {
      document.removeEventListener('keydown', onKey, true);
      back.remove();
      app?.removeAttribute('inert');
      prevFocus?.focus();
      resolve(r);
    };
    const curMode = () => back.querySelector<HTMLInputElement>('input[name="dv-mode"]:checked')!.value;
    const sync = () => {
      for (const d of back.querySelectorAll<HTMLElement>('.dv-sub')) d.classList.toggle('off', d.dataset.sub !== curMode());
    };
    for (const r of back.querySelectorAll<HTMLInputElement>('input[name="dv-mode"]')) r.addEventListener('change', sync);
    // 入力欄を押したら、その方式を選ぶ
    for (const d of back.querySelectorAll<HTMLElement>('.dv-sub'))
      d.addEventListener('focusin', () => {
        back.querySelector<HTMLInputElement>(`input[name="dv-mode"][value="${d.dataset.sub}"]`)!.checked = true;
        sync();
      });
    sync();

    const fail = (msg: string) => {
      err.textContent = msg;
      err.hidden = false;
    };
    const ok = () => {
      const strict = q<HTMLInputElement>('dv-strict').checked;
      if (curMode() === 'list') {
        const items = q<HTMLInputElement>('dv-items')
          .value.split(',')
          .map((s) => s.trim())
          .filter(Boolean);
        if (!items.length) return fail('項目を1つ以上、カンマ区切りで入力してください');
        const formula = `"${items.join(',').replace(/"/g, '""')}"`;
        // Excel の直接入力のリストは 255 文字まで
        if (formula.length - 2 > 255) return fail('直接入力の項目は、合わせて 255 文字までです（多いときはシートに並べて範囲で指定してください）');
        return close({ formula, strict });
      }
      const text = q<HTMLInputElement>('dv-range').value.trim();
      const sheet = q<HTMLSelectElement>('dv-sheet').value;
      // 範囲に「シート名!」が付いていたら、そちらを使う
      const s = text ? listSource(text, sheet) : null;
      if (!s) return fail('範囲を「A2:A20」や「A:A」の形で入力してください');
      if (!sheets.includes(s.sheet)) return fail(`シート「${s.sheet}」がありません`);
      close({ formula: refFormula(s.sheet, s.rect), strict });
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        close(null);
      } else if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') {
        e.preventDefault();
        ok();
      }
    };
    document.addEventListener('keydown', onKey, true);
    q<HTMLButtonElement>('dv-cancel').addEventListener('click', () => close(null));
    q<HTMLButtonElement>('dv-clear').addEventListener('click', () => close('clear'));
    q<HTMLButtonElement>('dv-ok').addEventListener('click', ok);
    (curMode() === 'list' ? q<HTMLInputElement>('dv-items') : q<HTMLInputElement>('dv-range')).focus();
  });
}
