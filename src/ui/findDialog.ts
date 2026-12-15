/**
 * 検索・置換のパネル（Ctrl+F・Ctrl+H）。Excel と同じく、開いたまま表を操作できる。
 * 探す・置き換える処理は Editor が持ち、ここは入力と結果の表示だけ。
 */
import type { FindHit, FindOpts } from '../core/find';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export interface FindRequest extends FindOpts {
  scope: 'sheet' | 'book';
  lookIn: 'formulas' | 'values';
  shapes: boolean;
  replaceWith: string;
}

export interface FindRow {
  hit: FindHit;
  sheet: string;
  /** セルの番地か「図形：名前」 */
  where: string;
  text: string;
}

export interface FindActions {
  /** 次（back なら前）を選ぶ。表示する文を返す */
  next(r: FindRequest, back: boolean): Promise<string>;
  all(r: FindRequest): Promise<{ rows: FindRow[]; msg: string }>;
  replaceOne(r: FindRequest): Promise<string>;
  replaceAll(r: FindRequest): Promise<string>;
  jump(hit: FindHit): void;
  /** 閉じたあと、表にフォーカスを戻す */
  closed(): void;
}

/** すべて検索の一覧に出す最大の行数 */
const LIST_MAX = 1000;

export class FindPanel {
  readonly el: HTMLElement;
  private mode: 'find' | 'replace' = 'find';
  private busy = false;
  constructor(private act: FindActions) {
    const el = document.createElement('div');
    el.className = 'find-panel';
    el.setAttribute('role', 'dialog');
    el.setAttribute('aria-label', '検索と置換');
    el.dataset.test = 'find-panel';
    el.hidden = true;
    el.innerHTML = `
      <div class="find-head">
        <button type="button" class="find-tab" data-mode="find" data-test="find-tab-find">検索</button>
        <button type="button" class="find-tab" data-mode="replace" data-test="find-tab-replace">置換</button>
        <span class="spacer-flex"></span>
        <button type="button" class="find-x" data-test="find-close" title="閉じる (Esc)">×</button>
      </div>
      <label class="find-row">検索する文字列 <input type="text" data-test="find-query" spellcheck="false" autocomplete="off" /></label>
      <label class="find-row rep">置換後の文字列 <input type="text" data-test="find-with" spellcheck="false" autocomplete="off" /></label>
      <div class="find-opts">
        <label><input type="checkbox" data-test="find-case" /> 大文字と小文字を区別する</label>
        <label><input type="checkbox" data-test="find-whole" /> セル内容が完全に同一であるものを検索する</label>
        <label><input type="checkbox" data-test="find-width" /> 半角と全角を区別する</label>
        <label><input type="checkbox" data-test="find-shapes" checked /> 図形の文字も探す</label>
        <label>検索場所 <select data-test="find-scope"><option value="sheet">シート</option><option value="book">ブック</option></select></label>
        <label class="look">検索対象 <select data-test="find-look"><option value="formulas">数式</option><option value="values">値</option></select></label>
      </div>
      <p class="hint">* は任意の文字列、? は任意の1文字（* ? そのものは ~* ~?）。Enter で次へ、Shift+Enter で前へ。</p>
      <div class="find-actions">
        <button type="button" class="rep" data-test="find-replace-all">すべて置換</button>
        <button type="button" class="rep" data-test="find-replace">置換</button>
        <span class="spacer-flex"></span>
        <button type="button" data-test="find-all">すべて検索</button>
        <button type="button" data-test="find-prev">前を検索</button>
        <button type="button" class="primary" data-test="find-next">次を検索</button>
      </div>
      <p class="find-msg" data-test="find-msg" aria-live="polite"></p>
      <div class="find-list" data-test="find-list" hidden></div>`;
    this.el = el;
    const q = <T extends HTMLElement>(t: string) => el.querySelector(`[data-test="${t}"]`) as T;
    for (const b of el.querySelectorAll<HTMLButtonElement>('.find-tab')) b.onclick = () => this.setMode(b.dataset.mode as 'find' | 'replace');
    q('find-close').onclick = () => this.close();
    q('find-next').onclick = () => this.run(() => this.act.next(this.req(), false));
    q('find-prev').onclick = () => this.run(() => this.act.next(this.req(), true));
    q('find-all').onclick = () => this.run(() => this.showAll());
    q('find-replace').onclick = () => this.run(() => this.act.replaceOne(this.req()));
    q('find-replace-all').onclick = () => this.run(() => this.act.replaceAll(this.req()));
    // 条件を変えたら、前の一覧は古いので消す
    for (const inp of el.querySelectorAll<HTMLInputElement | HTMLSelectElement>('input, select'))
      inp.addEventListener(inp instanceof HTMLInputElement && inp.type === 'text' ? 'input' : 'change', () => this.clearList());
    el.addEventListener('keydown', (e) => {
      const k = e.key.toLowerCase();
      if ((e.ctrlKey || e.metaKey) && !e.altKey && (k === 'f' || k === 'h')) {
        e.preventDefault();
        e.stopPropagation();
        this.open(k === 'h' ? 'replace' : 'find');
        return;
      }
      if (e.key === 'Escape' && !e.isComposing) {
        e.preventDefault();
        this.close();
        return;
      }
      if (e.key === 'Enter' && !e.isComposing && e.target instanceof HTMLInputElement && e.target.type === 'text') {
        e.preventDefault();
        q<HTMLButtonElement>(e.shiftKey ? 'find-prev' : 'find-next').click();
      }
    });
  }

  get isOpen() {
    return !this.el.hidden;
  }

  /** 開く（開いていればタブを切り替える）。initial は検索する文字列の初期値 */
  open(mode: 'find' | 'replace', initial?: string) {
    this.el.hidden = false;
    this.setMode(mode);
    const qi = this.q<HTMLInputElement>('find-query');
    if (initial) qi.value = initial;
    qi.focus();
    qi.select();
  }

  close() {
    if (this.el.hidden) return;
    this.el.hidden = true;
    this.act.closed();
  }

  private q<T extends HTMLElement>(t: string) {
    return this.el.querySelector(`[data-test="${t}"]`) as T;
  }

  private setMode(mode: 'find' | 'replace') {
    this.mode = mode;
    this.el.classList.toggle('replace', mode === 'replace');
    for (const b of this.el.querySelectorAll<HTMLButtonElement>('.find-tab')) b.classList.toggle('on', b.dataset.mode === mode);
    // 置換は数式（数式バーの文字）だけが相手（Excel と同じ）
    const look = this.q<HTMLSelectElement>('find-look');
    if (mode === 'replace') look.value = 'formulas';
    look.disabled = mode === 'replace';
  }

  private req(): FindRequest {
    const chk = (t: string) => this.q<HTMLInputElement>(t).checked;
    return {
      query: this.q<HTMLInputElement>('find-query').value,
      replaceWith: this.q<HTMLInputElement>('find-with').value,
      matchCase: chk('find-case'),
      wholeCell: chk('find-whole'),
      matchWidth: chk('find-width'),
      shapes: chk('find-shapes'),
      scope: this.q<HTMLSelectElement>('find-scope').value as 'sheet' | 'book',
      lookIn: this.mode === 'replace' ? 'formulas' : (this.q<HTMLSelectElement>('find-look').value as 'formulas' | 'values'),
    };
  }

  private async run(fn: () => string | Promise<string>) {
    if (this.busy) return;
    this.busy = true;
    try {
      this.say(await fn());
    } catch (e) {
      this.say(`できませんでした: ${e instanceof Error ? e.message : String(e)}`);
    } finally {
      this.busy = false;
    }
  }

  say(msg: string) {
    this.q('find-msg').textContent = msg;
  }

  private clearList() {
    const list = this.q('find-list');
    list.hidden = true;
    list.innerHTML = '';
  }

  private async showAll(): Promise<string> {
    const { rows, msg } = await this.act.all(this.req());
    const list = this.q('find-list');
    list.innerHTML = '';
    list.hidden = !rows.length;
    if (!rows.length) return msg;
    const table = document.createElement('table');
    table.innerHTML = '<thead><tr><th>シート</th><th>場所</th><th>値</th></tr></thead>';
    const body = document.createElement('tbody');
    for (const r of rows.slice(0, LIST_MAX)) {
      const tr = document.createElement('tr');
      tr.tabIndex = 0;
      tr.dataset.test = 'find-item';
      tr.innerHTML = `<td>${esc(r.sheet)}</td><td>${esc(r.where)}</td><td>${esc(r.text.length > 200 ? r.text.slice(0, 200) + '…' : r.text)}</td>`;
      const go = () => {
        for (const x of body.querySelectorAll('tr.on')) x.classList.remove('on');
        tr.classList.add('on');
        this.act.jump(r.hit);
      };
      tr.onclick = go;
      tr.onkeydown = (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          e.stopPropagation();
          go();
        } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
          e.preventDefault();
          const to = (e.key === 'ArrowDown' ? tr.nextElementSibling : tr.previousElementSibling) as HTMLElement | null;
          to?.focus();
          to?.click();
        }
      };
      body.append(tr);
    }
    table.append(body);
    list.append(table);
    return rows.length > LIST_MAX ? `${msg}（一覧には最初の ${LIST_MAX} 件だけを出しています）` : msg;
  }
}
