/** 小さな入力画面（表示形式・重複の削除・区切り位置・リンク） */
import type { CellStyle, StylePatch } from '../core/style';
import { FMT_PRESETS, fmtError } from '../core/numfmt';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

/** 画面を出し、OK なら read の値を、やめる・Esc なら null を返す。read が文字列を返したらエラーとして出す */
function ask<T extends object>(title: string, body: string, read: (q: <E extends HTMLElement>(s: string) => E) => T | string, setup?: (q: <E extends HTMLElement>(s: string) => E) => void): Promise<T | null> {
  return new Promise((resolve) => {
    const back = document.createElement('div');
    back.className = 'merge-back';
    back.innerHTML = `<form class="merge-dialog tool-dialog" role="dialog" aria-modal="true" aria-label="${esc(title)}" data-test="tool-dialog">
      <h2>${esc(title)}</h2>${body}
      <p class="hint err" data-test="tool-error" hidden></p>
      <div class="merge-actions"><button type="button" data-test="tool-cancel">やめる</button><button type="submit" class="primary" data-test="tool-ok">OK</button></div>
    </form>`;
    const q = <E extends HTMLElement>(s: string) => back.querySelector(s) as E;
    const close = (v: T | null) => {
      back.remove();
      resolve(v);
    };
    back.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape' && !e.isComposing) {
        e.preventDefault();
        close(null);
      }
    });
    q('[data-test="tool-cancel"]').addEventListener('click', () => close(null));
    q('form').addEventListener('submit', (e) => {
      e.preventDefault();
      const v = read(q);
      if (typeof v !== 'string') return close(v);
      const err = q('[data-test="tool-error"]');
      err.textContent = v;
      err.hidden = false;
    });
    document.body.append(back);
    setup?.(q);
    (back.querySelector<HTMLElement>('[autofocus]') ?? q('[data-test="tool-ok"]')).focus();
  });
}

const opts = (list: [string, string][], cur: string) => list.map(([v, n]) => `<option value="${esc(v)}" ${v === cur ? 'selected' : ''}>${esc(n)}</option>`).join('');

/** セルの書式設定（表示形式と配置） */
export function askFormat(fmt: string, style: CellStyle | undefined, preview: (fmt: string) => string): Promise<{ fmt: string | null; style: StylePatch } | null> {
  const first = { h: style?.h ?? '', v: style?.v ?? '', indent: String(style?.indent ?? 0), wrap: !!style?.wrap };
  const known = FMT_PRESETS.some((p) => p.fmt === fmt);
  return ask(
    'セルの書式設定',
    `<label class="row">表示形式 <select data-test="fd-kind">${opts([...FMT_PRESETS.map((p): [string, string] => [p.fmt, p.name]), ['', 'ユーザー定義']], known ? fmt : '')}</select></label>
     <label class="row">形式の文字 <input type="text" data-test="fd-fmt" value="${esc(fmt)}" spellcheck="false" autocomplete="off" maxlength="255" autofocus /></label>
     <p class="hint">例：<code>#,##0.00</code>　<code>yyyy/mm/dd</code>　<code>0"個"</code>　<code>[赤]</code> は <code>[Red]</code> と書きます。</p>
     <p class="row">見本 <output class="preview" data-test="fd-preview"></output></p>
     <label class="row">横の配置 <select data-test="fd-h">${opts([['', '標準'], ['left', '左揃え'], ['center', '中央揃え'], ['right', '右揃え'], ['justify', '両端揃え']], first.h)}</select></label>
     <label class="row">縦の配置 <select data-test="fd-v">${opts([['', '標準（下）'], ['top', '上揃え'], ['middle', '中央揃え'], ['bottom', '下揃え']], first.v)}</select></label>
     <label class="row">インデント <input type="number" data-test="fd-indent" min="0" max="15" value="${first.indent}" /></label>
     <label class="row check"><input type="checkbox" data-test="fd-wrap" ${first.wrap ? 'checked' : ''} /> 折り返して全体を表示する</label>`,
    (q) => {
      // 前後の空白も形式の一部（会計は「_ 」で終わる）なので削らない
      const typed = q<HTMLInputElement>('[data-test="fd-fmt"]').value;
      const f = typed.trim() ? typed : 'General';
      const bad = f === fmt ? null : fmtError(f);
      if (bad) return bad;
      const out: StylePatch = {};
      const h = q<HTMLSelectElement>('[data-test="fd-h"]').value;
      const v = q<HTMLSelectElement>('[data-test="fd-v"]').value;
      const indent = q<HTMLInputElement>('[data-test="fd-indent"]').value;
      const wrap = q<HTMLInputElement>('[data-test="fd-wrap"]').checked;
      if (h !== first.h) out.h = (h || null) as CellStyle['h'] | null;
      if (v !== first.v) out.v = (v || null) as CellStyle['v'] | null;
      if (indent !== first.indent) out.indent = Math.min(15, Math.max(0, Math.trunc(Number(indent)))) || null;
      if (wrap !== first.wrap) out.wrap = wrap;
      return { fmt: f === fmt ? null : f, style: out };
    },
    (q) => {
      const kind = q<HTMLSelectElement>('[data-test="fd-kind"]');
      const box = q<HTMLInputElement>('[data-test="fd-fmt"]');
      const show = () => (q('[data-test="fd-preview"]').textContent = preview(box.value.trim() ? box.value : 'General'));
      kind.addEventListener('change', () => {
        if (kind.value) box.value = kind.value;
        else box.focus();
        show();
      });
      box.addEventListener('input', () => {
        kind.value = FMT_PRESETS.some((p) => p.fmt === box.value) ? box.value : '';
        show();
      });
      show();
    },
  );
}

/** 重複の削除：比べる列と、見出しの有無 */
export function askDuplicates(target: string, cols: { col: number; name: string; head: string }[]): Promise<{ cols: number[]; header: boolean } | null> {
  return ask(
    `重複の削除：${target}`,
    `<p class="hint">選んだ列の値がすべて同じ行を、先に出てくる1行だけ残して消し、下の行を詰めます（Ctrl+Z で戻せます）。</p>
     <label class="row check"><input type="checkbox" data-test="dup-header" checked autofocus /> 先頭の行は見出し</label>
     <div class="checks">${cols.map((c) => `<label class="row check"><input type="checkbox" name="col" value="${c.col}" checked /> ${esc(c.name)} 列${c.head ? `（${esc(c.head.slice(0, 20))}）` : ''}</label>`).join('')}</div>`,
    (q) => {
      const picked = [...q('.checks').querySelectorAll<HTMLInputElement>('input:checked')].map((i) => Number(i.value));
      return picked.length ? { cols: picked, header: q<HTMLInputElement>('[data-test="dup-header"]').checked } : '列を1つ以上選んでください';
    },
  );
}

/** 区切り位置：区切りの文字 */
export function askSplit(target: string, sample: string): Promise<{ delims: string[]; merge: boolean } | null> {
  const guess = [',', '\t', ';', '、', ' '].find((d) => sample.includes(d)) ?? ',';
  const list: [string, string][] = [[',', 'カンマ ,'], ['\t', 'タブ'], [';', 'セミコロン ;'], [' ', 'スペース'], ['　', '全角スペース'], ['、', '読点 、'], ['/', 'スラッシュ /']];
  return ask(
    `区切り位置：${target}`,
    `<p class="hint">1つの列の文字を区切りの文字で分けて、右の列に並べます。</p>
     <div class="checks">${list.map(([v, n], i) => `<label class="row check"><input type="checkbox" name="d" value="${esc(v)}" ${v === guess ? 'checked' : ''} ${i ? '' : 'autofocus'} /> ${esc(n)}</label>`).join('')}</div>
     <label class="row">その他の1文字 <input type="text" data-test="split-other" maxlength="1" size="3" /></label>
     <label class="row check"><input type="checkbox" data-test="split-merge" /> 続いた区切りは1つとみなす</label>`,
    (q) => {
      const other = q<HTMLInputElement>('[data-test="split-other"]').value;
      const delims = [...q('.checks').querySelectorAll<HTMLInputElement>('input:checked')].map((i) => i.value).concat(other ? [other] : []);
      return delims.length ? { delims, merge: q<HTMLInputElement>('[data-test="split-merge"]').checked } : '区切りの文字を選んでください';
    },
  );
}

/** リンクの挿入 */
export function askLink(url: string, text: string): Promise<{ url: string; text: string } | null> {
  return ask(
    'リンクの挿入',
    `<label class="row">リンク先 <input type="text" data-test="link-url" value="${esc(url)}" placeholder="https://… / mailto:…" spellcheck="false" autofocus /></label>
     <label class="row">表示する文字 <input type="text" data-test="link-text" value="${esc(text)}" /></label>
     <p class="hint">HYPERLINK 関数で入ります。Ctrl+クリックで開きます。</p>`,
    (q) => {
      const u = q<HTMLInputElement>('[data-test="link-url"]').value.trim();
      if (!/^(https?|mailto|file):/i.test(u)) return 'https:// か mailto: か file: で始まるリンク先を入れてください';
      if (u.length > 255) return 'リンク先は 255 文字までです（Excel の数式の文字の上限）';
      return { url: u, text: q<HTMLInputElement>('[data-test="link-text"]').value.trim().slice(0, 255) };
    },
  );
}
