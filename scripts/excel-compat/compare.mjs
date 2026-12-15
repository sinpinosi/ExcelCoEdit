/**
 * dump.ps1 が書いた2つの JSON（元ファイルと保存後）を比べて、違うところを一覧にする。
 * 使い方: node compare.mjs <元.json> <保存後.json>
 */
import { readFileSync } from 'node:fs';

/** 入れ子の JSON を「パス → 値」の平らな表にする */
function flatten(o, prefix = '', out = new Map()) {
  if (o && typeof o === 'object') {
    // シートと図形は名前で引けるようにする（順番の違いで全部ずれて見えないように）
    if (Array.isArray(o) && o.every((x) => x && typeof x === 'object' && 'name' in x)) {
      for (const x of o) flatten(x, `${prefix}[${x.name}]`, out);
      return out;
    }
    if (Array.isArray(o) && o.every((x) => typeof x !== 'object' || x === null)) {
      out.set(prefix, JSON.stringify(o));
      return out;
    }
    for (const [k, v] of Object.entries(o)) flatten(v, prefix ? `${prefix}.${k}` : k, out);
    return out;
  }
  out.set(prefix, o);
  return out;
}

/** 違うところを { path, before, after } の配列で返す */
export function diffDumps(a, b) {
  const fa = flatten(a);
  const fb = flatten(b);
  const keys = [...new Set([...fa.keys(), ...fb.keys()])].filter((k) => k !== 'file');
  const out = [];
  for (const k of keys) {
    const x = fa.has(k) ? fa.get(k) : undefined;
    const y = fb.has(k) ? fb.get(k) : undefined;
    if (JSON.stringify(x) !== JSON.stringify(y)) out.push({ path: k, before: x, after: y });
  }
  return out;
}

if (process.argv[1] && import.meta.url.endsWith(process.argv[1].replace(/\\/g, '/').split('/').pop())) {
  const read = (p) => JSON.parse(readFileSync(p, 'utf8').replace(/^﻿/, ''));
  for (const d of diffDumps(read(process.argv[2]), read(process.argv[3]))) {
    console.log(`${d.path}: ${JSON.stringify(d.before)} → ${JSON.stringify(d.after)}`);
  }
}
