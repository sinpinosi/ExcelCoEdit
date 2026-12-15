/**
 * 図形（四角・角丸四角・吹き出し・角丸吹き出し）を、画面に出す SVG のパスにする。
 * 調整値（adj）は Excel のプリセットと同じ意味（100000 が幅・高さの全体）
 */
import { DEFAULT_ADJ, type Shape } from '../core/drawing';

const n = (v: number) => Math.round(v * 10) / 10;

/** 幅 w・高さ h の図形の輪郭。吹き出しの先は箱の外に出ることがある */
export function shapePath(kind: Shape['kind'], w: number, h: number, adj: Record<string, number> = {}): string {
  const a = { ...DEFAULT_ADJ[kind], ...adj };
  const ss = Math.min(w, h);
  const r =
    kind === 'roundRect' ? (ss * Math.min(50000, Math.max(0, a.adj))) / 100000 : kind === 'wedgeRoundRectCallout' ? (ss * Math.min(50000, Math.max(0, a.adj3))) / 100000 : 0;
  // 吹き出しの先と、どの辺から出すか
  let tip: { x: number; y: number; side: 't' | 'r' | 'b' | 'l' } | undefined;
  if (kind === 'wedgeRectCallout' || kind === 'wedgeRoundRectCallout') {
    const dx = a.adj1 / 100000;
    const dy = a.adj2 / 100000;
    if (Math.abs(dx) > 0.5 || Math.abs(dy) > 0.5) {
      const side = Math.abs(dy) >= Math.abs(dx) ? (dy > 0 ? 'b' : 't') : dx > 0 ? 'r' : 'l';
      tip = { x: w / 2 + dx * w, y: h / 2 + dy * h, side };
    }
  }
  // 辺の上の、吹き出しの付け根（Excel と同じく、先のある側の半分の 2/12〜5/12）
  const base = (len: number, toward: number) => (toward < len / 2 ? [(len * 2) / 12, (len * 5) / 12] : [(len * 7) / 12, (len * 10) / 12]);
  const d: string[] = [`M${n(r)},0`];
  // 上の辺（左→右）
  if (tip?.side === 't') {
    const [b1, b2] = base(w, tip.x);
    d.push(`L${n(b1)},0`, `L${n(tip.x)},${n(tip.y)}`, `L${n(b2)},0`);
  }
  d.push(`L${n(w - r)},0`);
  if (r) d.push(`A${n(r)},${n(r)} 0 0 1 ${n(w)},${n(r)}`);
  // 右の辺（上→下）
  if (tip?.side === 'r') {
    const [b1, b2] = base(h, tip.y);
    d.push(`L${n(w)},${n(b1)}`, `L${n(tip.x)},${n(tip.y)}`, `L${n(w)},${n(b2)}`);
  }
  d.push(`L${n(w)},${n(h - r)}`);
  if (r) d.push(`A${n(r)},${n(r)} 0 0 1 ${n(w - r)},${n(h)}`);
  // 下の辺（右→左）
  if (tip?.side === 'b') {
    const [b1, b2] = base(w, tip.x);
    d.push(`L${n(b2)},${n(h)}`, `L${n(tip.x)},${n(tip.y)}`, `L${n(b1)},${n(h)}`);
  }
  d.push(`L${n(r)},${n(h)}`);
  if (r) d.push(`A${n(r)},${n(r)} 0 0 1 0,${n(h - r)}`);
  // 左の辺（下→上）
  if (tip?.side === 'l') {
    const [b1, b2] = base(h, tip.y);
    d.push(`L0,${n(b2)}`, `L${n(tip.x)},${n(tip.y)}`, `L0,${n(b1)}`);
  }
  d.push(`L0,${n(r)}`);
  if (r) d.push(`A${n(r)},${n(r)} 0 0 1 ${n(r)},0`);
  d.push('Z');
  return d.join(' ');
}
