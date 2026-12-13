/**
 * 設定。coedit.html と同じフォルダの coedit.config.js（window.COEDIT_CONFIG = {...}）を読む。
 * file:// で開いたページからは fetch で隣のファイルを読めないため、script タグで読み込ませている。
 * ファイルが無い・値がおかしいときは既定値（リアルタイム方式・今までの間隔）を使う。
 */

export type Mode = 'realtime' | 'save';

export interface Config {
  /** realtime: 1秒ごとに編集・選択を共有する／save: 保存するときだけ読み書きし、ぶつかったら選ぶ */
  mode: Mode;
  /** 未保存の変更があれば、この間隔（分）で保存する。0 なら自動保存しない（それ以外は1分以上） */
  autosaveMinutes: number;
  /** 自動保存で控えを作る間隔（分）。手で保存したときは毎回作る */
  backupMinutes: number;
  /** 残す控えの数 */
  keepBackups: number;
  /** realtime のみ：他の人の編集・選択を読む間隔（秒） */
  pollSeconds: number;
  /** realtime のみ：自分の位置を書く間隔（秒）。居なくなった判定はこの3倍強 */
  presenceSeconds: number;
}

export const DEFAULT_CONFIG: Config = {
  mode: 'realtime',
  autosaveMinutes: 5,
  backupMinutes: 30,
  keepBackups: 20,
  pollSeconds: 1,
  presenceSeconds: 3,
};

/** 数値で、min 以上 max 以下なら採用する */
function num(v: unknown, def: number, min: number, max: number): number {
  return typeof v === 'number' && Number.isFinite(v) && v >= min && v <= max ? v : def;
}

export function parseConfig(raw: unknown): Config {
  const r = raw && typeof raw === 'object' ? (raw as Record<string, unknown>) : {};
  const d = DEFAULT_CONFIG;
  return {
    mode: r.mode === 'save' || r.mode === 'realtime' ? r.mode : d.mode,
    autosaveMinutes: r.autosaveMinutes === 0 ? 0 : num(r.autosaveMinutes, d.autosaveMinutes, 1, 24 * 60),
    backupMinutes: num(r.backupMinutes, d.backupMinutes, 0, 24 * 60),
    keepBackups: Math.floor(num(r.keepBackups, d.keepBackups, 1, 1000)),
    pollSeconds: num(r.pollSeconds, d.pollSeconds, 0.2, 600),
    presenceSeconds: num(r.presenceSeconds, d.presenceSeconds, 0.5, 600),
  };
}

export function loadConfig(): Config {
  return parseConfig((globalThis as any).COEDIT_CONFIG);
}
