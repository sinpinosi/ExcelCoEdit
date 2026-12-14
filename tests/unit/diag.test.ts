import { describe, expect, it } from 'vitest';
import { classifyEntry, errText } from '../../src/ui/diag';

describe('classifyEntry', () => {
  it('.xlsx・.xlsm は一覧に出す（大文字も）', () => {
    expect(classifyEntry('a.xlsx', 'file')).toBe('ok');
    expect(classifyEntry('B.XLSM', 'file')).toBe('ok');
  });
  it('出さないものは理由を返す', () => {
    expect(classifyEntry('sub', 'directory')).toContain('フォルダ');
    expect(classifyEntry('~$a.xlsx', 'file')).toContain('一時ファイル');
    expect(classifyEntry('old.xls', 'file')).toContain('.xls');
    expect(classifyEntry('a.csv', 'file')).toContain('対応していない');
    expect(classifyEntry('memo.txt', 'file')).toContain('Excel のファイルではない');
  });
});

describe('errText', () => {
  it('DOMException 風は種類と内容を出す', () => {
    expect(errText({ name: 'NotAllowedError', message: 'denied' })).toBe('NotAllowedError: denied');
  });
  it('ふつうの Error は内容だけ', () => {
    expect(errText(new Error('x'))).toBe('x');
  });
  it('文字列などはそのまま', () => {
    expect(errText('oops')).toBe('oops');
  });
});
