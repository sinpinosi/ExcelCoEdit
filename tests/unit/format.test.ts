import { describe, expect, it } from 'vitest';
import { dateToSerial, formatGeneral, formatNumber, isDateFormat } from '../../src/core/format';

const d = dateToSerial(2026, 12, 13); // 日曜日

describe('表示形式', () => {
  it('日本語の日付書式', () => {
    expect(formatNumber(d, 'yyyy/m/d')).toBe('2026/12/13');
    expect(formatNumber(d, 'yyyy年m月d日')).toBe('2026年12月13日');
    expect(formatNumber(d, 'yyyy"年"mm"月"dd"日"')).toBe('2026年12月13日');
    expect(formatNumber(d, 'm/d(aaa)')).toBe('12/13(日)');
    expect(formatNumber(d, 'aaaa')).toBe('日曜日');
    expect(formatNumber(d, 'ggge"年"m"月"d"日"')).toBe('令和8年12月13日');
    expect(formatNumber(d, '[$-ja-JP]ggge年m月d日')).toBe('令和8年12月13日');
    expect(formatNumber(dateToSerial(2019, 4, 30), 'ge.m.d')).toBe('H31.4.30');
  });
  it('数値・通貨・割合', () => {
    expect(formatNumber(1234567.8, '#,##0')).toBe('1,234,568');
    expect(formatNumber(1500, '¥#,##0')).toBe('¥1,500');
    expect(formatNumber(1500, '[$¥-411]#,##0')).toBe('¥1,500');
    expect(formatNumber(0.125, '0.0%')).toBe('12.5%');
    expect(formatNumber(3, '0"個"')).toBe('3個');
    expect(formatNumber(3, '0個')).toBe('3個');
  });
  it('標準', () => {
    expect(formatGeneral(0.1 + 0.2)).toBe('0.3');
    expect(formatGeneral(10)).toBe('10');
    expect(formatGeneral(12345678901)).toBe('12345678901');
    expect(formatGeneral(1 / 3)).toBe('0.333333333');
    expect(formatGeneral(123456789012)).toBe('1.23457E+11');
  });
  it('日付書式の判定', () => {
    expect(isDateFormat('yyyy/m/d')).toBe(true);
    expect(isDateFormat('yyyy年m月d日')).toBe(true);
    expect(isDateFormat('#,##0')).toBe(false);
    expect(isDateFormat('0.0%')).toBe(false);
    expect(isDateFormat('"件数"0')).toBe(false);
    expect(isDateFormat(undefined)).toBe(false);
  });
});
