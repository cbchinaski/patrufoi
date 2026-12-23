import { describe, expect, it } from 'vitest';
import { formatByNumFmtCode, formatCellValue } from '../../src/renderer/modules/sheets/sheets-engine';

const show = (value: number, numFmtCode: string) => formatCellValue(value, { numFmtCode });
const ACCOUNTING = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)';
// 45678.5 = marți, 21 ianuarie 2025, 12:00
const DATE = 45678.5;

describe('formatare după codul Excel', () => {
  it('zecimale, mii, procent și rotunjire ca în Excel', () => {
    expect(show(90.375, '0')).toBe('90');
    expect(show(2.5, '0')).toBe('3');
    expect(show(-2.5, '0')).toBe('-3');
    expect(show(1.005, '0.00')).toBe('1,01');
    expect(show(1234567.891, '#,##0')).toBe('1.234.568');
    expect(show(1234.5, '#,##0.00')).toBe('1.234,50');
    expect(show(0.003, '0.0%')).toBe('0,3%');
    expect(show(0.256, '0%')).toBe('26%');
    expect(show(7, '000')).toBe('007');
    expect(show(1.5, '0.0##')).toBe('1,5');
    expect(show(0.5, '#.00')).toBe(',50');
  });

  it('monede și text literal, fără să apară lei', () => {
    expect(show(470, '"$"#,##0')).toBe('$470');
    expect(show(-1234.5, '"$"#,##0.00')).toBe('-$1.234,50');
    expect(show(1234.5, '[$€-407] #,##0.00')).toBe('€ 1.234,50');
    expect(show(5, '[$$-409]#,##0.00')).toBe('$5,00');
    expect(show(12, '#,##0.00 "lei"')).toBe('12,00 lei');
    expect(show(3, '0\\ "buc."')).toBe('3 buc.');
  });

  it('secțiuni pozitiv; negativ; zero; text', () => {
    expect(show(1234.5, ACCOUNTING)).toBe('$1.234,50');
    expect(show(-1234.5, ACCOUNTING)).toBe('$(1.234,50)');
    expect(show(0, ACCOUNTING)).toBe('$-');
    expect(show(-5, '#,##0;[Red]#,##0')).toBe('5');
    expect(show(0, '0;-0;"zero"')).toBe('zero');
    expect(formatCellValue('abc', { numFmtCode: '0;-0;0;"Cod: "@' })).toBe('Cod: abc');
    expect(formatCellValue('abc', { numFmtCode: '0.00' })).toBe('abc');
    expect(formatCellValue('#DIV/0!', { numFmtCode: ACCOUNTING })).toBe('#DIV/0!');
  });

  it('date și ore cu nume românești', () => {
    expect(show(DATE, 'd/m/yyyy')).toBe('21.1.2025');
    expect(show(DATE, 'mm/dd/yyyy')).toBe('01.21.2025');
    expect(show(DATE, 'dddd, d mmmm yyyy')).toBe('marți, 21 ianuarie 2025');
    expect(show(DATE, 'ddd d-mmm-yy')).toBe('mar. 21-ian.-25');
    expect(show(DATE, '[$-409]mmmm yyyy;@')).toBe('ianuarie 2025');
    expect(show(DATE + 5 / 1440, 'h:mm')).toBe('12:05');
    expect(show(0.75 + 5 / 1440 + 9 / 86400, 'hh:mm:ss AM/PM')).toBe('06:05:09 PM');
    expect(show(5 / 1440 + 9 / 86400, 'mm:ss')).toBe('05:09');
    // Formatele predefinite regionale (id 14 și 22)
    expect(show(DATE, 'mm-dd-yy')).toBe('21.01.2025');
    expect(show(DATE, 'm/d/yy h:mm')).toBe('21.01.2025 12:00');
  });

  it('codurile complicate cad pe afișarea de azi, după categorie', () => {
    for (const code of ['# ?/?', '0.00E+00', '#,##0,', '[>100]0;0', '[h]:mm', '@']) {
      expect(formatByNumFmtCode(1.5, code), code).toBeNull();
    }
    expect(formatCellValue(1.5, { numFmtCode: '# ?/?' })).toBe('1,5');
    expect(formatCellValue(1500, { numFmt: 'number', numFmtCode: '#,##0.00,' })).toBe('1.500,00');
    expect(formatCellValue('21.01.2025', { numFmt: 'date', numFmtCode: 'd-mmm' })).toBe('21.01.2025');
  });
});
