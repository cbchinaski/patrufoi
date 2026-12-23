import { describe, expect, it } from 'vitest';
import { formatRawForRoEdit, normalizeRoNumberInput } from '../../src/renderer/modules/sheets/sheets-engine';
import { formatChartNumber } from '../../src/renderer/modules/sheets/sheet-charts';

describe('sheets decimal comma formatting (V093.5)', () => {
  it('formats plain decimal numbers with comma when re-editing, leaving formulas and text intact', () => {
    expect(formatRawForRoEdit('850.5')).toBe('850,5');
    expect(formatRawForRoEdit('-12.34')).toBe('-12,34');
    expect(formatRawForRoEdit('850')).toBe('850');
    expect(formatRawForRoEdit('=SUM(A1:A5)+1.5')).toBe('=SUM(A1:A5)+1.5');
    expect(formatRawForRoEdit("'850.5")).toBe("'850.5");
    expect(formatRawForRoEdit('12.03.2026')).toBe('12.03.2026');
    expect(formatRawForRoEdit('')).toBe('');
    // Round-trip with normalizeRoNumberInput
    expect(normalizeRoNumberInput(formatRawForRoEdit('850.5'))).toBe('850.5');
  });

  it('preserves exact round-trip symmetry for leading-zero codes and decimals (W2-R1)', () => {
    const samples = [
      '850.5',
      '-12.34',
      '0.5',
      '-0.75',
      '007.5',
      '-05.25',
      '01.10',
      '+1.5',
      '1.5e3',
      '1234567.891',
      '1.10',
      '=A1*1.5',
      "'3.14",
    ];
    for (const raw of samples) {
      expect(normalizeRoNumberInput(formatRawForRoEdit(raw)), `raw=${raw}`).toBe(raw);
    }
    expect(formatRawForRoEdit('007.5')).toBe('007.5');
    expect(formatRawForRoEdit('-05.25')).toBe('-05.25');
    expect(formatRawForRoEdit('0.5')).toBe('0,5');
    expect(formatRawForRoEdit('-0.75')).toBe('-0,75');
  });

  it('formats chart numbers with Romanian decimal comma', () => {
    expect(formatChartNumber(850.5)).toBe('850,5');
    expect(formatChartNumber(12.34)).toBe('12,34');
    expect(formatChartNumber(100)).toBe('100');
    expect(formatChartNumber(1_500_000)).toBe('1,5M');
    expect(formatChartNumber(15_000)).toBe('15k');
    expect(formatChartNumber(Number.NaN)).toBe('0');
  });
});
