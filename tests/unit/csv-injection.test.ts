import { describe, expect, it } from 'vitest';
import { parseCsvToWorkbook } from '../../src/main/csv-io';
import { evaluateSheetCells } from '../../src/renderer/modules/sheets/sheets-engine';

const CSV_SEMICOLON =
  'Nume;Valoare;Nota\n' +
  "=1+1;-5;+3\n" +
  "@SUM(A1);-6,3;=cmd|' /C calc'!A0\n" +
  '-abc;+;0,5';

const CSV_COMMA = 'a,b\n=2+2,1.5\n';

const CSV_HYPERLINK = 'Text\n=HYPERLINK("http://x";"clic")\n';

const CSV_SHORT_MARKERS = 'x;y\n=;-\n';

function rawValuesStartingWithEquals(cells: Record<string, { raw: string }>): string[] {
  return Object.values(cells)
    .map((cell) => cell.raw)
    .filter((raw) => raw.startsWith('='));
}

describe('csv import: formula injection protection (T-030, Q2, F-003)', () => {
  it('keeps dangerous leading characters as text prefixed with an apostrophe', () => {
    const wb = parseCsvToWorkbook(CSV_SEMICOLON, 'Import');
    const cells = wb.sheets[0].cells;

    expect(cells['1,0'].raw).toBe("'=1+1");
    expect(cells['1,0'].value).toBe("'=1+1");

    expect(cells['1,1'].raw).toBe('-5');
    expect(cells['1,1'].value).toBe(-5);

    expect(cells['1,2'].raw).toBe('+3');
    expect(cells['1,2'].value).toBe(3);

    expect(cells['2,0'].raw).toBe("'@SUM(A1)");
    expect(cells['2,0'].value).toBe("'@SUM(A1)");

    expect(cells['2,1'].raw).toBe('-6.3');
    expect(cells['2,1'].value).toBe(-6.3);

    expect(cells['2,2'].raw).toBe("'=cmd|' /C calc'!A0");
    expect(cells['2,2'].value).toBe("'=cmd|' /C calc'!A0");

    expect(cells['3,0'].raw).toBe("'-abc");
    expect(cells['3,0'].value).toBe("'-abc");

    expect(cells['3,1'].raw).toBe('+');
    expect(cells['3,1'].value).toBe('+');

    expect(cells['3,2'].raw).toBe('0.5');
    expect(cells['3,2'].value).toBe(0.5);
  });

  it('never stores a raw cell value that starts with an equals sign', () => {
    const wb = parseCsvToWorkbook(CSV_SEMICOLON, 'Import');
    const cells = wb.sheets[0].cells;

    expect(rawValuesStartingWithEquals(cells)).toEqual([]);
  });

  it('evaluates protected cells as text instead of formulas', () => {
    const wb = parseCsvToWorkbook(CSV_SEMICOLON, 'Import');
    const evaluated = evaluateSheetCells(wb.sheets[0].cells);

    expect(evaluated['1,0']).toBe("'=1+1");
    expect(evaluated['1,1']).toBe(-5);
  });

  it('applies the same protection when the separator is a comma', () => {
    const wb = parseCsvToWorkbook(CSV_COMMA, 'Import');
    const cells = wb.sheets[0].cells;

    expect(cells['1,0'].raw).toBe("'=2+2");
    expect(cells['1,1'].value).toBe(1.5);
  });

  it('does not store any raw cell starting with an equals sign for quoted hyperlink payloads', () => {
    const wb = parseCsvToWorkbook(CSV_HYPERLINK, 'Import');
    const cells = wb.sheets[0].cells;

    expect(rawValuesStartingWithEquals(cells)).toEqual([]);
  });

  it('keeps a lone equals or minus sign untouched because it is too short to be a formula', () => {
    const wb = parseCsvToWorkbook(CSV_SHORT_MARKERS, 'Import');
    const cells = wb.sheets[0].cells;

    expect(cells['1,0'].raw).toBe('=');
    expect(cells['1,1'].raw).toBe('-');
  });
});
