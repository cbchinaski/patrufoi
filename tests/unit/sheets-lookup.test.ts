import { describe, expect, it } from 'vitest';
import {
  cellKey,
  describeFormulaError,
  evaluateSheetCells,
  normalizeRoNumberInput,
} from '../../src/renderer/modules/sheets/sheets-engine';

function baseCells(): Record<string, { raw: string }> {
  return {
    [cellKey(1, 0)]: { raw: 'Ana' },
    [cellKey(1, 1)]: { raw: '9.5' },
    [cellKey(1, 2)]: { raw: 'IX A' },
    [cellKey(2, 0)]: { raw: 'Bogdan' },
    [cellKey(2, 1)]: { raw: '7' },
    [cellKey(2, 2)]: { raw: 'IX B' },
    [cellKey(3, 0)]: { raw: 'Cristi' },
    [cellKey(3, 1)]: { raw: '8.25' },
    [cellKey(3, 2)]: { raw: 'X A' },
    [cellKey(4, 0)]: { raw: 'Dana' },
    [cellKey(4, 1)]: { raw: '10' },
    [cellKey(4, 2)]: { raw: 'X B' },
    [cellKey(0, 6)]: { raw: '0' },
    [cellKey(0, 7)]: { raw: 'insuficient' },
    [cellKey(1, 6)]: { raw: '5' },
    [cellKey(1, 7)]: { raw: 'suficient' },
    [cellKey(2, 6)]: { raw: '7' },
    [cellKey(2, 7)]: { raw: 'bine' },
    [cellKey(3, 6)]: { raw: '9' },
    [cellKey(3, 7)]: { raw: 'foarte bine' },
    [cellKey(7, 0)]: { raw: 'Luni' },
    [cellKey(7, 1)]: { raw: 'Marți' },
    [cellKey(7, 2)]: { raw: 'Miercuri' },
    [cellKey(7, 3)]: { raw: 'Joi' },
    [cellKey(8, 0)]: { raw: '3' },
    [cellKey(8, 1)]: { raw: '5' },
    [cellKey(8, 2)]: { raw: '2' },
    [cellKey(8, 3)]: { raw: '4' },
    [cellKey(0, 9)]: { raw: '10' },
    [cellKey(1, 9)]: { raw: '8' },
    [cellKey(2, 9)]: { raw: '5' },
    [cellKey(3, 9)]: { raw: '1' },
  };
}

function evalFormula(formula: string): string | number | boolean | null {
  const cells = { ...baseCells(), [cellKey(0, 4)]: { raw: formula } };
  return evaluateSheetCells(cells)[cellKey(0, 4)];
}

describe('sheets-engine: VLOOKUP', () => {
  it('V1 returns the value from the requested column on an exact match', () => {
    expect(evalFormula('=VLOOKUP("Cristi";A2:C5;2;FALSE)')).toBe(8.25);
  });

  it('V2 treats match type 0 as exact and returns text', () => {
    expect(evalFormula('=VLOOKUP("cristi";A2:C5;3;0)')).toBe('X A');
  });

  it('V3 returns #N/A when the lookup value is missing', () => {
    expect(evalFormula('=VLOOKUP("Zoe";A2:C5;2;FALSE)')).toBe('#N/A');
  });

  it('V4 returns #REF! when the column index is out of range', () => {
    expect(evalFormula('=VLOOKUP("Ana";A2:C5;4;FALSE)')).toBe('#REF!');
  });

  it('V5 returns #VALUE! when the column index is zero', () => {
    expect(evalFormula('=VLOOKUP("Ana";A2:C5;0;FALSE)')).toBe('#VALUE!');
  });

  it('V6 uses approximate match by default', () => {
    expect(evalFormula('=VLOOKUP(8.5;G1:H4;2)')).toBe('bine');
  });

  it('V7 finds the exact row with approximate match enabled', () => {
    expect(evalFormula('=VLOOKUP(9;G1:H4;2;TRUE)')).toBe('foarte bine');
  });

  it('V8 returns #N/A when the lookup value is below the smallest entry', () => {
    expect(evalFormula('=VLOOKUP(-1;G1:H4;2)')).toBe('#N/A');
  });

  it('V9 clamps to the largest entry when the lookup value is too big', () => {
    expect(evalFormula('=VLOOKUP(100;G1:H4;2)')).toBe('foarte bine');
  });

  it('V10 accepts a cell reference as the lookup value', () => {
    expect(evalFormula('=VLOOKUP(A3;A2:C5;2;FALSE)')).toBe(7);
  });
});

describe('sheets-engine: HLOOKUP', () => {
  it('H1 returns the value from the requested row on an exact match', () => {
    expect(evalFormula('=HLOOKUP("Miercuri";A8:D9;2;FALSE)')).toBe(2);
  });

  it('H2 returns #REF! when the row index is out of range', () => {
    expect(evalFormula('=HLOOKUP("Luni";A8:D9;3;FALSE)')).toBe('#REF!');
  });
});

describe('sheets-engine: INDEX', () => {
  it('I1 returns the element at the given row and column', () => {
    expect(evalFormula('=INDEX(A2:C5;3;1)')).toBe('Cristi');
  });

  it('I2 returns the element from the third column', () => {
    expect(evalFormula('=INDEX(A2:C5;2;3)')).toBe('IX B');
  });

  it('I3 uses the single-index form on a one-column range', () => {
    expect(evalFormula('=INDEX(B2:B5;4)')).toBe(10);
  });

  it('I4 returns #REF! when the row index is out of range', () => {
    expect(evalFormula('=INDEX(A2:C5;5;1)')).toBe('#REF!');
  });

  it('I5 uses the single-index form on a one-row range', () => {
    expect(evalFormula('=INDEX(A8:D8;3)')).toBe('Miercuri');
  });
});

describe('sheets-engine: MATCH', () => {
  it('M1 returns the position of an exact match', () => {
    expect(evalFormula('=MATCH("Dana";A2:A5;0)')).toBe(4);
  });

  it('M2 uses approximate match with match type 1', () => {
    expect(evalFormula('=MATCH(8;G1:G4;1)')).toBe(3);
  });

  it('M3 defaults to approximate match when the type is omitted', () => {
    expect(evalFormula('=MATCH(8;G1:G4)')).toBe(3);
  });

  it('M4 returns #N/A when there is no exact match', () => {
    expect(evalFormula('=MATCH("Zoe";A2:A5;0)')).toBe('#N/A');
  });

  it('M5 uses descending match type -1', () => {
    expect(evalFormula('=MATCH(6;J1:J4;-1)')).toBe(2);
  });

  it('IM combines INDEX with MATCH', () => {
    expect(evalFormula('=INDEX(B2:B5;MATCH("Bogdan";A2:A5;0))')).toBe(7);
  });
});

describe('sheets-engine: CONCAT / CONCATENATE', () => {
  it('C1 joins text with a literal separator', () => {
    expect(evalFormula('=CONCATENATE(A2;" - ";C2)')).toBe('Ana - IX A');
  });

  it('C2 joins a range of cells', () => {
    expect(evalFormula('=CONCAT(A2:A3)')).toBe('AnaBogdan');
  });

  it('C3 converts a numeric cell to text', () => {
    expect(evalFormula('=CONCATENATE("Nota: ";B3)')).toBe('Nota: 7');
  });

  it('C4 propagates a division by zero error', () => {
    expect(evalFormula('=CONCATENATE(A2;1/0)')).toBe('#DIV/0!');
  });

  it('C5 does not treat a text error-looking value as an error', () => {
    expect(evalFormula('=CONCATENATE("#";"1")')).toBe('#1');
  });
});

describe('sheets-engine: LEN', () => {
  it('L1 counts the characters of a cell value', () => {
    expect(evalFormula('=LEN(A4)')).toBe(6);
  });

  it('L2 counts Romanian diacritics as single characters', () => {
    expect(evalFormula('=LEN("ăîșțâ")')).toBe(5);
  });

  it('L3 counts the digits of a numeric cell', () => {
    expect(evalFormula('=LEN(B5)')).toBe(2);
  });

  it('L4 returns 0 for an empty cell', () => {
    expect(evalFormula('=LEN(Z99)')).toBe(0);
  });

  it('L5 counts a literal that looks like an error code', () => {
    expect(evalFormula('=LEN("#abc")')).toBe(4);
  });
});

describe('sheets-engine: normalizeRoNumberInput', () => {
  it.each([
    ['850,5', '850.5'],
    ['-6,3', '-6.3'],
    ['0,5', '0.5'],
    ['1.234,56', '1234.56'],
    ['12.345.678,9', '12345678.9'],
    ['  850,5  ', '850.5'],
    ['850.5', '850.5'],
    ['007', '007'],
    ['12,5 lei', '12,5 lei'],
    ['1,2,3', '1,2,3'],
    ['=SUM(A1;B1)', '=SUM(A1;B1)'],
    ['', ''],
    ['abc', 'abc'],
  ])('normalizes %j to %j', (input, expected) => {
    expect(normalizeRoNumberInput(input)).toBe(expected);
  });
});

describe('sheets-engine: describeFormulaError', () => {
  it('suggests VLOOKUP for a #NAME? error', () => {
    const message = describeFormulaError('#NAME?', '=VLOKUP(1)');
    expect(message).toContain('Nume necunoscut');
    expect(message).toContain('VLOOKUP');
  });
});
