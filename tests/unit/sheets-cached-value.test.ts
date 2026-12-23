import { describe, expect, it } from 'vitest';
import type { SheetCellData, SheetTabData } from '../../src/shared/types';
import {
  cellKey,
  evaluateWorkbookSheet,
  hasUnsupportedReference,
} from '../../src/renderer/modules/sheets/sheets-engine';

function evalA1(a1: SheetCellData, others: Record<string, SheetCellData> = {}) {
  const sheet: SheetTabData = { id: 's1', name: 'Foaia 1', cells: { [cellKey(0, 0)]: a1, ...others } };
  return evaluateWorkbookSheet([sheet], 0);
}

describe('sheets-engine: values from the file survive unsupported references (V094 A2)', () => {
  it('keeps the value of external workbook references, quoted or not', () => {
    for (const raw of [
      '=VLOOKUP(B2,[1]Descrieri!$1:$1048576,2,FALSE)',
      "=VLOOKUP(B2,'[1]Descrieri 2023'!$1:$1048576,2,FALSE)",
    ]) {
      expect(evalA1({ raw, value: 'Minereuri de fier' })[cellKey(0, 0)]).toBe('Minereuri de fier');
    }
  });

  it('keeps structured references and lets ordinary formulas use them', () => {
    const out = evalA1(
      { raw: '=SUM(Vanzari[[#This Row],[Pret]])', value: 40 },
      { [cellKey(0, 1)]: { raw: '=A1/8', value: 999 } },
    );
    expect(out[cellKey(0, 0)]).toBe(40);
    expect(out[cellKey(0, 1)]).toBe(5);
  });

  it('is not fooled by IFERROR hiding the failed reference', () => {
    expect(evalA1({ raw: '=IFERROR([1]Foaie!B2,0)', value: 17 })[cellKey(0, 0)]).toBe(17);
  });

  it('still reports errors when there is no usable value, or the formula is supported', () => {
    expect(evalA1({ raw: '=[1]Foaie!B2' })[cellKey(0, 0)]).toMatch(/^#/);
    expect(evalA1({ raw: '=[1]Foaie!B2', value: '#REF!' })[cellKey(0, 0)]).toMatch(/^#/);
    expect(evalA1({ raw: '=1/0', value: 3 })[cellKey(0, 0)]).toBe('#DIV/0!');
    expect(evalA1({ raw: '=1/0&"[x]"', value: 'vechi' })[cellKey(0, 0)]).toMatch(/^#/);
  });

  it('looks for brackets only outside string literals', () => {
    expect(hasUnsupportedReference('=A1&"[x]"')).toBe(false);
    expect(hasUnsupportedReference('=A1&"a""[b"')).toBe(false);
    expect(hasUnsupportedReference('=Tabel[Col]')).toBe(true);
    expect(hasUnsupportedReference('text [1]')).toBe(false);
  });
});
