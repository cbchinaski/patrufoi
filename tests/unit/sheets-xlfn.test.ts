import { describe, expect, it } from 'vitest';
import type { SheetCellData, SheetTabData } from '../../src/shared/types';
import {
  cellKey,
  cloneCellForCopy,
  evaluateWorkbookSheet,
  normalizeFormulaForOoxml,
} from '../../src/renderer/modules/sheets/sheets-engine';

describe('sheets-engine: unsupported _xlfn formulas keep cached value and formula text (V093.8)', () => {
  it('displays cached value from file when _xlfn.XLOOKUP cannot be evaluated', () => {
    const sheet: SheetTabData = {
      id: 's1',
      name: 'Foaia 1',
      cells: {
        [cellKey(0, 0)]: { raw: 'Mere', value: 'Mere' },
        [cellKey(0, 1)]: { raw: '42', value: 42 },
        [cellKey(0, 2)]: {
          raw: '=_xlfn.XLOOKUP("Mere",A1:A1,B1:B1)',
          value: 42,
        },
        [cellKey(1, 2)]: {
          raw: '=UNKNOWNFUNC(1)',
        },
      },
    };

    const evaluated = evaluateWorkbookSheet([sheet], 0);
    // Cached value 42 is preserved for display & re-save
    expect(evaluated[cellKey(0, 2)]).toBe(42);
    // Newly typed unknown function without cached value still yields #NAME?
    expect(evaluated[cellKey(1, 2)]).toBe('#NAME?');
    // Formula text keeps _xlfn. prefix intact
    expect(normalizeFormulaForOoxml('=_xlfn.XLOOKUP("Mere",A1:A1,B1:B1)')).toBe(
      '=_xlfn.XLOOKUP("Mere",A1:A1,B1:B1)',
    );
  });

  it('drops cached value when copying or filling a formula cell (W3-R3)', () => {
    const srcFormula: SheetCellData = {
      raw: '=_xlfn.XLOOKUP(A1,B$1:B$5,C$1:C$5)',
      value: 17,
      style: { bold: true },
    };

    const filledDown = cloneCellForCopy(srcFormula, 1, 0);
    expect(filledDown.raw).toBe('=_xlfn.XLOOKUP(A2,B$1:B$5,C$1:C$5)');
    expect(filledDown.value).toBeUndefined();
    expect(filledDown.style).toEqual({ bold: true });

    const pastedSameOffset = cloneCellForCopy(srcFormula, 0, 0);
    expect(pastedSameOffset.raw).toBe(srcFormula.raw);
    expect(pastedSameOffset.value).toBeUndefined();

    // Non-formula cells keep their value untouched
    const srcLiteral: SheetCellData = { raw: '17', value: 17 };
    expect(cloneCellForCopy(srcLiteral, 1, 0).value).toBe(17);

    // Evaluating a sheet with source + filled-down copy shows cached 17 on source, #NAME? on copy
    const sheet: SheetTabData = {
      id: 's1',
      name: 'Foaia 1',
      cells: {
        [cellKey(0, 3)]: srcFormula,
        [cellKey(1, 3)]: filledDown,
      },
    };
    const evaluated = evaluateWorkbookSheet([sheet], 0);
    expect(evaluated[cellKey(0, 3)]).toBe(17);
    expect(evaluated[cellKey(1, 3)]).not.toBe(17);
    expect(String(evaluated[cellKey(1, 3)])).toMatch(/^#/);
  });
});

describe('sheets-engine: forma OOXML nu schimbă înțelesul formulei', () => {
  const same = [
    '=A1:B2 B1:C3', // intersecție
    '=SUM(A1:B2 B1:C3)',
    '="abc', // text neînchis: rămâne greșită, motorul o salvează ca text
    '=1 2',
    '={1;2}', // două rânduri, nu două coloane
    '={1,2;3}',
    "=SUM('a;b'!A1)",
    '=00012',
    '=A1#',
  ];

  it.each(same)('lasă %s neschimbată', (raw) => {
    expect(normalizeFormulaForOoxml(raw)).toBe(raw);
  });

  it('pune `,` între argumente și scoate doar spațiile fără înțeles', () => {
    expect(normalizeFormulaForOoxml('= SUM ( A1 ; "a; b" ) + LOG10 (B1)')).toBe('=SUM(A1,"a; b")+LOG10(B1)');
    expect(normalizeFormulaForOoxml('=SUM({1;2};B1 :B2)')).toBe('=SUM({1;2},B1:B2)');
    // `<` și `>` despărțite rămân despărțite: lipite ar fi alt operator.
    expect(normalizeFormulaForOoxml('=A1 < > B1')).toBe('=A1< >B1');
  });

  it('pune apostrofuri la foaia `TRUE`, altfel Excel nu deschide fișierul', () => {
    expect(normalizeFormulaForOoxml('=SUM(TRUE!A1,False!B2)')).toBe("=SUM('TRUE'!A1,'False'!B2)");
  });

  it.each(['=A1#', '=@A1:A3', '=LET(x,1,x+1)'])('păstrează valoarea din fișier pentru %s', (raw) => {
    const sheet: SheetTabData = { id: 's1', name: 'Foaia 1', cells: { [cellKey(0, 1)]: { raw, value: 7 } } };
    expect(evaluateWorkbookSheet([sheet], 0)[cellKey(0, 1)]).toBe(7);
  });
});
