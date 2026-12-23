import { describe, expect, it } from 'vitest';
import type { SheetTabData } from '@shared/types';
import {
  applyStructureChangeToWorkbook,
  breakSheetReferences,
  cellKey,
  evaluateSheetCells,
  evaluateWorkbookSheet,
  formatSheetPrefix,
  nextDefaultSheetName,
  normalizeFormulaForOoxml,
  renameSheetInFormulas,
  shiftFormulaReferences,
  validateSheetName,
} from '../../src/renderer/modules/sheets/sheets-engine';

describe('sheets cross-sheet formulas (XS1.1)', () => {
  describe('evaluation', () => {
    it('evaluates unquoted, quoted, ranges, mixed, and case-insensitive refs', () => {
      const sheets: SheetTabData[] = [
        {
          id: 's1',
          name: 'Date',
          cells: {
            [cellKey(0, 0)]: { raw: '10' },
          },
        },
        {
          id: 's2',
          name: 'Foaia 1',
          cells: {
            [cellKey(0, 0)]: { raw: '5' },
            [cellKey(1, 0)]: { raw: '15' },
            [cellKey(2, 0)]: { raw: '20' },
          },
        },
        {
          id: 's3',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 0)]: { raw: '7' },
            [cellKey(0, 1)]: { raw: '=Date!A1' },
            [cellKey(1, 1)]: { raw: "='Foaia 1'!A1*2" },
            [cellKey(2, 1)]: { raw: "=SUM('Foaia 1'!A1:A3)" },
            [cellKey(3, 1)]: { raw: '=A1+Date!A1' },
            [cellKey(4, 1)]: { raw: '=date!a1' },
          },
        },
      ];

      const res = evaluateWorkbookSheet(sheets, 2);
      expect(res[cellKey(0, 1)]).toBe(10);
      expect(res[cellKey(1, 1)]).toBe(10);
      expect(res[cellKey(2, 1)]).toBe(40);
      expect(res[cellKey(3, 1)]).toBe(17);
      expect(res[cellKey(4, 1)]).toBe(10);
    });

    it('returns #REF! for unknown sheet, 3D references, and external links', () => {
      const sheets: SheetTabData[] = [
        {
          id: 's1',
          name: 'Foaia 1',
          cells: {
            [cellKey(0, 0)]: { raw: '=Lipsa!A1' },
            [cellKey(1, 0)]: { raw: '=Foaia1:Foaia3!A1' },
            [cellKey(2, 0)]: { raw: '=[1]Foaie!A1' },
            [cellKey(3, 0)]: { raw: "='Foaia 1'!123" },
          },
        },
      ];
      const res = evaluateWorkbookSheet(sheets, 0);
      expect(res[cellKey(0, 0)]).toBe('#REF!');
      expect(res[cellKey(1, 0)]).toBe('#REF!');
      expect(res[cellKey(2, 0)]).toBe('#REF!');
      expect(res[cellKey(3, 0)]).toBe('#REF!');

      const single = evaluateSheetCells({
        [cellKey(0, 0)]: { raw: '=Date!A1' },
      });
      expect(single[cellKey(0, 0)]).toBe('#REF!');
    });

    it('detects cycles across sheets with #CIRC!', () => {
      const sheets: SheetTabData[] = [
        {
          id: 's1',
          name: 'Date',
          cells: {
            [cellKey(0, 1)]: { raw: "='Foaia 2'!B1" },
          },
        },
        {
          id: 's2',
          name: 'Foaia 2',
          cells: {
            [cellKey(0, 1)]: { raw: '=Date!B1' },
          },
        },
      ];
      expect(evaluateWorkbookSheet(sheets, 0)[cellKey(0, 1)]).toBe('#CIRC!');
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(0, 1)]).toBe('#CIRC!');
    });

    it('evaluates a 2000-row chain in another sheet without stack overflow', () => {
      const lungCells: SheetTabData['cells'] = {
        [cellKey(0, 0)]: { raw: '1' },
      };
      for (let r = 1; r < 2000; r++) {
        lungCells[cellKey(r, 0)] = { raw: `=A${r}+1` };
      }
      const sheets: SheetTabData[] = [
        { id: 's1', name: 'Lung', cells: lungCells },
        {
          id: 's2',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 0)]: { raw: '=Lung!A2000' },
          },
        },
      ];
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(0, 0)]).toBe(2000);
    });

    it('evaluates a 2000-row chain in another sheet even when keys are inserted in reverse order', () => {
      const lungCells: SheetTabData['cells'] = {};
      for (let r = 1999; r >= 1; r--) {
        lungCells[cellKey(r, 0)] = { raw: `=A${r}+1` };
      }
      lungCells[cellKey(0, 0)] = { raw: '1' };
      const sheets: SheetTabData[] = [
        { id: 's1', name: 'Lung', cells: lungCells },
        {
          id: 's2',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 0)]: { raw: '=Lung!A2000' },
          },
        },
      ];
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(0, 0)]).toBe(2000);
    });

    it('handles mutual non-cyclic references between sheets regardless of key order', () => {
      const sheets: SheetTabData[] = [
        {
          id: 's1',
          name: 'A',
          cells: {
            [cellKey(0, 0)]: { raw: '=B!A1' },
            [cellKey(0, 2)]: { raw: '=B!A2' },
          },
        },
        {
          id: 's2',
          name: 'B',
          cells: {
            [cellKey(0, 0)]: { raw: '5' },
            [cellKey(1, 0)]: { raw: '=A!A1+1' },
          },
        },
      ];
      const resA = evaluateWorkbookSheet(sheets, 0);
      expect(resA[cellKey(0, 0)]).toBe(5);
      expect(resA[cellKey(0, 2)]).toBe(6);
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(1, 0)]).toBe(6);

      const reversedA: SheetTabData[] = [
        {
          id: 's1',
          name: 'A',
          cells: {
            [cellKey(0, 2)]: { raw: '=B!A2' },
            [cellKey(0, 0)]: { raw: '=B!A1' },
          },
        },
        sheets[1],
      ];
      const resRevA = evaluateWorkbookSheet(reversedA, 0);
      expect(resRevA[cellKey(0, 0)]).toBe(5);
      expect(resRevA[cellKey(0, 2)]).toBe(6);
    });

    it('evaluates a 2000-row chain across three sheets (A -> B -> C)', () => {
      const cCells: SheetTabData['cells'] = {
        [cellKey(0, 0)]: { raw: '1' },
      };
      for (let r = 1; r < 2000; r++) {
        cCells[cellKey(r, 0)] = { raw: `=A${r}+1` };
      }
      const sheets: SheetTabData[] = [
        { id: 's1', name: 'A', cells: { [cellKey(0, 0)]: { raw: '=B!A1' } } },
        { id: 's2', name: 'B', cells: { [cellKey(0, 0)]: { raw: '=C!A2000' } } },
        { id: 's3', name: 'C', cells: cCells },
      ];
      expect(evaluateWorkbookSheet(sheets, 0)[cellKey(0, 0)]).toBe(2000);
    });

    it('detects a real cycle across three sheets (A -> B -> C -> A)', () => {
      const sheets: SheetTabData[] = [
        { id: 's1', name: 'A', cells: { [cellKey(0, 0)]: { raw: '=B!A1' } } },
        { id: 's2', name: 'B', cells: { [cellKey(0, 0)]: { raw: '=C!A1' } } },
        { id: 's3', name: 'C', cells: { [cellKey(0, 0)]: { raw: '=A!A1' } } },
      ];
      expect(evaluateWorkbookSheet(sheets, 0)[cellKey(0, 0)]).toBe('#CIRC!');
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(0, 0)]).toBe('#CIRC!');
      expect(evaluateWorkbookSheet(sheets, 2)[cellKey(0, 0)]).toBe('#CIRC!');
    });

    it('evaluates mutual rate-table case (Rezumat <-> Date)', () => {
      const sheets: SheetTabData[] = [
        {
          id: 's1',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 1)]: { raw: '0.1' },
            [cellKey(1, 1)]: { raw: '=SUM(Date!B1:B3)' },
          },
        },
        {
          id: 's2',
          name: 'Date',
          cells: {
            [cellKey(0, 0)]: { raw: '100' },
            [cellKey(1, 0)]: { raw: '200' },
            [cellKey(2, 0)]: { raw: '300' },
            [cellKey(0, 1)]: { raw: '=A1*Rezumat!B1' },
            [cellKey(1, 1)]: { raw: '=A2*Rezumat!B1' },
            [cellKey(2, 1)]: { raw: '=A3*Rezumat!B1' },
          },
        },
      ];
      expect(evaluateWorkbookSheet(sheets, 0)[cellKey(1, 1)]).toBe(60);
      const dateRes = evaluateWorkbookSheet(sheets, 1);
      expect(dateRes[cellKey(0, 1)]).toBe(10);
      expect(dateRes[cellKey(1, 1)]).toBe(20);
      expect(dateRes[cellKey(2, 1)]).toBe(30);
    });

    it('evaluates Date active with 2000-row chain read by Rezumat and read-back', () => {
      const dateCells: SheetTabData['cells'] = {
        [cellKey(0, 0)]: { raw: '1' },
      };
      for (let r = 1; r < 2000; r++) {
        dateCells[cellKey(r, 0)] = { raw: `=A${r}+1` };
      }
      dateCells[cellKey(0, 1)] = { raw: '=Rezumat!B1' };

      const sheets: SheetTabData[] = [
        { id: 's1', name: 'Date', cells: dateCells },
        {
          id: 's2',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 1)]: { raw: '0.1' },
            [cellKey(1, 1)]: { raw: '=Date!A2000' },
          },
        },
      ];

      const resDate = evaluateWorkbookSheet(sheets, 0);
      expect(resDate[cellKey(999, 0)]).toBe(1000);
      expect(resDate[cellKey(1999, 0)]).toBe(2000);
      expect(resDate[cellKey(0, 1)]).toBe(0.1);

      // With read-back Date!C1 = Rezumat!B2
      dateCells[cellKey(0, 2)] = { raw: '=Rezumat!B2' };
      const resDateBack = evaluateWorkbookSheet(sheets, 0);
      expect(resDateBack[cellKey(0, 2)]).toBe(2000);
      expect(resDateBack[cellKey(1999, 0)]).toBe(2000);
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(1, 1)]).toBe(2000);
    });

    it('evaluates a 2000-row same-sheet chain pointing down (A1 -> A2000)', () => {
      const cells: SheetTabData['cells'] = {};
      for (let r = 0; r < 1999; r++) {
        cells[cellKey(r, 0)] = { raw: `=A${r + 2}+1` };
      }
      cells[cellKey(1999, 0)] = { raw: '1' };

      const res = evaluateSheetCells(cells);
      expect(res[cellKey(0, 0)]).toBe(2000);
    });

    it('evaluates SUM over a 2000-row cross-sheet chain', () => {
      const lungCells: SheetTabData['cells'] = {
        [cellKey(0, 0)]: { raw: '1' },
      };
      for (let r = 1; r < 2000; r++) {
        lungCells[cellKey(r, 0)] = { raw: `=A${r}+1` };
      }
      const sheets: SheetTabData[] = [
        { id: 's1', name: 'Lung', cells: lungCells },
        {
          id: 's2',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 0)]: { raw: '=SUM(Lung!A1:A2000)' },
          },
        },
      ];
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(0, 0)]).toBe(2001000);
    });

    it('evaluates a full-grid range (A1:AZ2000) with only a few populated cells', () => {
      const sheets: SheetTabData[] = [
        {
          id: 's1',
          name: 'Date',
          cells: {
            [cellKey(0, 0)]: { raw: '10' },
            [cellKey(1000, 25)]: { raw: '20' },
            [cellKey(1999, 51)]: { raw: '30' },
          },
        },
        {
          id: 's2',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 0)]: { raw: '=SUM(Date!A1:AZ2000)' },
          },
        },
      ];
      expect(evaluateWorkbookSheet(sheets, 1)[cellKey(0, 0)]).toBe(60);
    });
  });

  describe('formatSheetPrefix', () => {
    it('quotes only when required by Excel rules', () => {
      expect(formatSheetPrefix('Date')).toBe('Date!');
      expect(formatSheetPrefix('Foaia 1')).toBe("'Foaia 1'!");
      expect(formatSheetPrefix('AB12')).toBe("'AB12'!");
      expect(formatSheetPrefix('TRUE')).toBe("'TRUE'!");
      expect(formatSheetPrefix("Mihai's")).toBe("'Mihai''s'!");
    });
  });

  describe('shiftFormulaReferences', () => {
    it('shifts cell refs after sheet prefix without touching quoted sheet names', () => {
      expect(shiftFormulaReferences("='Clasa A1'!B2", 1, 1)).toBe("='Clasa A1'!C3");
      expect(shiftFormulaReferences('=Date!$A$1', 2, 2)).toBe('=Date!$A$1');
    });
  });

  describe('applyStructureChangeToWorkbook', () => {
    it('adjusts cross-sheet refs into the changed sheet and leaves local refs untouched', () => {
      const sheets: SheetTabData[] = [
        {
          id: 's1',
          name: 'Date',
          cells: {
            [cellKey(0, 0)]: { raw: '10' },
          },
        },
        {
          id: 's2',
          name: 'Rezumat',
          cells: {
            [cellKey(0, 0)]: { raw: '99' },
            [cellKey(1, 0)]: { raw: '=Date!A1+A1' },
          },
        },
      ];

      const inserted = applyStructureChangeToWorkbook(sheets, 0, {
        axis: 'row',
        kind: 'insert',
        index: 0,
        count: 1,
      });
      expect(inserted[1].cells[cellKey(1, 0)].raw).toBe('=Date!A2+A1');

      const deleted = applyStructureChangeToWorkbook(inserted, 0, {
        axis: 'row',
        kind: 'delete',
        index: 1,
        count: 1,
      });
      expect(deleted[1].cells[cellKey(1, 0)].raw).toBe('=#REF!+A1');
    });
  });

  describe('renameSheetInFormulas and breakSheetReferences', () => {
    it('rewrites sheet prefixes on rename and leaves strings intact', () => {
      expect(renameSheetInFormulas("='Foaia 1'!A1", 'Foaia 1', 'Date')).toBe('=Date!A1');
      expect(renameSheetInFormulas('=Date!A1', 'Date', 'Note finale')).toBe("='Note finale'!A1");
      expect(renameSheetInFormulas('="Date!A1"&Date!A1', 'Date', 'X')).toBe('="Date!A1"&X!A1');
    });

    it('breaks references to a deleted sheet into #REF!', () => {
      const broken = breakSheetReferences('=Date!A1+1', 'Date');
      expect(broken).toBe('=#REF!+1');
      expect(evaluateSheetCells({ [cellKey(0, 0)]: { raw: broken } })[cellKey(0, 0)]).toBe('#REF!');
    });
  });

  describe('validateSheetName and nextDefaultSheetName', () => {
    it('validates all Excel sheet name rules', () => {
      expect(validateSheetName('Date', ['Foaia 1'])).toBeNull();
      expect(validateSheetName('   ', ['Foaia 1'])).not.toBeNull();
      expect(validateSheetName('a'.repeat(32), ['Foaia 1'])).not.toBeNull();
      for (const bad of ['a\\b', 'a/b', 'a?b', 'a*b', 'a[b', 'a]b', 'a:b', 'a;b']) {
        expect(validateSheetName(bad, [])).not.toBeNull();
      }
      expect(validateSheetName("'Date", [])).not.toBeNull();
      expect(validateSheetName("Date'", [])).not.toBeNull();
      expect(validateSheetName('foaia 1', ['Foaia 1'])).not.toBeNull();
      expect(validateSheetName('foaia 1', ['Foaia 1'], 'Foaia 1')).toBeNull();
    });

    it('picks the first free Foaia N starting from count + 1', () => {
      expect(nextDefaultSheetName(['Foaia 1', 'Foaia 3'])).toBe('Foaia 4');
      expect(nextDefaultSheetName(['Foaia 1'])).toBe('Foaia 2');
    });
  });

  describe('normalizeFormulaForOoxml', () => {
    it('preserves quoted sheet names and ranges', () => {
      expect(normalizeFormulaForOoxml("=SUM('Foaia 1'!A1:A2)")).toBe("=SUM('Foaia 1'!A1:A2)");
    });
  });
});
