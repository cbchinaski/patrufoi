import { describe, expect, it } from 'vitest';
import type { SheetTabData } from '@shared/types';
import {
  adjustFormulaForStructureChange,
  applyStructureChange,
  cellKey,
  describeFormulaError,
  excelColWidthToPx,
  MAX_GRID_COLS,
  MAX_GRID_ROWS,
  pxToExcelColWidth,
  type StructureOp,
} from '../../src/renderer/modules/sheets/sheets-engine';

describe('sheets structure operations (RC1.1)', () => {
  describe('adjustFormulaForStructureChange', () => {
    it('inserts 1 row at row 3 (index 2)', () => {
      const op: StructureOp = { axis: 'row', kind: 'insert', index: 2, count: 1 };
      expect(adjustFormulaForStructureChange('=A2+A3', op)).toBe('=A2+A4');
      expect(adjustFormulaForStructureChange('=$A$5', op)).toBe('=$A$6');
      expect(adjustFormulaForStructureChange('=SUM(A1:A10)', op)).toBe('=SUM(A1:A11)');
      expect(adjustFormulaForStructureChange('="A3"', op)).toBe('="A3"');
      expect(adjustFormulaForStructureChange('=Foaia2!A5', op)).toBe('=Foaia2!A5');
      expect(adjustFormulaForStructureChange('=LOG10(A3)', op)).toBe('=LOG10(A4)');
    });

    it('inserts 2 columns at B (index 1)', () => {
      const op: StructureOp = { axis: 'col', kind: 'insert', index: 1, count: 2 };
      expect(adjustFormulaForStructureChange('=A1+B1+C1', op)).toBe('=A1+D1+E1');
      expect(adjustFormulaForStructureChange('=SUM(A1:C1)', op)).toBe('=SUM(A1:E1)');
    });

    it('deletes row 3 (index 2)', () => {
      const op: StructureOp = { axis: 'row', kind: 'delete', index: 2, count: 1 };
      expect(adjustFormulaForStructureChange('=A3', op)).toBe('=#REF!');
      expect(adjustFormulaForStructureChange('=A4*2', op)).toBe('=A3*2');
      expect(adjustFormulaForStructureChange('=SUM(A1:A10)', op)).toBe('=SUM(A1:A9)');
      expect(adjustFormulaForStructureChange('=SUM(A3:A3)', op)).toBe('=SUM(#REF!)');
      expect(adjustFormulaForStructureChange('=SUM(A3:A5)', op)).toBe('=SUM(A3:A4)');
    });

    it('deletes rows 3-4 (index 2, count 2)', () => {
      const op: StructureOp = { axis: 'row', kind: 'delete', index: 2, count: 2 };
      expect(adjustFormulaForStructureChange('=SUM(A2:A6)', op)).toBe('=SUM(A2:A4)');
    });

    it('deletes column B (index 1)', () => {
      const op: StructureOp = { axis: 'col', kind: 'delete', index: 1, count: 1 };
      expect(adjustFormulaForStructureChange('=A1+C1', op)).toBe('=A1+B1');
      expect(adjustFormulaForStructureChange('=B1', op)).toBe('=#REF!');
    });

    it('keeps references past the PatruFoi grid; only the Excel sheet edge gives #REF!', () => {
      const rowOp: StructureOp = { axis: 'row', kind: 'insert', index: 0, count: 1 };
      expect(adjustFormulaForStructureChange(`=A${MAX_GRID_ROWS}`, rowOp)).toBe('=A2001');
      expect(adjustFormulaForStructureChange('=A1048576', rowOp)).toBe('=#REF!');

      const colOp: StructureOp = { axis: 'col', kind: 'insert', index: 0, count: 1 };
      expect(adjustFormulaForStructureChange('=AZ1', colOp)).toBe('=BA1');
      expect(adjustFormulaForStructureChange('=XFD1', colOp)).toBe('=#REF!');
      expect(MAX_GRID_COLS).toBe(52);
    });
  });

  describe('applyStructureChange', () => {
    it('moves cells and styles and drops cached formula values', () => {
      const sheet: SheetTabData = {
        id: 's1',
        name: 'Foaia 1',
        csvDelimiter: ';',
        cells: {
          [cellKey(4, 0)]: { raw: 'Salut', style: { bold: true } }, // A5
          [cellKey(5, 0)]: { raw: '=A5', value: 'Salut' }, // A6
        },
      };
      const next = applyStructureChange(sheet, { axis: 'row', kind: 'insert', index: 2, count: 1 });
      expect(next.cells[cellKey(4, 0)]).toBeUndefined();
      expect(next.cells[cellKey(5, 0)]).toEqual({ raw: 'Salut', style: { bold: true } });
      expect(next.cells[cellKey(6, 0)]).toEqual({ raw: '=A6' });
      expect(next.csvDelimiter).toBe(';');
      expect(next.name).toBe('Foaia 1');
      expect(next.id).toBe('s1');
    });

    it('updates merges on insert and delete', () => {
      const sheet: SheetTabData = {
        id: 's1',
        name: 'Foaia 1',
        cells: {},
        merges: [{ startRow: 1, startCol: 0, endRow: 3, endCol: 1 }], // A2:B4
      };
      const inserted = applyStructureChange(sheet, {
        axis: 'row',
        kind: 'insert',
        index: 2,
        count: 1,
      });
      expect(inserted.merges).toEqual([{ startRow: 1, startCol: 0, endRow: 4, endCol: 1 }]); // A2:B5

      const deletedAll = applyStructureChange(sheet, {
        axis: 'row',
        kind: 'delete',
        index: 1,
        count: 3,
      });
      expect(deletedAll.merges).toEqual([]);

      const twoRows: SheetTabData = {
        id: 's1',
        name: 'Foaia 1',
        cells: {},
        merges: [{ startRow: 1, startCol: 0, endRow: 2, endCol: 0 }], // A2:A3
      };
      const shrunkToSingle = applyStructureChange(twoRows, {
        axis: 'row',
        kind: 'delete',
        index: 2,
        count: 1,
      });
      expect(shrunkToSingle.merges).toEqual([]);
    });

    it('shifts colWidths on column insert/delete', () => {
      const sheet: SheetTabData = {
        id: 's1',
        name: 'Foaia 1',
        cells: {},
        colWidths: { 1: 120 },
      };
      const next = applyStructureChange(sheet, { axis: 'col', kind: 'insert', index: 0, count: 1 });
      expect(next.colWidths).toEqual({ 2: 120 });
    });

    it('round-trips insert then delete back to original cells', () => {
      const sheet: SheetTabData = {
        id: 's1',
        name: 'Foaia 1',
        cells: {
          [cellKey(0, 0)]: { raw: '10', value: 10 },
          [cellKey(1, 0)]: { raw: '20', value: 20, style: { bold: true } },
          [cellKey(2, 0)]: { raw: '=SUM(A1:A2)', value: 30 },
        },
      };
      const inserted = applyStructureChange(sheet, {
        axis: 'row',
        kind: 'insert',
        index: 1,
        count: 2,
      });
      const restored = applyStructureChange(inserted, {
        axis: 'row',
        kind: 'delete',
        index: 1,
        count: 2,
      });
      expect(restored.cells[cellKey(0, 0)]?.raw).toBe('10');
      expect(restored.cells[cellKey(1, 0)]).toEqual({
        raw: '20',
        value: 20,
        style: { bold: true },
      });
      expect(restored.cells[cellKey(2, 0)]?.raw).toBe('=SUM(A1:A2)');
      expect(Object.keys(restored.cells).sort()).toEqual(Object.keys(sheet.cells).sort());
    });

    it('shifts colWidths when inserting and deleting columns', () => {
      const sheet: SheetTabData = {
        id: 's1',
        name: 'Foaia 1',
        cells: { [cellKey(0, 0)]: { raw: 'A' }, [cellKey(0, 1)]: { raw: 'B' } },
        colWidths: { 0: 180, 1: 220, 2: 140 },
      };
      const inserted = applyStructureChange(sheet, { axis: 'col', kind: 'insert', index: 1, count: 1 });
      expect(inserted.colWidths).toEqual({ 0: 180, 2: 220, 3: 140 });

      const deleted = applyStructureChange(inserted, { axis: 'col', kind: 'delete', index: 1, count: 1 });
      expect(deleted.colWidths).toEqual({ 0: 180, 1: 220, 2: 140 });
    });
  });

  describe('foi mai mari decât grila', () => {
    it('keeps all 2500 rows when 3 are deleted and 5 inserted in the middle', () => {
      const cells: SheetTabData['cells'] = {};
      for (let r = 0; r < 2500; r++) cells[cellKey(r, 0)] = { raw: String(r + 1) };
      cells[cellKey(2499, 1)] = { raw: '=SUM(A1:A2500)' };
      cells[cellKey(0, 60)] = { raw: 'departe' };
      const sheet: SheetTabData = {
        id: 'sheet-1',
        name: 'Lung',
        cells,
        rowHeights: { 2400: 40 },
        colWidths: { 60: 90 },
        merges: [{ startRow: 2300, startCol: 0, endRow: 2301, endCol: 1 }],
      };
      const deleted = applyStructureChange(sheet, { axis: 'row', kind: 'delete', index: 1000, count: 3 });
      const next = applyStructureChange(deleted, { axis: 'row', kind: 'insert', index: 1000, count: 5 });
      expect(Object.keys(next.cells)).toHaveLength(2499);
      expect(next.cells[cellKey(999, 0)]).toEqual({ raw: '1000' });
      expect(next.cells[cellKey(1005, 0)]).toEqual({ raw: '1004' });
      expect(next.cells[cellKey(2501, 0)]).toEqual({ raw: '2500' });
      expect(next.cells[cellKey(2501, 1)]).toEqual({ raw: '=SUM(A1:A2502)' });
      expect(next.rowHeights).toEqual({ 2402: 40 });
      expect(next.merges).toEqual([{ startRow: 2302, startCol: 0, endRow: 2303, endCol: 1 }]);
      const wider = applyStructureChange(next, { axis: 'col', kind: 'insert', index: 0, count: 1 });
      expect(wider.cells[cellKey(0, 61)]).toEqual({ raw: 'departe' });
      expect(wider.colWidths).toEqual({ 61: 90 });
    });
  });

  describe('column width px <-> Excel chars conversion', () => {
    it('round-trips column widths between pixels and Excel character units', () => {
      for (const px of [48, 64, 104, 150, 210, 420]) {
        const chars = pxToExcelColWidth(px);
        expect(excelColWidthToPx(chars)).toBe(px);
      }
    });
  });

  describe('formula error hints (V09.4)', () => {
    it('returns clear Romanian explanations only for known error codes in formula cells', () => {
      expect(describeFormulaError('#CIRC!', '=SUM(B2:B8)', 'B8')).toContain('Referință circulară');
      expect(describeFormulaError('#CIRC!', '=SUM(B2:B8)', 'B8')).toContain('SUM(B2:B8) în B8');
      expect(describeFormulaError('#REF!', '=Foaie!A1')).toContain('Referință invalidă');
      expect(describeFormulaError('#NAME?', '=NECUNOSCUT(1)')).toContain('Nume necunoscut');
      expect(describeFormulaError('#DIV/0!', '=1/0')).toContain('Împărțire la zero');
      expect(describeFormulaError('#VALUE!', '="a"+1')).toContain('Valoare incompatibilă');
      expect(describeFormulaError('#N/A', '=VLOOKUP(1,A1:B2,2,0)')).toContain('Valoare indisponibilă');
      expect(describeFormulaError('#NUM!', '=SQRT(-1)')).toContain('Valoare numerică invalidă');
      expect(describeFormulaError('#NULL!', '=A1 B1')).toContain('Intersecție goală');
      expect(describeFormulaError(42, '=20+22')).toBeNull();
      expect(describeFormulaError('text', '=A1')).toBeNull();
      expect(describeFormulaError('#1 oferta', '#1 oferta')).toBeNull();
      expect(describeFormulaError('#', '#')).toBeNull();
      expect(describeFormulaError('#REF!', '#REF!')).toBeNull();
      expect(describeFormulaError('#1 oferta', '=A1')).toBeNull();
    });
  });
});
