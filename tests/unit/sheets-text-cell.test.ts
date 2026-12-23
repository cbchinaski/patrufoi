import { describe, expect, it } from 'vitest';
import type { SheetCellData, SheetTabData } from '../../src/shared/types';
import {
  applyStructureChange,
  cloneCellForCopy,
  evaluateSheetCells,
} from '../../src/renderer/modules/sheets/sheets-engine';

const code: SheetCellData = { raw: '2603', value: '2603', isText: true };

describe('text care arată ca număr', () => {
  it('rămâne text, SUM îl ignoră, aritmetica îl convertește', () => {
    const out = evaluateSheetCells({
      '0,0': code,
      '1,0': { raw: '10' },
      '2,0': { raw: 'TRUE', isText: true },
      '0,1': { raw: '=A1' },
      '1,1': { raw: '=SUM(A1:A3)' },
      '2,1': { raw: '=A1+1' },
      '3,1': { raw: '=COUNT(A1:A3)' },
    });
    expect(out['0,0']).toBe('2603');
    expect(out['2,0']).toBe('TRUE');
    expect(out['0,1']).toBe('2603');
    expect(out['1,1']).toBe(10);
    expect(out['2,1']).toBe(2604);
    expect(out['3,1']).toBe(1);
  });

  it('copierea și inserarea de rânduri păstrează marcajul', () => {
    expect(cloneCellForCopy(code, 2, 1).isText).toBe(true);
    const sheet: SheetTabData = { id: 's', name: 'Foaia 1', cells: { '0,0': code } };
    const moved = applyStructureChange(sheet, { axis: 'row', kind: 'insert', index: 0, count: 1 });
    expect(moved.cells['1,0'].isText).toBe(true);
  });
});
