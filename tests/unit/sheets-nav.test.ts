import { describe, expect, it } from 'vitest';
import type { SheetCellData } from '../../src/shared/types';
import {
  cellKey,
  findDataEdge,
  findFillDownTargetRow,
  findLastUsedCell,
} from '../../src/renderer/modules/sheets/sheets-engine';

const makeCells = (entries: [number, number, string][]): Record<string, SheetCellData> => {
  const map: Record<string, SheetCellData> = {};
  for (const [r, c, raw] of entries) map[cellKey(r, c)] = { raw };
  return map;
};

describe('sheets navigation helpers (V093.6)', () => {
  const cells = makeCells([
    [0, 0, 'A1'],
    [1, 0, 'A2'],
    [2, 0, 'A3'],
    [5, 0, 'A6'],
    [6, 0, 'A7'],
    [0, 1, 'B1'],
    [0, 2, 'C1'],
    [0, 5, 'F1'],
    [2099, 3, 'D2100'],
  ]);

  it('Ctrl+Arrow jumps to edge of contiguous block, then across gap to next block', () => {
    // From A1 down -> A3 (end of block 1)
    expect(findDataEdge(cells, 0, 0, 1, 0, 2150, 52)).toEqual({ row: 2, col: 0 });
    // From A3 down (next is empty) -> A6 (start of block 2)
    expect(findDataEdge(cells, 2, 0, 1, 0, 2150, 52)).toEqual({ row: 5, col: 0 });
    // From A6 down -> A7 (end of block 2)
    expect(findDataEdge(cells, 5, 0, 1, 0, 2150, 52)).toEqual({ row: 6, col: 0 });
    // From A7 down (no more data) -> bottom of grid
    expect(findDataEdge(cells, 6, 0, 1, 0, 2150, 52)).toEqual({ row: 2149, col: 0 });
    // From bottom up -> A7
    expect(findDataEdge(cells, 2149, 0, -1, 0, 2150, 52)).toEqual({ row: 6, col: 0 });

    // Horizontal: A1 right -> C1 -> F1 -> right edge
    expect(findDataEdge(cells, 0, 0, 0, 1, 2150, 52)).toEqual({ row: 0, col: 2 });
    expect(findDataEdge(cells, 0, 2, 0, 1, 2150, 52)).toEqual({ row: 0, col: 5 });
    expect(findDataEdge(cells, 0, 5, 0, 1, 2150, 52)).toEqual({ row: 0, col: 51 });
    expect(findDataEdge(cells, 0, 51, 0, -1, 2150, 52)).toEqual({ row: 0, col: 5 });
  });

  it('findLastUsedCell returns bottom-right used coordinates (or A1 on empty sheet)', () => {
    expect(findLastUsedCell(cells)).toEqual({ row: 2099, col: 5 });
    expect(findLastUsedCell({})).toEqual({ row: 0, col: 0 });
  });

  it('findFillDownTargetRow follows contiguous data in left adjacent column, falling back to right (V093.7)', () => {
    const table = makeCells([
      [0, 0, 'A1'],
      [1, 0, 'A2'],
      [2, 0, 'A3'],
      [3, 0, 'A4'],
      [4, 0, 'A5'],
      // gap at row 5
      [6, 0, 'A7'],
      [0, 1, '=A1*2'],
    ]);
    // From B1, left column A has contiguous data down to row 4 (A5)
    expect(findFillDownTargetRow(table, 0, 1, 1, 2000)).toBe(4);
    // From A1, no left column; right column B is empty at row 1 -> null
    expect(findFillDownTargetRow(table, 0, 0, 0, 2000)).toBeNull();
    // Fallback to right column when left column is empty
    const rightOnly = makeCells([
      [0, 1, 'X'],
      [0, 2, 'R1'],
      [1, 2, 'R2'],
      [2, 2, 'R3'],
    ]);
    expect(findFillDownTargetRow(rightOnly, 0, 1, 1, 2000)).toBe(2);
  });
});
