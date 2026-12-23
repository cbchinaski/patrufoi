import { describe, expect, it } from 'vitest';
import type { SheetCellData, SheetWorkbook } from '../../src/shared/types';
import {
  createCellIndexer,
  patchCells,
  stringifyWorkbook,
  type Cells,
} from '../../src/renderer/modules/sheets/sheet-cells';
import { expandToDataBlock, type CellArea } from '../../src/renderer/modules/sheets/sheet-table-format';
import { canGrowRow, createAutoRowHeights } from '../../src/renderer/modules/sheets/sheet-text';

function randomOf(seed: number) {
  let s = seed;
  return () => {
    s = (Math.imul(s, 1664525) + 1013904223) >>> 0;
    return s / 4294967296;
  };
}

/** Definiția blocului, scrisă direct: la fiecare pas marginea se citește întreagă. */
function blockByDefinition(cells: Cells, row: number, col: number): CellArea {
  const filled = (r: number, c: number) => (cells[`${r},${c}`]?.raw ?? '').trim() !== '';
  const a = { minRow: row, maxRow: row, minCol: col, maxCol: col };
  const rowHas = (r: number) => {
    for (let c = a.minCol - 1; c <= a.maxCol + 1; c++) if (filled(r, c)) return true;
    return false;
  };
  const colHas = (c: number) => {
    for (let r = a.minRow - 1; r <= a.maxRow + 1; r++) if (filled(r, c)) return true;
    return false;
  };
  for (let grown = true; grown; ) {
    grown = false;
    if (a.minRow > 0 && rowHas(a.minRow - 1)) (a.minRow--, (grown = true));
    if (rowHas(a.maxRow + 1)) (a.maxRow++, (grown = true));
    if (a.minCol > 0 && colHas(a.minCol - 1)) (a.minCol--, (grown = true));
    if (colHas(a.maxCol + 1)) (a.maxCol++, (grown = true));
  }
  return a;
}

describe('zona de date din jurul unei celule', () => {
  it('este aceeași ca prin definiție, pe foi la întâmplare', () => {
    const rnd = randomOf(7);
    for (let i = 0; i < 3000; i++) {
      const size = 3 + Math.floor(rnd() * 12);
      const density = 0.05 + rnd() * 0.5;
      const cells: Cells = {};
      for (let r = 0; r < size; r++) {
        for (let c = 0; c < size; c++) if (rnd() < density) cells[`${r},${c}`] = { raw: rnd() < 0.1 ? ' ' : 'x' };
      }
      const at = [Math.floor(rnd() * size), Math.floor(rnd() * size)] as const;
      expect(expandToDataBlock(cells, ...at)).toEqual(blockByDefinition(cells, ...at));
    }
  });

  it('citește fiecare celulă de câteva ori, nu o dată pentru fiecare rând', () => {
    const cells: Cells = {};
    for (let r = 0; r < 5000; r++) for (let c = 0; c < 6; c++) cells[`${r},${c}`] = { raw: 'x' };
    let reads = 0;
    const counted = new Proxy(cells, {
      get(target, key: string) {
        reads++;
        return target[key];
      },
    });
    expect(expandToDataBlock(counted, 0, 0)).toEqual({ minRow: 0, maxRow: 4999, minCol: 0, maxCol: 5 });
    expect(reads).toBeLessThan(5000 * 6 * 4);
  });
});

describe('ce se știe despre toată foaia', () => {
  const heights = createAutoRowHeights((text) => text.length * 7);
  const heightsOf = (cells: Cells, tall?: Iterable<string>) =>
    [...heights(cells, undefined, () => 60, (_, cell) => cell.raw, 'sans', tall)].sort((a, b) => a[0] - b[0]);

  it('după fiecare modificare sau Anulează este la fel ca o citire completă', () => {
    const rnd = randomOf(3);
    const index = createCellIndexer(canGrowRow);
    const history: Cells[] = [{}];
    let cells = history[0];
    for (let step = 0; step < 1500; step++) {
      if (rnd() < 0.2) cells = history[Math.floor(rnd() * history.length)];
      else {
        const changes: [string, SheetCellData | undefined][] = [];
        for (let i = 0; i < 1 + rnd() * 5; i++) {
          const key = `${Math.floor(rnd() * 40)},${Math.floor(rnd() * 5)}`;
          const kind = rnd();
          changes.push([
            key,
            kind < 0.4
              ? undefined
              : {
                  raw: kind < 0.5 ? '' : 'un text ceva mai lung',
                  style: kind < 0.7 ? { wrap: true } : kind < 0.8 ? { fontSize: 20 } : undefined,
                },
          ]);
        }
        cells = patchCells(cells, changes);
      }
      history.push(cells);
      const used = Object.entries(cells).filter(([, cell]) => cell.raw !== '');
      const found = index(cells);
      expect(found.filled).toBe(used.length);
      expect(found.maxUsedRow).toBe(Math.max(-1, ...used.map(([key]) => Number(key.split(',')[0]))));
      expect(heightsOf(cells, found.tall)).toEqual(heightsOf(cells));
    }
  });
});

describe('copia de recuperare făcută pe bucăți', () => {
  it('are exact textul lui JSON.stringify', async () => {
    const cells: Cells = {};
    for (let i = 0; i < 95; i++) cells[`${i},0`] = { raw: `"ț${i}\n`, style: i % 3 ? { bold: true } : undefined };
    const workbook = {
      title: 'Carte',
      nimic: undefined,
      sheets: [
        { id: 'a', name: 'Foaie "1"', cells, colWidths: { 2: 90 }, merges: undefined },
        { id: 'b', name: 'Goală', cells: {} },
      ],
    } as unknown as SheetWorkbook;
    for (const chunk of [1, 7, 95, 1000]) expect(await stringifyWorkbook(workbook, chunk)).toBe(JSON.stringify(workbook));
  });
});
