import { describe, expect, it } from 'vitest';
import type { SheetWorkbook } from '../../src/shared/types';
import { serializeWorkbookToCsv } from '../../src/main/csv-io';

describe('csv-io: evaluated values export (V09.3)', () => {
  it('writes evaluated formula values instead of formula text', () => {
    const wb: SheetWorkbook = {
      title: 'Buget',
      sheets: [
        {
          id: 's1',
          name: 'Foaia 1',
          cells: {
            '0,0': { raw: 'Diferență', value: 'Diferență' },
            '0,1': { raw: '=C8-B8', value: 630 },
            '1,0': { raw: 'Procent', value: 'Procent' },
            '1,1': { raw: '=C8/B8', value: 1.0926 },
          },
        },
      ],
    };

    const csv = serializeWorkbookToCsv(wb, 0);
    expect(csv).toContain('Diferență;630');
    expect(csv).toContain('Procent;1,0926');
    expect(csv).not.toContain('=C8-B8');
    expect(csv).not.toContain('=C8/B8');
  });

  it('exports the specified active sheet index', () => {
    const wb: SheetWorkbook = {
      title: 'Multi',
      sheets: [
        { id: 's1', name: 'Prima', cells: { '0,0': { raw: 'A', value: 'A' } } },
        { id: 's2', name: 'A doua', cells: { '0,0': { raw: 'B', value: 'B' } } },
      ],
    };
    expect(serializeWorkbookToCsv(wb, 1)).toBe('\uFEFFB');
  });
});
