import { describe, expect, it } from 'vitest';
import type { SheetCellData } from '../../src/shared/types';
import {
  applyBorders,
  applyTableFormat,
  clampToUsed,
  compactStyle,
  displayColor,
  expandToDataBlock,
  luminance,
  patchCellStyle,
  TABLE_STYLES,
} from '../../src/renderer/modules/sheets/sheet-table-format';
import {
  cellFont,
  createAutoRowHeights,
  lineHeight,
} from '../../src/renderer/modules/sheets/sheet-text';
import { evaluateWorkbookSheet } from '../../src/renderer/modules/sheets/sheets-engine';
import { serializeWorkbookToCsv } from '../../src/main/csv-io';

const one = { minRow: 0, maxRow: 0, minCol: 0, maxCol: 0 };

describe('aspectul celulelor', () => {
  it('alt format ales din listă înlocuiește codul din fișier; alt stil îl păstrează', () => {
    const one = { minRow: 0, maxRow: 0, minCol: 0, maxCol: 0 };
    const cells = { '0,0': { raw: '5', style: { numFmt: 'number' as const, numFmtCode: '0.0000' } } };
    expect(patchCellStyle(cells, one, { numFmt: 'percent' })['0,0'].style).toEqual({ numFmt: 'percent' });
    expect(patchCellStyle(cells, one, { bold: true })['0,0'].style?.numFmtCode).toBe('0.0000');
  });

  it('Bold păstrează valoarea din fișier a unei formule pe care motorul nu o calculează', () => {
    const cells = { '0,0': { raw: '=SUM(Vanzari[Pret])', value: 77 } };
    const next = patchCellStyle(cells, one, { bold: true });
    expect(next['0,0']).toEqual({ raw: '=SUM(Vanzari[Pret])', value: 77, style: { bold: true } });
    const sheet = { id: 's', name: 'Foaia 1', cells: next };
    expect(evaluateWorkbookSheet([sheet], 0)['0,0']).toBe(77);
  });

  it('nu scrie câmpuri implicite și nu lasă celule goale fără stil', () => {
    expect(compactStyle({ bold: false, italic: false, fontName: 'Calibri', fontSize: 11, borders: {} })).toBeUndefined();
    const cells: Record<string, SheetCellData> = { '0,0': { raw: '', style: { italic: true } } };
    expect(patchCellStyle(cells, one, { italic: false })).toEqual({});
    expect(patchCellStyle({ '0,0': { raw: 'x', style: { underline: true } } }, one, { underline: false })).toEqual({
      '0,0': { raw: 'x' },
    });
  });

  it('pe coloane sau rânduri întregi se oprește la ultima celulă folosită', () => {
    const cells = { '4,2': { raw: 'x' } };
    const column = { minRow: 0, maxRow: 1999, minCol: 1, maxCol: 1 };
    expect(clampToUsed(cells, column, 2000, 52)).toEqual({ minRow: 0, maxRow: 4, minCol: 1, maxCol: 1 });
    const row = { minRow: 9, maxRow: 9, minCol: 0, maxCol: 51 };
    expect(clampToUsed(cells, row, 2000, 52)).toEqual({ minRow: 9, maxRow: 9, minCol: 0, maxCol: 2 });
    const block = { minRow: 3, maxRow: 8, minCol: 3, maxCol: 8 };
    expect(clampToUsed(cells, block, 2000, 52)).toEqual(block);
  });

  it('pune chenarele cerute și le scoate', () => {
    const area = { minRow: 0, maxRow: 1, minCol: 0, maxCol: 1 };
    const outline = applyBorders({}, area, 'outline');
    expect(Object.keys(outline['0,0'].style!.borders!).sort()).toEqual(['left', 'top']);
    expect(Object.keys(outline['1,1'].style!.borders!).sort()).toEqual(['bottom', 'right']);
    expect(applyBorders({}, area, 'thickBottom')['1,0'].style!.borders).toEqual({ bottom: { style: 'thick' } });
    expect(Object.keys(applyBorders({}, area, 'thickBottom'))).toEqual(['1,0', '1,1']);
    expect(applyBorders(applyBorders({}, area, 'all'), area, 'none')).toEqual({});
  });

  it('extinde o celulă la blocul de date din jur', () => {
    const cells = { '1,1': { raw: 'a' }, '1,2': { raw: 'b' }, '2,2': { raw: 'c' }, '3,3': { raw: 'd' }, '6,6': { raw: 'e' } };
    expect(expandToDataBlock(cells, 2, 1)).toEqual({ minRow: 1, maxRow: 3, minCol: 1, maxCol: 3 });
    expect(expandToDataBlock(cells, 9, 9)).toEqual({ minRow: 9, maxRow: 9, minCol: 9, maxCol: 9 });
  });

  it('„Formatează ca tabel” scrie doar stiluri', () => {
    const cells = {
      '0,0': { raw: 'Nume', style: { align: 'center' as const, wrap: true } },
      '1,0': { raw: '=1+1', value: 2, style: { numFmtCode: '0.00', numFmt: 'number' as const } },
      '2,0': { raw: '007', isText: true },
    };
    const area = { minRow: 0, maxRow: 3, minCol: 0, maxCol: 1 };
    const opts = { header: true, banded: true, firstColumn: true, totalRow: true };
    const out = applyTableFormat(cells, area, 'green', opts);
    expect(out['0,0']).toMatchObject({ raw: 'Nume', style: { align: 'center', wrap: true, bold: true, bg: '#375623', color: '#ffffff' } });
    expect(out['1,0']).toMatchObject({ raw: '=1+1', value: 2, style: { numFmtCode: '0.00', numFmt: 'number', bg: '#e2efda' } });
    expect(out['2,0']).toMatchObject({ raw: '007', isText: true });
    expect(out['2,0'].style!.bg).toBeUndefined();
    expect(out['2,1']?.style?.bold).toBeUndefined();
    expect(out['3,1'].style).toMatchObject({ bold: true, bg: '#c6e0b4' });
    // Alt stil îl înlocuiește pe cel de dinainte.
    const lines = applyTableFormat(out, area, 'lines', opts);
    expect(lines['1,0'].style!.bg).toBeUndefined();
    expect(lines['0,0'].style!.color).toBeUndefined();
    expect(lines['1,1'].style!.borders!.left).toEqual({ style: 'thin', color: '#808080' });
  });

  it('antetele au contrast bun, iar culorile afișate rămân lizibile', () => {
    for (const s of TABLE_STYLES) {
      if (s.headerBg) expect(luminance(s.headerText!) - luminance(s.headerBg)).toBeGreaterThan(0.5);
    }
    expect(displayColor(undefined, '#fef08a', true)).toBe('#1b1f24');
    expect(displayColor(undefined, '#1f4e79', false)).toBe('#ffffff');
    expect(displayColor('#000000', undefined, false)).toBe('#000000');
    expect(displayColor('#000000', undefined, true)).toBe('#999999');
    expect(displayColor('#000000', '#ffffff', true)).toBe('#000000');
    expect(displayColor(undefined, undefined, true)).toBeUndefined();
  });

  it('măsurarea ține cont de font, mărime și cursiv; textul mare crește rândul și fără wrap', () => {
    expect(cellFont({ italic: true, bold: true, fontSize: 22, fontName: 'Arial' }, 'sans')).toBe(
      'italic 700 24px "Arial", sans',
    );
    expect(cellFont(undefined, 'sans')).toBe('400 12px sans');
    expect([lineHeight(undefined), lineHeight({ fontSize: 22 })]).toEqual([16, 32]);
    const auto = createAutoRowHeights((text) => text.length * 10);
    const heights = auto(
      {
        '0,0': { raw: '5', style: { fontSize: 22 } },
        '1,0': { raw: '', style: { fontSize: 22 } },
        '2,0': { raw: 'aaaa bbbb', style: { fontSize: 22, wrap: true } },
      },
      undefined,
      () => 60,
      (_key, cell) => (cell.raw === '5' ? null : cell.raw),
      'sans',
    );
    expect([...heights]).toEqual([
      [0, 38],
      [2, 70],
    ]);
  });
});

describe('CSV', () => {
  it('celulele goale doar cu stil nu adaugă rânduri sau coloane', () => {
    const csv = serializeWorkbookToCsv({
      title: 't',
      sheets: [
        {
          id: 's',
          name: 'Foaia 1',
          cells: { '0,0': { raw: 'a' }, '5,3': { raw: '', style: { bg: '#ffffff' } } },
        },
      ],
    });
    expect(csv.replace('\uFEFF', '').trim()).toBe('a');
  });
});
