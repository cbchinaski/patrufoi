import { describe, expect, it } from 'vitest';
import {
  buildRowLayout,
  nearestRowAt,
  rowTop,
  rowsHeight,
  shiftRowHeights,
  visibleIndexAt,
  visibleIndexOfRow,
} from '../../src/renderer/modules/sheets/sheet-rows';
import {
  countWrappedLines,
  createAutoRowHeights,
  fitNumberText,
  parseTsv,
  quoteTsvField,
  spillExtent,
} from '../../src/renderer/modules/sheets/sheet-text';
import {
  applyStructureChangeToWorkbook,
  cloneCellForCopy,
} from '../../src/renderer/modules/sheets/sheets-engine';

/** Fiecare caracter are 10 px, ca rezultatele să se poată număra. */
const measure = (text: string) => text.length * 10;

describe('sheet-rows: poziții cumulate', () => {
  const heights: Record<number, number> = { 1: 100, 3: 40 };
  const heightOf = (r: number) => heights[r] ?? 26;

  it('adună înălțimile și găsește rândul dintr-un punct', () => {
    const layout = buildRowLayout(5, null, heightOf);
    expect(layout.offsets).toEqual([0, 26, 126, 152, 192, 218]);
    expect(visibleIndexAt(layout, 0)).toBe(0);
    expect(visibleIndexAt(layout, 25)).toBe(0);
    expect(visibleIndexAt(layout, 26)).toBe(1);
    expect(visibleIndexAt(layout, 125)).toBe(1);
    expect(visibleIndexAt(layout, 9999)).toBe(4);
    expect(visibleIndexAt(layout, -5)).toBe(0);
    expect(rowTop(layout, 3)).toBe(152);
    expect(rowsHeight(layout, 1, 3)).toBe(166);
    expect(nearestRowAt(layout, 60)).toBe(1);
    expect(nearestRowAt(layout, 100)).toBe(2);
  });

  it('numără doar rândurile vizibile când e un filtru', () => {
    const layout = buildRowLayout(5, [0, 3, 4], heightOf);
    expect(layout.offsets).toEqual([0, 26, 66, 92]);
    expect(visibleIndexOfRow(layout, 3)).toBe(1);
    expect(visibleIndexOfRow(layout, 1)).toBe(1); // ascuns: următorul vizibil
    expect(rowTop(layout, 4)).toBe(66);
    expect(rowsHeight(layout, 0, 2)).toBe(26);
    expect(nearestRowAt(layout, 30)).toBe(3);
  });

  it('mută înălțimile fixate la inserare și ștergere', () => {
    const h = { 0: 30, 2: 40, 5: 50 };
    expect(shiftRowHeights(h, 'insert', 2, 3, 2000)).toEqual({ 0: 30, 5: 40, 8: 50 });
    expect(shiftRowHeights(h, 'delete', 1, 2, 2000)).toEqual({ 0: 30, 3: 50 });
    expect(shiftRowHeights(h, 'insert', 0, 1996, 2000)).toEqual({ 1996: 30, 1998: 40 });
  });

  it('motorul le mută odată cu rândurile și nu le atinge la coloane', () => {
    const sheets = [{ id: 's', name: 'Foaia 1', cells: {}, rowHeights: { 1: 90 } }];
    const rows = applyStructureChangeToWorkbook(sheets, 0, {
      axis: 'row',
      kind: 'insert',
      index: 0,
      count: 2,
    });
    expect(rows[0].rowHeights).toEqual({ 3: 90 });
    const cols = applyStructureChangeToWorkbook(sheets, 0, {
      axis: 'col',
      kind: 'insert',
      index: 0,
      count: 1,
    });
    expect(cols[0].rowHeights).toEqual({ 1: 90 });
  });
});

describe('sheet-text: încadrare, revărsare, numere', () => {
  it('rupe pe cuvinte, respectă rândurile noi și rupe cuvintele prea lungi', () => {
    expect(countWrappedLines('unu doi', 100, 'f', measure)).toBe(1);
    expect(countWrappedLines('unu doi trei', 70, 'f', measure)).toBe(2);
    expect(countWrappedLines('unu\ndoi\n\ntrei', 500, 'f', measure)).toBe(4);
    expect(countWrappedLines('abcdefghij', 30, 'f', measure)).toBe(4);
    expect(countWrappedLines('ab abcdefgh', 50, 'f', measure)).toBe(3);
    expect(countWrappedLines('123456789 ', 90, 'f', measure)).toBe(1);
  });

  it('înălțimea automată vine doar din celulele încadrate, neunite', () => {
    const auto = createAutoRowHeights(measure);
    const long = 'cuvant cuvant cuvant cuvant cuvant';
    const heights = auto(
      {
        '0,0': { raw: long, style: { wrap: true } },
        '1,0': { raw: long },
        '2,0': { raw: long, style: { wrap: true } },
        '3,0': { raw: 'scurt', style: { wrap: true } },
      },
      [{ startRow: 2, startCol: 0, endRow: 2, endCol: 1 }],
      () => 80,
      (_key, cell) => cell.raw,
      'sans-serif',
    );
    expect([...heights]).toEqual([[0, 5 * 16 + 6]]);
  });

  it('textul iese doar peste vecine libere, în direcția alinierii', () => {
    const free = (c: number) => c !== 4;
    const width = () => 100;
    expect(spillExtent(1, 'left', 150, free, width, 10)).toEqual({ left: 0, right: 200 });
    expect(spillExtent(3, 'left', 150, free, width, 10)).toEqual({ left: 0, right: 0 });
    expect(spillExtent(6, 'right', 250, free, width, 10)).toEqual({ left: 100, right: 0 });
    expect(spillExtent(2, 'center', 150, free, width, 10)).toEqual({ left: 100, right: 100 });
    expect(spillExtent(1, 'left', 0, free, width, 10)).toEqual({ left: 0, right: 0 });
  });

  it('un număr care nu încape își micșorează spațiul, apoi zecimalele, apoi devine ####', () => {
    const fit = (display: string, value: number, general: boolean, width: number) =>
      fitNumberText(display, value, general, width, 'f', measure);
    expect(fit('1.038,00', 1038, false, 90)).toEqual({ text: '1.038,00', tight: false });
    expect(fit('1.038,00', 1038, false, 84)).toEqual({ text: '1.038,00', tight: true });
    expect(fit('1.038,00', 1038, false, 60)).toEqual({ text: '####', tight: true });
    expect(fit('0,3333333333', 1 / 3, true, 60)).toEqual({ text: '0,333', tight: true });
    expect(fit('0,0000123', 0.0000123, true, 50)).toEqual({ text: '####', tight: true });
  });

  it('clipboardul păstrează valorile pe mai multe rânduri', () => {
    const value = 'rând 1\nrând "2"';
    expect(parseTsv(`${quoteTsvField(value)}\t5\r\n"a"\tb`)).toEqual([
      [value, '5'],
      ['"a"', 'b'],
    ]);
    expect(parseTsv('a\t\n')).toEqual([['a', ''], ['']]);
  });

  it('copierea și umplerea duc stilul de încadrare', () => {
    expect(cloneCellForCopy({ raw: 'x', style: { wrap: true } }, 1, 0).style).toEqual({ wrap: true });
  });
});
