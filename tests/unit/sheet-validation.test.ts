import { describe, expect, it } from 'vitest';
import type { SheetWorkbook } from '../../src/shared/types';
import {
  applyStructureChangeToWorkbook,
  createWorkbookEvaluator,
} from '../../src/renderer/modules/sheets/sheets-engine';
import {
  findValidationForCell,
  inlineListCharLength,
  isValidationValueAllowed,
  parseManualListInput,
  parseValidationRangeRef,
  renameSheetsInValidations,
  resolveValidationOptions,
  setValidationOnArea,
} from '../../src/renderer/modules/sheets/sheet-validation';

describe('sheet-validation', () => {
  it('parsează lista manuală cu virgulă sau punct și virgulă', () => {
    expect(parseManualListInput('Da, Nu; În curs,  ')).toEqual(['Da', 'Nu', 'În curs']);
    expect(inlineListCharLength(['Da', 'Nu', 'În curs'])).toBe('Da,Nu,În curs'.length);
  });

  it('parsează referințe de interval pe aceeași foaie și pe altă foaie', () => {
    expect(parseValidationRangeRef('F2:F10')).toEqual({
      sheetName: undefined,
      startRow: 1,
      startCol: 5,
      endRow: 9,
      endCol: 5,
      canonicalRef: '$F$2:$F$10',
    });
    expect(parseValidationRangeRef("='Foaia 2'!A1:A3")).toEqual({
      sheetName: 'Foaia 2',
      startRow: 0,
      startCol: 0,
      endRow: 2,
      endCol: 0,
      canonicalRef: "'Foaia 2'!$A$1:$A$3",
    });
    expect(parseValidationRangeRef('invalida')).toBeNull();
  });

  it('rezolvă opțiunile din interval și aplică regula strictă / permisivă', () => {
    const wb: SheetWorkbook = {
      title: 'Test.xlsx',
      sheets: [
        {
          id: 's1',
          name: 'Date',
          cells: {
            '0,0': { raw: 'Activ' },
          },
          validations: [
            {
              ranges: [{ startRow: 0, startCol: 0, endRow: 4, endCol: 0 }],
              source: { kind: 'range', ref: 'Liste!$A$1:$A$3' },
            },
          ],
        },
        {
          id: 's2',
          name: 'Liste',
          cells: {
            '0,0': { raw: 'Activ' },
            '1,0': { raw: 'În așteptare' },
            '2,0': { raw: 'Închis' },
          },
        },
      ],
    };
    const evaluator = createWorkbookEvaluator(wb.sheets);
    const dv = findValidationForCell(wb.sheets[0].validations, 2, 0);
    expect(dv).toBeDefined();
    const options = resolveValidationOptions(dv!, wb, 0, evaluator);
    expect(options).toEqual(['Activ', 'În așteptare', 'Închis']);

    // Strict implicit: acceptă valori din listă (insensibil la majuscule), gol și formule, respinge restul.
    expect(isValidationValueAllowed('activ', dv!, options)).toBe(true);
    expect(isValidationValueAllowed('', dv!, options)).toBe(true);
    expect(isValidationValueAllowed('=B1', dv!, options)).toBe(true);
    expect(isValidationValueAllowed('Altceva', dv!, options)).toBe(false);

    // Permisiv (`strict: false`): acceptă orice.
    expect(isValidationValueAllowed('Altceva', { ...dv!, strict: false }, options)).toBe(true);
  });

  it('taie suprapunerile când aplică sau elimină o listă pe o sub-zonă', () => {
    const initial = setValidationOnArea(
      undefined,
      { minRow: 0, maxRow: 4, minCol: 0, maxCol: 0 },
      { source: { kind: 'list', items: ['Da', 'Nu'] } },
    );
    const afterRemove = setValidationOnArea(
      initial,
      { minRow: 2, maxRow: 2, minCol: 0, maxCol: 0 },
      null,
    );
    expect(findValidationForCell(afterRemove, 1, 0)).toBeDefined();
    expect(findValidationForCell(afterRemove, 2, 0)).toBeUndefined();
    expect(findValidationForCell(afterRemove, 3, 0)).toBeDefined();
  });

  it('mută zonele și referințele la inserare/ștergere rânduri și redenumire foaie', () => {
    const wb: SheetWorkbook = {
      title: 'Test.xlsx',
      sheets: [
        {
          id: 's1',
          name: 'Date',
          cells: {},
          validations: [
            {
              ranges: [{ startRow: 1, startCol: 0, endRow: 3, endCol: 0 }],
              source: { kind: 'range', ref: 'Liste!$A$1:$A$3' },
            },
          ],
        },
        {
          id: 's2',
          name: 'Liste',
          cells: {},
        },
      ],
    };
    const inserted = applyStructureChangeToWorkbook(wb.sheets, 0, {
      axis: 'row',
      kind: 'insert',
      index: 0,
      count: 2,
    });
    expect(inserted[0].validations?.[0].ranges).toEqual([
      { startRow: 3, startCol: 0, endRow: 5, endCol: 0 },
    ]);

    const renamed = renameSheetsInValidations(
      inserted[0].validations,
      new Map([['liste', 'Opțiuni noi']]),
    );
    expect(renamed?.[0].source).toEqual({
      kind: 'range',
      ref: "'Opțiuni noi'!$A$1:$A$3",
    });
  });

  it('listele din nume definite: arată opțiunile, urmează zona mutată, iar ce nu se poate citi nu blochează', () => {
    const wb: SheetWorkbook = {
      title: 'Test.xlsx',
      sheets: [
        { id: 's1', name: 'Date', cells: {} },
        { id: 's2', name: '2026', cells: { '0,0': { raw: 'Cluj' }, '1,0': { raw: 'Iași' } } },
      ],
    };
    const evaluator = createWorkbookEvaluator(wb.sheets);
    const ranges = [{ startRow: 0, startCol: 0, endRow: 4, endCol: 0 }];
    const named = { ranges, source: { kind: 'range' as const, ref: 'Orase' }, resolved: "'2026'!$A$1:$A$2" };
    const options = resolveValidationOptions(named, wb, 0, evaluator);
    expect(options).toEqual(['Cluj', 'Iași']);
    expect(isValidationValueAllowed('Iași', named, options)).toBe(true);
    expect(isValidationValueAllowed('Xyz', named, options)).toBe(false);

    for (const ref of ['Necunoscut', 'INDIRECT($B$1)', 'Lipsa!$A$1:$A$2']) {
      const rule = { ranges, source: { kind: 'range' as const, ref } };
      const unknown = resolveValidationOptions(rule, wb, 0, evaluator);
      expect(unknown, ref).toBeNull();
      expect(isValidationValueAllowed('orice', rule, unknown), ref).toBe(true);
    }

    const renamed = renameSheetsInValidations([named], new Map([['2026', 'Liste']]));
    expect(renamed?.[0].source).toEqual({ kind: 'range', ref: 'Orase' });
    expect(renamed?.[0].resolved).toBe('Liste!$A$1:$A$2');
  });

  it('o listă mai lungă decât meniul acceptă și valorile de la coadă', () => {
    const cells = Object.fromEntries(Array.from({ length: 1500 }, (_, r) => [`${r},1`, { raw: `v${r}` }]));
    const wb: SheetWorkbook = { title: 'Test.xlsx', sheets: [{ id: 's1', name: 'Date', cells }] };
    const rule = { ranges: [], source: { kind: 'range' as const, ref: '$B$1:$B$1500' } };
    const evaluator = createWorkbookEvaluator(wb.sheets);
    expect(resolveValidationOptions(rule, wb, 0, evaluator)).toHaveLength(1000);
    expect(isValidationValueAllowed('v1400', rule, resolveValidationOptions(rule, wb, 0, evaluator, 200_000))).toBe(true);
  });
});
