import { describe, expect, it } from 'vitest';
import type { SheetChart, SheetTabData } from '../../src/shared/types';
import {
  applyStructureChangeToWorkbook,
  cellKey,
  evaluateWorkbookSheet,
} from '../../src/renderer/modules/sheets/sheets-engine';
import {
  breakSheetReferencesInCharts,
  buildChartSpecFromRange,
  effectiveLegend,
  effectiveShowValues,
  formatAxisTick,
  niceScale,
  specForKind,
  stackSeries,
  wrapLabel,
  findDefaultChartAnchor,
  renameSheetInCharts,
  resolveChartData,
} from '../../src/renderer/modules/sheets/sheet-charts';

function makeSheet(name: string, rows: (string | number | null)[][]): SheetTabData {
  const cells: SheetTabData['cells'] = {};
  rows.forEach((row, r) => {
    row.forEach((val, c) => {
      if (val === null || val === '') return;
      cells[cellKey(r, c)] = {
        raw: String(val),
        ...(typeof val === 'number' ? { value: val } : { value: val }),
      };
    });
  });
  return { id: `sheet-${name}`, name, cells };
}

describe('sheet-charts: series extraction', () => {
  it('extracts 2 series and 6 categories from a budget table with text header (A1:C7)', () => {
    const sheet = makeSheet('Buget', [
      ['Categorie', 'Previzionat (lei)', 'Real (lei)'],
      ['Transport', 1200, 1150],
      ['Cazare', 2400, 2600],
      ['Masă', 1500, 1680],
      ['Activități', 800, 950],
      ['Cumpărături', 600, 750],
      ['Urgențe', 300, 300],
    ]);
    const evalMap = evaluateWorkbookSheet([sheet], 0);
    const spec = buildChartSpecFromRange(sheet, evalMap, { minRow: 0, maxRow: 6, minCol: 0, maxCol: 2 });

    expect(spec.series).toHaveLength(2);
    expect(spec.categoriesRef).toEqual({ sheet: 'Buget', minRow: 1, maxRow: 6, minCol: 0, maxCol: 0 });
    expect(spec.series[0]).toEqual({
      nameRef: { sheet: 'Buget', minRow: 0, maxRow: 0, minCol: 1, maxCol: 1 },
      valuesRef: { sheet: 'Buget', minRow: 1, maxRow: 6, minCol: 1, maxCol: 1 },
    });
    expect(spec.series[1]).toEqual({
      nameRef: { sheet: 'Buget', minRow: 0, maxRow: 0, minCol: 2, maxCol: 2 },
      valuesRef: { sheet: 'Buget', minRow: 1, maxRow: 6, minCol: 2, maxCol: 2 },
    });
    expect(spec.defaultTitle).toBe('Previzionat (lei) vs Real (lei)');

    const resolved = resolveChartData(spec, [sheet], () => evalMap);
    expect(resolved.categories).toEqual(['Transport', 'Cazare', 'Masă', 'Activități', 'Cumpărături', 'Urgențe']);
    expect(resolved.series[0].name).toBe('Previzionat (lei)');
    expect(resolved.series[0].values).toEqual([1200, 2400, 1500, 800, 600, 300]);
    expect(resolved.series[1].name).toBe('Real (lei)');
    expect(resolved.series[1].values).toEqual([1150, 2600, 1680, 950, 750, 300]);
  });

  it('extracts 1 series without header row', () => {
    const sheet = makeSheet('Foaia 1', [
      ['Mate', 10],
      ['Română', 8],
      ['Fizică', 9],
    ]);
    const evalMap = evaluateWorkbookSheet([sheet], 0);
    const spec = buildChartSpecFromRange(sheet, evalMap, { minRow: 0, maxRow: 2, minCol: 0, maxCol: 1 });

    expect(spec.series).toHaveLength(1);
    expect(spec.series[0].nameRef).toBeUndefined();
    expect(spec.series[0].valuesRef).toEqual({ sheet: 'Foaia 1', minRow: 0, maxRow: 2, minCol: 1, maxCol: 1 });
    expect(spec.categoriesRef).toEqual({ sheet: 'Foaia 1', minRow: 0, maxRow: 2, minCol: 0, maxCol: 0 });
    expect(spec.defaultTitle).toBe('Grafic');
  });

  it('does not treat numeric first column as labels when only value columns are selected (B1:C4)', () => {
    const sheet = makeSheet('Buget', [
      ['Categorie', 'Previzionat', 'Real'],
      ['Transport', 1200, 1150],
      ['Cazare', 2400, 2600],
      ['Masă', 1500, 1680],
    ]);
    const evalMap = evaluateWorkbookSheet([sheet], 0);
    const spec = buildChartSpecFromRange(sheet, evalMap, { minRow: 0, maxRow: 3, minCol: 1, maxCol: 2 });

    expect(spec.categoriesRef).toBeUndefined();
    expect(spec.series).toHaveLength(2);
    const resolved = resolveChartData(spec, [sheet], () => evalMap);
    expect(resolved.categories).toEqual(['1', '2', '3']);
    expect(resolved.series[0].values).toEqual([1200, 2400, 1500]);
    expect(resolved.series[1].values).toEqual([1150, 2600, 1680]);
  });

  it('picks text column as labels even when first column is numeric, and supports 3 series', () => {
    const sheet = makeSheet('Date', [
      ['S1', 'Lună', 'S2', 'S3'],
      [10, 'Ian', 20, 30],
      [15, 'Feb', 25, 35],
    ]);
    const evalMap = evaluateWorkbookSheet([sheet], 0);
    const spec = buildChartSpecFromRange(sheet, evalMap, { minRow: 0, maxRow: 2, minCol: 0, maxCol: 3 });

    expect(spec.categoriesRef?.minCol).toBe(1);
    expect(spec.series.map((s) => s.valuesRef.minCol)).toEqual([0, 2, 3]);
    expect(spec.defaultTitle).toBe('S1, S2, S3');
  });

  it('ignores empty columns and handles text cells inside a numeric column', () => {
    const sheet = makeSheet('Date', [
      ['Etichetă', null, 'Valori'],
      ['A', null, 10],
      ['B', null, 'lipsă'],
      ['C', null, 30],
    ]);
    const evalMap = evaluateWorkbookSheet([sheet], 0);
    const spec = buildChartSpecFromRange(sheet, evalMap, { minRow: 0, maxRow: 3, minCol: 0, maxCol: 2 });

    expect(spec.categoriesRef?.minCol).toBe(0);
    expect(spec.series).toHaveLength(1);
    expect(spec.series[0].valuesRef.minCol).toBe(2);
    const resolved = resolveChartData(spec, [sheet], () => evalMap);
    expect(resolved.series[0].values).toEqual([10, null, 30]);
  });

  it('places default chart anchor in first free column to the right of selection', () => {
    const sheet = makeSheet('Foaia 1', [
      ['A', 10, 'ocupat'],
      ['B', 20, ''],
    ]);
    const anchor = findDefaultChartAnchor(sheet, { minRow: 0, maxRow: 1, minCol: 0, maxCol: 1 });
    expect(anchor).toEqual({ row: 0, col: 3 });
  });
});

describe('sheet-charts: structure & sheet reference rewriting', () => {
  const baseChart: SheetChart = {
    id: 'c1',
    kind: 'bar',
    title: 'Buget',
    anchor: { row: 0, col: 4 },
    widthPx: 480,
    heightPx: 288,
    categoriesRef: { sheet: 'Foaia 1', minRow: 1, maxRow: 3, minCol: 0, maxCol: 0 },
    series: [
      {
        nameRef: { sheet: 'Foaia 1', minRow: 0, maxRow: 0, minCol: 1, maxCol: 1 },
        valuesRef: { sheet: 'Foaia 1', minRow: 1, maxRow: 3, minCol: 1, maxCol: 1 },
      },
      {
        nameRef: { sheet: 'Foaia 1', minRow: 0, maxRow: 0, minCol: 2, maxCol: 2 },
        valuesRef: { sheet: 'Foaia 1', minRow: 1, maxRow: 3, minCol: 2, maxCol: 2 },
      },
    ],
  };

  it('shifts chart refs and anchor on row insert, drops deleted series, and drops empty charts', () => {
    const sheet: SheetTabData = { id: 's1', name: 'Foaia 1', cells: {}, charts: [baseChart] };

    // Insert 2 rows at row 0
    const afterIns = applyStructureChangeToWorkbook([sheet], 0, {
      axis: 'row',
      kind: 'insert',
      index: 0,
      count: 2,
    });
    const chIns = afterIns[0].charts?.[0];
    expect(chIns?.anchor).toEqual({ row: 2, col: 4 });
    expect(chIns?.categoriesRef?.minRow).toBe(3);
    expect(chIns?.categoriesRef?.maxRow).toBe(5);
    expect(chIns?.series[0].valuesRef.minRow).toBe(3);

    // Delete column 1 (first series) -> only second series remains, shifted to col 1
    const afterDelCol = applyStructureChangeToWorkbook([sheet], 0, {
      axis: 'col',
      kind: 'delete',
      index: 1,
      count: 1,
    });
    expect(afterDelCol[0].charts).toHaveLength(1);
    expect(afterDelCol[0].charts?.[0].series).toHaveLength(1);
    expect(afterDelCol[0].charts?.[0].series[0].valuesRef.minCol).toBe(1);

    // Delete columns 1..2 (both series) -> chart is removed
    const afterDelAll = applyStructureChangeToWorkbook([sheet], 0, {
      axis: 'col',
      kind: 'delete',
      index: 1,
      count: 2,
    });
    expect(afterDelAll[0].charts).toHaveLength(0);
  });

  it('updates sheet names on rename and drops broken series on sheet delete', () => {
    const renamed = renameSheetInCharts([baseChart], 'Foaia 1', 'Buget 2026');
    expect(renamed?.[0].categoriesRef?.sheet).toBe('Buget 2026');
    expect(renamed?.[0].series[0].valuesRef.sheet).toBe('Buget 2026');

    const broken = breakSheetReferencesInCharts([baseChart], 'Foaia 1');
    expect(broken).toHaveLength(0);
  });
});

describe('sheet-charts: scări, stivuire, puncte XY (V094 D3)', () => {
  it('gives round ticks that include zero for columns, also with negative values', () => {
    expect(niceScale([3, 7, 9], true).ticks).toEqual([0, 2, 4, 6, 8, 10]);
    expect(niceScale([-30, 80], true).ticks).toEqual([-50, -25, 0, 25, 50, 75, 100]);
    expect(niceScale([0, 0], true).ticks).toEqual([0, 0.2, 0.4, 0.6, 0.8, 1]);
    expect(niceScale([0.001, 0.004], true).ticks).toEqual([0, 0.001, 0.002, 0.003, 0.004]);
  });

  it('leaves zero out of a line axis only when the values sit far from it', () => {
    expect(niceScale([1000, 1010, 1020], false).min).toBe(1000);
    expect(niceScale([2, 9], false).min).toBe(0);
    expect(niceScale([1000, 1010], true).min).toBe(0);
  });

  it('wraps a long label on up to three rows at spaces, or gives up', () => {
    expect(wrapLabel('Utilități', 16)).toEqual(['Utilități']);
    expect(wrapLabel('Alimentație și restaurante', 16)).toEqual(['Alimentație și', 'restaurante']);
    expect(wrapLabel('Electrocasnice', 8)).toBeNull();
    expect(wrapLabel('Alimentație și restaurante', 13)).toEqual(['Alimentație', 'și', 'restaurante']);
    expect(wrapLabel('unu doi trei patru cinci sase', 8)).toBeNull();
  });

  it('formats ticks with a decimal comma and does not round 12500 to 13k', () => {
    expect(formatAxisTick(0.25, 0.25)).toBe('0,25');
    expect(formatAxisTick(12500, 2500)).toBe('12500');
    expect(formatAxisTick(20000, 5000)).toBe('20k');
  });

  it('stacks positives and negatives separately, and scales to 100%', () => {
    const series = [
      { name: 'A', values: [3, -2, 0, null] },
      { name: 'B', values: [1, 6, 0, 5] },
    ];
    const plain = stackSeries(series, 4, false);
    expect(plain[1][0]).toEqual({ from: 3, to: 4, value: 1 });
    expect(plain[0][1]).toEqual({ from: 0, to: -2, value: -2 });
    expect(plain[1][1]).toEqual({ from: 0, to: 6, value: 6 });
    expect(plain[0][3]).toBeNull();

    // Un negativ după un pozitiv coboară de la zero; negativele se adună între ele.
    const mixed = stackSeries(
      [3, -2, -4].map((v) => ({ name: String(v), values: [v] })),
      1,
      false,
    );
    expect(mixed.map((s) => [s[0]!.from, s[0]!.to])).toEqual([[0, 3], [0, -2], [-2, -6]]);

    const percent = stackSeries(series, 4, true);
    expect(percent[0][0]).toEqual({ from: 0, to: 75, value: 3 });
    expect(percent[1][0]).toEqual({ from: 75, to: 100, value: 1 });
    expect(percent[0][1]).toEqual({ from: 0, to: -25, value: -2 });
    expect(percent[1][1]).toEqual({ from: 0, to: 75, value: 6 });
    // Total zero: nimic de desenat, fără împărțire la zero.
    expect([percent[0][2], percent[1][2]]).toEqual([null, null]);
  });

  it('takes numeric X values for scatter and falls back to 1, 2, 3 when one is text', () => {
    const resolve = (rows: (string | number | null)[][]) => {
      const sheet = makeSheet('X', rows);
      const map = evaluateWorkbookSheet([sheet], 0);
      const spec = specForKind(
        buildChartSpecFromRange(sheet, map, { minRow: 0, maxRow: rows.length - 1, minCol: 0, maxCol: 1 }),
        'scatter',
      );
      return resolveChartData(spec, [sheet], () => map);
    };
    const numeric = resolve([['Timp', 'Temp'], [1.5, 10], [4, 12], [null, 13]]);
    expect(numeric.series.map((s) => s.name)).toEqual(['Temp']);
    expect(numeric.xValues).toEqual([1.5, 4, null]);
    expect(numeric.categories).toEqual(['1,5', '4', '3']);

    const text = resolve([['Luna', 'Temp'], ['Ian', 10], [7, 12]]);
    expect(text.xValues).toEqual([1, 2]);
  });

  it('keeps the columns layout for charts saved before the new options', () => {
    expect(effectiveLegend('bar', undefined, 1)).toBe('none');
    expect(effectiveLegend('bar', undefined, 2)).toBe('top');
    expect(effectiveLegend('pie', undefined, 1)).toBe('right');
    expect(effectiveShowValues('bar', undefined, 7, 2)).toBe(true);
    expect(effectiveShowValues('line', undefined, 8, 2)).toBe(false);
    expect(effectiveShowValues('pie', undefined, 2, 1)).toBe(false);
    expect(effectiveShowValues('bar', false, 2, 1)).toBe(false);
  });
});
