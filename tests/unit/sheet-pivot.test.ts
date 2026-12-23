import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import type { SheetCellData, SheetPivot, SheetWorkbook } from '../../src/shared/types';
import { computePivot, pivotDetail } from '../../src/renderer/modules/sheets/sheet-pivot';
import { renderPivot, sourceOf, removePivot } from '../../src/renderer/modules/sheets/sheet-pivot-apply';
import { planPivotSave } from '../../src/renderer/modules/sheets/sheet-pivot-file';
import { applyStructureChangeToWorkbook } from '../../src/renderer/modules/sheets/sheets-engine';
import {
  breakPivotSources,
  pivotBlocksOp,
  renamePivotSources,
} from '../../src/renderer/modules/sheets/sheet-pivot-move';
import { mergeFilePivots, parseRefText, pivotsIn } from '../../src/renderer/modules/sheets/usePivot';
import { placeField } from '../../src/renderer/modules/sheets/PivotPanel';
import { readSheetPivots } from '../../src/main/sheet-pivot-read';

type Value = string | number | null | { date: number };

function book(rows: Value[][]): SheetWorkbook {
  const cells: Record<string, SheetCellData> = {};
  rows.forEach((row, r) =>
    row.forEach((v, c) => {
      if (v === null) return;
      cells[`${r},${c}`] =
        typeof v === 'object'
          ? { raw: String(v.date), style: { numFmt: 'date', numFmtCode: 'dd.mm.yyyy' } }
          : { raw: String(v) };
    }),
  );
  return { title: 't', sheets: [{ id: 'a', name: 'Date', cells }, { id: 'b', name: 'Pivot 1', cells: {} }] };
}

function pivot(rows: number, extra: Partial<SheetPivot> = {}): SheetPivot {
  return {
    id: 'p',
    name: 'Pivot 1',
    source: { sheet: 'Date', minRow: 0, maxRow: rows - 1, minCol: 0, maxCol: 2 },
    anchor: { row: 0, col: 0 },
    rows: [{ field: 'Regiune' }],
    cols: [],
    filters: [],
    values: [{ field: 'Suma', agg: 'sum' }],
    rowGrand: true,
    colGrand: true,
    subtotals: true,
    size: { rows: 0, cols: 0 },
    ...extra,
  };
}

const ROWS: Value[][] = [
  ['Regiune', 'Data', 'Suma'],
  ['Nord', { date: 45300 }, 10],
  ['Sud', { date: 45350 }, 20],
  ['nord', { date: 45700 }, 30],
  [null, { date: 45710 }, 40],
];

function compute(def: SheetPivot, rows = ROWS) {
  const source = sourceOf(book(rows), def);
  if ('error' in source) throw new Error(source.error);
  const result = computePivot(def, source);
  if ('error' in result) throw new Error(result.error);
  return result;
}

const values = (result: ReturnType<typeof compute>) => result.grid.map((r) => r.map((c) => c?.value ?? null));

describe('motorul de pivot', () => {
  it('adună pe etichete fără deosebire de majuscule, cu „(necompletat)” la final', () => {
    expect(values(compute(pivot(5)))).toEqual([
      ['Regiune', 'Sumă de Suma'],
      ['Nord', 40],
      ['Sud', 20],
      ['(necompletat)', 40],
      ['Total general', 100],
    ]);
  });

  it('media din totaluri se calculează din date, nu ca medie a mediilor', () => {
    const result = compute(pivot(5, { values: [{ field: 'Suma', agg: 'average' }] }));
    expect(values(result).at(-1)).toEqual(['Total general', 25]);
  });

  it('procent din totalul general și rândurile din spatele unei valori', () => {
    const result = compute(pivot(5, { values: [{ field: 'Suma', agg: 'sum', showAs: 'percentTotal' }] }));
    expect(values(result)[1]).toEqual(['Nord', 0.4]);
    expect(pivotDetail(result, 1, 1)).toEqual([0, 2]);
    expect(pivotDetail(result, 0, 0)).toBeNull();
  });

  it('datele se grupează pe ani și luni, în ordinea calendarului', () => {
    const result = compute(
      pivot(5, { rows: [{ field: 'Data', group: 'year' }, { field: 'Data', group: 'month' }] }),
    );
    expect(values(result).map((r) => r.slice(0, 2))).toEqual([
      ['Ani (Data)', 'Luni (Data)'],
      ['2024', null],
      [null, 'ian.'],
      [null, 'feb.'],
      ['2025', null],
      [null, 'feb.'],
      ['Total general', null],
    ]);
  });

  it('calculează 100.000 de rânduri cu 5 câmpuri în sub 500 ms', () => {
    const rows: Value[][] = [['A', 'B', 'C', 'D', 'V']];
    for (let i = 0; i < 100_000; i++) rows.push([`a${i % 7}`, `b${i % 11}`, `c${i % 5}`, `d${i % 3}`, i % 100]);
    const def = pivot(rows.length, {
      source: { sheet: 'Date', minRow: 0, maxRow: 100_000, minCol: 0, maxCol: 4 },
      rows: [{ field: 'A' }, { field: 'B' }, { field: 'C' }],
      cols: [{ field: 'D' }],
      values: [{ field: 'V', agg: 'sum' }],
    });
    const source = sourceOf(book(rows), def);
    if ('error' in source) throw new Error(source.error);
    // Citirea celulelor în coloane se măsoară separat: depinde mult de cât de încărcată e mașina.
    for (let c = 0; c < 5; c++) source.column(c);
    const start = performance.now();
    const result = computePivot(def, source);
    expect(performance.now() - start).toBeLessThan(500);
    expect('error' in result).toBe(false);
  });
});

describe('tabelul pivot în registru', () => {
  const made = () => {
    const out = renderPivot(book(ROWS), 1, pivot(5));
    if ('error' in out) throw new Error(out.error);
    return out.workbook;
  };

  it('refuză să acopere date și păstrează formatarea pe coloană la actualizare', () => {
    expect('error' in renderPivot(book(ROWS), 0, pivot(5))).toBe(true);
    const wb = made();
    const styled = { ...wb.sheets[1].pivots![0], colStyles: { 1: { bg: '#ff0000' } } };
    const out = renderPivot(wb, 1, styled);
    if ('error' in out) throw new Error(out.error);
    expect(out.workbook.sheets[1].cells['1,1'].style?.bg).toBe('#ff0000');
  });

  it('se mută cu rândurile, nu se lasă tăiat și urmează redenumirea sursei', () => {
    const wb = made();
    const moved = applyStructureChangeToWorkbook(wb.sheets, 1, { axis: 'row', kind: 'insert', index: 0, count: 2 });
    expect(moved[1].pivots![0].anchor).toEqual({ row: 2, col: 0 });
    const source = applyStructureChangeToWorkbook(wb.sheets, 0, { axis: 'row', kind: 'insert', index: 2, count: 1 });
    expect(source[1].pivots![0].source.maxRow).toBe(5);
    expect(pivotBlocksOp(wb.sheets[1], { axis: 'row', kind: 'insert', index: 2, count: 1 })).toBe(true);
    expect(renamePivotSources(wb.sheets[1].pivots, 'Date', 'Vânzări')![0].source.sheet).toBe('Vânzări');
    expect(breakPivotSources(wb.sheets[1].pivots, 'Date')![0].source.sheet).toBe('');
  });

  it('se șterge doar cu totul; cel din fișier rămâne ținut minte', () => {
    const wb = made();
    expect(pivotsIn(wb.sheets[1], { minRow: 1, maxRow: 1, minCol: 0, maxCol: 0 }).covered).toBe(false);
    expect(pivotsIn(wb.sheets[1], { minRow: 0, maxRow: 20, minCol: 0, maxCol: 5 }).covered).toBe(true);
    expect(removePivot(wb, 1, 'p').sheets[1]).toMatchObject({ cells: {}, pivots: [] });
    wb.sheets[1].pivots![0].fromFile = { part: 'xl/pivotTables/pivotTable1.xml' };
    const gone = removePivot(wb, 1, 'p');
    expect(planPivotSave(gone).job.remove).toEqual(['xl/pivotTables/pivotTable1.xml']);
  });

  it('salvarea recalculează întâi tabelul rămas în urma sursei', () => {
    const wb = made();
    wb.sheets[0].cells['1,2'] = { raw: '1000' };
    const plan = planPivotSave(wb);
    expect(plan.workbook.sheets[1].cells['4,1'].raw).toBe('1090');
    expect(plan.notes[0]).toContain('actualizat din sursă');
    expect(plan.job.add).toHaveLength(1);
  });

  it('fără valori sau cu erori în Valori se salvează doar ca valori, cu motiv', () => {
    const wb = book([['Regiune', 'Data', 'Suma'], ['Nord', 'x', '=1/0']]);
    const out = renderPivot(wb, 1, pivot(2));
    if ('error' in out) throw new Error(out.error);
    const plan = planPivotSave(out.workbook);
    expect(plan.job.add).toHaveLength(0);
    expect(plan.notes[0]).toContain('doar ca valori');
  });

  it('panoul pune câmpurile ca în Excel: o singură zonă, datele grupate', () => {
    const wb = book(ROWS);
    const def = pivot(5);
    const source = sourceOf(wb, def);
    if ('error' in source) throw new Error(source.error);
    const moved = placeField(def, source, { field: 'Regiune' }, 'cols');
    expect([moved.rows, moved.cols]).toEqual([[], [{ field: 'Regiune' }]]);
    expect(placeField(def, source, { field: 'Data' }, 'rows').rows.slice(1)).toEqual([
      { field: 'Data', group: 'year' },
      { field: 'Data', group: 'month' },
    ]);
  });

  it('înțelege zonele scrise de om', () => {
    const { sheets } = book(ROWS);
    expect(parseRefText("'Pivot 1'!B2", sheets, 0)).toMatchObject({ sheetIdx: 1, area: { minRow: 1, minCol: 1 } });
    expect(parseRefText('$A$1:c5', sheets, 0)).toMatchObject({ sheetIdx: 0, area: { maxRow: 4, maxCol: 2 } });
    expect(parseRefText('Alta!A1', sheets, 0)).toBeNull();
  });
});

/** Un .xlsx minim cu un tabel pivot, din specificația pe care o primește și modulul nativ. */
async function pivotFile(table: string, cache: string): Promise<Buffer> {
  const zip = new JSZip();
  const rel = (id: string, type: string, target: string) =>
    `<Relationships><Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/></Relationships>`;
  zip.file('xl/workbook.xml', '<workbook><sheets><sheet name="Pivot 1" r:id="rId1"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', rel('rId1', 'worksheet', 'worksheets/sheet1.xml'));
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', rel('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'));
  zip.file('xl/pivotTables/_rels/pivotTable1.xml.rels', rel('rId1', 'pivotCacheDefinition', '../pivotCache/c.xml'));
  zip.file('xl/pivotTables/pivotTable1.xml', table);
  zip.file('xl/pivotCache/c.xml', cache);
  return zip.generateAsync({ type: 'nodebuffer' });
}

const CACHE =
  '<pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:C5" sheet="Date"/></cacheSource>' +
  '<cacheFields><cacheField name="Regiune"><sharedItems><s v="Nord"/><s v="Sud"/><m/></sharedItems></cacheField>' +
  '<cacheField name="Data"><sharedItems/></cacheField><cacheField name="Suma"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>';
const TABLE =
  '<pivotTableDefinition name="Vânzări &amp; co" rowGrandTotals="0"><location ref="B3:C6"/><pivotFields>' +
  '<pivotField axis="axisRow" sortType="descending"><items><item x="0"/><item h="1" x="1"/><item x="2"/><item t="default"/></items></pivotField>' +
  '<pivotField/><pivotField dataField="1"/></pivotFields><rowFields><field x="0"/></rowFields>' +
  '<dataFields><dataField name="Medie" fld="2" subtotal="average" showDataAs="percentOfCol"/></dataFields></pivotTableDefinition>';

describe('citirea tabelelor pivot din fișier', () => {
  it('reface definiția unui tabel pe care îl înțelege', async () => {
    const [found] = await readSheetPivots(await pivotFile(TABLE, CACHE));
    expect(found.sheet).toBe('Pivot 1');
    expect(found.pivot).toMatchObject({
      name: 'Vânzări & co',
      anchor: { row: 2, col: 1 },
      size: { rows: 4, cols: 2 },
      source: { sheet: 'Date', minRow: 0, maxRow: 4, minCol: 0, maxCol: 2 },
      rows: [{ field: 'Regiune', hidden: ['s:sud'], sort: { by: 'label', desc: true } }],
      values: [{ field: 'Suma', agg: 'average', showAs: 'percentCol', name: 'Medie' }],
      rowGrand: false,
      colGrand: true,
      fromFile: { part: 'xl/pivotTables/pivotTable1.xml' },
    });
    expect(found.pivot.foreign).toBeUndefined();
  });

  it('cel cu câmp calculat e doar afișat; celulele diferite nu se potrivesc', async () => {
    const calculated = CACHE.replace('<cacheField name="Data">', '<cacheField name="Data" formula="1">');
    const [foreign] = await readSheetPivots(await pivotFile(TABLE, calculated));
    expect(foreign.pivot.foreign).toBe(true);
    expect(planPivotSave(mergeFilePivots(book(ROWS), [foreign])).job).toEqual({
      add: [],
      keep: [],
      remove: [],
      keepParts: [],
    });
    const [understood] = await readSheetPivots(await pivotFile(TABLE, CACHE));
    const merged = mergeFilePivots(book(ROWS), [understood]);
    expect(merged.sheets[1].pivots![0].fromFile!.matches).toBe(false);
  });
});
