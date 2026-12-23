import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import type { CfRule } from '../../src/shared/sheet-extras';
import { readSheetExtras } from '../../src/main/sheet-extras';
import { parseRanges } from '../../src/main/sheet-extras-rules';
import { createCfEvaluator } from '../../src/renderer/modules/sheets/sheet-cf';
import { moveArea, moveDrawing } from '../../src/renderer/modules/sheets/sheet-extras-move';
import { builtInLook, tableCellStyle } from '../../src/renderer/modules/sheets/sheet-table-styles';
import { createWorkbookEvaluator, excelSerialOfDate } from '../../src/renderer/modules/sheets/sheets-engine';
import { sheetExtrasXlsx } from '../fixtures/sheet-extras-fixture';

/** Coloana A primește valorile date; regulile se aplică pe A1:An. */
function run(values: (number | string)[], rules: Partial<CfRule>[], today?: Date) {
  const cells = Object.fromEntries(values.map((v, i) => [`${i},0`, { raw: String(v) }]));
  const evaluator = createWorkbookEvaluator([{ id: 's', name: 'S', cells }]);
  const at = createCfEvaluator(
    rules.map((r, i) => ({ ranges: parseRanges(`A1:A${values.length}`), type: '', priority: i + 1, formulas: [], ...r })),
    { cells, values: evaluator(0), formula: (raw, pos) => evaluator.formula(0, raw, pos), today },
  );
  return values.map((_, row) => at(row, 0));
}
const red = { fill: '#ff0000' };
const hits = (out: ReturnType<typeof run>) => out.map((c) => (c?.fill ? 1 : 0));

describe('formatare condiționată', () => {
  it('cellIs: operatori, text mai mare ca numerele, celula goală ca zero', () => {
    const rule = (operator: string, formulas: string[]) => ({ type: 'cellIs', operator, formulas, style: red });
    expect(hits(run([1, 5, 'x', ''], [rule('greaterThan', ['4'])]))).toEqual([0, 1, 1, 0]);
    expect(hits(run([1, 5, ''], [rule('lessThan', ['4'])]))).toEqual([1, 0, 1]);
    expect(hits(run([1, 5, 9], [rule('between', ['9', '5'])]))).toEqual([0, 1, 1]);
    expect(hits(run([1, 5, 9], [rule('notEqual', ['$A$2'])]))).toEqual([1, 0, 1]);
  });

  it('expression: referințe relative la prima celulă, funcții de regulă, necunoscutele nu se aplică', () => {
    const rule = (formula: string) => ({ type: 'expression', formulas: [formula], style: red });
    expect(hits(run([1, 2, 3], [rule('A1>1')]))).toEqual([0, 1, 1]);
    expect(hits(run([1, 2, 3], [rule('MOD(ROW(),2)=1')]))).toEqual([1, 0, 1]);
    expect(hits(run(['abc', 'x', ''], [rule('NOT(ISERROR(SEARCH("B",A1)))')]))).toEqual([1, 0, 0]);
    expect(hits(run(['', 'x'], [rule('ISBLANK(A1)')]))).toEqual([1, 0]);
    expect(hits(run([1], [rule('IFERROR(NECUNOSCUT(A1),TRUE)')]))).toEqual([0]);
  });

  it('priority și stopIfTrue', () => {
    const rules = [
      { type: 'cellIs', operator: 'greaterThan', formulas: ['1'], style: { fill: '#111111' }, stopIfTrue: true },
      { type: 'cellIs', operator: 'greaterThan', formulas: ['0'], style: { fill: '#222222', bold: true } },
    ];
    const [a, b] = run([1, 2], rules);
    expect(a).toEqual({ fill: '#222222', bold: true });
    expect(b).toEqual({ fill: '#111111' });
  });

  it('top10, aboveAverage, dubluri, text și perioade', () => {
    expect(hits(run([5, 1, 9, 7], [{ type: 'top10', rank: 2, style: red }]))).toEqual([0, 0, 1, 1]);
    expect(hits(run([5, 1, 9, 7], [{ type: 'top10', rank: 25, percent: true, bottom: true, style: red }]))).toEqual([0, 1, 0, 0]);
    expect(hits(run([1, 2, 9], [{ type: 'aboveAverage', style: red }]))).toEqual([0, 0, 1]);
    expect(hits(run(['a', 'b', 'A'], [{ type: 'duplicateValues', style: red }]))).toEqual([1, 0, 1]);
    expect(hits(run(['a', 'b', 'A'], [{ type: 'uniqueValues', style: red }]))).toEqual([0, 1, 0]);
    expect(hits(run(['Grâu', 'orz'], [{ type: 'beginsWith', text: 'gr', style: red }]))).toEqual([1, 0]);
    const today = new Date(2026, 11, 23);
    const n = excelSerialOfDate(today);
    expect(hits(run([n, n - 1, n - 40], [{ type: 'timePeriod', timePeriod: 'yesterday', style: red }], today))).toEqual([0, 1, 0]);
    expect(hits(run([n, n - 40], [{ type: 'timePeriod', timePeriod: 'thisMonth', style: red }], today))).toEqual([1, 0]);
  });

  it('scară de culori, bară de date cu negative, pictograme inversate', () => {
    const scale = run([0, 50, 100], [{ type: 'colorScale', colorScale: { values: [{ type: 'min' }, { type: 'max' }], colors: ['#000000', '#ffffff'] } }]);
    expect(scale.map((c) => c?.fill)).toEqual(['#000000', '#808080', '#ffffff']);
    const bars = run([-50, 0, 50], [{
      type: 'dataBar',
      dataBar: { min: { type: 'autoMin' }, max: { type: 'autoMax' }, color: '#0000ff', negativeColor: '#ff0000', showValue: false, minLength: 0, maxLength: 100, gradient: false, axisPosition: 'automatic', extended: true },
    }]);
    expect(bars[0]?.bar).toMatchObject({ from: 0, width: 50, axis: 50, color: '#ff0000' });
    expect(bars[2]?.bar).toMatchObject({ from: 50, width: 50, color: '#0000ff' });
    expect(bars[2]?.hideValue).toBe(true);
    const icons = run([1, 2, 3], [{
      type: 'iconSet',
      iconSet: { set: '3Arrows', values: [{ type: 'percent', val: '0' }, { type: 'percent', val: '33' }, { type: 'percent', val: '67' }], showValue: true, reverse: true },
    }]);
    expect(icons.map((c) => c?.icon?.index)).toEqual([2, 1, 0]);
  });
});

describe('mutarea la inserări și ștergeri', () => {
  it('zonele se extind și se micșorează ca în Excel', () => {
    const area = { minRow: 1, maxRow: 4, minCol: 0, maxCol: 0 };
    expect(moveArea(area, [{ axis: 'row', kind: 'insert', index: 1, count: 2 }])).toMatchObject({ minRow: 3, maxRow: 6 });
    expect(moveArea(area, [{ axis: 'row', kind: 'insert', index: 3, count: 1 }])).toMatchObject({ minRow: 1, maxRow: 5 });
    expect(moveArea(area, [{ axis: 'row', kind: 'delete', index: 0, count: 9 }])).toBeNull();
  });

  it('editAs hotărăște ce se mișcă', () => {
    const anchor = { from: { row: 2, col: 0, rowOff: 0, colOff: 0 }, to: { row: 4, col: 2, rowOff: 0, colOff: 0 }, width: 10, height: 10 };
    const ops = [{ axis: 'row' as const, kind: 'insert' as const, index: 3, count: 2 }];
    const move = (editAs: 'twoCell' | 'oneCell' | 'absolute', index = 3) =>
      moveDrawing({ id: 'd', parts: [], anchor: { ...anchor, editAs } }, [{ ...ops[0], index }]).anchor;
    expect(move('twoCell')).toMatchObject({ from: { row: 2 }, to: { row: 6 } });
    expect(move('oneCell')).toMatchObject({ from: { row: 2 }, to: { row: 4 } });
    expect(move('oneCell', 0)).toMatchObject({ from: { row: 4 }, to: { row: 6 } });
    expect(move('absolute', 0)).toMatchObject({ from: { row: 2 } });
  });
});

it('stilul Medium 2: antet plin, dungi alternate, contur', () => {
  const theme = ['#ffffff', '#000000', '#eeece1', '#1f497d', '#4f81bd', '#c0504d', '#9bbb59', '#8064a2', '#4bacc6', '#f79646'];
  const table = { range: { minRow: 0, maxRow: 3, minCol: 0, maxCol: 1 }, headerRows: 1, totalsRows: 0, firstColumn: false, lastColumn: false, rowStripes: true, columnStripes: false };
  const look = builtInLook('TableStyleMedium2', theme)!;
  expect(tableCellStyle(table, look, 0, 0)).toMatchObject({ fill: '#4f81bd', color: '#ffffff', bold: true });
  expect(tableCellStyle(table, look, 1, 0).fill).toBe('#dce6f2');
  expect(tableCellStyle(table, look, 2, 0).fill).toBeUndefined();
  expect(tableCellStyle(table, look, 3, 1).borders?.right).toBeTruthy();
});

it('readSheetExtras: imagine decupată, casetă, reguli și tabel', async () => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-extras-'));
  try {
    const file = path.join(dir, 'a.xlsx');
    await fs.writeFile(file, await sheetExtrasXlsx());
    const extras = await readSheetExtras(file);
    const sheet = extras.sheets['sheet-1'];
    expect(sheet.rules.map((r) => r.type)).toEqual(['cellIs', 'expression', 'dataBar', 'iconSet']);
    expect(sheet.rules[0].style).toEqual({ bold: true, color: '#9c0006', fill: '#ffc7ce' });
    expect(sheet.tables[0]).toMatchObject({ styleName: 'TableStyleMedium2', rowStripes: true, range: { maxRow: 4, maxCol: 5 } });
    expect(sheet.drawings[0].anchor).toMatchObject({ editAs: 'twoCell', width: 128, height: 80 });
    expect(sheet.drawings[0].parts[0].crop).toMatchObject({ right: 0.5 });
    expect(sheet.drawings[1].parts[0].shape?.paragraphs[0].runs[0].text).toBe('Notă din fișier');
    expect(extras.media['xl/media/image1.png'].mime).toBe('image/png');
  } finally {
    await fs.rm(dir, { recursive: true, force: true });
  }
});
