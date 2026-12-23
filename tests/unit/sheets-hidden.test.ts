import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { SheetCellData, SheetSpan, SheetTabData } from '../../src/shared/types';
import { readSheetExtras } from '../../src/main/sheet-extras';
import {
  addSpan,
  adoptHidden,
  clipSpans,
  hiddenLength,
  hideLines,
  inSpans,
  linesToShow,
  nearestVisible,
  removeSpan,
  showLines,
  stepVisible,
  visibleLines,
  withFilter,
} from '../../src/renderer/modules/sheets/sheet-hidden';
import {
  applyStructureChangeToWorkbook,
  createWorkbookEvaluator,
  findDataEdge,
} from '../../src/renderer/modules/sheets/sheets-engine';
import { applyBorders, patchCellStyle } from '../../src/renderer/modules/sheets/sheet-table-format';
import { stringifyWorkbook } from '../../src/renderer/modules/sheets/sheet-cells';
import { resolveChartData } from '../../src/renderer/modules/sheets/sheet-charts';
import { placeDrawing } from '../../src/renderer/modules/sheets/SheetDecorations';

const LAST_ROW = 1_048_575;
const cellsOf = (rows: (string | number | null)[][]): Record<string, SheetCellData> =>
  Object.fromEntries(
    rows.flatMap((row, r) => row.flatMap((raw, c) => (raw === null ? [] : [[`${r},${c}`, { raw: String(raw) }]]))),
  );
const sheet = (extra: Partial<SheetTabData> = {}): SheetTabData => ({ id: 's1', name: 'Foaia 1', cells: {}, ...extra });

describe('intervalele de rânduri și coloane ascunse', () => {
  it('se unesc, se taie și se caută la fel ca o mulțime de numere', () => {
    let seed = 7;
    const rnd = (n: number) => (seed = (seed * 1103515245 + 12345) % 2147483648) % n;
    let spans: SheetSpan[] = [];
    const truth = new Set<number>();
    for (let i = 0; i < 400; i++) {
      const from = rnd(60);
      const to = from + rnd(6);
      const add = rnd(2) === 0;
      spans = add ? addSpan(spans, from, to) : removeSpan(spans, from, to);
      for (let at = from; at <= to; at++) {
        if (add) truth.add(at);
        else truth.delete(at);
      }
      for (let at = 0; at < 70; at++) expect(inSpans(spans, at)).toBe(truth.has(at));
      for (let k = 1; k < spans.length; k++) expect(spans[k][0]).toBeGreaterThan(spans[k - 1][1] + 1);
      const seen = visibleLines(spans, 40) ?? Array.from({ length: 40 }, (_, at) => at);
      expect(seen).toEqual(Array.from({ length: 40 }, (_, at) => at).filter((at) => !truth.has(at)));
    }
    expect(clipSpans([[2, 4], [8, 9]], 4, 8)).toEqual([[4, 4], [8, 8]]);
  });

  it('nu lasă totul ascuns și găsește ce se afișează, inclusiv rândul 1 și capătul foii', () => {
    expect(hideLines(sheet(), 'col', 0, 51, 52)).toBeNull();
    expect(hideLines(sheet({ hiddenCols: [[1, 51]] }), 'col', 0, 0, 52)).toBeNull();
    const hidden = hideLines(sheet(), 'row', 0, 2, 2000)!;
    expect(hidden.hiddenRows).toEqual([[0, 2]]);
    expect(linesToShow(hidden, 'row', 3, 3, 2000)).toEqual([0, 2]);
    expect(linesToShow(hidden, 'row', 4, 4, 2000)).toBeNull();
    expect(linesToShow(sheet({ hiddenRows: [[3, 5]] }), 'row', 2, 6, 2000)).toEqual([2, 6]);
    const tail = sheet({ hiddenRows: [[20, LAST_ROW]] });
    expect(linesToShow(tail, 'row', 19, 19, 2000)).toEqual([20, LAST_ROW]);
    expect(linesToShow(tail, 'row', 0, 1999, 2000)).toEqual([0, LAST_ROW]);
    // Afișate de om: lista rămâne, goală, ca salvarea să le afișeze și în fișier.
    expect(showLines(hidden, 'row', 0, 9).hiddenRows).toEqual([]);
  });

  it('săgețile sar peste ce e ascuns, iar la margine rămân pe loc', () => {
    const isHidden = (at: number) => at === 0 || (at >= 3 && at <= 5) || at >= 9;
    expect(stepVisible(isHidden, 2, 1, 12)).toBe(6);
    expect(stepVisible(isHidden, 6, -1, 12)).toBe(2);
    expect(stepVisible(isHidden, 1, -1, 12)).toBe(1);
    expect(stepVisible(isHidden, 8, 1, 12)).toBe(8);
    expect(nearestVisible(isHidden, 0, 1, 12)).toBe(1);
    expect(nearestVisible(isHidden, 11, -1, 12)).toBe(8);
  });

  it('Ctrl+săgeată trece peste rândurile ascunse ca și cum n-ar fi', () => {
    const cells = cellsOf([[1], [1], [null], [1], [1], [null], [1]]);
    const edge = (hidden: number[]) =>
      findDataEdge(cells, 0, 0, 1, 0, 100, 10, (r) => hidden.includes(r)).row;
    expect(edge([])).toBe(1);
    // Golul ascuns nu mai desparte blocurile.
    expect(edge([2])).toBe(4);
    expect(edge([1, 2, 3, 4])).toBe(6);
    expect(edge([1, 2, 3, 4, 5])).toBe(6);
  });

  it('filtrul din aplicație se adaugă peste ce e ascuns', () => {
    expect(withFilter([[1, 1], [8, LAST_ROW]], [0, 1, 3, 4, 7, 8, 9], 10)).toEqual([[1, 2], [5, 6], [8, LAST_ROW]]);
    expect(withFilter(undefined, [0, 2], 3)).toEqual([[1, 1]]);
  });

  it('formatarea sare peste rândurile filtrate', () => {
    const area = { minRow: 0, maxRow: 2, minCol: 0, maxCol: 0 };
    const skip = (r: number) => r === 1;
    expect(Object.keys(patchCellStyle({}, area, { bold: true }, skip))).toEqual(['0,0', '2,0']);
    expect(Object.keys(applyBorders({}, area, 'all', skip))).toEqual(['0,0', '2,0']);
  });

  it('o copie de recuperare veche ia ascunsele din fișierul ei; una nouă le are pe ale ei', () => {
    const original = { title: '', sheets: [sheet({ hiddenRows: [[4, 5]], hiddenCols: [[1, 1]] })] };
    const op = { axis: 'row' as const, kind: 'insert' as const, index: 0, count: 2 };
    const adopted = adoptHidden({ title: '', sheets: [sheet({ structureOps: [op] })] }, original);
    expect(adopted.sheets[0]).toMatchObject({ hiddenRows: [[6, 7]], hiddenCols: [[1, 1]] });
    const shown = { title: '', sheets: [sheet({ hiddenRows: [], hiddenCols: [] })] };
    expect(adoptHidden(shown, original)).toBe(shown);
  });

  it('copia de recuperare păstrează și lista goală', async () => {
    const cells = cellsOf(Array.from({ length: 30 }, (_, i) => [i]));
    const book = { title: 'T', sheets: [sheet({ cells, hiddenRows: [], hiddenCols: [[2, 3]] })] };
    expect(JSON.parse(await stringifyWorkbook(book, 10))).toEqual(book);
  });
});

describe('inserări și ștergeri cu rânduri ascunse (ca în Excel)', () => {
  const after = (spans: SheetSpan[], kind: 'insert' | 'delete', index: number, count: number) =>
    applyStructureChangeToWorkbook([sheet({ hiddenRows: spans })], 0, { axis: 'row', kind, index, count })[0].hiddenRows;

  it('intervalele se mută, se rup la inserare și se strâng la ștergere', () => {
    expect(after([[3, 5]], 'insert', 3, 2)).toEqual([[5, 7]]);
    expect(after([[3, 5]], 'insert', 6, 1)).toEqual([[3, 5]]);
    // Rândul inserat în mijloc e vizibil.
    expect(after([[3, 5]], 'insert', 4, 1)).toEqual([[3, 3], [5, 6]]);
    expect(after([[3, 5]], 'delete', 0, 2)).toEqual([[1, 3]]);
    expect(after([[3, 5], [8, 9]], 'delete', 4, 4)).toEqual([[3, 5]]);
    expect(after([[3, 5]], 'delete', 2, 6)).toEqual([]);
  });

  it('partea ascunsă până la capătul foii rămâne până la capăt', () => {
    expect(after([[20, LAST_ROW]], 'insert', 5, 2)).toEqual([[22, LAST_ROW]]);
    expect(after([[20, LAST_ROW]], 'insert', 25, 2)).toEqual([[20, LAST_ROW]]);
    expect(after([[20, LAST_ROW]], 'delete', 0, 3)).toEqual([[17, LAST_ROW]]);
  });

  it('coloanele se mută la fel, fără să atingă rândurile', () => {
    const [moved] = applyStructureChangeToWorkbook(
      [sheet({ hiddenRows: [[1, 1]], hiddenCols: [[2, 3]], filterRows: [[1, 9]] })],
      0,
      { axis: 'col', kind: 'insert', index: 1, count: 1 },
    );
    expect(moved).toMatchObject({ hiddenRows: [[1, 1]], hiddenCols: [[3, 4]], filterRows: [[1, 9]] });
  });
});

/** Valorile sunt cele calculate de Excel (COM) pe aceleași celule, cu rândurile 3, 6 și 10 ascunse. */
describe('SUBTOTAL și AGGREGATE', () => {
  const B = [null, 3, 7, 7, null, 'text', 2.5, 'TRUE', 10, -4, 6];
  const C = [
    null, '=1/0', 5, '=SUBTOTAL(9,B2:B3)', '=SUBTOTAL(9,B2:B3)+1', '=1+_xlfn.AGGREGATE(9,0,B2:B3)', 8,
    '=IF(TRUE,SUBTOTAL(9,B2:B3),0)', '="SUBTOTAL("', 9, '=SUM(B2:B3)',
  ];
  const hidden: SheetSpan[] = [[2, 2], [5, 5], [9, 9]];
  const evaluate = (formulas: string[], extra: Partial<SheetTabData>) => {
    const cells = cellsOf(B.map((b, i) => [`x${i + 1}`, b, C[i]]));
    formulas.forEach((f, i) => (cells[`${i + 20},7`] = { raw: f }));
    const values = createWorkbookEvaluator([sheet({ cells, ...extra })])(0);
    return formulas.map((_, i) => values[`${i + 20},7`]);
  };
  const close = (got: unknown[], want: (number | string)[], names: string[]) =>
    want.forEach((w, i) => {
      if (typeof w === 'number') expect(got[i], names[i]).toBeCloseTo(w, 9);
      else expect(got[i], names[i]).toBe(w);
    });

  it('funcțiile 1–11 numără și ce e ascuns de mână; 101–111 doar ce se vede', () => {
    const all = Array.from({ length: 11 }, (_, i) => `=SUBTOTAL(${i + 1},B2:B11)`);
    const seen = all.map((f) => f.replace('(', '(10').replace('1010', '110').replace('1011', '111'));
    const whole = [4.5, 7, 9, 10, -4, -88200, 4.536885862938733, 4.200340122282616, 31.5, 20.583333333333332, 17.642857142857142];
    const visible = [5.7, 5, 6, 10, 2.5, 3150, 3.07408522978788, 2.749545416973504, 28.5, 9.450000000000003, 7.56];
    close(evaluate(all, { hiddenRows: hidden }), whole, all);
    close(evaluate(seen, { hiddenRows: hidden }), visible, seen);
    // Cu un filtru activ în foaie, și 1–11 sar peste tot ce e ascuns.
    close(evaluate(all, { hiddenRows: hidden, filterRows: [[1, 10]] }), visible, all);
  });

  it('AGGREGATE: cele 19 funcții, cu și fără rândurile ascunse', () => {
    const k: Record<number, string> = { 14: ',2', 15: ',2', 16: ',0.3', 17: ',1', 18: ',0.3', 19: ',1' };
    const of = (option: number) =>
      Array.from({ length: 19 }, (_, i) => `=_xlfn.AGGREGATE(${i + 1},${option},B2:B11${k[i + 1] ?? ''})`);
    const seen = [
      5.7, 5, 6, 10, 2.5, 3150, 3.07408522978788, 2.749545416973504, 28.5, 9.450000000000003, 7.56, 6, '#N/A', 7, 3,
      3.6, 3, 2.9, 2.75,
    ];
    const whole = [
      4.5, 7, 9, 10, -4, -88200, 4.536885862938733, 4.200340122282616, 31.5, 20.583333333333332, 17.642857142857142, 6,
      7, 7, 2.5, 2.9, 2.75, 2.7, 2.5,
    ];
    close(evaluate(of(5), { hiddenRows: hidden }), seen, of(5));
    // Opțiunile pare numără rândurile ascunse chiar și cu un filtru activ.
    close(evaluate(of(0), { hiddenRows: hidden, filterRows: [[1, 10]] }), whole, of(0));
  });

  it('opțiunile: erori, subtotaluri imbricate și argumente greșite', () => {
    const cases: [string, number | string][] = [
      ['=AGGREGATE(9,0,C2:C11)', '#DIV/0!'],
      ['=AGGREGATE(9,2,C2:C11)', 32],
      ['=AGGREGATE(9,3,C2:C11)', 18],
      ['=AGGREGATE(9,6,C2:C11)', 74],
      ['=AGGREGATE(9,7,C2:C11)', 49],
      ['=AGGREGATE(9,4,C3:C11)', 74],
      ['=SUBTOTAL(9,C3:C11)', 32],
      ['=SUBTOTAL(109,C3:C11)', 18],
      ['=SUBTOTAL(9,C2:C11)', '#DIV/0!'],
      ['=SUBTOTAL(9,B2:B11,C3,C10)', 45.5],
      ['=SUBTOTAL(12,B2:B3)', '#VALUE!'],
      ['=AGGREGATE(9,8,B2:B3)', '#VALUE!'],
      ['=AGGREGATE(9,,B2:B11)', 31.5],
      ['=SUBTOTAL(1,E2:E5)', '#DIV/0!'],
      ['=SUBTOTAL(4,E2:E5)', 0],
      ['=AGGREGATE(14,0,B2:B4,9)', '#NUM!'],
      ['=SUBTOTAL(103,B2:B11)*2', 12],
    ];
    const formulas = cases.map(([f]) => f);
    close(evaluate(formulas, { hiddenRows: hidden }), cases.map(([, v]) => v), formulas);
  });

  it('o eroare calculată nu e înlocuită cu rezultatul vechi din fișier', () => {
    const cells = { '0,0': { raw: '=_xlfn.AGGREGATE(1,5,B1:B3)', value: 12 }, '0,2': { raw: '=_xlfn.AGGREGATE(14,6,B1:B3/1,1)', value: 5 } };
    const values = createWorkbookEvaluator([sheet({ cells })])(0);
    expect(values['0,0']).toBe('#DIV/0!');
    // Calculul pe matrice nu îl știm: rămâne ce a calculat Excel.
    expect(values['0,2']).toBe(5);
  });

  it('la ascundere se recalculează doar formulele care depind de ea', () => {
    const data = sheet({ id: 'd', name: 'Date', cells: cellsOf([[1], [2], [4]]) });
    const other = sheet({
      id: 'r',
      name: 'Rez',
      cells: cellsOf([['=SUBTOTAL(109,Date!A1:A3)', '=A1*10', '=SUM(Date!A1:A3)', '=SUBTOTAL(109,A9:A10)']]),
    });
    const first = createWorkbookEvaluator([data, other]);
    const before = first(1);
    expect([before['0,0'], before['0,1'], before['0,2']]).toEqual([7, 70, 7]);
    const next = first.next([{ ...data, hiddenRows: [[1, 1]] }, other]);
    expect(next(1)).toMatchObject({ '0,0': 5, '0,1': 50, '0,2': 7, '0,3': 0 });
    expect(next.next([{ ...data, hiddenRows: [] }, other])(1)).toMatchObject({ '0,0': 7, '0,1': 70 });
    expect(next.hasSubtotals()).toBe(true);
    expect(createWorkbookEvaluator([data]).hasSubtotals()).toBe(false);
  });

  it('calculul pas cu pas dă la fel ca unul de la zero, cu ascunderi și filtre la întâmplare', () => {
    let seed = 11;
    const rnd = (n: number) => (seed = (seed * 1103515245 + 12345) % 2147483648) % n;
    const cells = cellsOf(
      Array.from({ length: 20 }, (_, r) => [
        rnd(50), r % 5 === 4 ? `=SUBTOTAL(${rnd(2) ? 9 : 109},A${r - 3}:A${r})` : rnd(9),
        `=AGGREGATE(${1 + rnd(9)},${rnd(8)},B1:B${r + 1})`, `=SUM(C1:C${r + 1})`,
      ]),
    );
    let current = [sheet({ cells }), sheet({ id: 's2', name: 'B', cells: cellsOf([["=SUBTOTAL(109,'Foaia 1'!C1:D20)"]]) })];
    let evaluator = createWorkbookEvaluator(current);
    for (let i = 0; i < 60; i++) {
      const [a, b] = current;
      const at = rnd(20);
      const change: Partial<SheetTabData> =
        i % 4 === 3
          ? { cells: { ...a.cells, [`${at},0`]: { raw: String(rnd(90)) } } }
          : i % 7 === 5
            ? { filterRows: a.filterRows ? undefined : [[1, 19]] }
            : { hiddenRows: rnd(2) ? addSpan(a.hiddenRows, at, at + rnd(3)) : removeSpan(a.hiddenRows, at, at + rnd(5)) };
      current = [{ ...a, ...change }, b];
      evaluator = evaluator.next(current);
      const fresh = createWorkbookEvaluator(current);
      expect(evaluator(0)).toEqual(fresh(0));
      expect(evaluator(1)).toEqual(fresh(1));
    }
  });
});

describe('grafice și imagini peste rânduri ascunse', () => {
  const cells = cellsOf([['Luna', 'Vânzări', 'Cost', 'Alt'], ['L2', 20, 2, 6], ['L3', 30, 3, 9], ['L4', 40, 4, 12]]);
  const col = (c: number, from = 1, to = 3) => ({ sheet: 'Foaia 1', minRow: from, maxRow: to, minCol: c, maxCol: c });
  const chart = {
    categoriesRef: col(0),
    series: [1, 2, 3].map((c) => ({ nameRef: col(c, 0, 0), valuesRef: col(c) })),
  };
  const read = (extra: Partial<SheetTabData>, plotHidden?: boolean) => {
    const sheets = [sheet({ cells, ...extra })];
    return resolveChartData({ ...chart, plotHidden }, sheets, createWorkbookEvaluator(sheets));
  };

  it('datele ascunse nu se desenează; o serie ascunsă cu totul dispare, iar restul își țin culoarea', () => {
    const all = read({});
    expect(all.series.every((s) => s.color === undefined)).toBe(true);
    const some = read({ hiddenRows: [[0, 0], [2, 2]], hiddenCols: [[2, 2]] });
    expect(some.categories).toEqual(['L2', 'L4']);
    expect(some.series.map((s) => [s.name, s.values])).toEqual([['Vânzări', [20, 40]], ['Alt', [6, 12]]]);
    expect(some.series[1].color).toBeTruthy();
    expect(some.series[1].color).not.toBe(some.series[0].color);
    expect(read({ hiddenCols: [[0, 0]] }).categories).toEqual(['1', '2', '3']);
    expect(read({ hiddenRows: [[1, 3]] }).series).toEqual([]);
    expect(read({ hiddenRows: [[2, 2]], hiddenCols: [[2, 2]] }, true)).toEqual(all);
  });

  it('lungimea pierdută sub un obiect e cea a liniilor ascunse', () => {
    expect(hiddenLength(1, 50, [[2, 3]], () => 20)).toBe(30);
    expect(hiddenLength(2, 50, [[0, 1]], () => 20)).toBe(0);
    expect(hiddenLength(0, 50, [[0, 9]], () => 20)).toBe(50);
  });

  it('imaginea se micșorează, reapare și când era ascunsă de tot la deschidere', async () => {
    const zip = new JSZip();
    const rel = (id: string, type: string, target: string) =>
      `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
    const rels = (body: string) =>
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
    zip.file('_rels/.rels', rels(rel('r1', 'officeDocument', 'xl/workbook.xml')));
    zip.file('xl/workbook.xml', '<workbook xmlns:r="r"><sheets><sheet name="A" sheetId="1" r:id="r1"/></sheets></workbook>');
    zip.file('xl/_rels/workbook.xml.rels', rels(rel('r1', 'worksheet', 'worksheets/sheet1.xml')));
    zip.file(
      'xl/worksheets/sheet1.xml',
      '<worksheet xmlns:r="r"><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="10" hidden="1" customWidth="1"/><col min="4" max="4"/></cols>' +
        '<sheetData><row r="2" hidden="1"/><row r="3" ht="0" customHeight="1"/><row r="5" ht="30" hidden="1" customHeight="1"/></sheetData><drawing r:id="d1"/></worksheet>',
    );
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels(rel('d1', 'drawing', '../drawings/drawing1.xml')));
    const shape = (from: number[], to: number[]) =>
      `<xdr:twoCellAnchor><xdr:from><xdr:col>${from[0]}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${from[1]}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
      `<xdr:to><xdr:col>${to[0]}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${to[1]}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="F"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr></xdr:sp></xdr:twoCellAnchor>';
    zip.file('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="x" xmlns:a="a">${shape([0, 0], [3, 4])}${shape([1, 1], [2, 3])}</xdr:wsDr>`);
    const file = path.join(await fs.mkdtemp(path.join(os.tmpdir(), 'pf-hidden-')), 'a.xlsx');
    await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
    const open = (await readSheetExtras(file)).sheets['sheet-1'];
    await fs.rm(path.dirname(file), { recursive: true });

    expect(open.hiddenRows).toEqual([[1, 2], [4, 4]]);
    expect(open.hiddenCols).toEqual([[1, 1], [3, 3]]);
    const [big, gone] = open.drawings.map((d) => d.anchor);
    expect(big).toMatchObject({ width: 128, height: 40, full: { width: 198, height: 80 } });
    expect(gone).toMatchObject({ width: 0, height: 0, full: { width: 70, height: 40 } });

    const grid = (rows: SheetSpan[], cols: SheetSpan[]) => {
      const at = (spans: SheetSpan[], size: number) => (n: number) =>
        Array.from({ length: n }, (_, i) => (inSpans(spans, i) ? 0 : size)).reduce((a, b) => a + b, 0);
      return { left: at(cols, 100), top: at(rows, 26) };
    };
    const geo = grid(open.hiddenRows, open.hiddenCols);
    const full = grid([], []);
    const place = (anchor: typeof big, now: typeof geo) => placeDrawing(anchor, now, { anchor, geo, full });
    expect(place(big, geo)).toMatchObject({ width: 128, height: 40 });
    expect(place(big, grid([[0, 2]], open.hiddenCols))).toMatchObject({ width: 128, height: 20 });
    expect(place(gone, geo)).toMatchObject({ width: 0, height: 0 });
    expect(place(gone, full)).toMatchObject({ width: 70, height: 40 });
  });
});
