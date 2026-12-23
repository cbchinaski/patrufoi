import { describe, expect, it } from 'vitest';
import type { SheetCellData, SheetTabData } from '../../src/shared/types';
import {
  applyStructureChangeToWorkbook,
  cellKey,
  colIndexToName,
  createWorkbookEvaluator,
  type WorkbookEvaluator,
} from '../../src/renderer/modules/sheets/sheets-engine';
import { changedKeys, keysOf, patchCells } from '../../src/renderer/modules/sheets/sheet-cells';

/** Generator cu sămânță: o cădere se poate relua. */
function random(seed: number) {
  let a = seed;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function deepFreeze<T>(value: T): T {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    Object.freeze(value);
    Object.values(value).forEach(deepFreeze);
  }
  return value;
}

/** Verificarea lungă: `PF_FUZZ_SEEDS=60`. */
const SEEDS = Number(process.env.PF_FUZZ_SEEDS ?? 3);
const ROWS = 24;
const COLS = 8;
const NAMES = ['Foaia 1', 'Date', 'Rez'];

function makeRaw(rnd: () => number, allowCycles: boolean, row: number, col: number): SheetCellData {
  const int = (n: number) => Math.floor(rnd() * n);
  const pick = <T>(list: T[]) => list[int(list.length)];
  // Fără cicluri: formula citește doar mai sus în foaie sau din foi de dinainte.
  const ref = () => {
    const r = allowCycles ? int(ROWS) : int(Math.max(1, row));
    const c = int(COLS);
    return rnd() < 0.2 ? `$${colIndexToName(c)}$${r + 1}` : `${colIndexToName(c)}${r + 1}`;
  };
  const range = () => {
    const last = allowCycles ? int(ROWS) : int(Math.max(1, row));
    const first = rnd() < 0.5 ? 0 : int(last + 1);
    const [a, b] = [int(COLS), int(COLS)];
    return `${colIndexToName(a)}${first + 1}:${colIndexToName(rnd() < 0.5 ? a : b)}${last + 1}`;
  };
  const other = () => {
    const name = pick(allowCycles ? NAMES : NAMES.slice(0, 1));
    const at = `${colIndexToName(int(COLS))}${int(ROWS) + 1}`;
    return `${/ /.test(name) ? `'${name}'` : name}!${rnd() < 0.5 ? at : `${at}:${colIndexToName(int(COLS))}${int(ROWS) + 1}`}`;
  };
  const style = rnd() < 0.2 ? { style: { bold: true } } : {};
  const kind = rnd();
  if (kind < 0.3) return { raw: String(int(100) - 20), ...style };
  if (kind < 0.36) return { raw: pick(['Nord', 'Sud', 'TRUE', 'false', '007', ' 5 ', '1e3', '#N/A', '']), ...style };
  if (kind < 0.4) return { raw: pick(['12', '=A1', 'TRUE']), isText: true };
  const formula = pick<() => string>([
    () => `=${ref()}+${ref()}`,
    () => `=${ref()}*2-${ref()}/${ref()}`,
    () => `=SUM(${range()})`,
    () => `=SUM(${range()},${ref()},3)`,
    () => `=AVERAGE(${range()})`,
    () => `=COUNTA(${range()})&"x"`,
    () => `=IF(${ref()}>10,${ref()},${ref()})`,
    () => `=IFERROR(${ref()}/${ref()},"-")`,
    () => `=SUMIF(${range()},">5")`,
    () => `=COUNTIF(${range()},"Nord")`,
    () => `=VLOOKUP(${ref()},${range()},1,FALSE)`,
    () => `=MAX(${range()})-MIN(${range()})`,
    () => `=INDEX(${range()},1,1)`,
    () => `=${other()}`,
    () => (col === 0 ? `=SUM(${other()})` : `=IF(FALSE,${other()},1)`),
    () => '=TODAY()&""',
    () => `=NECUNOSCUT(${ref()})`,
    () => `=${ref()}+`,
    () => `=[1]Alt!A1+${ref()}`,
    () => `=Lipsa!A1+${ref()}`,
  ])();
  return { raw: formula, ...(rnd() < 0.3 ? { value: int(50) } : {}), ...style };
}

function makeSheets(rnd: () => number, allowCycles: boolean): SheetTabData[] {
  return NAMES.map((name, i) => {
    const cells: Record<string, SheetCellData> = {};
    for (let r = 0; r < ROWS; r++) {
      for (let c = 0; c < COLS; c++) {
        if (rnd() < 0.55) cells[cellKey(r, c)] = makeRaw(rnd, allowCycles, i === 0 ? 0 : r, c);
      }
    }
    if (i === 0 && !allowCycles) {
      for (const k of Object.keys(cells)) if (cells[k].raw.startsWith('=')) cells[k] = { raw: '4' };
    }
    return { id: `s${i}`, name, cells };
  });
}

function edit(rnd: () => number, sheets: SheetTabData[], allowCycles: boolean): SheetTabData[] {
  const at = Math.floor(rnd() * sheets.length);
  const count = rnd() < 0.7 ? 1 : 1 + Math.floor(rnd() * 25);
  const changes: [string, SheetCellData | undefined][] = [];
  for (let i = 0; i < count; i++) {
    const r = Math.floor(rnd() * ROWS);
    const c = Math.floor(rnd() * COLS);
    const cell = rnd() < 0.2 ? undefined : makeRaw(rnd, allowCycles, at === 0 ? 0 : r, c);
    changes.push([cellKey(r, c), at === 0 && !allowCycles && cell?.raw.startsWith('=') ? { raw: '9' } : cell]);
  }
  return sheets.map((s, i) => {
    if (i !== at) return s;
    if (rnd() < 0.5) return { ...s, cells: patchCells(s.cells, changes) };
    // Drumul fără listă de schimbări: diferența se află comparând.
    const cells = { ...s.cells };
    for (const [key, cell] of changes) {
      if (cell) cells[key] = cell;
      else delete cells[key];
    }
    return { ...s, cells };
  });
}

function sameResults(got: WorkbookEvaluator, sheets: SheetTabData[], label: string) {
  const want = createWorkbookEvaluator(sheets);
  sheets.forEach((sheet, i) => {
    const a = got(i);
    const b = want(i);
    for (const key of Object.keys(sheet.cells)) {
      if (!Object.is(a[key], b[key])) {
        throw new Error(`${label}: ${sheet.name} ${key} (${sheet.cells[key].raw}): ${a[key]} în loc de ${b[key]}`);
      }
    }
    if (Object.keys(a).length !== Object.keys(b).length) throw new Error(`${label}: alt număr de rezultate`);
  });
}

describe('recalcularea parțială dă exact rezultatul calculului complet', () => {
  for (const allowCycles of [false, true]) {
    it(`mii de modificări aleatoare ${allowCycles ? 'cu' : 'fără'} referințe circulare`, () => {
      for (let seed = 1; seed <= SEEDS; seed++) {
        const rnd = random(seed * 7919 + (allowCycles ? 1 : 0));
        let sheets = deepFreeze(makeSheets(rnd, allowCycles));
        let evaluator = createWorkbookEvaluator(sheets);
        const history = [sheets];
        for (let step = 0; step < 200; step++) {
          const dice = rnd();
          if (dice < 0.15) sheets = history[Math.floor(rnd() * history.length)];
          else if (dice < 0.18) {
            sheets = applyStructureChangeToWorkbook(sheets, Math.floor(rnd() * 3), {
              axis: rnd() < 0.5 ? 'row' : 'col',
              kind: rnd() < 0.5 ? 'insert' : 'delete',
              index: Math.floor(rnd() * 5),
              count: 1,
            });
          } else if (dice < 0.2) {
            sheets = sheets.map((s, i) => (i === 1 ? { ...s, name: s.name === 'Date' ? 'Altele' : 'Date' } : s));
          } else sheets = edit(rnd, sheets, allowCycles);
          deepFreeze(sheets);
          history.push(sheets);
          evaluator = evaluator.next(sheets);
          // Uneori se cere doar o foaie: restul rămân de calculat mai târziu.
          if (rnd() < 0.3) evaluator(Math.floor(rnd() * 3));
          else sameResults(evaluator, sheets, `sămânța ${seed}, pasul ${step}`);
        }
        sameResults(evaluator, sheets, `sămânța ${seed}, final`);
      }
    }, 280_000);
  }

  it('într-un ciclu între foi, rezultatul nu depinde de foaia cerută prima', () => {
    const sheets: SheetTabData[] = [
      { id: 'a', name: 'A', cells: { '0,0': { raw: '=B!A1+1' } } },
      { id: 'b', name: 'B', cells: { '0,0': { raw: '=IFERROR(A!A1,7)' }, '1,0': { raw: '=A1' } } },
    ];
    const first = createWorkbookEvaluator(sheets);
    const want = [first(0), first(1)];
    const second = createWorkbookEvaluator(sheets);
    expect([second(1), second(0)]).toEqual([want[1], want[0]]);
    const third = createWorkbookEvaluator(sheets);
    third.formula(1, 'A2', { row: 5, col: 5 });
    expect([third(0), third(1)]).toEqual(want);
  });

  it('versiunea veche dă în continuare rezultatele ei', () => {
    const first: SheetTabData[] = [
      { id: 'a', name: 'A', cells: { '0,0': { raw: '1' }, '0,1': { raw: '=A1*2' } } },
      { id: 'b', name: 'B', cells: { '0,0': { raw: '=A!B1' } } },
    ];
    const old = createWorkbookEvaluator(first);
    expect(old(0)['0,1']).toBe(2);
    const second = [{ ...first[0], cells: patchCells(first[0].cells, [['0,0', { raw: '10' }]]) }, first[1]];
    const now = old.next(second);
    expect(now(0)['0,1']).toBe(20);
    expect(now(1)['0,0']).toBe(20);
    expect(old(0)['0,1']).toBe(2);
    expect(old(1)['0,0']).toBe(2);
    expect(old.formula(0, 'B1', { row: 0, col: 0 })).toBe(2);
    expect(now.formula(0, 'B1', { row: 0, col: 0 })).toBe(20);
  });

  it('o modificare într-un tabel mare recalculează doar ce depinde de ea', () => {
    const cells: Record<string, SheetCellData> = {};
    for (let r = 0; r < 5000; r++) {
      cells[`${r},0`] = { raw: String(r) };
      cells[`${r},1`] = { raw: `=A${r + 1}*2` };
    }
    cells['0,2'] = { raw: '=SUM(B1:B5000)' };
    const sheets: SheetTabData[] = [{ id: 'a', name: 'A', cells }];
    let evaluator = createWorkbookEvaluator(sheets);
    const total = evaluator(0)['0,2'] as number;
    // Formulele neatinse nu se mai citesc: textul lor e înlocuit cu unul care ar da eroare dacă s-ar cere.
    let reads = 0;
    const watched = patchCells(cells, [['7,0', { raw: '1007' }]]);
    for (let r = 0; r < 5000; r++) {
      const raw = cells[`${r},1`].raw;
      Object.defineProperty(cells[`${r},1`], 'raw', {
        get: () => {
          reads++;
          return raw;
        },
      });
    }
    evaluator = evaluator.next([{ ...sheets[0], cells: watched }]);
    const values = evaluator(0);
    expect(values['7,1']).toBe(2014);
    expect(values['0,2']).toBe(total + 2000);
    // SUM adună 5000 de rezultate gata știute; fiecare formulă se atinge de câteva ori cel mult.
    expect(reads).toBeLessThan(50_000);
  });
});

describe('versiunile celulelor', () => {
  it('patchCells și changedKeys: adăugare, înlocuire, ștergere, înainte și înapoi', () => {
    const a = deepFreeze({ '0,0': { raw: '1' }, '0,1': { raw: '2' }, '1,0': { raw: '3' } });
    const b = patchCells(a, [['0,1', undefined], ['5,5', { raw: 'x' }], ['1,0', { raw: '4' }]]);
    expect(b).toEqual({ '0,0': { raw: '1' }, '1,0': { raw: '4' }, '5,5': { raw: 'x' } });
    expect(b['0,0']).toBe(a['0,0']);
    expect(keysOf(b)).toEqual(Object.keys(b));
    expect([...changedKeys(a, b)].sort()).toEqual(['0,1', '1,0', '5,5']);
    expect([...changedKeys(b, a)].sort()).toEqual(['0,1', '1,0', '5,5']);
    // Fără legătură între versiuni se compară.
    const c = { ...a, '9,9': { raw: 'n' } };
    expect(changedKeys(a, c)).toEqual(['9,9']);
    expect(changedKeys(c, a)).toEqual(['9,9']);
    expect(changedKeys(a, a)).toEqual([]);
  });
});
