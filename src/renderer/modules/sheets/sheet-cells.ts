/**
 * Celulele unei foi sunt un obiect mare care nu se modifică niciodată pe loc: fiecare schimbare face o
 * versiune nouă. Aici se fac copiile repede și se află ce s-a schimbat între două versiuni.
 */
import type { SheetCellData, SheetWorkbook } from '../../../shared/types';

export type Cells = Record<string, SheetCellData>;

/** Cheile unei versiuni, în ordinea obiectului. Versiunile cu aceleași chei împart aceeași listă. */
const keyLists = new WeakMap<object, readonly string[]>();
/** Din ce versiune s-a făcut alta și ce chei diferă; `WeakRef`, ca istoricul să se poată elibera. */
const origins = new WeakMap<Cells, { from: WeakRef<Cells>; keys: readonly string[] }>();

export function keysOf(cells: Record<string, unknown>): readonly string[] {
  let keys = keyLists.get(cells);
  if (!keys) keyLists.set(cells, (keys = Object.keys(cells)));
  return keys;
}

/** Cheile citite din nou: un calcul complet nu se bazează pe ce s-a reținut despre obiect. */
export function readKeys(cells: Record<string, unknown>): readonly string[] {
  keyLists.delete(cells);
  return keysOf(cells);
}

/** Copie de un singur nivel. Cu lista de chei știută e de patru ori mai rapidă decât `{ ...obiect }`. */
export function copyRecord<T>(source: Record<string, T>, keys: readonly string[] = keysOf(source)): Record<string, T> {
  const out: Record<string, T> = {};
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    out[key] = source[key];
  }
  return out;
}

/** Versiune nouă cu schimbările date (`undefined` = celula dispare). */
export function patchCells(cells: Cells, changes: Iterable<readonly [string, SheetCellData | undefined]>): Cells {
  const keys = keysOf(cells);
  const next = copyRecord(cells, keys);
  const touched = new Map(changes);
  const added: string[] = [];
  let removed = false;
  for (const [key, cell] of touched) {
    const had = next[key] !== undefined;
    if (cell === undefined) {
      delete next[key];
      removed ||= had;
    } else {
      next[key] = cell;
      if (!had) added.push(key);
    }
  }
  keyLists.set(
    next,
    removed ? [...keys.filter((key) => next[key] !== undefined), ...added] : added.length ? [...keys, ...added] : keys,
  );
  origins.set(next, { from: new WeakRef(cells), keys: [...touched.keys()] });
  return next;
}

/** Cheile ale căror celule diferă (adăugate, scoase sau înlocuite); poate cuprinde și câteva neschimbate. */
export function changedKeys(before: Cells, after: Cells): readonly string[] {
  if (before === after) return [];
  const forward = origins.get(after);
  if (forward?.from.deref() === before) return forward.keys;
  // Anulează: versiunea de dinainte revine.
  const back = origins.get(before);
  if (back?.from.deref() === after) return back.keys;
  const out: string[] = [];
  const now = keysOf(after);
  let shared = 0;
  for (let i = 0; i < now.length; i++) {
    const old = before[now[i]];
    if (old !== undefined) shared++;
    if (old !== after[now[i]]) out.push(now[i]);
  }
  const then = keysOf(before);
  if (shared < then.length) {
    for (const key of then) if (after[key] === undefined) out.push(key);
  }
  return out;
}

export interface CellIndex {
  /** Ultimul rând cu date; celulele goale doar cu stil nu sunt date. -1 = foaie goală. */
  maxUsedRow: number;
  /** Câte celule au conținut. */
  filled: number;
  /** Celulele care pot face rândul mai înalt: text pe mai multe rânduri sau font mare. */
  tall: ReadonlySet<string>;
}

/** Ține la zi ce trebuie știut despre toată foaia, citind la fiecare versiune doar celulele schimbate. */
export function createCellIndexer(isTall: (cell: SheetCellData) => boolean): (cells: Cells) => CellIndex {
  let known: Cells = {};
  let perRow = new Map<number, number>();
  let tall = new Set<string>();
  let maxUsedRow = -1;
  let filled = 0;
  let result: CellIndex = { maxUsedRow, filled, tall };
  const count = (key: string, by: 1 | -1) => {
    const row = Number(key.slice(0, key.indexOf(',')));
    if (!Number.isInteger(row)) return;
    const left = (perRow.get(row) ?? 0) + by;
    if (left > 0) perRow.set(row, left);
    else perRow.delete(row);
    if (left > 0 && row > maxUsedRow) maxUsedRow = row;
  };
  return (cells) => {
    if (cells === known) return result;
    const changed = changedKeys(known, cells);
    let nextTall: Set<string> | null = null;
    for (const key of changed) {
      const before = known[key];
      const after = cells[key];
      const had = before !== undefined && before.raw !== '';
      const has = after !== undefined && after.raw !== '';
      if (had !== has) {
        count(key, has ? 1 : -1);
        filled += has ? 1 : -1;
      }
      const isTallNow = after !== undefined && isTall(after);
      if (isTallNow !== tall.has(key) && isTallNow !== nextTall?.has(key)) {
        nextTall ??= new Set(tall);
        if (isTallNow) nextTall.add(key);
        else nextTall.delete(key);
      }
    }
    if (nextTall) tall = nextTall;
    if (perRow.size === 0) maxUsedRow = -1;
    else while (!perRow.has(maxUsedRow)) maxUsedRow--;
    known = cells;
    return (result = { maxUsedRow, filled, tall });
  };
}

/**
 * Același text ca `JSON.stringify(workbook)`, făcut pe bucăți: la un tabel mare, copia de recuperare nu
 * oprește tastarea. Versiunea primită nu se modifică, deci pauzele nu pot amesteca două stări.
 */
export async function stringifyWorkbook(workbook: SheetWorkbook, chunk = 10_000): Promise<string> {
  const total = workbook.sheets.reduce((n, sheet) => n + keysOf(sheet.cells).length, 0);
  if (total <= chunk) return JSON.stringify(workbook);
  const pause = () => new Promise<void>((resolve) => setTimeout(resolve));
  const cellsText = async (cells: Cells): Promise<string> => {
    const keys = keysOf(cells);
    const parts: string[] = [];
    for (let at = 0; at < keys.length; at += chunk) {
      const text = JSON.stringify(copyRecord(cells, keys.slice(at, at + chunk))).slice(1, -1);
      if (text) parts.push(text);
      await pause();
    }
    return `{${parts.join(',')}}`;
  };
  const sheets: string[] = [];
  for (const sheet of workbook.sheets) {
    const fields: string[] = [];
    for (const [name, value] of Object.entries(sheet)) {
      const text = name === 'cells' ? await cellsText(sheet.cells) : JSON.stringify(value);
      if (text !== undefined) fields.push(`${JSON.stringify(name)}:${text}`);
    }
    sheets.push(`{${fields.join(',')}}`);
  }
  const fields: string[] = [];
  for (const [name, value] of Object.entries(workbook)) {
    const text = name === 'sheets' ? `[${sheets.join(',')}]` : JSON.stringify(value);
    if (text !== undefined) fields.push(`${JSON.stringify(name)}:${text}`);
  }
  return `{${fields.join(',')}}`;
}
