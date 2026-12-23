/** Scrierea unui tabel pivot în celulele foii și ce ține de el în registru. */
import type {
  SheetCellData,
  SheetCellStyle,
  SheetPivot,
  SheetTabData,
  SheetWorkbook,
} from '../../../shared/types';
import {
  MAX_GRID_COLS,
  createWorkbookEvaluator,
  type WorkbookEvaluator,
} from './sheets-engine';
import {
  computePivot,
  readPivotSource,
  type PivotCell,
  type PivotResult,
  type PivotSource,
} from './sheet-pivot';
import { livePivots, pivotRect, rectsOverlap, type PivotRect } from './sheet-pivot-move';

export const EMPTY_PIVOT_HINT = 'alege câmpurile în panou';
export const NO_SOURCE = 'Sursa tabelului pivot nu mai există.';

export function sourceOf(
  workbook: SheetWorkbook,
  pivot: SheetPivot,
  evaluate: WorkbookEvaluator = createWorkbookEvaluator(workbook.sheets),
): PivotSource | { error: string } {
  const name = pivot.source.sheet.toLowerCase();
  const idx = workbook.sheets.findIndex((s) => s.name.toLowerCase() === name);
  if (idx < 0) return { error: NO_SOURCE };
  return readPivotSource(workbook.sheets[idx].cells, evaluate(idx), pivot.source);
}

export function isEmptyPivot(pivot: SheetPivot): boolean {
  return !pivot.rows.length && !pivot.cols.length && !pivot.values.length && !pivot.filters.length;
}

const HEADER: SheetCellStyle = { bold: true, bg: '#D9E1F2', color: '#000000' };
const GRAND: SheetCellStyle = { bold: true };

function styleOf(cell: PivotCell): SheetCellStyle {
  const style: SheetCellStyle =
    cell.kind === 'header' || cell.kind === 'filterName'
      ? { ...HEADER }
      : cell.kind === 'grandLabel' || cell.kind === 'grandValue'
        ? { ...GRAND }
        : cell.kind === 'groupLabel' || cell.kind === 'subtotalLabel' || cell.kind === 'subtotalValue'
          ? { bold: true }
          : {};
  if (cell.numFmtCode) {
    style.numFmtCode = cell.numFmtCode;
    style.numFmt = cell.numFmtCode.includes('%') ? 'percent' : /[dy]/i.test(cell.numFmtCode) ? 'date' : 'number';
  }
  return style;
}

function dataOf(
  cell: PivotCell,
  user: Partial<SheetCellStyle> | undefined,
  place: 'header' | 'totalRow' | 'body',
): SheetCellData {
  const own = place === 'header' && cell.kind.startsWith('grand') ? { ...HEADER } : styleOf(cell);
  if (place === 'totalRow') own.borders = { top: { style: 'thin' } };
  const style = { ...own, ...user };
  // Alt format ales de om înlocuiește codul venit din sursă.
  if (user && 'numFmt' in user && !user.numFmtCode) delete style.numFmtCode;
  const hasStyle = Object.values(style).some((v) => v !== undefined);
  const raw = cell.value === null ? '' : cell.type === 'boolean' ? (cell.value ? 'TRUE' : 'FALSE') : String(cell.value);
  const upper = raw.toUpperCase();
  const textual =
    cell.type === 'text' &&
    raw !== '' &&
    (upper === 'TRUE' || upper === 'FALSE' || raw.startsWith('=') || (raw.trim() !== '' && Number.isFinite(Number(raw))));
  return {
    raw,
    ...(cell.value !== null ? { value: cell.value } : {}),
    ...(textual ? { isText: true } : {}),
    ...(hasStyle ? { style } : {}),
  };
}

/** Celulele tabelului, pe chei `r,c`. */
export function pivotCells(pivot: SheetPivot, result: PivotResult): Record<string, SheetCellData> {
  const out: Record<string, SheetCellData> = {};
  const { row, col } = pivot.anchor;
  for (let r = 0; r < result.height; r++) {
    for (let c = 0; c < result.width; c++) {
      const cell = result.grid[r][c];
      const user = r >= result.table.top ? pivot.colStyles?.[c] : undefined;
      const place =
        r >= result.table.top && r < result.table.top + result.table.firstDataRow
          ? 'header'
          : pivot.rowGrand && pivot.rows.length > 0 && r === result.height - 1
            ? 'totalRow'
            : 'body';
      if (cell) out[`${row + r},${col + c}`] = dataOf(cell, user, place);
      else if (user && r >= result.table.top && c < result.table.width) {
        out[`${row + r},${col + c}`] = { raw: '', style: { ...user } };
      }
    }
  }
  return out;
}

/** Celulele din foaie arată exact ce ar da calculul (valorile, nu și aspectul). */
export function cellsMatch(sheet: SheetTabData, pivot: SheetPivot, result: PivotResult): boolean {
  if (pivot.size.rows !== result.height || pivot.size.cols !== result.width) return false;
  const { row, col } = pivot.anchor;
  for (let r = 0; r < result.height; r++) {
    for (let c = 0; c < result.width; c++) {
      const want = result.grid[r][c]?.value ?? null;
      const cell = sheet.cells[`${row + r},${col + c}`];
      const raw = cell?.raw ?? '';
      if (want === null) {
        if (raw !== '') return false;
      } else if (typeof want === 'number') {
        const have = raw === '' ? NaN : Number(raw);
        if (!(Math.abs(have - want) <= 1e-9 * Math.max(1, Math.abs(want)))) return false;
      } else if (raw.toUpperCase() !== String(want).toUpperCase()) return false;
    }
  }
  return true;
}

function cellsIn(sheet: SheetTabData, keep: (r: number, c: number) => boolean) {
  const out: Record<string, SheetCellData> = {};
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const comma = key.indexOf(',');
    if (keep(Number(key.slice(0, comma)), Number(key.slice(comma + 1)))) out[key] = cell;
  }
  return out;
}

const inside = (a: PivotRect, r: number, c: number) => r >= a.r0 && r <= a.r1 && c >= a.c0 && c <= a.c1;

export type RenderOutcome =
  | { workbook: SheetWorkbook; pivot: SheetPivot; result: PivotResult | null }
  | { error: string };

/**
 * Recalculează `pivot` pe foaia `sheetIdx` (îl adaugă dacă nu e acolo). Refuză dacă ar acoperi date,
 * alt pivot sau propria sursă.
 */
export function renderPivot(
  workbook: SheetWorkbook,
  sheetIdx: number,
  pivot: SheetPivot,
  evaluate?: WorkbookEvaluator,
): RenderOutcome {
  const sheet = workbook.sheets[sheetIdx];
  let result: PivotResult | null = null;
  let cells: Record<string, SheetCellData>;
  let size: { rows: number; cols: number };
  if (isEmptyPivot(pivot)) {
    cells = {
      [`${pivot.anchor.row},${pivot.anchor.col}`]: {
        raw: `${pivot.name}: ${EMPTY_PIVOT_HINT}`,
        style: { italic: true },
      },
    };
    size = { rows: 1, cols: 1 };
  } else {
    const source = sourceOf(workbook, pivot, evaluate);
    if ('error' in source) return source;
    const computed = computePivot(pivot, source);
    if ('error' in computed) return computed;
    result = computed;
    cells = pivotCells(pivot, computed);
    size = { rows: computed.height, cols: computed.width };
  }
  const next: SheetPivot = {
    ...pivot,
    size,
    ...(pivot.fromFile ? { fromFile: { ...pivot.fromFile, changed: true } } : {}),
  };
  const area = pivotRect(next);
  if (area.c1 >= MAX_GRID_COLS) {
    return { error: `Tabelul pivot ar trece de ultima coloană (${MAX_GRID_COLS} coloane). Pune mai puține câmpuri la Coloane.` };
  }
  const previous = livePivots(sheet).find((p) => p.id === pivot.id);
  const old = previous && previous.size.rows > 0 ? pivotRect(previous) : null;
  if (
    pivot.source.sheet.toLowerCase() === sheet.name.toLowerCase() &&
    rectsOverlap(area, {
      r0: pivot.source.minRow,
      c0: pivot.source.minCol,
      r1: pivot.source.maxRow,
      c1: pivot.source.maxCol,
    })
  ) {
    return { error: 'Tabelul pivot ar acoperi datele sursă. Pune-l în altă parte.' };
  }
  if (livePivots(sheet).some((p) => p.id !== pivot.id && rectsOverlap(area, pivotRect(p)))) {
    return { error: 'Tabelul pivot s-ar suprapune cu alt tabel pivot.' };
  }
  if (
    sheet.merges?.some((m) => rectsOverlap(area, { r0: m.startRow, c0: m.startCol, r1: m.endRow, c1: m.endCol }))
  ) {
    return { error: 'Tabelul pivot ar acoperi celule unite. Anulează unirea sau alege alt loc.' };
  }
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (cell.raw === '') continue;
    const comma = key.indexOf(',');
    const r = Number(key.slice(0, comma));
    const c = Number(key.slice(comma + 1));
    if (inside(area, r, c) && !(old && inside(old, r, c))) {
      return { error: 'Tabelul pivot ar suprascrie date din foaie. Eliberează zona sau alege alt loc.' };
    }
  }
  const kept = cellsIn(sheet, (r, c) => !(old && inside(old, r, c)));
  const exists = sheet.pivots?.some((p) => p.id === pivot.id);
  const pivots = exists
    ? sheet.pivots!.map((p) => (p.id === pivot.id ? next : p))
    : [...(sheet.pivots ?? []), next];
  const sheets = workbook.sheets.map((s, i) =>
    i === sheetIdx ? { ...s, cells: { ...kept, ...cells }, pivots } : s,
  );
  return { workbook: { ...workbook, sheets }, pivot: next, result };
}

/** Scoate tabelul cu tot cu celulele lui; cel din fișier rămâne ținut minte, ca să dispară și de acolo. */
export function removePivot(workbook: SheetWorkbook, sheetIdx: number, id: string): SheetWorkbook {
  const sheets = workbook.sheets.map((sheet, i) => {
    const pivot = i === sheetIdx ? sheet.pivots?.find((p) => p.id === id) : undefined;
    if (!pivot) return sheet;
    const area = pivotRect(pivot);
    return {
      ...sheet,
      cells: cellsIn(sheet, (r, c) => !inside(area, r, c)),
      pivots: pivot.fromFile
        ? sheet.pivots!.map((p) => (p.id === id ? { ...p, deleted: true as const } : p))
        : sheet.pivots!.filter((p) => p.id !== id),
    };
  });
  return { ...workbook, sheets };
}

export function nextPivotName(workbook: SheetWorkbook): string {
  const taken = new Set(
    workbook.sheets.flatMap((s) => [s.name, ...(s.pivots ?? []).map((p) => p.name)]).map((n) => n.toLowerCase()),
  );
  let n = 1;
  while (taken.has(`pivot ${n}`)) n++;
  return `Pivot ${n}`;
}
