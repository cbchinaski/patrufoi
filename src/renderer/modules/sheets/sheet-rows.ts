/** Pozițiile rândurilor din grila Tabel: înălțimi variabile, doar rândurile vizibile (cu filtrul). */

export const ROW_HEIGHT = 26;
/** Limitele pentru tragerea cu mouse-ul; 545 px = 409 pt, maximul din Excel. */
export const MIN_ROW_HEIGHT = 18;
export const MAX_ROW_HEIGHT = 545;

export interface RowLayout {
  /** Rândurile vizibile, crescător; `null` = toate (poziția = numărul rândului). */
  rows: number[] | null;
  count: number;
  /** offsets[i] = distanța de la începutul grilei până la al i-lea rând vizibil; lungime count + 1. */
  offsets: number[];
}

export function buildRowLayout(
  rowCount: number,
  visibleRows: number[] | null,
  heightOf: (row: number) => number,
): RowLayout {
  const count = visibleRows ? visibleRows.length : rowCount;
  const offsets = new Array<number>(count + 1);
  offsets[0] = 0;
  for (let i = 0; i < count; i++) {
    offsets[i + 1] = offsets[i] + heightOf(visibleRows ? visibleRows[i] : i);
  }
  return { rows: visibleRows, count, offsets };
}

export function rowAtIndex(layout: RowLayout, visIdx: number): number {
  return layout.rows ? layout.rows[visIdx] : visIdx;
}

/** Poziția vizibilă a rândului; dacă e ascuns, a primului rând vizibil de după el. */
export function visibleIndexOfRow(layout: RowLayout, row: number): number {
  if (!layout.rows) return Math.max(0, Math.min(layout.count, row));
  let lo = 0;
  let hi = layout.count;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (layout.rows[mid] < row) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** Poziția vizibilă a rândului care conține punctul `y` (limitată la primul / ultimul rând). */
export function visibleIndexAt(layout: RowLayout, y: number): number {
  let lo = 0;
  let hi = layout.count - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (layout.offsets[mid] <= y) lo = mid;
    else hi = mid - 1;
  }
  return Math.max(0, lo);
}

export function rowTop(layout: RowLayout, row: number): number {
  return layout.offsets[visibleIndexOfRow(layout, row)];
}

/** Înălțimea rândurilor vizibile dintre `startRow` și `endRow`, inclusiv. */
export function rowsHeight(layout: RowLayout, startRow: number, endRow: number): number {
  return rowTop(layout, endRow + 1) - rowTop(layout, startRow);
}

/** Rândul al cărui început e cel mai aproape de `y` (pentru ancorarea unui grafic tras). */
export function nearestRowAt(layout: RowLayout, y: number): number {
  let idx = visibleIndexAt(layout, y);
  if (idx + 1 < layout.count && layout.offsets[idx + 1] - y <= y - layout.offsets[idx]) idx += 1;
  return rowAtIndex(layout, idx) ?? 0;
}

/** Mută înălțimile fixate odată cu rândurile inserate sau șterse. */
export function shiftRowHeights(
  heights: Record<number, number>,
  kind: 'insert' | 'delete',
  index: number,
  count: number,
  maxRows: number,
): Record<number, number> {
  const next: Record<number, number> = {};
  for (const [key, height] of Object.entries(heights)) {
    let row = Number(key);
    if (!Number.isInteger(row)) continue;
    if (kind === 'insert') {
      if (row >= index) row += count;
      if (row >= maxRows) continue;
    } else {
      if (row >= index && row < index + count) continue;
      if (row >= index + count) row -= count;
    }
    next[row] = height;
  }
  return next;
}
