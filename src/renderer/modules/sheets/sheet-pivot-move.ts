/**
 * Tabelele pivot la inserări, ștergeri, redenumiri și foi șterse. Separat de motor, ca
 * `sheets-engine` să-l poată folosi fără import circular.
 */
import type { SheetPivot, SheetTabData } from '../../../shared/types';
import type { StructureOp } from './sheet-formula-refs';

export interface PivotRect {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

export function pivotRect(pivot: SheetPivot): PivotRect {
  return {
    r0: pivot.anchor.row,
    c0: pivot.anchor.col,
    r1: pivot.anchor.row + Math.max(1, pivot.size.rows) - 1,
    c1: pivot.anchor.col + Math.max(1, pivot.size.cols) - 1,
  };
}

export function livePivots(sheet: SheetTabData): SheetPivot[] {
  return sheet.pivots?.filter((p) => !p.deleted) ?? [];
}

export function pivotAt(sheet: SheetTabData, row: number, col: number): SheetPivot | undefined {
  return livePivots(sheet).find((p) => {
    const a = pivotRect(p);
    return row >= a.r0 && row <= a.r1 && col >= a.c0 && col <= a.c1;
  });
}

export function rectsOverlap(a: PivotRect, b: PivotRect): boolean {
  return a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1;
}

const deletedBelow = (op: StructureOp, end: number) =>
  Math.max(0, Math.min(end, op.index + op.count) - op.index);

/** Cum se mută un interval închis [min, max] de rânduri sau coloane. */
function moveSpan(op: StructureOp, min: number, max: number): [number, number] {
  if (op.kind === 'insert') {
    if (op.index <= min) return [min + op.count, max + op.count];
    return op.index <= max ? [min, max + op.count] : [min, max];
  }
  const from = min - deletedBelow(op, min);
  return [from, Math.max(from, max - deletedBelow(op, max + 1))];
}

const axisSpan = (op: StructureOp, a: PivotRect): [number, number] =>
  op.axis === 'row' ? [a.r0, a.r1] : [a.c0, a.c1];

/** Operația ar tăia un tabel pivot (ca în Excel, nu se permite). */
export function pivotBlocksOp(sheet: SheetTabData, op: StructureOp): boolean {
  return livePivots(sheet).some((p) => {
    const [min, max] = axisSpan(op, pivotRect(p));
    if (op.kind === 'insert') return op.index > min && op.index <= max;
    const end = op.index + op.count - 1;
    const touches = op.index <= max && end >= min;
    return touches && !(op.index <= min && end >= max);
  });
}

/** Pivoții unei foi după o operație pe foaia `changedSheet`. */
export function movePivots(
  sheet: SheetTabData,
  changedSheet: string,
  op: StructureOp,
): SheetPivot[] | undefined {
  if (!sheet.pivots?.length) return sheet.pivots;
  const own = sheet.name === changedSheet;
  let changed = false;
  const out: SheetPivot[] = [];
  for (const pivot of sheet.pivots) {
    let next = pivot;
    if (own && !pivot.deleted) {
      const [min, max] = axisSpan(op, pivotRect(pivot));
      // Șters cu totul: cel din fișier rămâne ținut minte, ca să fie scos la salvare.
      if (op.kind === 'delete' && op.index <= min && op.index + op.count - 1 >= max) {
        changed = true;
        if (pivot.fromFile) out.push({ ...pivot, deleted: true });
        continue;
      }
      if (op.index <= min) {
        const by = op.kind === 'insert' ? op.count : -deletedBelow(op, min);
        next = { ...next, anchor: { ...next.anchor, [op.axis]: next.anchor[op.axis] + by } };
      }
    }
    const src = next.source;
    if (src.sheet.toLowerCase() === changedSheet.toLowerCase()) {
      const rows = op.axis === 'row' ? moveSpan(op, src.minRow, src.maxRow) : [src.minRow, src.maxRow];
      const cols = op.axis === 'col' ? moveSpan(op, src.minCol, src.maxCol) : [src.minCol, src.maxCol];
      if (rows[0] !== src.minRow || rows[1] !== src.maxRow || cols[0] !== src.minCol || cols[1] !== src.maxCol) {
        next = { ...next, source: { ...src, minRow: rows[0], maxRow: rows[1], minCol: cols[0], maxCol: cols[1] } };
        // Coloanele sursei schimbate: motorul nu le mută în cache, deci tabelul se scrie de la capăt.
        const columns = cols[1] - cols[0] !== src.maxCol - src.minCol;
        if (columns && next.fromFile?.matches) next = { ...next, fromFile: { ...next.fromFile, changed: true } };
      }
    }
    if (next !== pivot) changed = true;
    out.push(next);
  }
  return changed ? out : sheet.pivots;
}

export function renamePivotSources(
  pivots: SheetPivot[] | undefined,
  oldName: string,
  newName: string,
): SheetPivot[] | undefined {
  const lower = oldName.toLowerCase();
  if (!pivots?.some((p) => p.source.sheet.toLowerCase() === lower)) return pivots;
  return pivots.map((p) =>
    p.source.sheet.toLowerCase() === lower ? { ...p, source: { ...p.source, sheet: newName } } : p,
  );
}

/** Sursa e pe o foaie ștearsă: tabelul rămâne ca valori, deci cel din fișier se rescrie (fără el). */
export function breakPivotSources(
  pivots: SheetPivot[] | undefined,
  deletedName: string,
): SheetPivot[] | undefined {
  const lower = deletedName.toLowerCase();
  if (!pivots?.some((p) => p.source.sheet.toLowerCase() === lower)) return pivots;
  return pivots.map((p) =>
    p.source.sheet.toLowerCase() === lower
      ? {
          ...p,
          source: { ...p.source, sheet: '' },
          ...(p.fromFile ? { fromFile: { ...p.fromFile, changed: true } } : {}),
        }
      : p,
  );
}
