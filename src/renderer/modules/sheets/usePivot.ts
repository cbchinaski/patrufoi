/** Starea tabelelor pivot din Tabel: ce e deschis în panou, ce celule sunt ferite și acțiunile. */
import { useEffect, useState } from 'react';
import type { SheetCellData, SheetCellStyle, SheetPivot, SheetTabData, SheetWorkbook } from '@shared/types';
import {
  nextDefaultSheetName,
  colIndexToName,
  parseCellRef,
  MAX_GRID_ROWS,
  MAX_GRID_COLS,
  type WorkbookEvaluator,
} from './sheets-engine';
import { keysOf } from './sheet-cells';
import { expandToDataBlock, type CellArea } from './sheet-table-format';
import { computePivot, headerProblem, pivotDetail, readPivotSource } from './sheet-pivot';
import { livePivots, pivotAt, pivotRect, rectsOverlap } from './sheet-pivot-move';
import {
  cellsMatch,
  isEmptyPivot,
  nextPivotName,
  removePivot,
  renderPivot,
  sourceOf,
} from './sheet-pivot-apply';

export const PIVOT_LOCKED =
  'Celulele unui tabel pivot nu se pot modifica direct. Schimbă câmpurile din panoul tabelului pivot.';
export const PIVOT_FOREIGN = 'Acest tabel pivot este doar afișat; PatruFoi nu îl poate modifica.';

const asRect = (a: CellArea) => ({ r0: a.minRow, c0: a.minCol, r1: a.maxRow, c1: a.maxCol });

/** Tabelele atinse de `area`; `covered` = sunt prinse toate cu totul (atunci ștergerea e permisă). */
export function pivotsIn(sheet: SheetTabData, area: CellArea) {
  const rect = asRect(area);
  const hit = livePivots(sheet).filter((p) => rectsOverlap(rect, pivotRect(p)));
  const covered = hit.every((p) => {
    const a = pivotRect(p);
    return !p.foreign && a.r0 >= rect.r0 && a.r1 <= rect.r1 && a.c0 >= rect.c0 && a.c1 <= rect.c1;
  });
  return { hit, covered };
}

/** Pivoții foii după ce cei din `ids` au fost șterși cu tot cu celule. */
export function dropPivots(sheet: SheetTabData, ids: Set<string>): SheetPivot[] | undefined {
  if (!ids.size) return sheet.pivots;
  return sheet.pivots?.flatMap((p) =>
    !ids.has(p.id) ? [p] : p.fromFile ? [{ ...p, deleted: true as const }] : [],
  );
}

/** Formatarea pusă de om peste un tabel pivot, ținută pe coloană ca să reziste la actualizare. */
export function rememberPivotStyle(
  sheet: SheetTabData,
  area: CellArea,
  patch: Partial<SheetCellStyle>,
): SheetPivot[] | undefined {
  const rect = asRect(area);
  if (!livePivots(sheet).some((p) => rectsOverlap(rect, pivotRect(p)))) return sheet.pivots;
  return sheet.pivots!.map((p) => {
    const a = pivotRect(p);
    if (p.deleted || p.foreign || !rectsOverlap(rect, a)) return p;
    const colStyles = { ...p.colStyles };
    for (let c = Math.max(a.c0, rect.c0); c <= Math.min(a.c1, rect.c1); c++) {
      colStyles[c - a.c0] = { ...colStyles[c - a.c0], ...patch };
    }
    return { ...p, colStyles };
  });
}

/** Tabelele citite din fișier, puse pe foile lor, cu verificarea că celulele arată ca un calcul al nostru. */
export function mergeFilePivots(
  workbook: SheetWorkbook,
  found: { sheet: string; pivot: SheetPivot }[],
): SheetWorkbook {
  if (!found.length) return workbook;
  return {
    ...workbook,
    sheets: workbook.sheets.map((sheet) => {
      const mine = found.filter((f) => f.sheet.toLowerCase() === sheet.name.toLowerCase());
      if (!mine.length || sheet.pivots?.length) return sheet;
      const pivots = mine.map(({ pivot }) => {
        if (pivot.foreign) return pivot;
        const source = sourceOf(workbook, pivot);
        const result = 'error' in source ? source : computePivot(pivot, source);
        const matches = !('error' in result) && cellsMatch(sheet, pivot, result);
        return { ...pivot, fromFile: { ...pivot.fromFile!, matches } };
      });
      return { ...sheet, pivots };
    }),
  };
}

const quoteSheet = (name: string) => (/^[\p{L}\p{N}_]+$/u.test(name) ? name : `'${name.replace(/'/g, "''")}'`);

export function refText(sheet: string, area: CellArea): string {
  const a1 = (r: number, c: number) => `${colIndexToName(c)}${r + 1}`;
  return `${quoteSheet(sheet)}!${a1(area.minRow, area.minCol)}:${a1(area.maxRow, area.maxCol)}`;
}

/** „Foaie!A1:D9”, „A1:D9” sau „Foaie!B2”; `null` = nu se înțelege. */
export function parseRefText(text: string, sheets: SheetTabData[], fallback: number) {
  const found = /^(?:(?:'((?:[^']|'')+)'|([^!']+))!)?\s*([A-Za-z$]+\$?\d+)(?:\s*:\s*([A-Za-z$]+\$?\d+))?$/.exec(
    text.trim(),
  );
  if (!found) return null;
  const name = found[1]?.replace(/''/g, "'") ?? found[2]?.trim();
  const sheetIdx = name ? sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase()) : fallback;
  const first = parseCellRef(found[3].replace(/\$/g, ''));
  const last = found[4] ? parseCellRef(found[4].replace(/\$/g, '')) : first;
  if (sheetIdx < 0 || !first || !last) return null;
  const area = {
    minRow: Math.min(first.row, last.row),
    maxRow: Math.max(first.row, last.row),
    minCol: Math.min(first.col, last.col),
    maxCol: Math.max(first.col, last.col),
  };
  if (area.maxCol >= MAX_GRID_COLS) return null;
  return { sheetIdx, area };
}

interface Options {
  workbook: SheetWorkbook;
  activeSheetIdx: number;
  selectedCell: { row: number; col: number };
  normRange: CellArea;
  /** Registrul cu modificarea din editorul deschis, dacă există. */
  currentWorkbook: () => SheetWorkbook;
  /** Rezultatele registrului dat, din calculul ținut la zi. */
  evaluatorFor: (workbook: SheetWorkbook) => WorkbookEvaluator;
  /** Un pas de Anulează; `select` mută selecția (și foaia). */
  commit: (base: SheetWorkbook, next: SheetWorkbook, select?: { sheet: number; row: number; col: number }) => void;
  notify: (message: string) => void;
}

export function usePivot(options: Options) {
  const { workbook, activeSheetIdx, selectedCell, normRange, currentWorkbook, evaluatorFor, commit, notify } = options;
  const [openId, setOpenId] = useState<string | null>(null);
  const [dialog, setDialog] = useState<{ source: string } | null>(null);
  const sheet = workbook.sheets[activeSheetIdx];

  // Panoul urmează selecția: se deschide pe un tabel pivot și se închide în afara lui.
  useEffect(() => {
    const here = sheet ? pivotAt(sheet, selectedCell.row, selectedCell.col) : undefined;
    setOpenId(here && !here.foreign ? here.id : null);
  }, [activeSheetIdx, selectedCell.row, selectedCell.col]);

  const pivot = livePivots(sheet ?? { id: '', name: '', cells: {} }).find((p) => p.id === openId && !p.foreign);

  const apply = (next: SheetPivot) => {
    const base = currentWorkbook();
    const out = renderPivot(base, activeSheetIdx, next, evaluatorFor(base));
    if ('error' in out) notify(out.error);
    else commit(base, out.workbook);
  };

  const open = () => {
    const here = sheet && pivotAt(sheet, selectedCell.row, selectedCell.col);
    if (here) {
      if (here.foreign) notify(PIVOT_FOREIGN);
      else setOpenId(here.id);
      return;
    }
    const single = normRange.minRow === normRange.maxRow && normRange.minCol === normRange.maxCol;
    const area = single ? expandToDataBlock(sheet.cells, normRange.minRow, normRange.minCol) : normRange;
    setDialog({ source: refText(sheet.name, area) });
  };

  /** Întoarce mesajul de eroare pentru fereastră, sau `null` dacă tabelul a fost creat. */
  const create = (sourceText: string, destination: string | null): string | null => {
    const base = currentWorkbook();
    const source = parseRefText(sourceText, base.sheets, activeSheetIdx);
    if (!source) return 'Scrie zona sursă ca „Foaie1!A1:D20”.';
    const data = base.sheets[source.sheetIdx];
    // Coloanele întregi selectate se opresc la ultimul rând cu date.
    let last = source.area.minRow;
    for (const key of keysOf(data.cells)) {
      if (data.cells[key].raw === '') continue;
      const comma = key.indexOf(',');
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      if (c >= source.area.minCol && c <= source.area.maxCol && r <= source.area.maxRow) {
        last = Math.max(last, r);
      }
    }
    const range = { ...source.area, maxRow: last };
    const read = readPivotSource(data.cells, {}, { sheet: data.name, ...range });
    if ('error' in read) return read.error;
    const problem = headerProblem(read.names);
    if (problem) return problem;

    let target = base;
    let sheetIdx: number;
    let anchor = { row: 0, col: 0 };
    const name = nextPivotName(base);
    if (destination === null) {
      sheetIdx = base.sheets.length;
      target = {
        ...base,
        sheets: [...base.sheets, { id: `sheet-${Date.now()}`, name, cells: {}, colWidths: { 0: 160 } }],
      };
    } else {
      const place = parseRefText(destination, base.sheets, activeSheetIdx);
      if (!place) return 'Scrie celula de destinație ca „Foaie1!F2”.';
      sheetIdx = place.sheetIdx;
      anchor = { row: place.area.minRow, col: place.area.minCol };
    }
    const out = renderPivot(target, sheetIdx, {
      id: `pivot-${Date.now()}`,
      name,
      source: { sheet: data.name, ...range },
      anchor,
      rows: [],
      cols: [],
      filters: [],
      values: [],
      rowGrand: true,
      colGrand: true,
      subtotals: true,
      size: { rows: 0, cols: 0 },
    });
    if ('error' in out) return out.error;
    commit(base, out.workbook, { sheet: sheetIdx, ...anchor });
    setDialog(null);
    setOpenId(out.pivot.id);
    return null;
  };

  const remove = () => {
    if (!pivot) return;
    const base = currentWorkbook();
    commit(base, removePivot(base, activeSheetIdx, pivot.id));
    setOpenId(null);
  };

  /** Dublu clic pe o valoare: foaie nouă cu rândurile din spate. `false` = celula nu e într-un tabel pivot. */
  const doubleClick = (row: number, col: number): boolean => {
    const here = sheet && pivotAt(sheet, row, col);
    if (!here) return false;
    if (here.foreign) {
      notify(PIVOT_FOREIGN);
      return true;
    }
    const base = currentWorkbook();
    const source = isEmptyPivot(here) ? null : sourceOf(base, here, evaluatorFor(base));
    const result = source && !('error' in source) ? computePivot(here, source) : null;
    const records =
      result && !('error' in result) ? pivotDetail(result, row - here.anchor.row, col - here.anchor.col) : null;
    if (!records) {
      notify(PIVOT_LOCKED);
      return true;
    }
    const data = base.sheets.find((s) => s.name.toLowerCase() === here.source.sheet.toLowerCase())!;
    const { minRow, minCol, maxCol } = here.source;
    const cells: Record<string, SheetCellData> = {};
    const colWidths: Record<number, number> = {};
    [minRow, ...records.map((i) => minRow + 1 + i)].slice(0, MAX_GRID_ROWS).forEach((from, to) => {
      for (let c = minCol; c <= maxCol; c++) {
        const cell = data.cells[`${from},${c}`];
        if (!cell) continue;
        // Formulele ar arăta spre alte rânduri: se copiază rezultatul.
        const formula = !cell.isText && cell.raw.startsWith('=');
        cells[`${to},${c - minCol}`] = formula
          ? { raw: String(cell.value ?? ''), ...(cell.style ? { style: cell.style } : {}) }
          : cell;
      }
    });
    for (let c = minCol; c <= maxCol; c++) if (data.colWidths?.[c]) colWidths[c - minCol] = data.colWidths[c];
    let name = 'Detalii 1';
    for (let n = 2; base.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase()); n++) name = `Detalii ${n}`;
    const next = {
      ...base,
      sheets: [...base.sheets, { id: `sheet-${Date.now()}`, name: name || nextDefaultSheetName([]), cells, colWidths }],
    };
    commit(base, next, { sheet: base.sheets.length, row: 0, col: 0 });
    return true;
  };

  return {
    pivot,
    dialog,
    open,
    create,
    apply,
    remove,
    doubleClick,
    reopen: (row: number, col: number) => {
      const here = sheet && pivotAt(sheet, row, col);
      if (here && !here.foreign) setOpenId(here.id);
    },
    closePanel: () => setOpenId(null),
    closeDialog: () => setDialog(null),
  };
}
