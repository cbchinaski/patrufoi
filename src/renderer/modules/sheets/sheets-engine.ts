import type {
  SheetCellData,
  SheetCellStyle,
  SheetTabData,
  SheetWorkbook,
} from '@shared/types';
import { adjustChartsForStructureChange } from './sheet-charts';
import { adjustValidationsForStructureChange } from './sheet-validation';
import { isFormulaErrorValue } from './formula-errors';
import { shiftRowHeights } from './sheet-rows';
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  adjustFormulaForStructureChangeIn,
  formatSheetPrefix,
  type StructureOp,
} from './sheet-formula-refs';
import { movePivots } from './sheet-pivot-move';
import { inSpans, shiftHidden } from './sheet-hidden';
import { aggregate } from './sheet-subtotal';
import { changedKeys, copyRecord, keysOf, readKeys } from './sheet-cells';

export {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  adjustFormulaForStructureChange,
  adjustFormulaForStructureChangeIn,
  breakSheetReferences,
  formatSheetPrefix,
  renameSheetInFormulas,
  renameSheetsInFormulas,
  type StructureOp,
} from './sheet-formula-refs';

export type CellScalar = string | number | boolean | null;

export const MAX_GRID_ROWS = 2000;
export const MAX_GRID_COLS = 52; // A .. AZ

export function pxToExcelColWidth(px: number): number {
  if (!Number.isFinite(px) || px <= 0) return 0;
  if (px < 12) return Number((px / 12).toFixed(4));
  return Number((px / 7).toFixed(4));
}

export function excelColWidthToPx(width: number): number {
  if (!Number.isFinite(width) || width <= 0) return 0;
  if (width < 1) return Math.max(1, Math.round(width * 12));
  return Math.max(1, Math.round(width * 7));
}

export function describeFormulaError(
  value: CellScalar | undefined,
  formula?: string,
  cellAddr?: string,
): string | null {
  if (!formula || !formula.trim().startsWith('=')) return null;
  if (typeof value !== 'string' || !value.startsWith('#')) return null;
  const code = value.trim().toUpperCase();
  const cleanFormula = formula.replace(/^=/, '').trim();
  switch (code) {
    case '#CIRC!':
      return cleanFormula && cellAddr
        ? `Referință circulară: formula se include pe sine (${cleanFormula} în ${cellAddr}).`
        : 'Referință circulară: formula se include pe sine.';
    case '#REF!':
      return 'Referință invalidă: celula sau foaia folosită în formulă a fost ștearsă.';
    case '#NAME?':
      return 'Nume necunoscut: funcția sau celula din formulă nu există în PatruFoi. Verifică scrierea. Funcții disponibile: SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTIF, SUMIF, AVERAGEIF, IF, IFERROR, AND, OR, ROUND, ABS, INT, MOD, SQRT, POWER, TODAY, VLOOKUP, HLOOKUP, INDEX, MATCH, CONCATENATE, CONCAT, LEN.';
    case '#DIV/0!':
      return 'Împărțire la zero: numitorul formulei este 0 sau o celulă goală.';
    case '#VALUE!':
      return 'Valoare incompatibilă: formula a primit text acolo unde aștepta un număr.';
    case '#N/A':
      return 'Valoare indisponibilă: criteriul căutat nu a fost găsit.';
    case '#NUM!':
      return 'Valoare numerică invalidă: rezultatul sau argumentul depășește domeniul admis.';
    case '#NULL!':
      return 'Intersecție goală: intervalele din formulă nu se intersectează.';
    default:
      return null;
  }
}

/**
 * Transformă un număr tastat în format românesc („850,5”, „-6,3”, „1.234,56”) în forma internă cu punct.
 * Orice alt text (inclusiv formule, „007”, „12,5 lei”) rămâne neschimbat.
 */
export function normalizeRoNumberInput(text: string): string {
  const t = text.trim();
  if (t === '' || t.startsWith('=') || /^[+-]?0\d/.test(t)) return text;
  if (/^[+-]?\d+,\d+$/.test(t)) return t.replace(',', '.');
  if (/^[+-]?\d{1,3}(\.\d{3})+,\d+$/.test(t)) return t.replace(/\./g, '').replace(',', '.');
  return text;
}

/**
 * Pregătește valoarea internă a unei celule pentru editare în format românesc:
 * numerele zecimale simple („850.5”, „-12.34”) apar cu virgulă („850,5”, „-12,34”).
 * Formulele („=...”), textul protejat („'...”) și celelalte șiruri rămân neschimbate.
 */
export function formatRawForRoEdit(raw: string): string {
  if (!raw || raw.startsWith('=') || raw.startsWith("'") || /^[+-]?0\d/.test(raw)) return raw;
  if (/^[+-]?\d+\.\d+$/.test(raw)) return raw.replace('.', ',');
  return raw;
}

function isNonEmptyCell(cells: Record<string, SheetCellData>, r: number, c: number): boolean {
  const raw = cells[cellKey(r, c)]?.raw;
  return raw !== undefined && raw.trim() !== '';
}

/**
 * Calculează celula țintă pentru Ctrl+Săgeată (ca în Excel):
 * - din interiorul unui bloc de date -> marginea blocului;
 * - din margine sau celulă goală -> prima celulă negoală în direcția dată (sau marginea grilei).
 */
export function findDataEdge(
  cells: Record<string, SheetCellData>,
  startRow: number,
  startCol: number,
  dRow: number,
  dCol: number,
  maxRowCount: number,
  maxColCount: number,
  /** Rândurile sau coloanele de pe drum care nu se văd: se trece peste ele ca și cum n-ar fi. */
  isHidden: (at: number) => boolean = () => false,
): { row: number; col: number } {
  const step = (row: number, col: number) => {
    do {
      row += dRow;
      col += dCol;
    } while (row >= 0 && row < maxRowCount && col >= 0 && col < maxColCount && isHidden(dRow !== 0 ? row : col));
    return [row, col];
  };
  const [nextR, nextC] = step(startRow, startCol);
  if (nextR < 0 || nextR >= maxRowCount || nextC < 0 || nextC >= maxColCount) {
    return { row: startRow, col: startCol };
  }

  const startHas = isNonEmptyCell(cells, startRow, startCol);
  const nextHas = isNonEmptyCell(cells, nextR, nextC);

  if (startHas && nextHas) {
    let r = nextR;
    let c = nextC;
    while (true) {
      const [tr, tc] = step(r, c);
      if (tr < 0 || tr >= maxRowCount || tc < 0 || tc >= maxColCount) break;
      if (!isNonEmptyCell(cells, tr, tc)) break;
      r = tr;
      c = tc;
    }
    return { row: r, col: c };
  }

  // Sari peste spațiul gol până la următoarea celulă negoală (scanăm cheile existente pentru viteză)
  if (dRow !== 0) {
    let best: number | null = null;
    for (const [k, cell] of Object.entries(cells)) {
      if ((cell.raw ?? '').trim() === '') continue;
      const [rs, cs] = k.split(',');
      const r = Number(rs);
      const c = Number(cs);
      if (c !== startCol || !Number.isInteger(r) || isHidden(r)) continue;
      if (dRow > 0 && r > startRow && r < maxRowCount) {
        if (best === null || r < best) best = r;
      } else if (dRow < 0 && r < startRow && r >= 0) {
        if (best === null || r > best) best = r;
      }
    }
    return { row: best ?? (dRow > 0 ? maxRowCount - 1 : 0), col: startCol };
  }

  let bestCol: number | null = null;
  for (const [k, cell] of Object.entries(cells)) {
    if ((cell.raw ?? '').trim() === '') continue;
    const [rs, cs] = k.split(',');
    const r = Number(rs);
    const c = Number(cs);
    if (r !== startRow || !Number.isInteger(c) || isHidden(c)) continue;
    if (dCol > 0 && c > startCol && c < maxColCount) {
      if (bestCol === null || c < bestCol) bestCol = c;
    } else if (dCol < 0 && c < startCol && c >= 0) {
      if (bestCol === null || c > bestCol) bestCol = c;
    }
  }
  return { row: startRow, col: bestCol ?? (dCol > 0 ? maxColCount - 1 : 0) };
}

/** Ultima celulă folosită (colțul dreapta-jos al zonei cu date), pentru Ctrl+End. */
export function findLastUsedCell(cells: Record<string, SheetCellData>): { row: number; col: number } {
  let maxRow = -1;
  let maxCol = -1;
  for (const k of keysOf(cells)) {
    const comma = k.indexOf(',');
    const r = Number(k.slice(0, comma));
    const c = Number(k.slice(comma + 1));
    // Textul se citește doar la celulele care pot muta marginea.
    if (!(r > maxRow || c > maxCol) || (cells[k].raw ?? '').trim() === '') continue;
    if (Number.isInteger(r) && r > maxRow) maxRow = r;
    if (Number.isInteger(c) && c > maxCol) maxCol = c;
  }
  if (maxRow < 0 || maxCol < 0) return { row: 0, col: 0 };
  return { row: maxRow, col: maxCol };
}

/**
 * Calculează ultimul rând până la care umple dublu-clicul pe mânerul de umplere:
 * urmărește datele contigue din coloana vecină stânga (sau dreapta, dacă stânga e goală).
 */
export function findFillDownTargetRow(
  cells: Record<string, SheetCellData>,
  srcMaxRow: number,
  srcMinCol: number,
  srcMaxCol: number,
  maxRowCount: number,
): number | null {
  const candidates: number[] = [];
  if (srcMinCol > 0) candidates.push(srcMinCol - 1);
  if (srcMaxCol + 1 < MAX_GRID_COLS) candidates.push(srcMaxCol + 1);

  for (const adjCol of candidates) {
    if (srcMaxRow + 1 >= maxRowCount) continue;
    if (!isNonEmptyCell(cells, srcMaxRow + 1, adjCol)) continue;
    let r = srcMaxRow + 1;
    while (r + 1 < maxRowCount && isNonEmptyCell(cells, r + 1, adjCol)) {
      r += 1;
    }
    return r;
  }
  return null;
}

export function cellKey(row: number, col: number): string {
  return `${row},${col}`;
}

export function colIndexToName(col: number): string {
  let n = col + 1;
  let name = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

export function colNameToIndex(name: string): number {
  let col = 0;
  const upper = name.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    const code = upper.charCodeAt(i);
    if (code < 65 || code > 90) return -1;
    col = col * 26 + (code - 64);
  }
  return col - 1;
}

export function formatCellAddress(row: number, col: number): string {
  return `${colIndexToName(col)}${row + 1}`;
}

export function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,6})$/.exec(ref.trim());
  if (!m) return null;
  const col = colNameToIndex(m[1]);
  const row = Number(m[2]) - 1;
  if (col < 0 || row < 0) return null;
  return { row, col };
}

/**
 * Shifts relative cell references in a formula by (deltaRow, deltaCol),
 * preserving `$A$1` absolute row/col anchors and leaving string literals untouched.
 */
function readDoubleQuotedSegment(body: string, start: number): number {
  let i = start + 1;
  while (i < body.length) {
    if (body[i] === '"') {
      if (body[i + 1] === '"') {
        i += 2;
      } else {
        i++;
        break;
      }
    } else {
      i++;
    }
  }
  return i;
}

function readSingleQuotedSegment(body: string, start: number): { end: number; unquoted: string } | null {
  let i = start + 1;
  let name = '';
  while (i < body.length) {
    if (body[i] === "'") {
      if (body[i + 1] === "'") {
        name += "'";
        i += 2;
      } else {
        return { end: i + 1, unquoted: name };
      }
    } else {
      name += body[i];
      i++;
    }
  }
  return null;
}

export function validateSheetName(
  name: string,
  existingNames: string[],
  ownName?: string,
): string | null {
  const trimmed = name.trim();
  if (trimmed.length === 0 || trimmed.length > 31) {
    return 'Numele foii trebuie să aibă între 1 și 31 de caractere.';
  }
  if (/[\\/?*[\]:;]/.test(trimmed)) {
    return 'Numele foii nu poate conține \\ / ? * [ ] : ;.';
  }
  if (trimmed.startsWith("'") || trimmed.endsWith("'")) {
    return "Numele foii nu poate începe sau se termina cu '.";
  }
  const lower = trimmed.toLowerCase();
  const ownLower = ownName?.trim().toLowerCase();
  if (lower !== ownLower && existingNames.some((n) => n.trim().toLowerCase() === lower)) {
    return 'Există deja o foaie cu acest nume.';
  }
  return null;
}

export function nextDefaultSheetName(existingNames: string[]): string {
  const taken = new Set(existingNames.map((n) => n.trim().toLowerCase()));
  let n = existingNames.length + 1;
  while (taken.has(`foaia ${n}`)) {
    n++;
  }
  return `Foaia ${n}`;
}

export function shiftFormulaReferences(
  raw: string,
  deltaRow: number,
  deltaCol: number,
): string {
  if (!raw.startsWith('=') || (deltaRow === 0 && deltaCol === 0)) return raw;
  const body = raw.slice(1);
  let out = '=';
  let i = 0;
  while (i < body.length) {
    if (body[i] === '"') {
      const end = readDoubleQuotedSegment(body, i);
      out += body.slice(i, end);
      i = end;
      continue;
    }
    if (body[i] === "'") {
      const seg = readSingleQuotedSegment(body, i);
      if (seg) {
        out += body.slice(i, seg.end);
        i = seg.end;
        continue;
      }
    }

    const slice = body.slice(i);
    const refMatch = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,6})(?![A-Za-z0-9_(!])/.exec(slice);
    if (refMatch) {
      const prevChar = i > 0 ? body[i - 1] : '';
      if (!/[A-Za-z0-9_]/.test(prevChar)) {
        const colAbs = refMatch[1] === '$';
        const colIdx = colNameToIndex(refMatch[2]);
        const rowAbs = refMatch[3] === '$';
        const rowIdx = Number(refMatch[4]) - 1;
        if (colIdx >= 0 && rowIdx >= 0) {
          const nextCol = colAbs ? colIdx : colIdx + deltaCol;
          const nextRow = rowAbs ? rowIdx : rowIdx + deltaRow;
          if (nextCol < 0 || nextRow < 0) {
            out += '#REF!';
          } else {
            out += `${colAbs ? '$' : ''}${colIndexToName(nextCol)}${rowAbs ? '$' : ''}${nextRow + 1}`;
          }
          i += refMatch[0].length;
          continue;
        }
      }
    }

    out += body[i];
    i++;
  }
  return out;
}

/**
 * Clones a cell for fill-handle or paste operations: shifts relative formula
 * references by (deltaRow, deltaCol) and drops any cached `value` on formulas
 * so stale cached results (e.g. imported `_xlfn.XLOOKUP`) never leak into copies.
 */
export function cloneCellForCopy(
  srcCell: SheetCellData,
  deltaRow: number,
  deltaCol: number,
): SheetCellData {
  const cloned: SheetCellData = structuredClone(srcCell);
  if (!cloned.isText && cloned.raw.startsWith('=')) {
    if (deltaRow !== 0 || deltaCol !== 0) {
      cloned.raw = shiftFormulaReferences(cloned.raw, deltaRow, deltaCol);
    }
    cloned.value = undefined;
  }
  return cloned;
}

/** Formula rescrisă de o mutare: valoarea din fișier se ține doar unde motorul nostru nu o poate recalcula. */
function movedFormulaCell(cell: SheetCellData, raw: string): SheetCellData {
  return {
    raw,
    ...(cell.style ? { style: cell.style } : {}),
    ...(cell.value !== undefined && hasUnsupportedReference(raw) ? { value: cell.value } : {}),
  };
}

/** Copiile vechi au doar `structureEdited`, fără listă: rămân așa, ca salvarea să ceară refacerea. */
function withStructureOp(sheet: SheetTabData, op: StructureOp): SheetTabData {
  if (sheet.structureEdited && !sheet.structureOps) return sheet;
  return { ...sheet, structureOps: [...(sheet.structureOps ?? []), { ...op }] };
}

export function applyStructureChange(sheet: SheetTabData, op: StructureOp): SheetTabData {
  if (op.count <= 0) return sheet;

  const nextCells: Record<string, SheetCellData> = {};
  const d0 = op.index;
  const d1 = op.index + op.count - 1;

  for (const [key, cell] of Object.entries(sheet.cells)) {
    const [rStr, cStr] = key.split(',');
    const r = Number(rStr);
    const c = Number(cStr);
    if (!Number.isInteger(r) || !Number.isInteger(c)) continue;

    let nr = r;
    let nc = c;
    if (op.axis === 'row') {
      if (op.kind === 'insert') {
        if (r >= op.index) nr = r + op.count;
        if (nr >= EXCEL_MAX_ROWS) continue;
      } else {
        if (r >= d0 && r <= d1) continue;
        if (r > d1) nr = r - op.count;
      }
    } else {
      if (op.kind === 'insert') {
        if (c >= op.index) nc = c + op.count;
        if (nc >= EXCEL_MAX_COLS) continue;
      } else {
        if (c >= d0 && c <= d1) continue;
        if (c > d1) nc = c - op.count;
      }
    }

    if (!cell.isText && cell.raw.startsWith('=')) {
      const nextRaw = adjustFormulaForStructureChangeIn(cell.raw, op, {
        formulaSheetName: sheet.name,
        changedSheetName: sheet.name,
      });
      nextCells[cellKey(nr, nc)] = movedFormulaCell(cell, nextRaw);
    } else {
      nextCells[cellKey(nr, nc)] = { ...cell };
    }
  }

  let nextColWidths = sheet.colWidths ? { ...sheet.colWidths } : undefined;
  if (op.axis === 'col' && sheet.colWidths) {
    nextColWidths = {};
    for (const [cStr, w] of Object.entries(sheet.colWidths)) {
      const c = Number(cStr);
      if (!Number.isInteger(c)) continue;
      let nc = c;
      if (op.kind === 'insert') {
        if (c >= op.index) nc = c + op.count;
        if (nc >= EXCEL_MAX_COLS) continue;
      } else {
        if (c >= d0 && c <= d1) continue;
        if (c > d1) nc = c - op.count;
      }
      nextColWidths[nc] = w;
    }
  }

  const nextRowHeights =
    op.axis === 'row' && sheet.rowHeights
      ? shiftRowHeights(sheet.rowHeights, op.kind, op.index, op.count, EXCEL_MAX_ROWS)
      : sheet.rowHeights;

  let nextMerges = sheet.merges ? [...sheet.merges] : undefined;
  if (sheet.merges) {
    nextMerges = [];
    for (const m of sheet.merges) {
      let startRow = m.startRow;
      let endRow = m.endRow;
      let startCol = m.startCol;
      let endCol = m.endCol;

      if (op.axis === 'row') {
        if (op.kind === 'insert') {
          if (startRow >= op.index) startRow += op.count;
          if (endRow >= op.index) endRow += op.count;
          if (startRow >= EXCEL_MAX_ROWS) continue;
          endRow = Math.min(endRow, EXCEL_MAX_ROWS - 1);
        } else {
          if (startRow >= d0 && endRow <= d1) continue;
          if (startRow >= d0 && startRow <= d1) startRow = d0;
          else if (startRow > d1) startRow -= op.count;
          if (endRow >= d0 && endRow <= d1) endRow = d0 - 1;
          else if (endRow > d1) endRow -= op.count;
        }
      } else {
        if (op.kind === 'insert') {
          if (startCol >= op.index) startCol += op.count;
          if (endCol >= op.index) endCol += op.count;
          if (startCol >= EXCEL_MAX_COLS) continue;
          endCol = Math.min(endCol, EXCEL_MAX_COLS - 1);
        } else {
          if (startCol >= d0 && endCol <= d1) continue;
          if (startCol >= d0 && startCol <= d1) startCol = d0;
          else if (startCol > d1) startCol -= op.count;
          if (endCol >= d0 && endCol <= d1) endCol = d0 - 1;
          else if (endCol > d1) endCol -= op.count;
        }
      }

      if (startRow > endRow || startCol > endCol) continue;
      if (startRow === endRow && startCol === endCol) continue;
      nextMerges.push({ startRow, startCol, endRow, endCol });
    }
  }

  const nextCharts = adjustChartsForStructureChange(
    sheet.charts,
    sheet.name,
    sheet.name,
    op,
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLS,
  );

  const nextValidations = adjustValidationsForStructureChange(
    sheet.validations,
    sheet.name,
    sheet.name,
    op,
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLS,
  );

  return {
    ...withStructureOp(sheet, op),
    cells: nextCells,
    ...(nextColWidths !== undefined ? { colWidths: nextColWidths } : {}),
    ...(nextRowHeights !== undefined ? { rowHeights: nextRowHeights } : {}),
    ...shiftHidden(sheet, op.axis, op.kind, op.index, op.count),
    ...(nextMerges !== undefined ? { merges: nextMerges } : {}),
    ...(nextValidations !== undefined ? { validations: nextValidations } : {}),
    ...(nextCharts !== undefined ? { charts: nextCharts } : {}),
  };
}

export function applyStructureChangeToWorkbook(
  sheets: SheetTabData[],
  sheetIdx: number,
  op: StructureOp,
): SheetTabData[] {
  if (op.count <= 0 || sheetIdx < 0 || sheetIdx >= sheets.length) return sheets;
  const changedSheetName = sheets[sheetIdx].name;
  const moved = sheets.map((sheet, idx) => {
    if (idx === sheetIdx) {
      return applyStructureChange(sheet, op);
    }
    let anyChanged = false;
    const nextCells: Record<string, SheetCellData> = {};
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (!cell.isText && cell.raw.startsWith('=')) {
        const nextRaw = adjustFormulaForStructureChangeIn(cell.raw, op, {
          formulaSheetName: sheet.name,
          changedSheetName,
        });
        if (nextRaw !== cell.raw) anyChanged = true;
        nextCells[key] = nextRaw !== cell.raw ? movedFormulaCell(cell, nextRaw) : cell;
      } else {
        nextCells[key] = cell;
      }
    }
    const nextCharts = adjustChartsForStructureChange(
      sheet.charts,
      sheet.name,
      changedSheetName,
      op,
      EXCEL_MAX_ROWS,
      EXCEL_MAX_COLS,
    );
    const nextValidations = adjustValidationsForStructureChange(
      sheet.validations,
      sheet.name,
      changedSheetName,
      op,
      EXCEL_MAX_ROWS,
      EXCEL_MAX_COLS,
    );
    const chartsChanged = nextCharts !== sheet.charts;
    const validationsChanged = nextValidations !== sheet.validations;
    if (!anyChanged && !chartsChanged && !validationsChanged) return sheet;
    return {
      ...sheet,
      cells: anyChanged ? nextCells : sheet.cells,
      ...(chartsChanged ? { charts: nextCharts } : {}),
      ...(validationsChanged ? { validations: nextValidations } : {}),
    };
  });
  return moved.map((sheet, idx) => {
    const pivots = movePivots(sheets[idx], changedSheetName, op);
    return pivots === sheets[idx].pivots ? sheet : { ...sheet, pivots };
  });
}

export function createDefaultWorkbook(title = 'Tabel fără titlu.xlsx'): SheetWorkbook {
  return {
    title,
    sheets: [
      {
        id: 'sheet-1',
        name: 'Foaia 1',
        cells: {},
        colWidths: {},
      },
    ],
  };
}

class FormulaError extends Error {
  readonly code: string;
  constructor(code: string) {
    super(code);
    this.code = code;
  }
}

type Token =
  | { type: 'num'; value: number }
  | { type: 'str'; value: string }
  | { type: 'bool'; value: boolean }
  | { type: 'error'; value: string }
  | { type: 'sheet'; name: string }
  | { type: 'ident'; value: string }
  | { type: 'op'; value: string }
  | { type: 'lparen' }
  | { type: 'rparen' }
  | { type: 'sep' }
  | { type: 'colon' };

function tokenizeFormula(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const len = expr.length;

  while (i < len) {
    const ch = expr[i];
    if (ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n') {
      i++;
      continue;
    }

    if (ch === '"') {
      i++;
      let str = '';
      while (i < len) {
        if (expr[i] === '"') {
          if (expr[i + 1] === '"') {
            str += '"';
            i += 2;
          } else {
            i++;
            break;
          }
        } else {
          str += expr[i];
          i++;
        }
      }
      tokens.push({ type: 'str', value: str });
      continue;
    }

    if (ch === "'") {
      const seg = readSingleQuotedSegment(expr, i);
      if (seg && expr[seg.end] === '!') {
        tokens.push({ type: 'sheet', name: seg.unquoted });
        i = seg.end + 1;
        continue;
      }
      throw new FormulaError('#VALUE!');
    }

    if (ch === '[') {
      const extMatch = /^(\[[^\]]+\][^!\s()+\-*/^=<>&,;:"']+)!/.exec(expr.slice(i));
      if (extMatch) {
        tokens.push({ type: 'sheet', name: extMatch[1] });
        i += extMatch[0].length;
        continue;
      }
      throw new FormulaError('#VALUE!');
    }

    if ((ch >= '0' && ch <= '9') || (ch === '.' && i + 1 < len && expr[i + 1] >= '0' && expr[i + 1] <= '9')) {
      const start = i;
      while (i < len && ((expr[i] >= '0' && expr[i] <= '9') || expr[i] === '.')) {
        i++;
      }
      const num = Number(expr.slice(start, i));
      if (!Number.isFinite(num)) throw new FormulaError('#VALUE!');
      tokens.push({ type: 'num', value: num });
      continue;
    }

    const slice = expr.slice(i);
    // Excel scrie în fișier prefixul la funcțiile mai noi; pe cea asta o calculăm.
    if (ch === '_' && /^_xlfn\.(?=AGGREGATE\()/i.test(slice)) {
      i += 6;
      continue;
    }
    const sheet3dMatch = /^([\p{L}_][\p{L}\p{N}_.]*:[\p{L}_][\p{L}\p{N}_.]*)!/u.exec(slice);
    if (sheet3dMatch) {
      tokens.push({ type: 'sheet', name: sheet3dMatch[1] });
      i += sheet3dMatch[0].length;
      continue;
    }
    const sheetMatch = /^([\p{L}_][\p{L}\p{N}_.]*)!/u.exec(slice);
    if (sheetMatch) {
      tokens.push({ type: 'sheet', name: sheetMatch[1] });
      i += sheetMatch[0].length;
      continue;
    }

    if ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch === '$' || ch === '_') {
      const start = i;
      while (
        i < len &&
        ((expr[i] >= 'A' && expr[i] <= 'Z') ||
          (expr[i] >= 'a' && expr[i] <= 'z') ||
          (expr[i] >= '0' && expr[i] <= '9') ||
          expr[i] === '$' ||
          expr[i] === '_')
      ) {
        i++;
      }
      const rawIdent = expr.slice(start, i);
      const upper = rawIdent.toUpperCase();
      if (upper === 'TRUE') {
        tokens.push({ type: 'bool', value: true });
      } else if (upper === 'FALSE') {
        tokens.push({ type: 'bool', value: false });
      } else {
        tokens.push({ type: 'ident', value: rawIdent });
      }
      continue;
    }

    if (ch === '(') {
      tokens.push({ type: 'lparen' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'rparen' });
      i++;
      continue;
    }
    if (ch === ',' || ch === ';') {
      tokens.push({ type: 'sep' });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ type: 'colon' });
      i++;
      continue;
    }

    const two = expr.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=') {
      tokens.push({ type: 'op', value: two });
      i += 2;
      continue;
    }

    if (ch === '#') {
      const errMatch = /^#(?:[A-Z0-9/]+[!?]|N\/A)/i.exec(expr.slice(i));
      if (errMatch) {
        tokens.push({ type: 'error', value: errMatch[0].toUpperCase() });
        i += errMatch[0].length;
        continue;
      }
    }

    if ('+-*/^=<>&'.includes(ch)) {
      tokens.push({ type: 'op', value: ch });
      i++;
      continue;
    }

    throw new FormulaError('#VALUE!');
  }

  return tokens;
}

/** Funcții care arată ca o adresă de celulă: spațiul dinaintea parantezei lor nu e intersecție. */
const CELL_LIKE_FUNCTIONS = new Set(['LOG10', 'ATAN2', 'DAYS360', 'BIN2DEC', 'BIN2HEX', 'BIN2OCT', 'DEC2BIN', 'DEC2HEX', 'DEC2OCT', 'HEX2BIN', 'HEX2DEC', 'HEX2OCT', 'OCT2BIN', 'OCT2DEC', 'OCT2HEX']);

/** Spațiile dintre `before` și `after` nu înseamnă nimic (altfel pot fi operatorul de intersecție). */
function isIgnorableSpace(before: string, after: string): boolean {
  const prev = before.slice(-1);
  // `< >` sau `* *` lipite ar deveni alt operator.
  if (prev && ['<>', '<=', '>=', '**'].includes(prev + after)) return false;
  if ('(,;+-*/^&=<>:{@'.includes(prev) || '),;+-*/^&=<>:}%'.includes(after)) return true;
  if (after !== '(') return false;
  const word = /[\p{L}_][\p{L}\p{N}_.]*$/u.exec(before)?.[0];
  if (!word) return false;
  return CELL_LIKE_FUNCTIONS.has(word.toUpperCase()) || !/^[A-Za-z]{1,3}\d+$/.test(word);
}

/**
 * Forma formulei pentru OOXML (.xlsx): `;` dintre argumente devine `,` și dispar spațiile fără înțeles.
 * Restul rămâne literă cu literă: o formulă greșită trebuie să rămână greșită (motorul o salvează ca
 * text), spațiul de intersecție rămâne, iar `;` dintr-o matrice `{1;2}` desparte rânduri.
 */
export function normalizeFormulaForOoxml(raw: string): string {
  if (!raw.startsWith('=')) return raw;
  let out = '';
  let braces = 0;
  let i = 1;
  while (i < raw.length) {
    const ch = raw[i];
    let end = i + 1;
    if (ch === '"' || ch === "'") {
      // Text sau nume de foaie; ghilimelele dublate se citesc ca două bucăți la rând.
      const close = raw.indexOf(ch, end);
      end = close < 0 ? raw.length : close + 1;
    } else if (ch === '[') {
      let depth = 1;
      while (end < raw.length && depth > 0) {
        if (raw[end] === "'") end++;
        else if (raw[end] === '[') depth++;
        else if (raw[end] === ']') depth--;
        end++;
      }
    } else if (/\s/.test(ch)) {
      while (end < raw.length && /\s/.test(raw[end])) end++;
      if (end < raw.length && !isIgnorableSpace(out, raw[end])) out += raw.slice(i, end);
      i = end;
      continue;
    }
    else if (ch === '!') {
      // Foaia `TRUE` sau `FALSE` fără apostrofuri strică tot fișierul.
      out = out.replace(/(^|[(,;+\-*/^&=<>: ])(TRUE|FALSE)$/i, "$1'$2'");
    }
    if (ch === '{') braces++;
    else if (ch === '}') braces--;
    out += ch === ';' && braces <= 0 ? ',' : raw.slice(i, end);
    i = end;
  }
  return `=${out}`;
}

function toNumber(val: CellScalar): number {
  if (val === null || val === '') return 0;
  if (typeof val === 'number') return val;
  if (typeof val === 'boolean') return val ? 1 : 0;
  const trimmed = val.trim();
  if (trimmed === '') return 0;
  if (isFormulaErrorValue(trimmed)) throw new FormulaError(trimmed.toUpperCase());
  const n = Number(trimmed);
  if (!Number.isFinite(n)) throw new FormulaError('#VALUE!');
  return n;
}

function toBool(val: CellScalar): boolean {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val !== 0;
  if (val === null || val === '') return false;
  if (val.toUpperCase() === 'TRUE') return true;
  if (val.toUpperCase() === 'FALSE') return false;
  throw new FormulaError('#VALUE!');
}

function compareScalars(a: CellScalar, b: CellScalar): number {
  if (a === null && b === null) return 0;
  if (a === null) {
    if (typeof b === 'number') return 0 - b;
    if (typeof b === 'boolean') return b ? -1 : 0;
    return ''.localeCompare(String(b).toLowerCase(), 'ro-RO');
  }
  if (b === null) {
    if (typeof a === 'number') return a - 0;
    if (typeof a === 'boolean') return a ? 1 : 0;
    return a.toLowerCase().localeCompare('', 'ro-RO');
  }
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
  return String(a).toLowerCase().localeCompare(String(b).toLowerCase(), 'ro-RO');
}

/** `#`, `@`, LET, LAMBDA: se salvează bine, dar motorul de aici nu le calculează. */
function usesExcelOnlySyntax(raw: string): boolean {
  const code = raw
    .replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]/g, '')
    .replace(/#(?:REF!|N\/A|DIV\/0!|VALUE!|NAME\?|NUM!|NULL!)/gi, '');
  return /[#@]|\b(?:LET|LAMBDA)\s*\(/i.test(code);
}

/**
 * True when a formula uses a reference this engine cannot resolve: another workbook
 * (`[1]Foaie!A1`) or a structured table (`Tabel[[#This Row],[Preț]]`). Both need `[`
 * outside string literals.
 */
export function hasUnsupportedReference(raw: string): boolean {
  if (!raw.startsWith('=')) return false;
  return raw.replace(/"(?:[^"]|"")*"/g, '').includes('[');
}

export function evaluateWorkbookSheet(
  sheets: SheetTabData[],
  sheetIdx: number,
): Record<string, CellScalar> {
  if (sheetIdx < 0 || sheetIdx >= sheets.length) return {};
  return createWorkbookEvaluator(sheets)(sheetIdx);
}

/** Calculul foilor aceluiași registru; `formula` evaluează o formulă care nu stă într-o celulă. */
export interface WorkbookEvaluator {
  (sheetIdx: number): Record<string, CellScalar>;
  /**
   * Formula unei reguli de formatare, ca și cum ar sta în celula `at`. Întoarce `undefined` dacă are
   * ceva ce nu știm calcula; o eroare Excel se întoarce ca text (`#DIV/0!`).
   */
  formula: (sheetIdx: number, raw: string, at: { row: number; col: number }) => CellScalar | undefined;
  /** Același calcul pentru altă versiune a registrului: se reiau doar celulele atinse și ce depinde de ele. */
  next: (sheets: SheetTabData[]) => WorkbookEvaluator;
  /** Printre formulele calculate până acum e un SUBTOTAL sau un AGGREGATE. */
  hasSubtotals: () => boolean;
}

/** O zonă citită de o formulă; `sheet` lipsește când e pe foaia formulei. */
interface FormulaRef {
  sheet?: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

interface ParsedFormula {
  tokens: Token[];
  /** Formula nu se poate citi: eroarea apare la calcul. */
  error?: unknown;
  /** Tot ce ar putea citi formula (și ramurile nealese ale lui IF). */
  refs: FormulaRef[];
  /** Rezultatul depinde de ziua de azi. */
  usesToday: boolean;
  /** SUBTOTAL sau AGGREGATE: rezultatul depinde și de rândurile ascunse. */
  subtotal: boolean;
}

const NO_REFS: FormulaRef[] = [];

function parseFormula(raw: string): ParsedFormula {
  let tokens: Token[];
  try {
    tokens = tokenizeFormula(raw.slice(1));
  } catch (error) {
    return { tokens: [], error, refs: NO_REFS, usesToday: false, subtotal: false };
  }
  const refs: FormulaRef[] = [];
  let usesToday = false;
  let subtotal = false;
  let i = 0;
  while (i < tokens.length) {
    let sheet: string | undefined;
    const t = tokens[i];
    if (t.type === 'sheet') {
      sheet = t.name;
      i++;
      if (i >= tokens.length) break;
    }
    const curr = tokens[i];
    if (curr.type !== 'ident') {
      i++;
      continue;
    }
    if (tokens[i + 1]?.type === 'lparen') {
      const fn = curr.value.toUpperCase();
      if (fn === 'TODAY') usesToday = true;
      else if (fn === 'SUBTOTAL' || fn === 'AGGREGATE') subtotal = true;
      i++;
      continue;
    }
    const p1 = parseCellRef(curr.value);
    if (!p1) {
      i++;
      continue;
    }
    const endTok = tokens[i + 2];
    const p2 = tokens[i + 1]?.type === 'colon' && endTok?.type === 'ident' ? parseCellRef(endTok.value) : null;
    const last = p2 ?? p1;
    refs.push({
      ...(sheet !== undefined ? { sheet } : {}),
      r1: Math.min(p1.row, last.row),
      c1: Math.min(p1.col, last.col),
      r2: Math.max(p1.row, last.row),
      c2: Math.max(p1.col, last.col),
    });
    i += p2 ? 3 : 1;
  }
  return { tokens, refs, usesToday, subtotal };
}

/** O formulă calculată, legată de celulele pe care le citește. */
interface FormulaNode {
  sIdx: number;
  key: string;
  raw: string;
  /** Formula din celulă s-a schimbat: legăturile ei nu mai contează. */
  dead?: true;
}

/** O zonă mare, citită de una sau mai multe formule. */
interface RangeNode {
  r1: number;
  r2: number;
  readers: FormulaNode[];
}

/** Zonele de cel mult atâtea celule se leagă celulă cu celulă. */
const SMALL_RANGE = 24;
/** Zonele mai late nu se mai trec pe coloane. */
const WIDE_RANGE = 64;

/** Cine citește celulele unei foi. */
interface Readers {
  cells: Map<string, FormulaNode[]>;
  ranges: Map<string, RangeNode>;
  byCol: Map<number, RangeNode[]>;
  wide: { range: RangeNode; c1: number; c2: number }[];
}

/** Calculul unei foi. `values` e predat afară când e complet, deci apoi nu se mai scrie în el. */
interface SheetState {
  values: Record<string, CellScalar | undefined>;
  complete: boolean;
  /** Formulele: 1 = i se adună dependențele, 2 = calculată. */
  state: Map<string, 1 | 2>;
  nodes: Map<string, FormulaNode>;
  readers: Readers;
}

/** Ce rămâne de la o versiune a registrului la alta. */
interface EngineState {
  sheets: SheetTabData[];
  states: SheetState[];
  parsed: Map<string, ParsedFormula>;
  /** S-a întâlnit o referință circulară: rezultatul depinde de ordine, deci se reia tot de la capăt. */
  circular: boolean;
  /** Cu referințe circulare: foile au fost calculate toate, în ordinea din registru. */
  ordered: boolean;
  usesToday: boolean;
  /** Formulele care depind de rândurile ascunse. */
  subtotals: FormulaNode[];
  /** Legături rămase de la formule înlocuite; când se adună prea multe, se ia de la capăt. */
  dead: number;
  day: string;
  version: number;
}

/** Mai multe schimbări deodată (sortare, inserări): e mai ieftin să se recalculeze tot. */
const MAX_INCREMENTAL_CHANGES = 20_000;
const MAX_DEAD_NODES = 50_000;

const isFormulaCell = (cell: SheetCellData | undefined): cell is SheetCellData =>
  cell !== undefined && !cell.isText && cell.raw.startsWith('=');

const newSheetState = (): SheetState => ({
  values: {},
  complete: false,
  state: new Map(),
  nodes: new Map(),
  readers: { cells: new Map(), ranges: new Map(), byCol: new Map(), wide: [] },
});

function newEngineState(sheets: SheetTabData[], parsed: Map<string, ParsedFormula> = new Map()): EngineState {
  for (const sheet of sheets) readKeys(sheet.cells);
  return {
    sheets,
    states: sheets.map(newSheetState),
    parsed,
    circular: false,
    ordered: false,
    usesToday: false,
    subtotals: [],
    dead: 0,
    day: new Date().toDateString(),
    version: 0,
  };
}

function addReader(readers: Readers, ref: FormulaRef, node: FormulaNode): void {
  const { r1, r2, c1, c2 } = ref;
  if ((r2 - r1 + 1) * (c2 - c1 + 1) <= SMALL_RANGE) {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const key = cellKey(r, c);
        const list = readers.cells.get(key);
        if (!list) readers.cells.set(key, [node]);
        else if (list[list.length - 1] !== node) list.push(node);
      }
    }
    return;
  }
  const id = `${r1},${c1},${r2},${c2}`;
  let range = readers.ranges.get(id);
  if (!range) {
    range = { r1, r2, readers: [] };
    readers.ranges.set(id, range);
    if (c2 - c1 >= WIDE_RANGE) readers.wide.push({ range, c1, c2 });
    else {
      for (let c = c1; c <= c2; c++) {
        const list = readers.byCol.get(c);
        if (list) list.push(range);
        else readers.byCol.set(c, [range]);
      }
    }
  }
  if (range.readers[range.readers.length - 1] !== node) range.readers.push(node);
}

/**
 * Aduce calculul la versiunea `sheets`: șterge rezultatele celulelor schimbate și ale tuturor formulelor
 * care le citesc, direct sau prin altele. `null` = trebuie recalculat tot.
 */
function invalidate(engine: EngineState, sheets: SheetTabData[]): { sIdx: number; key: string }[] | null {
  const before = engine.sheets;
  if (engine.circular || engine.dead > MAX_DEAD_NODES || before.length !== sheets.length) return null;
  const changed: (readonly string[])[] = [];
  let total = 0;
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].id !== before[i].id || sheets[i].name !== before[i].name) return null;
    const keys = changedKeys(before[i].cells, sheets[i].cells);
    changed.push(keys);
    total += keys.length;
  }
  const size = sheets.reduce((n, s) => n + keysOf(s.cells).length, 0);
  if (total > MAX_INCREMENTAL_CHANGES || total * 2 > size + 100) return null;

  const dirty = sheets.map(() => new Set<string>());
  const queue: { sIdx: number; key: string }[] = [];
  const mark = (sIdx: number, key: string) => {
    if (dirty[sIdx].has(key)) return;
    dirty[sIdx].add(key);
    queue.push({ sIdx, key });
  };
  changed.forEach((keys, sIdx) => keys.forEach((key) => mark(sIdx, key)));
  const day = new Date().toDateString();
  if (engine.usesToday && day !== engine.day) {
    engine.states.forEach((state, sIdx) => {
      for (const node of state.nodes.values()) {
        if (engine.parsed.get(node.raw)?.usesToday !== false) mark(sIdx, node.key);
      }
    });
  }
  engine.day = day;
  // Ascunderea nu schimbă nicio valoare, doar formulele care sar peste rândurile ascunse.
  const hiding = new Set(
    sheets.flatMap((s, i) =>
      s.hiddenRows !== before[i].hiddenRows || s.filterRows !== before[i].filterRows ? [s.name.toLowerCase()] : [],
    ),
  );
  if (hiding.size > 0) {
    engine.subtotals = engine.subtotals.filter((node) => !node.dead);
    for (const node of engine.subtotals) {
      const refs = engine.parsed.get(node.raw)?.refs;
      if (!refs || refs.some((r) => hiding.has((r.sheet ?? sheets[node.sIdx].name).toLowerCase()))) {
        mark(node.sIdx, node.key);
      }
    }
  }

  const seen = new Set<RangeNode>();
  for (let q = 0; q < queue.length; q++) {
    const { sIdx, key } = queue[q];
    const { readers } = engine.states[sIdx];
    const direct = readers.cells.get(key);
    if (direct) for (const node of direct) if (!node.dead) mark(node.sIdx, node.key);
    if (readers.ranges.size === 0) continue;
    const comma = key.indexOf(',');
    const row = Number(key.slice(0, comma));
    const col = Number(key.slice(comma + 1));
    const visit = (range: RangeNode) => {
      if (row < range.r1 || row > range.r2 || seen.has(range)) return;
      seen.add(range);
      for (const node of range.readers) if (!node.dead) mark(node.sIdx, node.key);
    };
    readers.byCol.get(col)?.forEach(visit);
    for (const { range, c1, c2 } of readers.wide) if (col >= c1 && col <= c2) visit(range);
  }

  dirty.forEach((keys, sIdx) => {
    if (keys.size === 0) return;
    const state = engine.states[sIdx];
    // Rezultatele versiunii vechi sunt deja afară: se lucrează pe o copie.
    if (state.complete) state.values = copyRecord(state.values, keysOf(before[sIdx].cells));
    const { cells } = sheets[sIdx];
    for (const key of keys) {
      const cell = cells[key];
      if (cell === undefined) delete state.values[key];
      else state.values[key] = undefined;
      state.state.delete(key);
      const node = state.nodes.get(key);
      if (node && (!isFormulaCell(cell) || cell.raw !== node.raw)) {
        node.dead = true;
        engine.dead++;
        state.nodes.delete(key);
      }
    }
  });
  return queue;
}

export function createWorkbookEvaluator(sheets: SheetTabData[]): WorkbookEvaluator {
  return evaluatorOf(sheets, newEngineState(sheets), []);
}

/** `dirty` = celulele șterse de `invalidate`, de recalculat pe foile deja complete. */
function evaluatorOf(
  sheets: SheetTabData[],
  engine: EngineState,
  dirty: { sIdx: number; key: string }[],
): WorkbookEvaluator {
  const { states, parsed } = engine;
  const version = engine.version;
  const tokenCache = new Map<string, Token[]>();
  const sheetIndexByName = new Map<string, number>();
  for (let i = 0; i < sheets.length; i++) {
    const lower = sheets[i].name.toLowerCase();
    if (!sheetIndexByName.has(lower)) {
      sheetIndexByName.set(lower, i);
    }
  }
  const findSheetIndex = (name: string): number => sheetIndexByName.get(name.toLowerCase()) ?? -1;

  const visiting = new Set<string>();

  /** Pozițiile celulelor unei foi, rând cu rând: ordinea de calcul. */
  const coordCache: ({ key: string; r: number; c: number }[] | undefined)[] = [];
  const coordsOf = (sIdx: number) =>
    (coordCache[sIdx] ??= keysOf(sheets[sIdx].cells)
      .map((key) => {
        const comma = key.indexOf(',');
        return { key, r: Number(key.slice(0, comma)), c: Number(key.slice(comma + 1)) };
      })
      .sort((a, b) => a.r - b.r || a.c - b.c));

  const parsedOf = (raw: string): ParsedFormula => {
    let found = parsed.get(raw);
    if (!found) {
      found = parseFormula(raw);
      // Formulele vechi, din istoric, nu se adună la nesfârșit.
      if (parsed.size > 300_000) parsed.clear();
      parsed.set(raw, found);
    }
    return found;
  };

  /** Formulele citite de o formulă; celulele cu valori simple nu au nevoie de ordine. */
  type CellDep = { sIdx: number; key: string };
  const getCellDependencies = (sIdx: number, key: string): CellDep[] => {
    const cell = sheets[sIdx].cells[key];
    if (!isFormulaCell(cell)) return [];
    const deps: CellDep[] = [];
    for (const ref of parsedOf(cell.raw).refs) {
      const targetIdx = ref.sheet === undefined ? sIdx : findSheetIndex(ref.sheet);
      if (targetIdx < 0) continue;
      const { cells } = sheets[targetIdx];
      const { r1, r2, c1, c2 } = ref;
      if ((r2 - r1 + 1) * (c2 - c1 + 1) <= keysOf(cells).length || (r1 === r2 && c1 === c2)) {
        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            const k = cellKey(r, c);
            if (isFormulaCell(cells[k])) deps.push({ sIdx: targetIdx, key: k });
          }
        }
      } else {
        for (const entry of coordsOf(targetIdx)) {
          if (
            entry.r >= r1 && entry.r <= r2 && entry.c >= c1 && entry.c <= c2 &&
            isFormulaCell(cells[entry.key])
          ) {
            deps.push({ sIdx: targetIdx, key: entry.key });
          }
        }
      }
    }
    return deps;
  };

  /** Ține minte cine citește ce, ca o schimbare să ajungă la formula asta. */
  const register = (sIdx: number, key: string, raw: string, formula: ParsedFormula) => {
    const { nodes } = states[sIdx];
    if (nodes.has(key)) return;
    const node: FormulaNode = { sIdx, key, raw };
    nodes.set(key, node);
    if (formula.usesToday) engine.usesToday = true;
    if (formula.subtotal) engine.subtotals.push(node);
    for (const ref of formula.refs) {
      const targetIdx = ref.sheet === undefined ? sIdx : findSheetIndex(ref.sheet);
      if (targetIdx >= 0) addReader(states[targetIdx].readers, ref, node);
    }
  };

  /** `at` = evaluare pentru o regulă de formatare: are în plus funcțiile folosite de reguli. */
  const runFormula = (sIdx: number, tokens: Token[], at?: { row: number; col: number }): CellScalar => {
      const collectRangeValues = (
        targetIdx: number,
        startRef: string,
        endRef: string,
      ): CellScalar[] => {
        if (targetIdx < 0) throw new FormulaError('#REF!');
        const p1 = parseCellRef(startRef);
        const p2 = parseCellRef(endRef);
        if (!p1 || !p2) throw new FormulaError('#REF!');
        const rMin = Math.min(p1.row, p2.row);
        const rMax = Math.max(p1.row, p2.row);
        const cMin = Math.min(p1.col, p2.col);
        const cMax = Math.max(p1.col, p2.col);
        if ((rMax - rMin + 1) * (cMax - cMin + 1) > MAX_GRID_ROWS * MAX_GRID_COLS) {
          throw new FormulaError('#REF!');
        }
        const vals: CellScalar[] = [];
        for (let r = rMin; r <= rMax; r++) {
          for (let c = cMin; c <= cMax; c++) {
            vals.push(evalCell(targetIdx, cellKey(r, c)));
          }
        }
        return vals;
      };

      const evalExpressionTokens = (exprTokens: Token[]): CellScalar => {
        if (exprTokens.length === 0) return '';
        let pos = 0;
        const peek = () => exprTokens[pos];
        const consume = () => exprTokens[pos++];

        const evalArgSlice = (slice: Token[]): CellScalar[] => {
          if (
            slice.length === 3 &&
            slice[0]?.type === 'ident' &&
            slice[1]?.type === 'colon' &&
            slice[2]?.type === 'ident'
          ) {
            return collectRangeValues(sIdx, slice[0].value, slice[2].value);
          }
          if (
            slice.length === 4 &&
            slice[0]?.type === 'sheet' &&
            slice[1]?.type === 'ident' &&
            slice[2]?.type === 'colon' &&
            slice[3]?.type === 'ident'
          ) {
            return collectRangeValues(
              findSheetIndex(slice[0].name),
              slice[1].value,
              slice[3].value,
            );
          }
          return [evalExpressionTokens(slice)];
        };

        /** Zona dintr-un argument. Un calcul pe matrice nu îl știm face: rămâne valoarea din fișier. */
        const areaOf = (slice: Token[]): { target: number; r1: number; c1: number; r2: number; c2: number } => {
          const [first, ...rest] = slice;
          const target = first?.type === 'sheet' ? findSheetIndex(first.name) : sIdx;
          const parts = first?.type === 'sheet' ? rest : slice;
          const [a, colon, b] = parts;
          const from = a?.type === 'ident' ? parseCellRef(a.value) : null;
          const to = parts.length === 1 ? from : colon?.type === 'colon' && b?.type === 'ident' ? parseCellRef(b.value) : null;
          if (!from || !to || parts.length === 2 || parts.length > 3) throw new FormulaError('#NAME?');
          if (target < 0) throw new FormulaError('#REF!');
          return {
            target,
            r1: Math.min(from.row, to.row),
            c1: Math.min(from.col, to.col),
            r2: Math.max(from.row, to.row),
            c2: Math.max(from.col, to.col),
          };
        };

        const subtotal = (isAggregate: boolean, args: Token[][]): CellScalar => {
          const number = (i: number) => Math.trunc(toNumber(args[i]?.length ? (evalArgSlice(args[i])[0] ?? 0) : 0));
          const code = number(0);
          const option = isAggregate ? number(1) : 0;
          const fn = !isAggregate && code > 100 ? code - 100 : code;
          if (fn < 1 || fn > (isAggregate ? 19 : 11) || option < 0 || option > 7) throw new FormulaError('#VALUE!');
          // Opțiunile: 0–3 sar peste alte subtotaluri, 1/3/5/7 peste rândurile ascunse, 2/3/6/7 peste erori.
          const skipNested = option < 4;
          const skipErrors = (option & 2) !== 0;
          const needsK = isAggregate && fn >= 14;
          let areas = args.slice(isAggregate ? 2 : 1);
          let k: number | undefined;
          if (needsK) {
            if (areas.length !== 2) throw new FormulaError('#VALUE!');
            const value = evalArgSlice(areas[1])[0] ?? 0;
            if (isFormulaErrorValue(value)) throw new FormulaError(value);
            k = toNumber(value);
            areas = areas.slice(0, 1);
          }
          if (areas.length === 0) throw new FormulaError('#VALUE!');

          const numbers: number[] = [];
          let filled = 0;
          for (const slice of areas) {
            const { target, r1, c1, r2, c2 } = areaOf(slice);
            if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_GRID_ROWS * MAX_GRID_COLS) throw new FormulaError('#REF!');
            const sheet = sheets[target];
            // Cu un filtru în foaie, SUBTOTAL(1–11) sare peste tot ce e ascuns, nu doar peste ce a ascuns filtrul.
            const skipHidden = isAggregate ? (option & 1) !== 0 : code > 100 || Boolean(sheet.filterRows?.length);
            for (let r = r1; r <= r2; r++) {
              if (skipHidden && inSpans(sheet.hiddenRows, r)) continue;
              for (let c = c1; c <= c2; c++) {
                const key = cellKey(r, c);
                const cell = sheet.cells[key];
                if (cell === undefined) continue;
                if (skipNested && isFormulaCell(cell) && parsedOf(cell.raw).subtotal) continue;
                const value = evalCell(target, key);
                if (value === null || value === '') continue;
                if (isFormulaErrorValue(value)) {
                  // COUNTA numără și erorile.
                  if (skipErrors) continue;
                  if (fn !== 2 && fn !== 3) throw new FormulaError(value);
                }
                filled++;
                if (typeof value === 'number' && Number.isFinite(value)) numbers.push(value);
              }
            }
          }
          const result = aggregate(fn, numbers, filled, k);
          if (typeof result === 'string') throw new FormulaError(result);
          return result;
        };

        const callFunction = (fnName: string, argSlices: Token[][]): CellScalar => {
          const fn = fnName.toUpperCase();
          if (at) {
            const extra = ruleFunction(fn, argSlices, at, evalArgSlice);
            if (extra !== undefined) return extra;
          }
          if (fn === 'IF') {
            const cond = argSlices[0]?.length ? (evalArgSlice(argSlices[0])[0] ?? false) : false;
            if (toBool(cond)) {
              return argSlices[1]?.length ? (evalArgSlice(argSlices[1])[0] ?? true) : true;
            }
            return argSlices[2]?.length ? (evalArgSlice(argSlices[2])[0] ?? false) : false;
          }
          if (fn === 'IFERROR') {
            try {
              const val = argSlices[0]?.length ? (evalArgSlice(argSlices[0])[0] ?? '') : '';
              if (isFormulaErrorValue(val)) {
                return argSlices[1]?.length ? (evalArgSlice(argSlices[1])[0] ?? '') : '';
              }
              return val;
            } catch (err) {
              // Într-o regulă, o funcție necunoscută nu trebuie ascunsă: regula nu se aplică.
              if (at && err instanceof FormulaError && err.code === '#NAME?') throw err;
              return argSlices[1]?.length ? (evalArgSlice(argSlices[1])[0] ?? '') : '';
            }
          }

          if (fn === 'SUBTOTAL' || fn === 'AGGREGATE') return subtotal(fn === 'AGGREGATE', argSlices);

          const argGroups = argSlices.map(evalArgSlice);
          const rangeWidth = (slice: Token[] | undefined): number => {
            if (!slice) return 1;
            let startRef: string | undefined;
            let endRef: string | undefined;
            if (
              slice.length === 3 &&
              slice[0]?.type === 'ident' &&
              slice[1]?.type === 'colon' &&
              slice[2]?.type === 'ident'
            ) {
              startRef = slice[0].value;
              endRef = slice[2].value;
            } else if (
              slice.length === 4 &&
              slice[0]?.type === 'sheet' &&
              slice[1]?.type === 'ident' &&
              slice[2]?.type === 'colon' &&
              slice[3]?.type === 'ident'
            ) {
              startRef = slice[1].value;
              endRef = slice[3].value;
            }
            if (!startRef || !endRef) return 1;
            const p1 = parseCellRef(startRef);
            const p2 = parseCellRef(endRef);
            if (!p1 || !p2) return 1;
            return Math.abs(p2.col - p1.col) + 1;
          };
          const flat = argGroups.flat();
          const numericValues = (): number[] => {
            const out: number[] = [];
            for (const v of flat) {
              if (isFormulaErrorValue(v)) throw new FormulaError(v);
              if (typeof v === 'number' && Number.isFinite(v)) out.push(v);
            }
            return out;
          };
          const matchesCriteria = (val: CellScalar, crit: CellScalar): boolean => {
            if (typeof crit === 'string') {
              const m = crit.match(/^(>=|<=|<>|>|<|=)(.*)$/);
              if (m) {
                const op = m[1];
                const rawRhs = m[2].trim();
                const numRhs = rawRhs !== '' ? Number(rawRhs) : NaN;
                const rhs: CellScalar = Number.isFinite(numRhs) && rawRhs !== '' ? numRhs : rawRhs;
                if (typeof rhs === 'number' && typeof val !== 'number') return false;
                const cmp = compareScalars(val, rhs);
                if (op === '>=') return cmp >= 0;
                if (op === '<=') return cmp <= 0;
                if (op === '<>') return cmp !== 0;
                if (op === '>') return cmp > 0;
                if (op === '<') return cmp < 0;
                return cmp === 0;
              }
            }
            return compareScalars(val, crit) === 0;
          };

          switch (fn) {
            case 'VLOOKUP':
            case 'HLOOKUP': {
              const needle = argGroups[0]?.[0] ?? null;
              const table = argGroups[1] ?? [];
              const width = rangeWidth(argSlices[1]);
              const height = Math.max(1, Math.ceil(table.length / width));
              const index = Math.trunc(toNumber(argGroups[2]?.[0] ?? 0));
              const exact = argSlices[3]?.length ? !toBool(argGroups[3]?.[0] ?? true) : false;
              const isVertical = fn === 'VLOOKUP';
              const lineCount = isVertical ? height : width;
              const span = isVertical ? width : height;
              if (index < 1) throw new FormulaError('#VALUE!');
              if (index > span) throw new FormulaError('#REF!');
              const at = (line: number, k: number): CellScalar =>
                (isVertical ? table[line * width + k] : table[k * width + line]) ?? null;
              let found = -1;
              for (let i = 0; i < lineCount; i++) {
                const key = at(i, 0);
                if (key === null || key === '') continue;
                if (exact) {
                  if (compareScalars(key, needle) === 0) {
                    found = i;
                    break;
                  }
                } else {
                  if (typeof needle === 'number' && typeof key !== 'number') continue;
                  if (compareScalars(key, needle) <= 0) found = i;
                  else break;
                }
              }
              if (found < 0) throw new FormulaError('#N/A');
              const hit = at(found, index - 1);
              return hit === null ? 0 : hit;
            }
            case 'INDEX': {
              const table = argGroups[0] ?? [];
              const width = rangeWidth(argSlices[0]);
              const height = Math.max(1, Math.ceil(table.length / width));
              let rowNum = Math.trunc(toNumber(argGroups[1]?.[0] ?? 0));
              let colNum = argSlices[2]?.length ? Math.trunc(toNumber(argGroups[2]?.[0] ?? 0)) : 1;
              if (height === 1 && width > 1 && !argSlices[2]?.length) {
                colNum = rowNum;
                rowNum = 1;
              }
              if (rowNum < 1 || colNum < 1 || rowNum > height || colNum > width) {
                throw new FormulaError('#REF!');
              }
              const hit = table[(rowNum - 1) * width + (colNum - 1)] ?? null;
              return hit === null ? 0 : hit;
            }
            case 'MATCH': {
              const needle = argGroups[0]?.[0] ?? null;
              const list = argGroups[1] ?? [];
              const matchType = argSlices[2]?.length ? Math.trunc(toNumber(argGroups[2]?.[0] ?? 1)) : 1;
              let found = -1;
              for (let i = 0; i < list.length; i++) {
                const v = list[i];
                if (v === null || v === '') continue;
                if (matchType === 0) {
                  if (compareScalars(v, needle) === 0) {
                    found = i;
                    break;
                  }
                } else if (typeof needle === 'number' && typeof v !== 'number') {
                  continue;
                } else if (matchType > 0) {
                  if (compareScalars(v, needle) <= 0) found = i;
                  else break;
                } else {
                  if (compareScalars(v, needle) >= 0) found = i;
                  else break;
                }
              }
              if (found < 0) throw new FormulaError('#N/A');
              return found + 1;
            }
            case 'CONCATENATE':
            case 'CONCAT': {
              let joined = '';
              for (const v of flat) {
                if (isFormulaErrorValue(v)) throw new FormulaError(v);
                joined += v === null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
              }
              return joined;
            }
            case 'LEN': {
              const v = argGroups[0]?.[0] ?? null;
              if (isFormulaErrorValue(v)) throw new FormulaError(v);
              const text = v === null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
              return text.length;
            }
            case 'SUM': {
              return numericValues().reduce((acc, n) => acc + n, 0);
            }
            case 'AVERAGE': {
              const nums = numericValues();
              if (nums.length === 0) throw new FormulaError('#DIV/0!');
              return nums.reduce((acc, n) => acc + n, 0) / nums.length;
            }
            case 'MIN': {
              const nums = numericValues();
              return nums.length === 0 ? 0 : Math.min(...nums);
            }
            case 'MAX': {
              const nums = numericValues();
              return nums.length === 0 ? 0 : Math.max(...nums);
            }
            case 'COUNT': {
              return numericValues().length;
            }
            case 'COUNTA': {
              return flat.filter((v) => v !== null && v !== '').length;
            }
            case 'ROUND': {
              const val = toNumber(argGroups[0]?.[0] ?? 0);
              const digits = Math.trunc(toNumber(argGroups[1]?.[0] ?? 0));
              const factor = Math.pow(10, digits);
              const sign = val < 0 ? -1 : 1;
              const absScaled = Math.abs(val) * factor;
              return (sign * Math.floor(absScaled + 0.5 + 1e-12)) / factor;
            }
            case 'ABS': {
              return Math.abs(toNumber(argGroups[0]?.[0] ?? 0));
            }
            case 'INT': {
              return Math.floor(toNumber(argGroups[0]?.[0] ?? 0));
            }
            case 'MOD': {
              const a = toNumber(argGroups[0]?.[0] ?? 0);
              const b = toNumber(argGroups[1]?.[0] ?? 0);
              if (b === 0) throw new FormulaError('#DIV/0!');
              return a - b * Math.floor(a / b);
            }
            case 'SQRT': {
              const n = toNumber(argGroups[0]?.[0] ?? 0);
              if (n < 0) throw new FormulaError('#NUM!');
              return Math.sqrt(n);
            }
            case 'POWER': {
              const a = toNumber(argGroups[0]?.[0] ?? 0);
              const b = toNumber(argGroups[1]?.[0] ?? 0);
              return Math.pow(a, b);
            }
            case 'AND': {
              const vals = flat.filter((v) => v !== null && v !== '');
              if (vals.length === 0) throw new FormulaError('#VALUE!');
              return vals.every((v) => toBool(v));
            }
            case 'OR': {
              const vals = flat.filter((v) => v !== null && v !== '');
              if (vals.length === 0) throw new FormulaError('#VALUE!');
              return vals.some((v) => toBool(v));
            }
            case 'TODAY': {
              const now = new Date();
              const dd = String(now.getDate()).padStart(2, '0');
              const mm = String(now.getMonth() + 1).padStart(2, '0');
              const yyyy = now.getFullYear();
              return `${dd}.${mm}.${yyyy}`;
            }
            case 'COUNTIF': {
              const range = argGroups[0] ?? [];
              const crit = argGroups[1]?.[0] ?? '';
              let count = 0;
              for (const v of range) {
                if (matchesCriteria(v, crit)) count++;
              }
              return count;
            }
            case 'SUMIF': {
              const range = argGroups[0] ?? [];
              const crit = argGroups[1]?.[0] ?? '';
              const sumRange = argGroups[2] ?? range;
              let total = 0;
              for (let i = 0; i < range.length; i++) {
                if (matchesCriteria(range[i], crit)) {
                  const sv = sumRange[i];
                  if (typeof sv === 'number' && Number.isFinite(sv)) total += sv;
                }
              }
              return total;
            }
            case 'AVERAGEIF': {
              const range = argGroups[0] ?? [];
              const crit = argGroups[1]?.[0] ?? '';
              const avgRange = argGroups[2] ?? range;
              let total = 0;
              let count = 0;
              for (let i = 0; i < range.length; i++) {
                if (matchesCriteria(range[i], crit)) {
                  const av = avgRange[i];
                  if (typeof av === 'number' && Number.isFinite(av)) {
                    total += av;
                    count++;
                  }
                }
              }
              if (count === 0) throw new FormulaError('#DIV/0!');
              return total / count;
            }
            default:
              throw new FormulaError('#NAME?');
          }
        };

        const parsePrimary = (): CellScalar => {
          const t = peek();
          if (!t) throw new FormulaError('#VALUE!');

          if (t.type === 'num' || t.type === 'str' || t.type === 'bool') {
            consume();
            return t.value;
          }

          if (t.type === 'error') {
            consume();
            throw new FormulaError(t.value);
          }

          if (t.type === 'lparen') {
            consume();
            const val = parseComparison();
            if (peek()?.type !== 'rparen') throw new FormulaError('#VALUE!');
            consume();
            return val;
          }

          if (t.type === 'sheet') {
            consume();
            const next = peek();
            if (next?.type !== 'ident') throw new FormulaError('#REF!');
            const ref = parseCellRef(next.value);
            if (!ref) throw new FormulaError('#REF!');
            consume();
            if (peek()?.type === 'lparen') throw new FormulaError('#REF!');
            const targetIdx = findSheetIndex(t.name);
            if (targetIdx < 0) throw new FormulaError('#REF!');
            const val = evalCell(targetIdx, cellKey(ref.row, ref.col));
            if (isFormulaErrorValue(val)) {
              throw new FormulaError(val);
            }
            return val;
          }

          if (t.type === 'ident') {
            consume();
            if (peek()?.type === 'lparen') {
              consume();
              const argSlices: Token[][] = [];
              if (peek()?.type !== 'rparen') {
                let current: Token[] = [];
                let depth = 0;
                while (pos < exprTokens.length) {
                  const next = peek()!;
                  if (next.type === 'lparen') {
                    depth++;
                    current.push(consume());
                  } else if (next.type === 'rparen') {
                    if (depth === 0) {
                      argSlices.push(current);
                      break;
                    }
                    depth--;
                    current.push(consume());
                  } else if (next.type === 'sep' && depth === 0) {
                    consume();
                    argSlices.push(current);
                    current = [];
                  } else {
                    current.push(consume());
                  }
                }
              }
              if (peek()?.type !== 'rparen') throw new FormulaError('#VALUE!');
              consume();
              return callFunction(t.value, argSlices);
            }

            const ref = parseCellRef(t.value);
            if (!ref) throw new FormulaError('#NAME?');
            const val = evalCell(sIdx, cellKey(ref.row, ref.col));
            if (isFormulaErrorValue(val)) {
              throw new FormulaError(val);
            }
            return val;
          }

          throw new FormulaError('#VALUE!');
        };

        const parseUnary = (): CellScalar => {
          const t = peek();
          if (t?.type === 'op' && (t.value === '+' || t.value === '-')) {
            consume();
            const v = toNumber(parseUnary());
            return t.value === '-' ? -v : v;
          }
          return parsePrimary();
        };

        const parsePower = (): CellScalar => {
          let left = parseUnary();
          let t = peek();
          while (t?.type === 'op' && t.value === '^') {
            consume();
            const right = parseUnary();
            left = Math.pow(toNumber(left), toNumber(right));
            t = peek();
          }
          return left;
        };

        const parseMulDiv = (): CellScalar => {
          let left = parsePower();
          let t = peek();
          while (t?.type === 'op' && (t.value === '*' || t.value === '/')) {
            const op = t.value;
            consume();
            const right = parsePower();
            const a = toNumber(left);
            const b = toNumber(right);
            if (op === '/') {
              if (b === 0) throw new FormulaError('#DIV/0!');
              left = a / b;
            } else {
              left = a * b;
            }
            t = peek();
          }
          return left;
        };

        const parseAddSub = (): CellScalar => {
          let left = parseMulDiv();
          let t = peek();
          while (t?.type === 'op' && (t.value === '+' || t.value === '-')) {
            const op = t.value;
            consume();
            const right = parseMulDiv();
            const a = toNumber(left);
            const b = toNumber(right);
            left = op === '+' ? a + b : a - b;
            t = peek();
          }
          return left;
        };

        const parseConcat = (): CellScalar => {
          let left = parseAddSub();
          let t = peek();
          while (t?.type === 'op' && t.value === '&') {
            consume();
            const right = parseAddSub();
            const sLeft =
              left === null ? '' : typeof left === 'boolean' ? (left ? 'TRUE' : 'FALSE') : String(left);
            const sRight =
              right === null ? '' : typeof right === 'boolean' ? (right ? 'TRUE' : 'FALSE') : String(right);
            left = sLeft + sRight;
            t = peek();
          }
          return left;
        };

        const parseComparison = (): CellScalar => {
          let left = parseConcat();
          let t = peek();
          while (
            t?.type === 'op' &&
            ['=', '<>', '<', '<=', '>', '>='].includes(t.value)
          ) {
            const op = t.value;
            consume();
            const right = parseConcat();
            const cmp = compareScalars(left, right);
            switch (op) {
              case '=':
                left = cmp === 0;
                break;
              case '<>':
                left = cmp !== 0;
                break;
              case '<':
                left = cmp < 0;
                break;
              case '<=':
                left = cmp <= 0;
                break;
              case '>':
                left = cmp > 0;
                break;
              case '>=':
                left = cmp >= 0;
                break;
            }
            t = peek();
          }
          return left;
        };

        const val = parseComparison();
        if (pos < exprTokens.length) {
          throw new FormulaError('#VALUE!');
        }
        return val;
      };

      const result = evalExpressionTokens(tokens);
      return typeof result === 'number' && !Number.isFinite(result) ? '#DIV/0!' : result;
  };

  const evalCell = (sIdx: number, key: string): CellScalar => {
    const cell = sheets[sIdx].cells[key];
    if (!cell) return null;
    const { values } = states[sIdx];
    const known = values[key];
    if (known !== undefined) return known;
    const raw = cell.raw;
    if (raw === '') return (values[key] = null);
    if (cell.isText) return (values[key] = raw);
    if (!raw.startsWith('=')) return (values[key] = plainValue(raw));

    const formula = parsedOf(raw);
    register(sIdx, key, raw, formula);

    // The file already holds the right result; evaluating would give an error, or a wrong
    // value when IFERROR hides that error.
    if (
      cell.value !== undefined &&
      cell.value !== null &&
      !isFormulaErrorValue(cell.value) &&
      hasUnsupportedReference(raw)
    ) {
      return (values[key] = cell.value);
    }

    const id = `${sIdx}|${key}`;
    if (visiting.has(id)) {
      engine.circular = true;
      return '#CIRC!';
    }
    visiting.add(id);

    let result: CellScalar;
    try {
      if (formula.error !== undefined) throw formula.error;
      result = runFormula(sIdx, formula.tokens);
    } catch (err) {
      const code: CellScalar = err instanceof FormulaError ? err.code : '#VALUE!';
      if (
        cell.value !== undefined &&
        cell.value !== null &&
        !isFormulaErrorValue(cell.value) &&
        (/\b_xlfn\.(?!AGGREGATE\()/i.test(raw) || code === '#NAME?' || usesExcelOnlySyntax(raw))
      ) {
        result = cell.value;
      } else {
        result = code;
      }
    } finally {
      visiting.delete(id);
    }

    return (values[key] = result);
  };

  type StackFrame = CellDep & { nextDep: number; deps?: CellDep[] };

  /** Calculează o celulă după tot ce citește ea, fără recursivitate (lanțurile pot fi foarte lungi). */
  const settle = (sIdx: number, rootKey: string) => {
    if (!isFormulaCell(sheets[sIdx].cells[rootKey])) {
      evalCell(sIdx, rootKey);
      return;
    }
    if (states[sIdx].state.has(rootKey)) return;
    const stack: StackFrame[] = [{ sIdx, key: rootKey, nextDep: 0 }];
    while (stack.length > 0) {
      const top = stack[stack.length - 1];
      const { state } = states[top.sIdx];
      const st = state.get(top.key);
      if (st === 2) {
        stack.pop();
        continue;
      }
      if (st === undefined) {
        state.set(top.key, 1);
        top.deps = getCellDependencies(top.sIdx, top.key);
      }
      const deps = top.deps!;
      if (top.nextDep < deps.length) {
        const dep = deps[top.nextDep++];
        if (!states[dep.sIdx].state.has(dep.key)) {
          stack.push({ sIdx: dep.sIdx, key: dep.key, nextDep: 0 });
        }
      } else {
        stack.pop();
        state.set(top.key, 2);
        evalCell(top.sIdx, top.key);
      }
    }
  };

  // Foile complete rămân complete: se recalculează doar ce s-a șters din ele.
  for (const { sIdx, key } of dirty) {
    if (states[sIdx].complete && sheets[sIdx].cells[key] !== undefined) settle(sIdx, key);
  }

  /** Rezultatele predate; rămân bune și după ce calculul trece la altă versiune. */
  const results: (Record<string, CellScalar> | undefined)[] = states.map((s) =>
    s.complete ? (s.values as Record<string, CellScalar>) : undefined,
  );
  /** Calculul a trecut la altă versiune sau s-a schimbat ziua: versiunea asta se recalculează singură. */
  let own: WorkbookEvaluator | null = null;
  const stale = (): WorkbookEvaluator | null => {
    if (own) return own;
    if (engine.version === version && !(engine.usesToday && engine.day !== new Date().toDateString())) return null;
    return (own = createWorkbookEvaluator(sheets));
  };

  const completeSheet = (sheetIdx: number) => {
    if (states[sheetIdx].complete) return;
    for (const { key } of coordsOf(sheetIdx)) settle(sheetIdx, key);
    states[sheetIdx].complete = true;
  };

  /**
   * Într-un ciclu, care celulă arată #CIRC! depinde de unde începe calculul. Ca foaia cerută prima să nu
   * schimbe rezultatul, un registru cu cicluri se calculează mereu întreg, de la prima foaie.
   */
  const orderCircular = (): boolean => {
    if (!engine.circular || engine.ordered) return false;
    engine.ordered = true;
    results.fill(undefined);
    states.forEach((_, i) => {
      states[i] = newSheetState();
    });
    states.forEach((_, i) => completeSheet(i));
    return true;
  };

  const evaluateSheet = (sheetIdx: number): Record<string, CellScalar> => {
    if (!sheets[sheetIdx]) return {};
    const today = !engine.usesToday || engine.day === new Date().toDateString();
    const done = results[sheetIdx];
    if (done && today) return done;
    const other = stale();
    if (other) return other(sheetIdx);
    completeSheet(sheetIdx);
    orderCircular();
    return (results[sheetIdx] = states[sheetIdx].values as Record<string, CellScalar>);
  };

  const self: WorkbookEvaluator = Object.assign(evaluateSheet, {
    formula: (sheetIdx: number, raw: string, at: { row: number; col: number }): CellScalar | undefined => {
      if (!sheets[sheetIdx]) return undefined;
      const other = stale();
      if (other) return other.formula(sheetIdx, raw, at);
      const text = raw.startsWith('=') ? raw.slice(1) : raw;
      try {
        let tokens = tokenCache.get(text);
        if (!tokens) {
          tokens = tokenizeFormula(text);
          if (tokenCache.size > 50_000) tokenCache.clear();
          tokenCache.set(text, tokens);
        }
        try {
          const value = runFormula(sheetIdx, tokens, at);
          return orderCircular() ? runFormula(sheetIdx, tokens, at) : value;
        } catch (err) {
          if (orderCircular()) return runFormula(sheetIdx, tokens, at);
          throw err;
        }
      } catch (err) {
        if (!(err instanceof FormulaError) || err.code === '#NAME?') return undefined;
        return err.code;
      }
    },
    hasSubtotals: () => engine.subtotals.some((node) => !node.dead),
    next: (after: SheetTabData[]): WorkbookEvaluator => {
      if (after === sheets && !stale()) return self;
      if (engine.version !== version) return createWorkbookEvaluator(after);
      engine.version++;
      const cleared = invalidate(engine, after);
      if (cleared) {
        engine.sheets = after;
        const evaluator = evaluatorOf(after, engine, cleared);
        if (!engine.circular) return evaluator;
      }
      return evaluatorOf(after, newEngineState(after, parsed), []);
    },
  });
  return self;
}

/** Valoarea unei celule fără formulă: număr, TRUE/FALSE sau textul ei. */
function plainValue(raw: string): CellScalar {
  const trimmed = raw.trim();
  if (trimmed.length === 4 || trimmed.length === 5) {
    const upper = trimmed.toUpperCase();
    if (upper === 'TRUE') return true;
    if (upper === 'FALSE') return false;
  }
  if (trimmed !== '' && !/^[+-]?0\d/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) return num;
  }
  return raw;
}

/** Numărul de serie Excel al unei zile locale. */
export function excelSerialOfDate(date: Date): number {
  return Math.round(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()) / 86_400_000) + 25569;
}

/** Funcțiile care apar în regulile de formatare și lipsesc din calculul celulelor. */
function ruleFunction(
  fn: string,
  args: Token[][],
  at: { row: number; col: number },
  evalArg: (slice: Token[]) => CellScalar[],
): CellScalar | undefined {
  const value = (i: number): CellScalar => (args[i]?.length ? (evalArg(args[i])[0] ?? null) : null);
  const checked = (i: number): CellScalar => {
    const v = value(i);
    if (isFormulaErrorValue(v)) throw new FormulaError(String(v));
    return v;
  };
  const text = (i: number): string => {
    const v = checked(i);
    return v === null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
  };
  /** Valoarea sau codul de eroare, fără să oprească formula. */
  const probe = (): CellScalar => {
    try {
      return value(0);
    } catch (err) {
      if (err instanceof FormulaError && err.code !== '#NAME?') return err.code;
      throw err;
    }
  };
  const date = () => new Date(Math.round((toNumber(checked(0)) - 25569) * 86_400_000));
  const refPart = (axis: 'row' | 'col'): number => {
    const slice = args[0];
    if (!slice?.length) return at[axis] + 1;
    const ref = slice[0].type === 'ident' ? parseCellRef(slice[0].value) : null;
    if (!ref) throw new FormulaError('#VALUE!');
    return ref[axis] + 1;
  };

  switch (fn) {
    case 'ROW':
      return refPart('row');
    case 'COLUMN':
      return refPart('col');
    case 'ISBLANK':
      return probe() === null;
    case 'ISNUMBER':
      return typeof probe() === 'number';
    case 'ISTEXT': {
      const v = probe();
      return typeof v === 'string' && !isFormulaErrorValue(v);
    }
    case 'ISERROR':
      return isFormulaErrorValue(probe());
    case 'ISERR': {
      const v = probe();
      return isFormulaErrorValue(v) && v !== '#N/A';
    }
    case 'ISNA':
      return probe() === '#N/A';
    case 'ISEVEN':
      return Math.trunc(toNumber(checked(0))) % 2 === 0;
    case 'ISODD':
      return Math.trunc(toNumber(checked(0))) % 2 !== 0;
    case 'NOT':
      return !toBool(checked(0));
    case 'TRIM':
      return text(0).replace(/ +/g, ' ').replace(/^ | $/g, '');
    case 'UPPER':
      return text(0).toUpperCase();
    case 'LOWER':
      return text(0).toLowerCase();
    case 'LEFT':
      return text(0).slice(0, args[1] ? toNumber(checked(1)) : 1);
    case 'RIGHT': {
      const s = text(0);
      return s.slice(Math.max(0, s.length - (args[1] ? toNumber(checked(1)) : 1)));
    }
    case 'MID': {
      const from = toNumber(checked(1)) - 1;
      return text(0).slice(from, from + toNumber(checked(2)));
    }
    case 'SEARCH':
    case 'FIND': {
      const insensitive = fn === 'SEARCH';
      const needle = insensitive ? text(0).toLowerCase() : text(0);
      const hay = insensitive ? text(1).toLowerCase() : text(1);
      const found = hay.indexOf(needle, args[2] ? toNumber(checked(2)) - 1 : 0);
      if (found < 0) throw new FormulaError('#VALUE!');
      return found + 1;
    }
    case 'TODAY':
      return excelSerialOfDate(new Date());
    case 'YEAR':
      return date().getUTCFullYear();
    case 'MONTH':
      return date().getUTCMonth() + 1;
    case 'DAY':
      return date().getUTCDate();
    case 'WEEKDAY': {
      const day = date().getUTCDay();
      const type = args[1] ? toNumber(checked(1)) : 1;
      return type === 2 ? ((day + 6) % 7) + 1 : type === 3 ? (day + 6) % 7 : day + 1;
    }
    default:
      return undefined;
  }
}

export function evaluateSheetCells(
  cells: Record<string, SheetCellData>,
): Record<string, CellScalar> {
  return evaluateWorkbookSheet([{ id: '__single__', name: '', cells }], 0);
}

const RO_NUMBER_FMT = new Intl.NumberFormat('ro-RO', {
  minimumFractionDigits: 2,
  maximumFractionDigits: 2,
});

const RO_GENERAL_FMT = new Intl.NumberFormat('ro-RO', {
  useGrouping: false,
  maximumFractionDigits: 10,
});

function formatExcelSerialDate(serial: number): string {
  // Excel epoch 1900-01-01 (with 1900 leap-year bug for serial >= 60 -> 25569 days to 1970-01-01)
  const adjusted = serial < 60 ? serial + 1 : serial;
  const ms = Math.round((adjusted - 25569) * 86_400_000);
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return String(serial);
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const yyyy = d.getUTCFullYear();
  return `${dd}.${mm}.${yyyy}`;
}

const RO_MONTHS = [
  'ianuarie', 'februarie', 'martie', 'aprilie', 'mai', 'iunie',
  'iulie', 'august', 'septembrie', 'octombrie', 'noiembrie', 'decembrie',
];
const RO_MONTHS_SHORT = [
  'ian.', 'feb.', 'mar.', 'apr.', 'mai', 'iun.', 'iul.', 'aug.', 'sept.', 'oct.', 'nov.', 'dec.',
];
const RO_DAYS = ['duminică', 'luni', 'marți', 'miercuri', 'joi', 'vineri', 'sâmbătă'];
const RO_DAYS_SHORT = ['dum.', 'lun.', 'mar.', 'mie.', 'joi', 'vin.', 'sâm.'];

type NumFmtToken = {
  kind: 'lit' | 'num' | 'date' | 'ampm' | 'percent' | 'slash' | 'text' | 'general';
  text: string;
};

/** Secțiunile unui cod de format; null dacă are ceva ce nu știm să afișăm. */
function parseNumFmtCode(code: string): NumFmtToken[][] | null {
  let section: NumFmtToken[] = [];
  const sections = [section];
  let i = 0;
  const push = (kind: NumFmtToken['kind'], text: string) => section.push({ kind, text });
  while (i < code.length) {
    const ch = code[i];
    const rest = code.slice(i);
    if (ch === ';') {
      section = [];
      sections.push(section);
      i++;
    } else if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      if (end < 0) return null;
      push('lit', code.slice(i + 1, end));
      i = end + 1;
    } else if (ch === '\\' || ch === '!') {
      push('lit', code[i + 1] ?? '');
      i += 2;
    } else if (ch === '_' || ch === '*') {
      i += 2;
    } else if (ch === '[') {
      const end = code.indexOf(']', i + 1);
      if (end < 0) return null;
      const inner = code.slice(i + 1, end);
      if (inner.startsWith('$')) {
        push('lit', inner.slice(1).split('-')[0]);
      } else if (!/^(black|blue|cyan|green|magenta|red|white|yellow|color ?\d+)$/i.test(inner)) {
        return null; // condiții, durate [h] etc.
      }
      i = end + 1;
    } else if (/^general/i.test(rest)) {
      push('general', '');
      i += 'general'.length;
    } else if (/^(am\/pm|a\/p)/i.test(rest)) {
      const text = /^am/i.test(rest) ? 'AM/PM' : 'A/P';
      push('ampm', text);
      i += text.length;
    } else if (/[ymdhs]/i.test(ch)) {
      let j = i + 1;
      while (j < code.length && code[j].toLowerCase() === ch.toLowerCase()) j++;
      push('date', code.slice(i, j).toLowerCase());
      i = j;
    } else if ('0#?.,'.includes(ch)) {
      push('num', ch);
      i++;
    } else if (ch === '%') {
      push('percent', ch);
      i++;
    } else if (ch === '/') {
      push('slash', ch);
      i++;
    } else if (ch === '@') {
      push('text', ch);
      i++;
    } else if (/[A-Za-z]/.test(ch)) {
      return null; // notație științifică sau literă necunoscută
    } else {
      push('lit', ch);
      i++;
    }
  }
  return sections.length <= 4 ? sections : null;
}

function formatDateSection(serial: number, tokens: NumFmtToken[]): string | null {
  if (serial < 0) return null;
  // „.” și „,” sunt aici simple separatoare; cifre (fracțiuni de secundă) nu știm să afișăm.
  if (tokens.some((t) => t.kind === 'num' && !'.,'.includes(t.text))) return null;
  const adjusted = serial < 60 ? serial + 1 : serial;
  const d = new Date(Math.round((adjusted - 25569) * 86_400_000));
  if (Number.isNaN(d.getTime())) return null;
  const pad = (n: number, len: number) => (len > 1 ? String(n).padStart(2, '0') : String(n));
  const hasAmPm = tokens.some((t) => t.kind === 'ampm');
  const hours = d.getUTCHours();
  const parts = tokens.filter((t) => t.kind === 'date');
  return tokens
    .map((t) => {
      if (t.kind === 'slash') return '.';
      if (t.kind === 'ampm') {
        const half = hours < 12 ? 'AM' : 'PM';
        return t.text === 'A/P' ? half[0] : half;
      }
      if (t.kind !== 'date') return t.text;
      const len = t.text.length;
      switch (t.text[0]) {
        case 'y':
          return len > 2 ? String(d.getUTCFullYear()) : pad(d.getUTCFullYear() % 100, 2);
        case 'd':
          if (len === 3) return RO_DAYS_SHORT[d.getUTCDay()];
          if (len > 3) return RO_DAYS[d.getUTCDay()];
          return pad(d.getUTCDate(), len);
        case 'h':
          return pad(hasAmPm ? hours % 12 || 12 : hours, len);
        case 's':
          return pad(d.getUTCSeconds(), len);
        default: {
          const at = parts.indexOf(t);
          const minutes =
            len <= 2 && (parts[at - 1]?.text[0] === 'h' || parts[at + 1]?.text[0] === 's');
          if (minutes) return pad(d.getUTCMinutes(), len);
          const month = d.getUTCMonth();
          if (len === 3) return RO_MONTHS_SHORT[month];
          if (len === 4) return RO_MONTHS[month];
          if (len > 4) return RO_MONTHS[month][0];
          return pad(month + 1, len);
        }
      }
    })
    .join('');
}

function formatNumberSection(value: number, tokens: NumFmtToken[]): string | null {
  if (tokens.some((t) => t.kind === 'slash' || t.kind === 'text')) return null;
  const first = tokens.findIndex((t) => t.kind === 'num');
  let last = first;
  tokens.forEach((t, i) => {
    if (t.kind === 'num') last = i;
  });
  const block = first < 0 ? [] : tokens.slice(first, last + 1);
  if (block.some((t) => t.kind !== 'num')) return null;
  const pattern = block.map((t) => t.text).join('');
  if (pattern.endsWith(',') || pattern.split('.').length > 2) return null; // scalare cu „,”

  const scaled = value * 100 ** tokens.filter((t) => t.kind === 'percent').length;
  let digits = '';
  if (pattern) {
    const [intPart, decPart] = pattern.split('.');
    const count = (s: string, re: RegExp) => (s.match(re) ?? []).length;
    const minDec = count(decPart ?? '', /0/g);
    const maxDec = count(decPart ?? '', /[0#?]/g);
    if (maxDec > 15) return null;
    let [int, dec = ''] = new Intl.NumberFormat('en-US', {
      useGrouping: false,
      minimumFractionDigits: minDec,
      maximumFractionDigits: maxDec,
    })
      .format(scaled)
      .split('.');
    const minInt = count(intPart, /0/g);
    if (int === '0' && minInt === 0) int = '';
    int = int.padStart(minInt, '0');
    if (intPart.includes(',')) int = int.replace(/\B(?=(\d{3})+$)/g, '.');
    digits = decPart === undefined ? int : `${int},${dec}`;
  }

  return tokens
    .map((t, i) => {
      if (t.kind === 'num') return i === first ? digits : '';
      if (t.kind === 'general') return RO_GENERAL_FMT.format(scaled);
      return t.text;
    })
    .join('');
}

/**
 * Afișează o valoare după codul de format Excel, cu separatori și nume românești.
 * Returnează null pentru codurile pe care nu le știm (fracții, științific, condiții, scalare).
 */
export function formatByNumFmtCode(value: number | string, code: string): string | null {
  // Formatele de dată predefinite 14 și 22 urmează setările regionale.
  const localized =
    code === 'mm-dd-yy' ? 'dd.mm.yyyy' : code === 'm/d/yy h:mm' ? 'dd.mm.yyyy hh:mm' : code;
  const sections = parseNumFmtCode(localized);
  if (!sections) return null;

  if (typeof value === 'string') {
    const textSection =
      sections.length === 4 ? sections[3] : sections[0].some((t) => t.kind === 'text') ? sections[0] : null;
    if (!textSection) return null;
    return textSection.map((t) => (t.kind === 'text' ? value : t.text)).join('');
  }

  if (!Number.isFinite(value)) return null;
  let section = sections[0];
  let sign = value < 0 ? '-' : '';
  if (value < 0 && sections.length > 1) {
    section = sections[1];
    sign = '';
  } else if (value === 0 && sections.length > 2) {
    section = sections[2];
  }
  if (section.some((t) => t.kind === 'date' || t.kind === 'ampm')) {
    return formatDateSection(value, section);
  }
  const body = formatNumberSection(Number(Math.abs(value).toPrecision(12)), section);
  return body === null ? null : sign + body;
}

export function formatCellValue(value: CellScalar, style?: SheetCellStyle): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  const code = style?.numFmtCode;
  if (typeof value === 'string') {
    if (!code || isFormulaErrorValue(value)) return value;
    return formatByNumFmtCode(value, code) ?? value;
  }

  const num = Number(value.toPrecision(12));
  if (code) {
    // Valoarea întreagă: 12 cifre ar muta orele cu un minut în urmă.
    const shown = formatByNumFmtCode(value, code);
    if (shown !== null) return shown;
  }
  const fmt = style?.numFmt ?? 'general';
  switch (fmt) {
    case 'date':
      return formatExcelSerialDate(num);
    case 'number':
      return RO_NUMBER_FMT.format(num);
    case 'percent':
      return `${RO_NUMBER_FMT.format(num * 100)}%`;
    case 'currency':
      return `${RO_NUMBER_FMT.format(num)} lei`;
    default:
      return RO_GENERAL_FMT.format(num);
  }
}

export function withEvaluatedSheet(sheet: SheetTabData): SheetTabData {
  const evaluated = evaluateSheetCells(sheet.cells);
  const nextCells: Record<string, SheetCellData> = {};
  for (const [k, cell] of Object.entries(sheet.cells)) {
    nextCells[k] = {
      ...cell,
      value: evaluated[k] ?? null,
    };
  }
  return { ...sheet, cells: nextCells };
}
