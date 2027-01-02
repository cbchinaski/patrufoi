import type {
  SheetDataValidation,
  SheetMergeRange,
  SheetStructureOp,
  SheetWorkbook,
} from '../../../shared/types';
import {
  adjustFormulaForStructureChangeIn,
  renameSheetsInFormulas,
} from './sheet-formula-refs';
import {
  cellKey,
  formatCellAddress,
  formatCellValue,
  parseCellRef,
  type WorkbookEvaluator,
} from './sheets-engine';

/** Limita din Excel pentru o listă scrisă direct în validare (caractere, cu tot cu virgule). */
export const MAX_INLINE_LIST_CHARS = 255;

export interface CellRangeBox {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

export function rangeContainsCell(range: SheetMergeRange, row: number, col: number): boolean {
  return row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol;
}

export function findValidationForCell(
  validations: SheetDataValidation[] | undefined,
  row: number,
  col: number,
): SheetDataValidation | undefined {
  if (!validations?.length) return undefined;
  return validations.find((v) => v.ranges.some((r) => rangeContainsCell(r, row, col)));
}

/** Împarte textul introdus manual (separat prin `,` sau `;`) în opțiuni curate, fără duplicate goale. */
export function parseManualListInput(text: string): string[] {
  return text
    .split(/[;,]+/)
    .map((item) => item.trim())
    .filter((item) => item.length > 0);
}

/** Lungimea pe care o ocupă lista în formatul Excel (`"a,b,c"` fără ghilimelele exterioare). */
export function inlineListCharLength(items: string[]): number {
  if (items.length === 0) return 0;
  return items.join(',').length;
}

export interface ParsedValidationRange {
  sheetName?: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  /** Forma canonică fără `=` (ex. `$F$2:$F$10` sau `'Foaie 2'!$A$1:$A$5`). */
  canonicalRef: string;
}

function unquoteSheetName(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.startsWith("'") && trimmed.endsWith("'") && trimmed.length >= 2) {
    return trimmed.slice(1, -1).replace(/''/g, "'");
  }
  return trimmed;
}

function formatSheetPrefix(name: string): string {
  if (/^[A-Za-z0-9_.\u00C0-\u024F]+$/.test(name)) return `${name}!`;
  return `'${name.replace(/'/g, "''")}'!`;
}

/** Parsează o referință de interval pentru listă (ex. `F2:F10`, `$A$1:$A$5`, `Liste!B1:B8`, `'Foaia 2'!A1:A4`). */
export function parseValidationRangeRef(input: string): ParsedValidationRange | null {
  let trimmed = input.trim();
  if (!trimmed) return null;
  if (trimmed.startsWith('=')) trimmed = trimmed.slice(1).trim();
  if (!trimmed) return null;

  let sheetName: string | undefined;
  let rangePart = trimmed;

  // Separăm numele foii (cu sau fără apostrofuri) la ultimul `!` din afara apostrofurilor.
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx !== -1) {
    const rawSheet = trimmed.slice(0, bangIdx).trim();
    rangePart = trimmed.slice(bangIdx + 1).trim();
    if (!rawSheet || !rangePart) return null;
    sheetName = unquoteSheetName(rawSheet);
    if (!sheetName) return null;
  }

  const parts = rangePart.split(':');
  if (parts.length > 2) return null;
  const start = parseCellRef(parts[0].trim());
  const end = parts.length === 2 ? parseCellRef(parts[1].trim()) : start;
  if (!start || !end) return null;

  const startRow = Math.min(start.row, end.row);
  const endRow = Math.max(start.row, end.row);
  const startCol = Math.min(start.col, end.col);
  const endCol = Math.max(start.col, end.col);

  const a = `$${formatCellAddress(startRow, startCol).replace(/^([A-Z]+)(\d+)$/, '$1$$$2')}`;
  const b = `$${formatCellAddress(endRow, endCol).replace(/^([A-Z]+)(\d+)$/, '$1$$$2')}`;
  const coords = startRow === endRow && startCol === endCol ? a : `${a}:${b}`;
  const canonicalRef = sheetName ? `${formatSheetPrefix(sheetName)}${coords}` : coords;

  return { sheetName, startRow, startCol, endRow, endCol, canonicalRef };
}

/** Câte celule dintr-un interval ajung în meniul listei. */
const MAX_MENU_CELLS = 1000;

/**
 * Returnează opțiunile unei reguli, rezolvând eventualul interval de celule. `null` = nu se pot afla aici
 * (o formulă ca `INDIRECT`, un nume care nu e o zonă, o foaie lipsă): nu înseamnă că lista e goală.
 */
export function resolveValidationOptions(
  validation: SheetDataValidation,
  workbook: SheetWorkbook,
  activeSheetIdx: number,
  evaluator: WorkbookEvaluator,
  maxCells = MAX_MENU_CELLS,
): string[] | null {
  if (validation.source.kind === 'list') {
    return validation.source.items;
  }
  const parsed = parseValidationRangeRef(validation.source.ref) ?? parseValidationRangeRef(validation.resolved ?? '');
  if (!parsed) return null;
  const targetIdx = parsed.sheetName
    ? workbook.sheets.findIndex((s) => s.name.toLowerCase() === parsed.sheetName!.toLowerCase())
    : activeSheetIdx;
  if (targetIdx < 0 || targetIdx >= workbook.sheets.length) return null;

  const targetSheet = workbook.sheets[targetIdx];
  const evaluated = evaluator(targetIdx);
  const options: string[] = [];
  // Evităm să iterăm milioane de celule pe un interval accidental imens.
  let seen = 0;
  for (let r = parsed.startRow; r <= parsed.endRow && seen < maxCells; r++) {
    for (let c = parsed.startCol; c <= parsed.endCol && seen < maxCells; c++) {
      seen++;
      const k = cellKey(r, c);
      const cell = targetSheet.cells[k];
      if (!cell) continue;
      const val = evaluated[k] !== undefined ? evaluated[k] : cell.value ?? null;
      const display =
        val !== null && val !== undefined
          ? formatCellValue(val, cell.style)
          : cell.raw;
      if (display !== '') options.push(display);
    }
  }
  return options;
}

/** Verifică dacă valoarea introdusă într-o celulă respectă regula de listă derulantă. */
export function isValidationValueAllowed(
  raw: string,
  validation: SheetDataValidation,
  options: string[] | null,
): boolean {
  // Ce nu putem citi nu blocăm: altfel am respinge și valorile bune.
  if (validation.strict === false || options === null) return true;
  if (raw.trim() === '' && validation.allowBlank !== false) return true;
  if (raw.startsWith('=')) return true;
  const needle = raw.trim().toLowerCase();
  return options.some((opt) => opt.trim().toLowerCase() === needle);
}

/** Scade dreptunghiul `cut` din `rect`, întorcând cel mult 4 dreptunghiuri rămase. */
function subtractRect(rect: SheetMergeRange, cut: SheetMergeRange): SheetMergeRange[] {
  if (
    cut.endRow < rect.startRow ||
    cut.startRow > rect.endRow ||
    cut.endCol < rect.startCol ||
    cut.startCol > rect.endCol
  ) {
    return [rect];
  }
  const out: SheetMergeRange[] = [];
  if (cut.startRow > rect.startRow) {
    out.push({
      startRow: rect.startRow,
      endRow: cut.startRow - 1,
      startCol: rect.startCol,
      endCol: rect.endCol,
    });
  }
  if (cut.endRow < rect.endRow) {
    out.push({
      startRow: cut.endRow + 1,
      endRow: rect.endRow,
      startCol: rect.startCol,
      endCol: rect.endCol,
    });
  }
  const midStartRow = Math.max(rect.startRow, cut.startRow);
  const midEndRow = Math.min(rect.endRow, cut.endRow);
  if (cut.startCol > rect.startCol) {
    out.push({
      startRow: midStartRow,
      endRow: midEndRow,
      startCol: rect.startCol,
      endCol: cut.startCol - 1,
    });
  }
  if (cut.endCol < rect.endCol) {
    out.push({
      startRow: midStartRow,
      endRow: midEndRow,
      startCol: cut.endCol + 1,
      endCol: rect.endCol,
    });
  }
  return out;
}

/**
 * Aplică sau elimină (`nextRule === null`) o listă derulantă pe zona `area`,
 * tăind curat suprapunerile din regulile existente ca o celulă să aibă o singură regulă.
 */
export function setValidationOnArea(
  existing: SheetDataValidation[] | undefined,
  area: CellRangeBox,
  nextRule: Omit<SheetDataValidation, 'ranges'> | null,
): SheetDataValidation[] | undefined {
  const cut: SheetMergeRange = {
    startRow: area.minRow,
    endRow: area.maxRow,
    startCol: area.minCol,
    endCol: area.maxCol,
  };
  const kept: SheetDataValidation[] = [];
  for (const rule of existing ?? []) {
    const ranges = rule.ranges.flatMap((r) => subtractRect(r, cut));
    if (ranges.length > 0) kept.push({ ...rule, ranges });
  }
  if (nextRule) {
    kept.push({ ...nextRule, ranges: [cut] });
  }
  return kept.length > 0 ? kept : undefined;
}

function shiftRangeForOp(
  r: SheetMergeRange,
  op: SheetStructureOp,
  maxRow: number,
  maxCol: number,
): SheetMergeRange | null {
  if (op.axis === 'row') {
    if (op.kind === 'insert') {
      const startRow = r.startRow >= op.index ? r.startRow + op.count : r.startRow;
      const endRow = r.endRow >= op.index ? r.endRow + op.count : r.endRow;
      if (startRow >= maxRow) return null;
      return { ...r, startRow, endRow: Math.min(endRow, maxRow - 1) };
    }
    const delEnd = op.index + op.count - 1;
    if (r.startRow >= op.index && r.endRow <= delEnd) return null;
    const startRow =
      r.startRow > delEnd ? r.startRow - op.count : r.startRow >= op.index ? op.index : r.startRow;
    const endRow =
      r.endRow > delEnd ? r.endRow - op.count : r.endRow >= op.index ? op.index - 1 : r.endRow;
    if (endRow < startRow) return null;
    return { ...r, startRow, endRow };
  }

  if (op.kind === 'insert') {
    const startCol = r.startCol >= op.index ? r.startCol + op.count : r.startCol;
    const endCol = r.endCol >= op.index ? r.endCol + op.count : r.endCol;
    if (startCol >= maxCol) return null;
    return { ...r, startCol, endCol: Math.min(endCol, maxCol - 1) };
  }
  const delEnd = op.index + op.count - 1;
  if (r.startCol >= op.index && r.endCol <= delEnd) return null;
  const startCol =
    r.startCol > delEnd ? r.startCol - op.count : r.startCol >= op.index ? op.index : r.startCol;
  const endCol =
    r.endCol > delEnd ? r.endCol - op.count : r.endCol >= op.index ? op.index - 1 : r.endCol;
  if (endCol < startCol) return null;
  return { ...r, startCol, endCol };
}

/** Trece intervalul listei și zona numelui definit prin `change`; aceeași regulă dacă nu s-a schimbat nimic. */
function mapRefs(rule: SheetDataValidation, change: (ref: string) => string): SheetDataValidation {
  if (rule.source.kind !== 'range') return rule;
  const ref = change(rule.source.ref);
  const resolved = rule.resolved === undefined ? undefined : change(rule.resolved);
  if (ref === rule.source.ref && resolved === rule.resolved) return rule;
  const next: SheetDataValidation = { ...rule, source: { kind: 'range', ref } };
  if (resolved !== undefined) next.resolved = resolved;
  return next;
}

/** Ajustează zonele și referințele de interval ale listelor derulante după o inserare/ștergere de rânduri sau coloane. */
export function adjustValidationsForStructureChange(
  validations: SheetDataValidation[] | undefined,
  formulaSheetName: string,
  changedSheetName: string,
  op: SheetStructureOp,
  maxRow = 1_048_576,
  maxCol = 16_384,
): SheetDataValidation[] | undefined {
  if (!validations?.length) return validations;
  const sameSheet = formulaSheetName.toLowerCase() === changedSheetName.toLowerCase();
  let changed = false;
  const next: SheetDataValidation[] = [];
  for (const rule of validations) {
    let ranges = rule.ranges;
    if (sameSheet) {
      const shifted: SheetMergeRange[] = [];
      for (const r of rule.ranges) {
        const s = shiftRangeForOp(r, op, maxRow, maxCol);
        if (s) shifted.push(s);
        if (
          !s ||
          s.startRow !== r.startRow ||
          s.endRow !== r.endRow ||
          s.startCol !== r.startCol ||
          s.endCol !== r.endCol
        ) {
          changed = true;
        }
      }
      if (shifted.length === 0) continue;
      ranges = shifted;
    }

    const shift = (ref: string): string => {
      const adjusted = adjustFormulaForStructureChangeIn(`=${ref}`, op, {
        formulaSheetName,
        changedSheetName,
      });
      return adjusted.startsWith('=') ? adjusted.slice(1) : adjusted;
    };
    const moved = mapRefs(rule, shift);
    if (moved !== rule) changed = true;
    next.push({ ...moved, ranges });
  }
  if (!changed) return validations;
  return next.length > 0 ? next : undefined;
}

/** Actualizează referințele de interval ale listelor derulante când o foaie este redenumită. */
export function renameSheetsInValidations(
  validations: SheetDataValidation[] | undefined,
  renames: Map<string, string>,
): SheetDataValidation[] | undefined {
  if (!validations?.length || renames.size === 0) return validations;
  let changed = false;
  const next = validations.map((rule) => {
    const renamed = mapRefs(rule, (ref) => {
      const formula = renameSheetsInFormulas(`=${ref}`, renames);
      return formula.startsWith('=') ? formula.slice(1) : formula;
    });
    if (renamed !== rule) changed = true;
    return renamed;
  });
  return changed ? next : validations;
}

export function formatAreaLabel(area: CellRangeBox): string {
  const a = formatCellAddress(area.minRow, area.minCol);
  if (area.minRow === area.maxRow && area.minCol === area.maxCol) return a;
  return `${a}:${formatCellAddress(area.maxRow, area.maxCol)}`;
}
