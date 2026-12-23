import type { SheetCellData, SheetStructureOp, SheetWorkbook } from '../../../shared/types';
import {
  adjustFormulaForStructureChangeIn,
  breakSheetReferences,
  createWorkbookEvaluator,
  type WorkbookEvaluator,
  normalizeFormulaForOoxml,
  renameSheetsInFormulas,
} from './sheets-engine';

/** Celula de la deschidere din care a ajuns `key`; `null` = celulă apărută prin inserare. */
function sourceKey(key: string, ops: SheetStructureOp[]): string | null {
  const [row, col] = key.split(',').map(Number);
  const at = { row, col };
  for (let i = ops.length - 1; i >= 0; i--) {
    const { axis, kind, index, count } = ops[i];
    if (at[axis] < index) continue;
    if (kind === 'delete') at[axis] += count;
    else if (at[axis] >= index + count) at[axis] -= count;
    else return null;
  }
  return `${at.row},${at.col}`;
}

/**
 * Cum arată acum o formulă de la deschidere dacă n-a atins-o nimeni: întâi rândurile și coloanele
 * (cu numele de atunci), apoi foile șterse, apoi redenumirile, toate deodată. Aceeași ordine ca în motor.
 */
function formulaMover(atOpen: SheetWorkbook, current: SheetWorkbook) {
  const now = new Map(current.sheets.map((sheet) => [sheet.id, sheet]));
  const renames = new Map<string, string>();
  for (const sheet of atOpen.sheets) {
    const name = now.get(sheet.id)?.name;
    if (name !== undefined && name !== sheet.name) renames.set(sheet.name.toLowerCase(), name);
  }
  return (raw: string, formulaSheetName: string): string => {
    let out = raw;
    for (const sheet of atOpen.sheets) {
      for (const op of now.get(sheet.id)?.structureOps ?? []) {
        out = adjustFormulaForStructureChangeIn(out, op, {
          formulaSheetName,
          changedSheetName: sheet.name,
        });
      }
    }
    for (const sheet of atOpen.sheets) {
      if (!now.has(sheet.id)) out = breakSheetReferences(out, sheet.name);
    }
    return renames.size > 0 ? renameSheetsInFormulas(out, renames) : out;
  };
}

/** Modelul de la deschidere nu se schimbă: se calculează o singură dată, nu la fiecare salvare. */
const openEvaluators = new WeakMap<SheetWorkbook, WorkbookEvaluator>();
function evaluatorAtOpen(atOpen: SheetWorkbook): WorkbookEvaluator {
  let evaluator = openEvaluators.get(atOpen);
  if (!evaluator) openEvaluators.set(atOpen, (evaluator = createWorkbookEvaluator(atOpen.sheets)));
  return evaluator;
}

/**
 * Modelul trimis la salvare. Formulele primesc valoarea calculată, `saveRaw` când forma OOXML diferă de
 * cea din model și `valueChanged` când formula e aceeași ca la deschidere, dar rezultatul nu.
 * `atOpen` = modelul citit din original; lipsește la documentele fără original.
 */
export function buildTransportWorkbook(
  current: SheetWorkbook,
  atOpen?: SheetWorkbook | null,
  evaluate: WorkbookEvaluator = createWorkbookEvaluator(current.sheets),
): SheetWorkbook {
  const evaluateAtOpen = atOpen ? evaluatorAtOpen(atOpen) : null;
  const movedRaw = atOpen ? formulaMover(atOpen, current) : (raw: string) => raw;
  return {
    ...current,
    sheets: current.sheets.map((sheet, idx) => {
      const evaluated = evaluate(idx);
      const baseIdx = atOpen ? atOpen.sheets.findIndex((s) => s.id === sheet.id) : -1;
      const base = baseIdx >= 0 ? atOpen!.sheets[baseIdx] : undefined;
      const before = base ? evaluateAtOpen!(baseIdx) : undefined;
      // Foaia cu structură schimbată fără listă (copie veche) se reface oricum: cheia rămâne aceeași.
      const ops = sheet.structureOps ?? [];
      let changed = false;
      const cells: Record<string, SheetCellData> = {};
      for (const [key, cell] of Object.entries(sheet.cells)) {
        if (cell.isText || !cell.raw.startsWith('=')) {
          cells[key] = cell;
          continue;
        }
        changed = true;
        const value = evaluated[key] !== undefined ? evaluated[key] : null;
        const next: SheetCellData = { ...cell, value };
        const ooxml = normalizeFormulaForOoxml(cell.raw);
        if (ooxml !== cell.raw) next.saveRaw = ooxml;
        const source = before ? sourceKey(key, ops) : null;
        const baseRaw = source === null ? undefined : base!.cells[source]?.raw;
        if (
          baseRaw !== undefined &&
          movedRaw(baseRaw, base!.name) === cell.raw &&
          !Object.is(before![source!] ?? null, value)
        ) {
          next.valueChanged = true;
        }
        cells[key] = next;
      }
      return changed ? { ...sheet, cells } : sheet;
    }),
  };
}
