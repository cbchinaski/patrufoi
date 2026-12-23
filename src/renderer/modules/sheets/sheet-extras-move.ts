/**
 * Unde ajung acum zonele și ancorele citite la deschidere: se refac din inserările, ștergerile și
 * redenumirile din model, deci Undo le mută singur înapoi.
 */
import type { SheetTabData, SheetWorkbook } from '@shared/types';
import type { CellArea, CfRule, DrawingAnchor, SheetDrawing, SheetExtrasSheet } from '@shared/sheet-extras';
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  adjustFormulaForStructureChange,
  adjustFormulaForStructureChangeIn,
  renameSheetsInFormulas,
  type StructureOp,
} from './sheet-formula-refs';
import { colIndexToName, parseCellRef } from './sheets-engine';

/** Zona după operații, cu regulile din formule; `null` = ștearsă de tot. */
export function moveArea(area: CellArea, ops: StructureOp[]): CellArea | null {
  let ref = `${colIndexToName(area.minCol)}${area.minRow + 1}:${colIndexToName(area.maxCol)}${area.maxRow + 1}`;
  const fullCols = area.minRow === 0 && area.maxRow >= EXCEL_MAX_ROWS - 1;
  const fullRows = area.minCol === 0 && area.maxCol >= EXCEL_MAX_COLS - 1;
  if (fullCols) ref = `${colIndexToName(area.minCol)}:${colIndexToName(area.maxCol)}`;
  else if (fullRows) ref = `${area.minRow + 1}:${area.maxRow + 1}`;
  let out = `=${ref}`;
  for (const op of ops) out = adjustFormulaForStructureChange(out, op);
  if (out.includes('#REF!')) return null;
  const [a, b] = out.slice(1).split(':');
  if (fullCols) return { ...area, minCol: parseCellRef(`${a}1`)!.col, maxCol: parseCellRef(`${b}1`)!.col };
  if (fullRows) return { ...area, minRow: Number(a) - 1, maxRow: Number(b) - 1 };
  const from = parseCellRef(a);
  const to = parseCellRef(b ?? a);
  return from && to ? { minRow: from.row, minCol: from.col, maxRow: to.row, maxCol: to.col } : null;
}

function moveMarker(
  marker: NonNullable<DrawingAnchor['from']>,
  ops: StructureOp[],
): NonNullable<DrawingAnchor['from']> {
  const next = { ...marker };
  for (const { axis, kind, index, count } of ops) {
    const off = axis === 'row' ? 'rowOff' : 'colOff';
    if (next[axis] < index) continue;
    if (kind === 'insert') next[axis] += count;
    else if (next[axis] >= index + count) next[axis] -= count;
    else {
      next[axis] = index;
      next[off] = 0;
    }
  }
  return next;
}

export function moveDrawing(drawing: SheetDrawing, ops: StructureOp[]): SheetDrawing {
  const { anchor } = drawing;
  if (ops.length === 0 || anchor.editAs === 'absolute' || !anchor.from) return drawing;
  const from = moveMarker(anchor.from, ops);
  let to = anchor.to && moveMarker(anchor.to, ops);
  // „Mută, nu redimensiona”: colțul de jos își păstrează distanța față de cel de sus.
  if (anchor.editAs === 'oneCell' && to && anchor.to) {
    to = { ...anchor.to, row: from.row + anchor.to.row - anchor.from.row, col: from.col + anchor.to.col - anchor.from.col };
  }
  return { ...drawing, anchor: { ...anchor, from, ...(to ? { to } : {}) } };
}

/** Ce se vede pe o foaie în forma ei de acum; `atOpen` = numele foilor la deschidere. */
export function moveExtras(
  extras: SheetExtrasSheet,
  sheet: SheetTabData,
  workbook: SheetWorkbook,
  openNames: ReadonlyMap<string, string>,
): SheetExtrasSheet {
  const ops = sheet.structureOps ?? [];
  const renames = new Map<string, string>();
  for (const s of workbook.sheets) {
    const was = openNames.get(s.id);
    if (was !== undefined && was !== s.name) renames.set(was.toLowerCase(), s.name);
  }
  const changed = workbook.sheets.filter((s) => s.structureOps?.length);
  if (renames.size === 0 && changed.length === 0) return extras;
  const formulaSheetName = openNames.get(sheet.id) ?? sheet.name;

  const moveFormula = (formula: string): string => {
    let out = `=${formula}`;
    for (const s of changed) {
      for (const op of s.structureOps!) {
        out = adjustFormulaForStructureChangeIn(out, op, {
          formulaSheetName,
          changedSheetName: openNames.get(s.id) ?? s.name,
        });
      }
    }
    if (renames.size > 0) out = renameSheetsInFormulas(out, renames);
    return out.slice(1);
  };

  const rules: CfRule[] = [];
  for (const rule of extras.rules) {
    const ranges = rule.ranges.map((r) => moveArea(r, ops)).filter((r): r is CellArea => r !== null);
    if (ranges.length === 0) continue;
    const values = (list: CfRule['colorScale']) =>
      list && { ...list, values: list.values.map((v) => (v.type === 'formula' && v.val ? { ...v, val: moveFormula(v.val) } : v)) };
    rules.push({
      ...rule,
      ranges,
      formulas: rule.formulas.map(moveFormula),
      ...(rule.colorScale ? { colorScale: values(rule.colorScale) } : {}),
    });
  }
  return {
    ...extras,
    rules,
    tables: extras.tables.flatMap((t) => {
      const range = moveArea(t.range, ops);
      return range ? [{ ...t, range }] : [];
    }),
    drawings: extras.drawings.map((d) => moveDrawing(d, ops)),
  };
}
