import type { BrokenFormulaRef, SheetCellData, SheetTabData, SheetWorkbook } from './types';

/**
 * Modelul pentru scriitorul „de la zero” (`xlsx write` și CSV): formula ia forma ei OOXML (`saveRaw`),
 * iar câmpurile de transport dispar.
 */
export function withSavedRaw(workbook: SheetWorkbook): SheetWorkbook {
  return {
    ...workbook,
    sheets: workbook.sheets.map((sheet) => {
      const cells: Record<string, SheetCellData> = {};
      for (const [key, cell] of Object.entries(sheet.cells)) {
        const { saveRaw, valueChanged: _valueChanged, ...rest } = cell;
        cells[key] = saveRaw === undefined ? rest : { ...rest, raw: saveRaw };
      }
      return { ...sheet, cells };
    }),
  };
}

const listed = (items: string[]) =>
  items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} și ${items[items.length - 1]}`;

/** Ce i se spune omului când formule greșite au rămas ca text; `null` = n-au fost. */
export function brokenFormulasMessage(
  cells: BrokenFormulaRef[] | undefined,
  count: number | undefined,
  activeSheetName: string,
): string | null {
  if (!cells?.length || !count) return null;
  const names = cells.map(({ sheet, cell }) =>
    sheet === activeSheetName ? cell : `${cell} (foaia „${sheet}”)`,
  );
  if (count === 1) return `Salvat. Formula din ${names[0]} e greșită și a rămas ca text.`;
  const where =
    count <= 3 ? listed(names.slice(0, count)) : `${names.slice(0, 2).join(', ')} și încă ${count - 2}`;
  return `Salvat. Formulele din ${where} sunt greșite și au rămas ca text.`;
}

const unreadable = (sheets: SheetTabData[]) => sheets.filter((sheet) => sheet.unreadable);

/** Anunțul de la deschidere pentru foile care apar goale. */
export function unreadableWarnings(sheets: SheetTabData[]): string[] {
  return unreadable(sheets).map(
    (sheet) => `Foaia «${sheet.name}» nu a putut fi citită și apare goală. Rămâne neschimbată în fișier.`,
  );
}

/** Ce pierde orice rescriere din foile necitite. */
export function unreadableLosses(sheets: SheetTabData[]): string[] {
  return unreadable(sheets).map((sheet) => `foaia «${sheet.name}», care nu a putut fi citită`);
}
