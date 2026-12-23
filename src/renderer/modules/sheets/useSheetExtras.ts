/** Încarcă ce se afișează din copia originalului și o potrivește cu foaia activă. */
import { useEffect, useMemo, useRef, useState } from 'react';
import type { SheetTabData, SheetWorkbook } from '@shared/types';
import type { CfStyle, SheetDrawing, SheetExtras } from '@shared/sheet-extras';
import { createCfEvaluator, type CfCell } from './sheet-cf';
import { moveExtras } from './sheet-extras-move';
import { tableCellStyle, tableLook } from './sheet-table-styles';
import type { CellScalar, WorkbookEvaluator } from './sheets-engine';

interface Loaded {
  id: string;
  extras: SheetExtras;
  urls: Record<string, string | null>;
}

export function useSheetExtras(
  originalId: string | undefined,
  workbook: SheetWorkbook,
  sheet: SheetTabData,
  sheetIdx: number,
  values: Record<string, CellScalar>,
  evaluator: WorkbookEvaluator,
) {
  const [loaded, setLoaded] = useState<Loaded | null>(null);
  const openNames = useRef(new Map<string, string>());

  useEffect(() => {
    if (!originalId) {
      setLoaded(null);
      return;
    }
    let live = true;
    let urls: string[] = [];
    // Numele de la deschidere: la recuperare foile pot fi deja redenumite, atunci regulile rămân ca în fișier.
    openNames.current = new Map(workbook.sheets.map((s) => [s.id, s.name]));
    void window.patrufoi.sheetsReadExtras(originalId).then((extras) => {
      if (!live || !extras) return;
      const map: Record<string, string | null> = {};
      for (const [key, media] of Object.entries(extras.media)) {
        map[key] =
          media.mime && media.data
            ? URL.createObjectURL(new Blob([media.data as Uint8Array<ArrayBuffer>], { type: media.mime }))
            : null;
      }
      urls = Object.values(map).filter((u): u is string => u !== null);
      setLoaded({ id: originalId, extras, urls: map });
    });
    return () => {
      live = false;
      urls.forEach((u) => URL.revokeObjectURL(u));
    };
  }, [originalId]);

  const current = loaded && loaded.id === originalId ? loaded : null;
  const open = current?.extras.sheets[sheet.id];
  const structure = workbook.sheets.map((s) => `${s.id} ${s.name} ${s.structureOps?.length ?? 0}`).join('|');
  const moved = useMemo(
    () => (open ? moveExtras(open, sheet, workbook, openNames.current) : undefined),
    // Se schimbă doar la redenumiri și la operații de structură, nu la fiecare editare.
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [open, structure, sheet.id],
  );

  const decorate = useMemo(() => {
    if (!current || !moved || (moved.rules.length === 0 && moved.tables.length === 0)) return undefined;
    const theme = current.extras.theme;
    const tables = moved.tables.flatMap((table) => {
      const look = tableLook(table, theme);
      return look ? [{ table, look }] : [];
    });
    const cf = createCfEvaluator(moved.rules, {
      cells: sheet.cells,
      values,
      formula: (raw, at) => evaluator.formula(sheetIdx, raw, at),
    });
    return (row: number, col: number): { table?: CfStyle; cf?: CfCell } => {
      const hit = tables.find(
        ({ table: { range } }) =>
          row >= range.minRow && row <= range.maxRow && col >= range.minCol && col <= range.maxCol,
      );
      return {
        table: hit && tableCellStyle(hit.table, hit.look, row, col),
        cf: moved.rules.length ? cf(row, col) : undefined,
      };
    };
  }, [current, moved, sheet.cells, values, evaluator, sheetIdx]);

  const drawings: { now: SheetDrawing; open: SheetDrawing }[] = useMemo(
    () => (moved && open ? moved.drawings.map((now, i) => ({ now, open: open.drawings[i] })) : []),
    [moved, open],
  );

  return {
    decorate,
    drawings,
    urls: current?.urls ?? {},
    openGrid: open,
    loadedId: current?.id,
  };
}
