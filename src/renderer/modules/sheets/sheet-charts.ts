import type {
  SheetCellRangeRef,
  SheetChart,
  SheetChartKind,
  SheetChartLegend,
  SheetChartSeries,
  SheetTabData,
} from '@shared/types';
import { isFormulaErrorValue } from './formula-errors';
import { inSpans } from './sheet-hidden';
import { EXCEL_MAX_COLS, EXCEL_MAX_ROWS } from './sheet-formula-refs';

export type ChartScalar = string | number | boolean | null;

/** Formatează o valoare numerică pentru etichete, axe și legende de grafic, cu virgulă zecimală. */
export function formatChartNumber(val: number): string {
  if (!Number.isFinite(val)) return '0';
  const rounded = Math.round(val * 100) / 100;
  if (Math.abs(rounded) >= 1_000_000) {
    return `${(rounded / 1_000_000).toFixed(1).replace('.', ',')}M`;
  }
  if (Math.abs(rounded) >= 10_000) {
    return `${Math.round(rounded / 1_000)}k`;
  }
  return String(rounded).replace('.', ',');
}

export interface ResolvedChartSeries {
  /** Culorile din fișier (doar la graficele din prezentări); lipsă = paleta aplicației. */
  color?: string;
  pointColors?: string[];
  name: string;
  values: (number | null)[];
}

export interface ResolvedChartData {
  categories: string[];
  series: ResolvedChartSeries[];
  /** Valorile X pentru graficul „Puncte XY”. */
  xValues?: (number | null)[];
}

export interface ExtractedChartSpec {
  categoriesRef?: SheetCellRangeRef;
  series: SheetChartSeries[];
  defaultTitle: string;
}

export interface ChartStructureOp {
  axis: 'row' | 'col';
  kind: 'insert' | 'delete';
  index: number;
  count: number;
}

export const DEFAULT_CHART_WIDTH_PX = 480;
export const DEFAULT_CHART_HEIGHT_PX = 288;

export const CHART_SERIES_COLORS = [
  '#2563eb',
  '#16a34a',
  '#ea580c',
  '#9333ea',
  '#dc2626',
  '#0891b2',
  '#ca8a04',
  '#db2777',
  '#0d9488',
  '#6366f1',
  '#65a30d',
  '#b45309',
];

export function effectiveLegend(
  kind: SheetChartKind,
  legend: SheetChartLegend | undefined,
  seriesCount: number,
): SheetChartLegend {
  if (legend) return legend;
  if (kind === 'pie' || kind === 'doughnut') return 'right';
  return seriesCount >= 2 ? 'top' : 'none';
}

/** Aceeași regulă e în `xlsx_charts.rs`, ca fișierul salvat să arate ca aplicația. */
export function effectiveShowValues(
  kind: SheetChartKind,
  showValues: boolean | undefined,
  categoryCount: number,
  seriesCount: number,
): boolean {
  if (showValues !== undefined) return showValues;
  return (kind === 'bar' || kind === 'line') && categoryCount * seriesCount <= 14;
}

/** Împarte o etichetă în cel mult trei rânduri, la spații; `null` dacă nu încape așa. */
export function wrapLabel(text: string, maxChars: number, maxLines = 3): string[] | null {
  const lines: string[] = [];
  for (const word of text.split(/\s+/)) {
    if (word.length > maxChars) return null;
    const last = lines[lines.length - 1];
    if (last !== undefined && last.length + 1 + word.length <= maxChars) lines[lines.length - 1] = `${last} ${word}`;
    else lines.push(word);
  }
  return lines.length <= maxLines ? lines : null;
}

export interface ChartScale {
  min: number;
  max: number;
  step: number;
  ticks: number[];
}

/** Axă cu pași „frumoși” (1, 2, 2,5 sau 5 × 10ⁿ). */
export function niceScale(values: number[], fromZero: boolean): ChartScale {
  let lo = Infinity;
  let hi = -Infinity;
  for (const v of values) {
    if (!Number.isFinite(v)) continue;
    lo = Math.min(lo, v);
    hi = Math.max(hi, v);
  }
  if (lo > hi) {
    lo = 0;
    hi = 1;
  }
  // Ca în Excel: fără zero doar când valorile sunt strânse departe de el.
  const nearZeroNotNeeded = (lo > 0 && lo > (hi * 5) / 6) || (hi < 0 && hi < (lo * 5) / 6);
  if (fromZero || !nearZeroNotNeeded) {
    lo = Math.min(0, lo);
    hi = Math.max(0, hi);
  }
  if (lo === hi) hi = lo + 1;
  const rough = (hi - lo) / 5;
  const pow = 10 ** Math.floor(Math.log10(rough));
  const step = ([1, 2, 2.5, 5, 10].find((m) => m * pow >= rough * (1 - 1e-9)) ?? 10) * pow;
  const clean = (n: number) => Number(n.toPrecision(12));
  const min = clean(Math.floor(lo / step + 1e-9) * step);
  const max = clean(Math.ceil(hi / step - 1e-9) * step);
  const count = Math.round((max - min) / step);
  const ticks = Array.from({ length: count + 1 }, (_, i) => clean(min + i * step));
  return { min, max, step, ticks };
}

export function formatAxisTick(value: number, step: number): string {
  if (Math.abs(value) >= 1_000_000 && step % 100_000 === 0) {
    return `${String(value / 1_000_000).replace('.', ',')}M`;
  }
  if (Math.abs(value) >= 10_000 && step % 1_000 === 0) return `${value / 1_000}k`;
  return String(Number(value.toPrecision(12))).replace('.', ',');
}

export interface ChartSegment {
  /** Capetele segmentului pe axa valorilor. */
  from: number;
  to: number;
  value: number;
}

/**
 * Stivuire ca în Excel: pozitivele urcă de la zero, negativele coboară separat.
 * La 100% fiecare valoare e raportată la suma modulelor din categorie.
 */
export function stackSeries(
  series: ResolvedChartSeries[],
  categoryCount: number,
  percent: boolean,
): (ChartSegment | null)[][] {
  const out: (ChartSegment | null)[][] = series.map(() => []);
  for (let ci = 0; ci < categoryCount; ci++) {
    const total = percent ? series.reduce((a, s) => a + Math.abs(s.values[ci] ?? 0), 0) : 0;
    let up = 0;
    let down = 0;
    series.forEach((s, si) => {
      const value = s.values[ci];
      if (value === null || value === undefined || (percent && total === 0)) {
        out[si].push(null);
        return;
      }
      const size = percent ? (value / total) * 100 : value;
      const from = size < 0 ? down : up;
      const to = from + size;
      if (size < 0) down = to;
      else up = to;
      out[si].push({ from, to, value });
    });
  }
  return out;
}

/**
 * La „Puncte XY” prima coloană numerică dă valorile X, când selecția nu are coloană de text.
 */
export function specForKind(
  spec: Pick<ExtractedChartSpec, 'categoriesRef' | 'series'>,
  kind: SheetChartKind,
): Pick<ExtractedChartSpec, 'categoriesRef' | 'series'> {
  if (kind !== 'scatter' || spec.categoriesRef || spec.series.length < 2) return spec;
  return { categoriesRef: spec.series[0].valuesRef, series: spec.series.slice(1) };
}

function keyOf(r: number, c: number): string {
  return `${r},${c}`;
}

function readCellScalar(
  sheet: SheetTabData,
  evaluatedMap: Record<string, ChartScalar>,
  r: number,
  c: number,
): ChartScalar {
  const k = keyOf(r, c);
  if (evaluatedMap[k] !== undefined) return evaluatedMap[k];
  const cell = sheet.cells[k];
  if (!cell) return null;
  if (cell.value !== undefined) return cell.value;
  const trimmed = cell.raw.trim();
  if (!trimmed) return null;
  if (!trimmed.startsWith('=')) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) return num;
  }
  return cell.raw;
}

function isNumericScalar(v: ChartScalar): v is number {
  return typeof v === 'number' && Number.isFinite(v);
}

function isTextScalar(v: ChartScalar): v is string {
  return typeof v === 'string' && v.trim() !== '' && !isFormulaErrorValue(v);
}

export function buildChartSpecFromRange(
  sheet: SheetTabData,
  evaluatedMap: Record<string, ChartScalar>,
  range: { minRow: number; maxRow: number; minCol: number; maxCol: number },
): ExtractedChartSpec {
  const valueCols: number[] = [];
  const textCols: number[] = [];

  for (let c = range.minCol; c <= range.maxCol; c++) {
    let numCount = 0;
    let textCount = 0;
    for (let r = range.minRow; r <= range.maxRow; r++) {
      const val = readCellScalar(sheet, evaluatedMap, r, c);
      if (isNumericScalar(val)) {
        numCount++;
      } else if (isTextScalar(val)) {
        textCount++;
      }
    }
    if (numCount > 0) {
      valueCols.push(c);
    } else if (textCount > 0) {
      textCols.push(c);
    }
  }

  if (valueCols.length === 0) {
    return { series: [], defaultTitle: 'Grafic' };
  }

  const labelCol = textCols.length > 0 ? textCols[0] : undefined;
  const hasHeader =
    range.maxRow > range.minRow &&
    valueCols.every((vc) => isTextScalar(readCellScalar(sheet, evaluatedMap, range.minRow, vc)));
  const dataStartRow = hasHeader ? range.minRow + 1 : range.minRow;

  const series: SheetChartSeries[] = valueCols.map((vc) => ({
    ...(hasHeader
      ? {
          nameRef: {
            sheet: sheet.name,
            minRow: range.minRow,
            maxRow: range.minRow,
            minCol: vc,
            maxCol: vc,
          },
        }
      : {}),
    valuesRef: {
      sheet: sheet.name,
      minRow: dataStartRow,
      maxRow: range.maxRow,
      minCol: vc,
      maxCol: vc,
    },
  }));

  const categoriesRef: SheetCellRangeRef | undefined =
    labelCol !== undefined
      ? {
          sheet: sheet.name,
          minRow: dataStartRow,
          maxRow: range.maxRow,
          minCol: labelCol,
          maxCol: labelCol,
        }
      : undefined;

  let defaultTitle = 'Grafic';
  if (hasHeader) {
    const headerNames = valueCols
      .map((vc) => {
        const v = readCellScalar(sheet, evaluatedMap, range.minRow, vc);
        return typeof v === 'string' ? v.trim() : '';
      })
      .filter(Boolean);
    if (headerNames.length === 1) {
      defaultTitle = headerNames[0];
    } else if (headerNames.length === 2) {
      defaultTitle = `${headerNames[0]} vs ${headerNames[1]}`;
    } else if (headerNames.length > 2) {
      defaultTitle = headerNames.join(', ');
    }
  }

  return { categoriesRef, series, defaultTitle };
}

export function findDefaultChartAnchor(
  sheet: SheetTabData,
  range: { minRow: number; maxRow: number; minCol: number; maxCol: number },
  maxCols = 52,
  maxRows = 2000,
): { row: number; col: number } {
  let col = Math.min(maxCols - 1, range.maxCol + 1);
  while (col < maxCols - 1) {
    let colOccupied = false;
    for (let r = range.minRow; r <= range.maxRow; r++) {
      const cell = sheet.cells[keyOf(r, col)];
      if (cell && cell.raw.trim() !== '') {
        colOccupied = true;
        break;
      }
    }
    if (!colOccupied) break;
    col++;
  }

  let row = Math.max(0, Math.min(maxRows - 1, range.minRow));
  const existing = sheet.charts ?? [];
  while (existing.some((ch) => ch.anchor.row === row && ch.anchor.col === col) && row < maxRows - 3) {
    row += 2;
  }
  return { row, col };
}

function resolveRefCells(
  ref: SheetCellRangeRef,
  sheets: SheetTabData[],
  getEvaluatedMap: (sheetIdx: number) => Record<string, ChartScalar>,
  visibleOnly = false,
): ChartScalar[] {
  const sheetIdx = sheets.findIndex((s) => s.name.toLowerCase() === ref.sheet.toLowerCase());
  if (sheetIdx < 0) return [];
  const sheet = sheets[sheetIdx];
  const evalMap = getEvaluatedMap(sheetIdx);
  const out: ChartScalar[] = [];
  for (let r = ref.minRow; r <= ref.maxRow; r++) {
    if (visibleOnly && inSpans(sheet.hiddenRows, r)) continue;
    for (let c = ref.minCol; c <= ref.maxCol; c++) {
      if (visibleOnly && inSpans(sheet.hiddenCols, c)) continue;
      out.push(readCellScalar(sheet, evalMap, r, c));
    }
  }
  return out;
}

export function resolveChartData(
  chart: Pick<SheetChart, 'categoriesRef' | 'series' | 'plotHidden'>,
  sheets: SheetTabData[],
  getEvaluatedMap: (sheetIdx: number) => Record<string, ChartScalar>,
): ResolvedChartData {
  const visibleOnly = !chart.plotHidden;
  const resolvedSeries: ResolvedChartSeries[] = chart.series.flatMap((s, idx) => {
    let name = `Seria ${idx + 1}`;
    if (s.nameRef) {
      const nameCells = resolveRefCells(s.nameRef, sheets, getEvaluatedMap);
      const first = nameCells[0];
      if (first !== undefined && first !== null && String(first).trim() !== '') {
        name = String(first).trim();
      }
    }
    const rawVals = resolveRefCells(s.valuesRef, sheets, getEvaluatedMap, visibleOnly);
    // O serie ascunsă cu totul dispare din grafic; una ștearsă rămâne, goală.
    if (rawVals.length === 0 && resolveRefCells(s.valuesRef, sheets, getEvaluatedMap).length > 0) return [];
    const values = rawVals.map((v) => (isNumericScalar(v) ? v : null));
    // Seriile rămase își păstrează culoarea.
    return [{ name, values, ...(visibleOnly ? { color: CHART_SERIES_COLORS[idx % CHART_SERIES_COLORS.length] } : {}) }];
  });
  if (resolvedSeries.length === chart.series.length) resolvedSeries.forEach((s) => delete s.color);

  const maxLen = resolvedSeries.reduce((m, s) => Math.max(m, s.values.length), 0);
  const rawCats = chart.categoriesRef
    ? resolveRefCells(chart.categoriesRef, sheets, getEvaluatedMap, visibleOnly)
    : [];

  const categories: string[] = [];
  for (let i = 0; i < maxLen; i++) {
    const rawCat = rawCats[i];
    if (rawCat !== undefined && rawCat !== null && String(rawCat).trim() !== '') {
      categories.push(
        typeof rawCat === 'number' ? String(rawCat).replace('.', ',') : String(rawCat).trim(),
      );
    } else {
      categories.push(String(i + 1));
    }
  }

  // Ca în Excel: un singur X care nu e număr face ca toate să devină 1, 2, 3…
  const filled = rawCats.filter((v) => v !== null && String(v).trim() !== '');
  const numericX = filled.length > 0 && filled.every(isNumericScalar);
  const xValues = categories.map((_, i) => {
    if (!numericX) return i + 1;
    const v = rawCats[i];
    return v !== undefined && isNumericScalar(v) ? v : null;
  });

  return { categories, series: resolvedSeries, xValues };
}

function adjustRangeRef(
  ref: SheetCellRangeRef,
  changedSheetName: string,
  op: ChartStructureOp,
  maxRows: number,
  maxCols: number,
): SheetCellRangeRef | null {
  if (ref.sheet.toLowerCase() !== changedSheetName.toLowerCase()) return ref;
  const d0 = op.index;
  const d1 = op.index + op.count - 1;
  let { minRow, maxRow, minCol, maxCol } = ref;

  if (op.axis === 'row') {
    if (op.kind === 'insert') {
      if (minRow >= op.index) minRow += op.count;
      if (maxRow >= op.index) maxRow += op.count;
      if (minRow >= maxRows) return null;
      maxRow = Math.min(maxRow, maxRows - 1);
    } else {
      if (minRow >= d0 && maxRow <= d1) return null;
      if (minRow >= d0 && minRow <= d1) minRow = d0;
      else if (minRow > d1) minRow -= op.count;
      if (maxRow >= d0 && maxRow <= d1) maxRow = d0 - 1;
      else if (maxRow > d1) maxRow -= op.count;
    }
  } else {
    if (op.kind === 'insert') {
      if (minCol >= op.index) minCol += op.count;
      if (maxCol >= op.index) maxCol += op.count;
      if (minCol >= maxCols) return null;
      maxCol = Math.min(maxCol, maxCols - 1);
    } else {
      if (minCol >= d0 && maxCol <= d1) return null;
      if (minCol >= d0 && minCol <= d1) minCol = d0;
      else if (minCol > d1) minCol -= op.count;
      if (maxCol >= d0 && maxCol <= d1) maxCol = d0 - 1;
      else if (maxCol > d1) maxCol -= op.count;
    }
  }

  if (minRow > maxRow || minCol > maxCol) return null;
  return { sheet: ref.sheet, minRow, maxRow, minCol, maxCol };
}

export function adjustChartsForStructureChange(
  charts: SheetChart[] | undefined,
  ownSheetName: string,
  changedSheetName: string,
  op: ChartStructureOp,
  maxRows = EXCEL_MAX_ROWS,
  maxCols = EXCEL_MAX_COLS,
): SheetChart[] | undefined {
  if (!charts || charts.length === 0) return charts;
  const isOwnSheet = ownSheetName.toLowerCase() === changedSheetName.toLowerCase();
  const d0 = op.index;
  const d1 = op.index + op.count - 1;

  const nextCharts: SheetChart[] = [];
  for (const chart of charts) {
    const nextSeries: SheetChartSeries[] = [];
    for (const s of chart.series) {
      const nextValues = adjustRangeRef(s.valuesRef, changedSheetName, op, maxRows, maxCols);
      if (!nextValues) continue;
      const nextName = s.nameRef
        ? adjustRangeRef(s.nameRef, changedSheetName, op, maxRows, maxCols) ?? undefined
        : undefined;
      nextSeries.push({
        ...(nextName ? { nameRef: nextName } : {}),
        valuesRef: nextValues,
      });
    }
    if (nextSeries.length === 0) continue;

    const nextCategories = chart.categoriesRef
      ? adjustRangeRef(chart.categoriesRef, changedSheetName, op, maxRows, maxCols) ?? undefined
      : undefined;

    let anchorRow = chart.anchor.row;
    let anchorCol = chart.anchor.col;
    if (isOwnSheet) {
      if (op.axis === 'row') {
        if (op.kind === 'insert') {
          if (anchorRow >= op.index) anchorRow = Math.min(maxRows - 1, anchorRow + op.count);
        } else {
          if (anchorRow >= d0 && anchorRow <= d1) anchorRow = Math.max(0, d0);
          else if (anchorRow > d1) anchorRow -= op.count;
        }
      } else {
        if (op.kind === 'insert') {
          if (anchorCol >= op.index) anchorCol = Math.min(maxCols - 1, anchorCol + op.count);
        } else {
          if (anchorCol >= d0 && anchorCol <= d1) anchorCol = Math.max(0, d0);
          else if (anchorCol > d1) anchorCol -= op.count;
        }
      }
    }

    nextCharts.push({
      ...chart,
      anchor: { row: anchorRow, col: anchorCol },
      categoriesRef: nextCategories,
      series: nextSeries,
    });
  }

  return nextCharts;
}

export function renameSheetInCharts(
  charts: SheetChart[] | undefined,
  oldName: string,
  newName: string,
): SheetChart[] | undefined {
  if (!charts || charts.length === 0) return charts;
  const oldLower = oldName.toLowerCase();
  const renameRef = (ref: SheetCellRangeRef): SheetCellRangeRef =>
    ref.sheet.toLowerCase() === oldLower ? { ...ref, sheet: newName } : ref;
  return charts.map((ch) => ({
    ...ch,
    ...(ch.categoriesRef ? { categoriesRef: renameRef(ch.categoriesRef) } : {}),
    series: ch.series.map((s) => ({
      ...(s.nameRef ? { nameRef: renameRef(s.nameRef) } : {}),
      valuesRef: renameRef(s.valuesRef),
    })),
  }));
}

export function breakSheetReferencesInCharts(
  charts: SheetChart[] | undefined,
  deletedName: string,
): SheetChart[] | undefined {
  if (!charts || charts.length === 0) return charts;
  const delLower = deletedName.toLowerCase();
  const out: SheetChart[] = [];
  for (const ch of charts) {
    const nextSeries = ch.series
      .filter((s) => s.valuesRef.sheet.toLowerCase() !== delLower)
      .map((s) => ({
        ...(s.nameRef && s.nameRef.sheet.toLowerCase() !== delLower ? { nameRef: s.nameRef } : {}),
        valuesRef: s.valuesRef,
      }));
    if (nextSeries.length === 0) continue;
    const nextCat =
      ch.categoriesRef && ch.categoriesRef.sheet.toLowerCase() !== delLower
        ? ch.categoriesRef
        : undefined;
    out.push({
      ...ch,
      categoriesRef: nextCat,
      series: nextSeries,
    });
  }
  return out;
}
