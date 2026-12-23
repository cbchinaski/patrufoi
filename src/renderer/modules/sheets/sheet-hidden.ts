/** Rândurile și coloanele ascunse: intervale `[de la, până la]`, numărate de la 0, în ordine, fără atingeri. */
import type { SheetSpan, SheetTabData, SheetWorkbook } from '@shared/types';
import { EXCEL_MAX_COLS, EXCEL_MAX_ROWS } from './sheet-formula-refs';

type Spans = readonly SheetSpan[] | undefined;
type Axis = 'row' | 'col';

const FIELD = { row: 'hiddenRows', col: 'hiddenCols' } as const;
export const lastOf = (axis: Axis): number => (axis === 'row' ? EXCEL_MAX_ROWS : EXCEL_MAX_COLS) - 1;

/** Primul interval care se termină la `at` sau după. */
function spanFrom(spans: readonly SheetSpan[], at: number): number {
  let lo = 0;
  let hi = spans.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (spans[mid][1] < at) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export function inSpans(spans: Spans, at: number): boolean {
  if (!spans?.length) return false;
  const span = spans[spanFrom(spans, at)];
  return span !== undefined && span[0] <= at;
}

export function addSpan(spans: Spans, from: number, to: number): SheetSpan[] {
  const out: SheetSpan[] = [];
  let [a, b] = [from, to];
  for (const span of spans ?? []) {
    if (span[1] < a - 1) out.push(span);
    else if (span[0] > b + 1) {
      out.push([a, b]);
      [a, b] = span;
    } else [a, b] = [Math.min(a, span[0]), Math.max(b, span[1])];
  }
  out.push([a, b]);
  return out;
}

export function removeSpan(spans: Spans, from: number, to: number): SheetSpan[] {
  return (spans ?? []).flatMap(([a, b]): SheetSpan[] => {
    if (b < from || a > to) return [[a, b]];
    const left: SheetSpan[] = a < from ? [[a, from - 1]] : [];
    return b > to ? [...left, [to + 1, b]] : left;
  });
}

/** Părțile din `spans` aflate între `from` și `to`. */
export function clipSpans(spans: Spans, from: number, to: number): SheetSpan[] {
  if (!spans?.length) return [];
  const out: SheetSpan[] = [];
  for (let i = spanFrom(spans, from); i < spans.length && spans[i][0] <= to; i++) {
    out.push([Math.max(from, spans[i][0]), Math.min(to, spans[i][1])]);
  }
  return out;
}

export function spansCount(spans: readonly SheetSpan[]): number {
  return spans.reduce((n, [a, b]) => n + b - a + 1, 0);
}

/**
 * Mută intervalele la inserări și ștergeri, ca Excel: ce se inserează în mijlocul lor e vizibil,
 * în afară de partea ascunsă până la capătul foii.
 */
function shiftSpans(
  spans: readonly SheetSpan[],
  kind: 'insert' | 'delete',
  index: number,
  count: number,
  last: number,
  whole = false,
): SheetSpan[] {
  const out: SheetSpan[] = [];
  const push = (a: number, b: number) => {
    if (a > b || a > last) return;
    const prev = out[out.length - 1];
    if (prev && prev[1] + 1 >= a) prev[1] = Math.max(prev[1], b);
    else out.push([a, Math.min(b, last)]);
  };
  for (const [a, b] of spans) {
    if (kind === 'insert') {
      if (a >= index) push(a + count, b === last ? last : b + count);
      else if (b < index) push(a, b);
      else if (b === last || whole) push(a, b === last ? last : b + count);
      else {
        push(a, index - 1);
        push(index + count, b + count);
      }
    } else {
      const end = index + count;
      const from = a < index ? a : Math.max(a, end) - count;
      const to = b < index ? b : b >= end ? b - count : index - 1;
      push(from, b === last ? last : to);
    }
  }
  return out;
}

/** Pozițiile vizibile din primele `size`; `null` dacă nu lipsește niciuna. */
export function visibleLines(spans: readonly SheetSpan[], size: number): number[] | null {
  if (!spans.length || spans[0][0] >= size) return null;
  const out: number[] = [];
  let at = 0;
  for (const [a, b] of [...spans, [size, size]]) {
    for (; at < Math.min(a, size); at++) out.push(at);
    at = Math.max(at, b + 1);
  }
  return out;
}

/** Ce e ascuns după ce un filtru din aplicație lasă din primele `size` rânduri doar pe `kept` (crescător). */
export function withFilter(spans: Spans, kept: readonly number[], size: number): SheetSpan[] {
  const out: SheetSpan[] = [];
  const push = (a: number, b: number) => {
    const prev = out[out.length - 1];
    if (prev && prev[1] === a - 1) prev[1] = b;
    else out.push([a, b]);
  };
  let k = 0;
  for (let r = 0; r < size; r++) {
    while (kept[k] < r) k++;
    if (kept[k] !== r || inSpans(spans, r)) push(r, r);
  }
  for (const [a, b] of clipSpans(spans, size, lastOf('row'))) push(a, b);
  return out;
}

/** O copie de recuperare făcută înainte să știm de ascunse le ia din fișierul ei. */
export function adoptHidden(workbook: SheetWorkbook, original: SheetWorkbook): SheetWorkbook {
  if (workbook.sheets.some((s) => s.hiddenRows || s.hiddenCols)) return workbook;
  let changed = false;
  const sheets = workbook.sheets.map((sheet) => {
    const from = original.sheets.find((s) => s.id === sheet.id);
    if (!from?.hiddenRows && !from?.hiddenCols) return sheet;
    changed = true;
    let next: SheetTabData = {
      ...sheet,
      ...(from.hiddenRows ? { hiddenRows: from.hiddenRows } : {}),
      ...(from.hiddenCols ? { hiddenCols: from.hiddenCols } : {}),
      ...(from.filterRows ? { filterRows: from.filterRows } : {}),
    };
    for (const op of sheet.structureOps ?? []) next = { ...next, ...shiftHidden(next, op.axis, op.kind, op.index, op.count) };
    return next;
  });
  return changed ? { ...workbook, sheets } : workbook;
}

/** Câmpurile de ascundere după o inserare sau o ștergere. */
export function shiftHidden(
  sheet: SheetTabData,
  axis: Axis,
  kind: 'insert' | 'delete',
  index: number,
  count: number,
): Partial<Pick<SheetTabData, 'hiddenRows' | 'hiddenCols' | 'filterRows'>> {
  const last = lastOf(axis);
  const spans = sheet[FIELD[axis]];
  return {
    ...(spans ? { [FIELD[axis]]: shiftSpans(spans, kind, index, count, last) } : {}),
    // Un rând inserat într-o zonă filtrată intră în ea.
    ...(axis === 'row' && sheet.filterRows
      ? { filterRows: shiftSpans(sheet.filterRows, kind, index, count, last, true) }
      : {}),
  };
}

/** Un filtru cu criterii din fișier e activ: tot ce e ascuns trece drept filtrat (ca în Excel). */
export const hasFileFilter = (sheet: SheetTabData): boolean => Boolean(sheet.filterRows?.length);

/** Foaia cu `from..to` ascunse; `null` dacă n-ar mai rămâne nimic vizibil din primele `size`. */
export function hideLines(sheet: SheetTabData, axis: Axis, from: number, to: number, size: number): SheetTabData | null {
  const next = addSpan(sheet[FIELD[axis]], from, to);
  if (spansCount(clipSpans(next, 0, size - 1)) >= size) return null;
  return { ...sheet, [FIELD[axis]]: next };
}

export function showLines(sheet: SheetTabData, axis: Axis, from: number, to: number): SheetTabData {
  return { ...sheet, [FIELD[axis]]: removeSpan(sheet[FIELD[axis]], from, to) };
}

/**
 * Ce ar afișa comanda pe selecția `from..to`: ce e ascuns în ea, iar dacă nu e nimic, ce e ascuns
 * lipit de ea la marginea foii (altfel rândul 1 și coloana A n-ar mai putea fi aduse înapoi).
 * O selecție care ajunge la capătul grilei (`size`) merge până la capătul foii. `null` = nimic.
 */
export function linesToShow(sheet: SheetTabData, axis: Axis, from: number, to: number, size: number): SheetSpan | null {
  const spans = sheet[FIELD[axis]];
  const last = lastOf(axis);
  const end = to >= size - 1 ? last : to;
  if (clipSpans(spans, from, end).length) return [from, end];
  const first = spans?.[0];
  if (first && first[0] === 0 && first[1] === from - 1) return first;
  const tail = spans?.[spans.length - 1];
  if (tail && tail[0] === to + 1 && tail[1] >= size - 1) return tail;
  return null;
}

/** Cea mai apropiată poziție vizibilă: întâi în direcția `dir`, apoi invers; `at` dacă nu e niciuna. */
export function nearestVisible(isHidden: (at: number) => boolean, at: number, dir: 1 | -1, size: number): number {
  for (const step of [dir, -dir]) {
    for (let i = at; i >= 0 && i < size; i += step) if (!isHidden(i)) return i;
  }
  return at;
}

/** Pasul săgeților: sare peste ce e ascuns; la margine rămâne pe loc. */
export function stepVisible(isHidden: (at: number) => boolean, at: number, delta: number, size: number): number {
  if (delta === 0) return at;
  const dir = delta > 0 ? 1 : -1;
  for (let i = Math.max(0, Math.min(size - 1, at + delta)); i >= 0 && i < size; i += dir) {
    if (i !== at && !isHidden(i)) return i;
  }
  return at;
}

/** Cât pierde din lungime un obiect care pornește la `from`, din ce e ascuns sub el. */
export function hiddenLength(from: number, length: number, spans: Spans, sizeOf: (at: number) => number): number {
  if (!spans?.length) return 0;
  let gone = 0;
  let left = length;
  for (let at = from; left > 0 && at - from < 10_000; at++) {
    const size = Math.min(left, sizeOf(at));
    if (inSpans(spans, at)) gone += size;
    left -= size;
  }
  return gone;
}
