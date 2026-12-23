/**
 * Motorul tabelelor pivot: citește sursa din model, grupează, agregă și produce celulele, după aspectul
 * „schiță” din Excel. Pur (fără React, fără fișiere); aceleași reguli ca la „Reîmprospătare” în Excel în
 * română, ca fișierul scris să arate la fel după recalculare.
 */
import type {
  PivotAgg,
  PivotAxisField,
  PivotDateGroup,
  PivotValueField,
  SheetCellData,
  SheetCellRangeRef,
  SheetPivot,
} from '../../../shared/types';
import { isFormulaErrorValue } from './formula-errors';
import { formatByNumFmtCode, type CellScalar } from './sheets-engine';

export type PivotScalar =
  | { t: 'n'; v: number; date?: boolean }
  | { t: 's'; v: string }
  | { t: 'b'; v: boolean }
  | { t: 'e'; v: string }
  | { t: 'm' };

export interface PivotColumn {
  name: string;
  values: PivotScalar[];
  /** Toate valorile necompletate sunt date calendaristice. */
  isDate: boolean;
  numFmtCode?: string;
}

export interface PivotSource {
  names: string[];
  rowCount: number;
  column: (index: number) => PivotColumn;
}

export const BLANK_LABEL = '(necompletat)';
export const GRAND_LABEL = 'Total general';
export const ALL_LABEL = '(Toate)';
export const MULTI_LABEL = '(Elemente multiple)';
export const VALUES_LABEL = 'Valori';

export const AGG_LABELS: Record<PivotAgg, string> = {
  sum: 'Sumă',
  count: 'Număr',
  average: 'Medie',
  min: 'Minim',
  max: 'Maxim',
  product: 'Produs',
  countNums: 'Număr de valori numerice',
};

export const GROUP_LABELS: Record<PivotDateGroup, string> = {
  year: 'Ani',
  quarter: 'Trimestre',
  month: 'Luni',
};

export const MONTH_LABELS = [
  'ian.', 'feb.', 'mar.', 'apr.', 'mai', 'iun.', 'iul.', 'aug.', 'sept.', 'oct.', 'nov.', 'dec.',
];

export const MAX_PIVOT_CELLS = 200_000;
const PERCENT_FMT = '0.00%';

// ---------------------------------------------------------------- sursa

function isDateStyle(cell: SheetCellData): boolean {
  const style = cell.style;
  if (!style) return false;
  if (style.numFmtCode) {
    const code = style.numFmtCode.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
    return /[dy]|mmm/i.test(code);
  }
  return style.numFmt === 'date';
}

export function scalarOf(cell: SheetCellData | undefined, evaluated: CellScalar | undefined): PivotScalar {
  if (!cell || cell.raw === '') return { t: 'm' };
  let value: CellScalar;
  if (cell.isText) return { t: 's', v: cell.raw };
  if (cell.raw.startsWith('=')) value = evaluated !== undefined ? evaluated : (cell.value ?? null);
  else {
    const raw = cell.raw;
    const number = Number(raw);
    if (Number.isFinite(number) && raw.trim() !== '') value = number;
    else {
      const upper = raw.length <= 5 ? raw.toUpperCase() : '';
      value = upper === 'TRUE' || upper === 'FALSE' ? upper === 'TRUE' : raw;
    }
  }
  if (value === null || value === '') return { t: 'm' };
  if (typeof value === 'number') {
    return isDateStyle(cell) ? { t: 'n', v: value, date: true } : { t: 'n', v: value };
  }
  if (typeof value === 'boolean') return { t: 'b', v: value };
  return isFormulaErrorValue(value) ? { t: 'e', v: value } : { t: 's', v: value };
}

/** `null` = antetele sunt bune; altfel mesajul pentru om. */
export function headerProblem(names: string[]): string | null {
  if (names.some((n) => n.trim() === '')) {
    return 'Fiecare coloană din sursă are nevoie de un antet. Completează antetele goale.';
  }
  const seen = new Set<string>();
  for (const name of names) {
    const key = name.trim().toLocaleLowerCase('ro');
    if (seen.has(key)) return `Antetul „${name}” apare de două ori. Antetele trebuie să fie diferite.`;
    seen.add(key);
  }
  return null;
}

export function readPivotSource(
  cells: Record<string, SheetCellData>,
  evaluated: Record<string, CellScalar>,
  ref: SheetCellRangeRef,
): PivotSource | { error: string } {
  if (ref.maxRow <= ref.minRow) {
    return { error: 'Alege un rând de antet și cel puțin un rând de date.' };
  }
  const names: string[] = [];
  for (let c = ref.minCol; c <= ref.maxCol; c++) {
    const key = `${ref.minRow},${c}`;
    const cell = cells[key];
    const value = evaluated[key] ?? cell?.raw ?? '';
    names.push(String(value).trim() === '' ? '' : String(value));
  }
  const problem = headerProblem(names);
  if (problem) return { error: problem };
  const rowCount = ref.maxRow - ref.minRow;
  const cache = new Map<number, PivotColumn>();
  const column = (index: number): PivotColumn => {
    let found = cache.get(index);
    if (found) return found;
    const values = new Array<PivotScalar>(rowCount);
    let dates = 0;
    let others = 0;
    let numFmtCode: string | undefined;
    for (let i = 0; i < rowCount; i++) {
      const key = `${ref.minRow + 1 + i},${ref.minCol + index}`;
      const cell = cells[key];
      // Rezultatele calculate se caută doar pentru formule (a doua căutare dubla timpul de citire).
      const scalar = scalarOf(cell, cell && cell.raw.charCodeAt(0) === 61 ? evaluated[key] : undefined);
      values[i] = scalar;
      if (scalar.t === 'm') continue;
      if (scalar.t === 'n' && scalar.date) dates++;
      else others++;
      if (numFmtCode === undefined && scalar.t === 'n') {
        const fmt = cell?.style?.numFmt;
        numFmtCode =
          cell?.style?.numFmtCode ??
          (fmt === 'number' ? '#,##0.00' : fmt === 'currency' ? '#,##0.00 "lei"' : fmt === 'percent' ? '0.00%' : undefined);
      }
    }
    found = { name: names[index], values, isDate: dates > 0 && others === 0, numFmtCode };
    cache.set(index, found);
    return found;
  };
  return { names, rowCount, column };
}

export function fieldIndex(source: PivotSource, name: string): number {
  const wanted = name.toLocaleLowerCase('ro');
  return source.names.findIndex((n) => n.toLocaleLowerCase('ro') === wanted);
}

// ---------------------------------------------------------------- elemente

export interface PivotItem {
  key: string;
  /** Ce apare în celulă. */
  value: PivotScalar;
  /** Ce apare în „X Total”, în filtru și în listele din panou. */
  caption: string;
}

export interface PivotEntry {
  field: PivotAxisField;
  /** Coloana din sursă. */
  column: number;
  name: string;
  /** Elementele, în ordinea din fișier (crescător sau descrescător după etichetă). */
  items: PivotItem[];
  /** Elementul fiecărei înregistrări. */
  records: Int32Array;
  numFmtCode?: string;
  isDate: boolean;
}

const collator = new Intl.Collator('ro', { sensitivity: 'accent' });
const RANK = { n: 0, s: 1, b: 2, e: 3, m: 4 } as const;

const MONTH_NAMES = [
  ['ianuarie', 'ian', 'ian.', 'january', 'jan'],
  ['februarie', 'feb', 'feb.', 'february'],
  ['martie', 'mar', 'mar.', 'march'],
  ['aprilie', 'apr', 'apr.', 'april'],
  ['mai', 'may'],
  ['iunie', 'iun', 'iun.', 'june', 'jun'],
  ['iulie', 'iul', 'iul.', 'july', 'jul'],
  ['august', 'aug', 'aug.'],
  ['septembrie', 'sept', 'sept.', 'september', 'sep'],
  ['octombrie', 'oct', 'oct.', 'october'],
  ['noiembrie', 'noi', 'nov', 'nov.', 'november'],
  ['decembrie', 'dec', 'dec.', 'december'],
];
const MONTH_ORDER = new Map(MONTH_NAMES.flatMap((names, i) => names.map((n) => [n, i] as const)));

export function itemKey(value: PivotScalar): string {
  switch (value.t) {
    case 'm':
      return 'm';
    case 's':
      return `s:${value.v.toLocaleLowerCase('ro')}`;
    case 'b':
      return `b:${value.v ? 1 : 0}`;
    default:
      return `${value.t}:${value.v}`;
  }
}

export function serialToDate(serial: number): Date {
  return new Date(Math.round((serial - 25569) * 86_400_000));
}

export function scalarCaption(value: PivotScalar, numFmtCode?: string): string {
  switch (value.t) {
    case 'm':
      return BLANK_LABEL;
    case 'b':
      return value.v ? 'TRUE' : 'FALSE';
    case 'n': {
      if (value.date) return formatByNumFmtCode(value.v, numFmtCode ?? 'dd.mm.yyyy') ?? String(value.v);
      return (numFmtCode ? formatByNumFmtCode(value.v, numFmtCode) : null) ?? String(value.v).replace('.', ',');
    }
    default:
      return value.v;
  }
}

function compareScalars(a: PivotScalar, b: PivotScalar): number {
  if (a.t !== b.t) return RANK[a.t] - RANK[b.t];
  if (a.t === 'm' || b.t === 'm') return 0;
  if (a.t === 's') return collator.compare(a.v, b.v as string);
  return Number(a.v) - Number(b.v);
}

/** Numele de luni scrise ca text se ordonează calendaristic, nu alfabetic. */
function sortItems(list: PivotItem[]): number[] {
  const order = list.map((_, i) => i);
  const texts = list.filter((item) => item.value.t !== 'm');
  const months =
    texts.length > 1 &&
    texts.every((item) => item.value.t === 's' && MONTH_ORDER.has(item.value.v.trim().toLocaleLowerCase('ro')));
  const rank = (item: PivotItem) =>
    item.value.t === 's' ? MONTH_ORDER.get(item.value.v.trim().toLocaleLowerCase('ro'))! : 12;
  order.sort((a, b) =>
    months ? rank(list[a]) - rank(list[b]) : compareScalars(list[a].value, list[b].value),
  );
  return order;
}

export function groupOf(value: PivotScalar, group: PivotDateGroup): number | null {
  if (value.t !== 'n') return null;
  const d = serialToDate(value.v);
  if (group === 'year') return d.getUTCFullYear();
  return group === 'quarter' ? Math.floor(d.getUTCMonth() / 3) + 1 : d.getUTCMonth() + 1;
}

export function buildEntry(source: PivotSource, field: PivotAxisField): PivotEntry | { error: string } {
  const column = fieldIndex(source, field.field);
  if (column < 0) return { error: `Câmpul „${field.field}” nu mai există în sursă.` };
  const data = source.column(column);
  const group = field.group && data.isDate ? field.group : undefined;
  const found: PivotItem[] = [];
  const ids = new Map<string, number>();
  const raw = new Int32Array(source.rowCount);
  const add = (key: string, value: PivotScalar, caption: string): number => {
    let id = ids.get(key);
    if (id === undefined) {
      id = found.length;
      ids.set(key, id);
      found.push({ key, value, caption });
    }
    return id;
  };

  if (group) {
    // Lunile și trimestrele sunt toate în listă, ca în Excel; anii, de la primul la ultimul.
    if (group === 'month') MONTH_LABELS.forEach((label, i) => add(`mo:${i + 1}`, { t: 's', v: label }, label));
    else if (group === 'quarter') [1, 2, 3, 4].forEach((q) => add(`q:${q}`, { t: 's', v: `Trim${q}` }, `Trim${q}`));
    else {
      let min = Infinity;
      let max = -Infinity;
      for (const value of data.values) {
        const year = groupOf(value, 'year');
        if (year === null) continue;
        min = Math.min(min, year);
        max = Math.max(max, year);
      }
      for (let year = min; year <= max; year++) add(`y:${year}`, { t: 's', v: String(year) }, String(year));
    }
    const offset = group === 'month' ? 'mo' : group === 'quarter' ? 'q' : 'y';
    for (let i = 0; i < source.rowCount; i++) {
      const part = groupOf(data.values[i], group);
      raw[i] = part === null ? add('m', { t: 'm' }, BLANK_LABEL) : ids.get(`${offset}:${part}`)!;
    }
  } else {
    // Textele repetate nu se mai trec de fiecare dată prin litere mici (scump la 100.000 de rânduri).
    const texts = new Map<string, number>();
    for (let i = 0; i < source.rowCount; i++) {
      const value = data.values[i];
      let id = value.t === 's' ? texts.get(value.v) : undefined;
      if (id === undefined) {
        const key = itemKey(value);
        id = ids.get(key) ?? add(key, value, scalarCaption(value, data.numFmtCode));
        if (value.t === 's') texts.set(value.v, id);
      }
      raw[i] = id;
    }
  }

  const order = group ? found.map((_, i) => i) : sortItems(found);
  if (field.sort?.by === 'label' && field.sort.desc) order.reverse();
  const position = new Int32Array(found.length);
  order.forEach((old, now) => {
    position[old] = now;
  });
  for (let i = 0; i < raw.length; i++) raw[i] = position[raw[i]];
  return {
    field,
    column,
    name: group ? `${GROUP_LABELS[group]} (${data.name})` : data.name,
    items: order.map((old) => found[old]),
    records: raw,
    numFmtCode: data.numFmtCode,
    isDate: data.isDate,
  };
}

// ---------------------------------------------------------------- agregarea

interface Acc {
  filled: number;
  nums: number;
  sum: number;
  min: number;
  max: number;
  product: number;
  error: string | null;
  /** Rândul primei erori: la totaluri câștigă prima din sursă. */
  errorAt: number;
}

const newAcc = (): Acc => ({
  filled: 0,
  nums: 0,
  sum: 0,
  min: Infinity,
  max: -Infinity,
  product: 1,
  error: null,
  errorAt: Infinity,
});

function mergeAcc(into: Acc, from: Acc): void {
  into.filled += from.filled;
  into.nums += from.nums;
  into.sum += from.sum;
  if (from.min < into.min) into.min = from.min;
  if (from.max > into.max) into.max = from.max;
  into.product *= from.product;
  if (from.errorAt < into.errorAt) {
    into.error = from.error;
    into.errorAt = from.errorAt;
  }
}

/** `null` = celulă goală; text = eroare Excel. */
export function aggregate(acc: Acc | undefined, agg: PivotAgg): number | string | null {
  if (!acc || acc.filled === 0) return null;
  if (agg === 'count') return acc.filled;
  if (agg === 'countNums') return acc.nums;
  if (acc.error) return acc.error;
  if (agg === 'sum') return acc.sum;
  if (agg === 'average') return acc.nums ? acc.sum / acc.nums : '#DIV/0!';
  if (!acc.nums) return 0;
  const out = agg === 'min' ? acc.min : agg === 'max' ? acc.max : acc.product;
  return Number.isFinite(out) ? out : '#NUM!';
}

interface Node {
  id: number;
  item: number;
  children: Map<number, Node>;
}

export interface PivotAxisRow {
  /** 'item' = un element (la rânduri, și rândul de grup, cu subtotalul lui). */
  kind: 'item' | 'subtotal' | 'grand';
  /** Elementele de pe drum, de la primul câmp al axei. */
  path: number[];
  node: number;
  /** Indicele valorii, doar pe coloane. */
  data: number;
}

export type PivotCellKind =
  | 'filterName'
  | 'filterValue'
  | 'header'
  | 'label'
  | 'groupLabel'
  | 'subtotalLabel'
  | 'grandLabel'
  | 'value'
  | 'subtotalValue'
  | 'grandValue';

export interface PivotCell {
  kind: PivotCellKind;
  value: number | string | boolean | null;
  /** `true` = text care trebuie păstrat ca text; 'error' = eroare. */
  type: 'number' | 'text' | 'boolean' | 'error' | 'empty';
  numFmtCode?: string;
}

export interface PivotResult {
  rows: PivotEntry[];
  cols: PivotEntry[];
  filters: PivotEntry[];
  values: { field: PivotValueField; column: number; name: string }[];
  rowAxis: PivotAxisRow[];
  colAxis: PivotAxisRow[];
  /** Câmpurile sortate după valoare la care două elemente au ieșit egale. */
  tiedSorts: PivotEntry[];
  /** Grila întreagă, de la ancoră (zona de filtre + tabelul). */
  grid: (PivotCell | null)[][];
  width: number;
  height: number;
  /** Poziția tabelului în grilă și reperele lui, ca în `<location>`. */
  table: {
    top: number;
    width: number;
    height: number;
    firstHeaderRow: number;
    firstDataRow: number;
    firstDataCol: number;
  };
  /** Înregistrările care trec de filtre. */
  included: Uint8Array;
  includedCount: number;
}

export function dataNames(values: PivotValueField[], source: PivotSource): string[] {
  const taken = new Set(source.names.map((n) => n.toLocaleLowerCase('ro')));
  return values.map((value) => {
    const base = value.name ?? `${AGG_LABELS[value.agg]} de ${value.field}`;
    let name = base;
    for (let n = 2; taken.has(name.toLocaleLowerCase('ro')); n++) name = `${base} ${n}`;
    taken.add(name.toLocaleLowerCase('ro'));
    return name.slice(0, 255);
  });
}

function textCell(kind: PivotCellKind, value: string): PivotCell {
  return { kind, value, type: 'text' };
}

function scalarCell(kind: PivotCellKind, value: PivotScalar, numFmtCode?: string): PivotCell {
  switch (value.t) {
    case 'm':
      return textCell(kind, BLANK_LABEL);
    case 'b':
      // Excel scrie elementele logice ale unui pivot ca text.
      return textCell(kind, value.v ? 'TRUE' : 'FALSE');
    case 'e':
      return { kind, value: value.v, type: 'error' };
    case 'n':
      return {
        kind,
        value: value.v,
        type: 'number',
        numFmtCode: value.date ? (numFmtCode ?? 'dd.mm.yyyy') : numFmtCode,
      };
    default:
      return textCell(kind, value.v);
  }
}

export function computePivot(
  pivot: SheetPivot,
  source: PivotSource,
): PivotResult | { error: string } {
  const build = (fields: PivotAxisField[]): PivotEntry[] | { error: string } => {
    const out: PivotEntry[] = [];
    for (const field of fields) {
      const entry = buildEntry(source, field);
      if ('error' in entry) return entry;
      out.push(entry);
    }
    return out;
  };
  const rows = build(pivot.rows);
  if ('error' in rows) return rows;
  const cols = build(pivot.cols);
  if ('error' in cols) return cols;
  const filters = build(pivot.filters);
  if ('error' in filters) return filters;

  const names = dataNames(pivot.values, source);
  const values: PivotResult['values'] = [];
  for (let i = 0; i < pivot.values.length; i++) {
    const column = fieldIndex(source, pivot.values[i].field);
    if (column < 0) return { error: `Câmpul „${pivot.values[i].field}” nu mai există în sursă.` };
    values.push({ field: pivot.values[i], column, name: names[i] });
  }

  const rn = rows.length;
  const cn = cols.length;
  const nd = values.length;
  const multi = nd > 1;

  // Înregistrările rămase după elementele ascunse.
  const count = source.rowCount;
  const included = new Uint8Array(count).fill(1);
  for (const entry of [...rows, ...cols, ...filters]) {
    const hidden = new Set(entry.field.hidden ?? []);
    if (hidden.size === 0) continue;
    const off = entry.items.map((item) => hidden.has(item.key));
    for (let i = 0; i < count; i++) if (off[entry.records[i]]) included[i] = 0;
  }

  const newNode = (id: number, item: number): Node => ({ id, item, children: new Map() });
  const rowRoot = newNode(0, -1);
  const colRoot = newNode(0, -1);
  let rowNodes = 1;
  let colNodes = 1;
  const accs = new Map<number, Acc[]>();
  const leaves = new Map<number, { list: Acc[]; rows: number[]; cols: number[] }>();
  const STRIDE = 4_000_000;
  const data = values.map((v) => source.column(v.column).values);
  const rowPath = new Array<number>(rn + 1).fill(0);
  const colPath = new Array<number>(cn + 1).fill(0);
  let includedCount = 0;

  for (let i = 0; i < count; i++) {
    if (!included[i]) continue;
    includedCount++;
    let node = rowRoot;
    for (let level = 0; level < rn; level++) {
      const item = rows[level].records[i];
      let child = node.children.get(item);
      if (!child) {
        child = newNode(rowNodes++, item);
        node.children.set(item, child);
      }
      node = child;
      rowPath[level + 1] = node.id;
    }
    node = colRoot;
    for (let level = 0; level < cn; level++) {
      const item = cols[level].records[i];
      let child = node.children.get(item);
      if (!child) {
        child = newNode(colNodes++, item);
        node.children.set(item, child);
      }
      node = child;
      colPath[level + 1] = node.id;
    }
    if (nd === 0) continue;
    // Se adună doar pe frunze; totalurile se compun din ele la final.
    const key = rowPath[rn] * STRIDE + colPath[cn];
    let leaf = leaves.get(key);
    if (!leaf) {
      leaf = { list: values.map(newAcc), rows: [...rowPath], cols: [...colPath] };
      leaves.set(key, leaf);
    }
    for (let v = 0; v < nd; v++) {
      const value = data[v][i];
      if (value.t === 'm') continue;
      const acc = leaf.list[v];
      acc.filled++;
      if (value.t === 'e') {
        if (acc.error === null) {
          acc.error = value.v;
          acc.errorAt = i;
        }
      } else if (value.t === 'n') {
        acc.nums++;
        acc.sum += value.v;
        if (value.v < acc.min) acc.min = value.v;
        if (value.v > acc.max) acc.max = value.v;
        acc.product *= value.v;
      }
    }
    if (colNodes >= STRIDE) return { error: 'Tabelul pivot ar avea prea multe coloane.' };
  }

  for (const leaf of leaves.values()) {
    for (let r = 0; r <= rn; r++) {
      for (let c = 0; c <= cn; c++) {
        const key = leaf.rows[r] * STRIDE + leaf.cols[c];
        let list = accs.get(key);
        if (!list) {
          list = values.map(newAcc);
          accs.set(key, list);
        }
        for (let v = 0; v < nd; v++) mergeAcc(list[v], leaf.list[v]);
      }
    }
  }

  const accOf = (rowNode: number, colNode: number, v: number) => accs.get(rowNode * STRIDE + colNode)?.[v];

  const tiedSorts = new Set<PivotEntry>();
  /** Copiii unui nod, în ordinea de afișare. */
  const ordered = (entry: PivotEntry, node: Node, total: (child: Node, v: number) => Acc | undefined): Node[] => {
    const list = [...node.children.values()].sort((a, b) => a.item - b.item);
    const sort = entry.field.sort;
    if (!sort || sort.by === 'label' || !values[sort.by]) return list;
    const by = sort.by;
    const score = new Map(
      list.map((child) => {
        const out = aggregate(total(child, by), values[by].field.agg);
        return [child, typeof out === 'number' ? out : 0] as const;
      }),
    );
    list.sort((a, b) => (sort.desc ? score.get(b)! - score.get(a)! : score.get(a)! - score.get(b)!) || a.item - b.item);
    if (list.some((child, i) => i > 0 && score.get(child) === score.get(list[i - 1]))) tiedSorts.add(entry);
    return list;
  };

  const rowAxis: PivotAxisRow[] = [];
  const colAxis: PivotAxisRow[] = [];
  const limit = () => rowAxis.length * Math.max(1, colAxis.length) > MAX_PIVOT_CELLS;

  const walkCols = (node: Node, path: number[]) => {
    const level = path.length;
    for (const child of ordered(cols[level], node, (n, v) => accOf(0, n.id, v))) {
      const next = [...path, child.item];
      if (level === cn - 1) {
        for (let v = 0; v < Math.max(1, nd); v++) colAxis.push({ kind: 'item', path: next, node: child.id, data: v });
      } else {
        walkCols(child, next);
        if (pivot.subtotals) {
          for (let v = 0; v < Math.max(1, nd); v++) {
            colAxis.push({ kind: 'subtotal', path: next, node: child.id, data: v });
          }
        }
      }
      if (colAxis.length > MAX_PIVOT_CELLS) return;
    }
  };
  if (cn > 0) {
    walkCols(colRoot, []);
    if (pivot.colGrand && includedCount > 0) {
      for (let v = 0; v < Math.max(1, nd); v++) colAxis.push({ kind: 'grand', path: [], node: 0, data: v });
    }
  } else {
    for (let v = 0; v < nd; v++) colAxis.push({ kind: 'item', path: [], node: 0, data: v });
  }

  const walkRows = (node: Node, path: number[]) => {
    const level = path.length;
    for (const child of ordered(rows[level], node, (n, v) => accOf(n.id, 0, v))) {
      const next = [...path, child.item];
      rowAxis.push({ kind: 'item', path: next, node: child.id, data: 0 });
      if (level < rn - 1) walkRows(child, next);
      if (limit()) return;
    }
  };
  if (rn > 0) {
    walkRows(rowRoot, []);
    if (pivot.rowGrand) rowAxis.push({ kind: 'grand', path: [], node: 0, data: 0 });
  } else {
    rowAxis.push({ kind: 'item', path: [], node: 0, data: 0 });
  }
  if (limit()) return { error: 'Tabelul pivot ar fi prea mare. Alege mai puține câmpuri sau filtrează sursa.' };

  // ------------------------------------------------------------ grila
  const labelCols = rn > 0 ? rn : cn > 0 && !multi && nd > 0 ? 1 : 0;
  const headerRows = cn > 0 ? 1 + cn + (multi ? 1 : 0) : 1;
  const bodyRows = nd === 0 && rn === 0 ? 0 : rowAxis.length;
  const tableHeight = headerRows + bodyRows;
  const axisWidth = labelCols + colAxis.length;
  const nameWidth = cn > 0 ? labelCols + cn + (multi ? 1 : 0) : 0;
  const tableWidth = Math.max(1, axisWidth, nameWidth);
  const top = filters.length > 0 ? filters.length + 1 : 0;
  const width = Math.max(tableWidth, filters.length > 0 ? 2 : 1);
  const height = top + tableHeight;
  const grid: (PivotCell | null)[][] = Array.from({ length: height }, () => new Array(width).fill(null));
  const put = (r: number, c: number, cell: PivotCell) => {
    grid[top + r][c] = cell;
  };

  filters.forEach((entry, i) => {
    grid[i][0] = textCell('filterName', entry.name);
    const hidden = new Set(entry.field.hidden ?? []);
    const off = entry.items.filter((item) => hidden.has(item.key)).length;
    const shown = entry.items.filter((item) => !hidden.has(item.key));
    grid[i][1] =
      off === 0
        ? textCell('filterValue', ALL_LABEL)
        : shown.length === 1
          ? scalarCell('filterValue', shown[0].value, entry.numFmtCode)
          : textCell('filterValue', MULTI_LABEL);
  });

  rows.forEach((entry, c) => put(headerRows - 1, c, textCell('header', entry.name)));
  if (cn === 0) {
    colAxis.forEach((col, i) => put(0, labelCols + i, textCell('header', values[col.data].name)));
  } else {
    if (!multi && rn > 0 && nd > 0) put(0, 0, textCell('header', values[0].name));
    cols.forEach((entry, j) => put(0, labelCols + j, textCell('header', entry.name)));
    if (multi) put(0, labelCols + cn, textCell('header', VALUES_LABEL));
    let previous: number[] = [];
    colAxis.forEach((col, i) => {
      const c = labelCols + i;
      if (col.kind === 'grand') {
        if (multi) put(1, c, textCell('grandLabel', `Total ${values[col.data].name}`));
        else put(1, c, textCell('grandLabel', GRAND_LABEL));
      } else if (col.kind === 'subtotal') {
        const level = col.path.length - 1;
        const caption = cols[level].items[col.path[level]].caption;
        put(1 + level, c, textCell('subtotalLabel', `${caption} ${multi ? values[col.data].name : 'Total'}`));
        previous = [];
      } else {
        let level = 0;
        while (level < previous.length && previous[level] === col.path[level]) level++;
        for (; level < cn; level++) {
          const item = cols[level].items[col.path[level]];
          put(1 + level, c, scalarCell('header', item.value, cols[level].numFmtCode));
        }
        previous = col.path;
        if (multi) put(cn + 1, c, textCell('header', values[col.data].name));
      }
    });
  }

  const percentFmt = (field: PivotValueField, column: number): string | undefined => {
    if (field.showAs && field.showAs !== 'normal') return PERCENT_FMT;
    if (field.agg === 'count' || field.agg === 'countNums') return undefined;
    const own = source.column(column);
    if (own.isDate) return field.agg === 'min' || field.agg === 'max' ? 'dd.mm.yyyy' : undefined;
    return own.numFmtCode ?? (field.agg === 'average' ? '0.00' : undefined);
  };
  const formats = values.map((v) => percentFmt(v.field, v.column));

  const valueAt = (row: PivotAxisRow, col: PivotAxisRow): number | string | null => {
    const v = col.data;
    const { agg, showAs } = values[v].field;
    const own = aggregate(accOf(row.node, col.node, v), agg);
    if (!showAs || showAs === 'normal') return own;
    if (typeof own === 'string') return own;
    const base = aggregate(
      accOf(showAs === 'percentRow' ? row.node : 0, showAs === 'percentCol' ? col.node : 0, v),
      agg,
    );
    if (typeof base === 'string') return base;
    if (!base) return '#DIV/0!';
    return (own ?? 0) / base;
  };

  for (let r = 0; r < bodyRows; r++) {
    const row = rowAxis[r];
    const at = headerRows + r;
    const level = row.path.length - 1;
    const parent = row.kind === 'item' && rn > 0 && level < rn - 1;
    if (row.kind === 'grand') put(at, 0, textCell('grandLabel', GRAND_LABEL));
    else if (rn > 0) {
      const item = rows[level].items[row.path[level]];
      put(at, level, scalarCell(parent ? 'groupLabel' : 'label', item.value, rows[level].numFmtCode));
    } else if (labelCols === 1) {
      put(at, 0, textCell('label', values[0].name));
    }
    if (nd === 0 || (parent && !pivot.subtotals)) continue;
    colAxis.forEach((col, i) => {
      const value = valueAt(row, col);
      if (value === null) return;
      const kind: PivotCellKind =
        row.kind === 'grand' || col.kind === 'grand'
          ? 'grandValue'
          : parent || col.kind === 'subtotal'
            ? 'subtotalValue'
            : 'value';
      put(at, labelCols + i, {
        kind,
        value,
        type: typeof value === 'number' ? 'number' : 'error',
        ...(formats[col.data] ? { numFmtCode: formats[col.data] } : {}),
      });
    });
  }

  return {
    rows,
    cols,
    filters,
    values,
    rowAxis,
    colAxis,
    tiedSorts: [...tiedSorts],
    grid,
    width,
    height,
    table: {
      top,
      width: tableWidth,
      height: tableHeight,
      firstHeaderRow: cn === 0 && multi ? 0 : 1,
      firstDataRow: headerRows,
      firstDataCol: labelCols,
    },
    included,
    includedCount,
  };
}

/**
 * Înregistrările din spatele unei celule de valori (`row`, `col` de la ancoră); `null` = celula nu e
 * o valoare.
 */
export function pivotDetail(result: PivotResult, row: number, col: number): number[] | null {
  const kind = result.grid[row]?.[col]?.kind;
  if (kind !== 'value' && kind !== 'subtotalValue' && kind !== 'grandValue') return null;
  const rowEntry = result.rowAxis[row - result.table.top - result.table.firstDataRow];
  const colEntry = result.colAxis[col - result.table.firstDataCol];
  if (!rowEntry || !colEntry) return null;
  const out: number[] = [];
  for (let i = 0; i < result.included.length; i++) {
    if (
      result.included[i] &&
      rowEntry.path.every((item, level) => result.rows[level].records[i] === item) &&
      colEntry.path.every((item, level) => result.cols[level].records[i] === item)
    ) {
      out.push(i);
    }
  }
  return out;
}
