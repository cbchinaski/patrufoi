/**
 * Ce primește modulul nativ ca să scrie un tabel pivot adevărat: cache-ul, câmpurile și elementele,
 * cu indicii gata calculați. Nativul doar le pune în XML.
 */
import type { SheetPivot, SheetWorkbook } from '../../../shared/types';
import type { PivotFileJob, PivotFileSpec } from '../../../shared/sheet-pivot-file';
import { colIndexToName, createWorkbookEvaluator, type WorkbookEvaluator } from './sheets-engine';
import {
  MONTH_LABELS,
  computePivot,
  groupOf,
  itemKey,
  serialToDate,
  type PivotColumn,
  type PivotEntry,
  type PivotResult,
  type PivotScalar,
  type PivotSource,
} from './sheet-pivot';
import { cellsMatch, isEmptyPivot, renderPivot, sourceOf } from './sheet-pivot-apply';

const EXCEL_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const GROUP_ORDER = ['month', 'quarter', 'year'] as const;
const GROUP_BY = { month: 'months', quarter: 'quarters', year: 'years' } as const;
const SHOW_AS = { percentTotal: 'percentOfTotal', percentRow: 'percentOfRow', percentCol: 'percentOfCol' } as const;
// eslint-disable-next-line no-control-regex
const BAD_TEXT = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/;

const isoDate = (serial: number) => serialToDate(serial).toISOString().slice(0, 19);

function rawValue(value: PivotScalar): [string, string] {
  switch (value.t) {
    case 'm':
      return ['m', ''];
    case 'b':
      return ['b', value.v ? '1' : '0'];
    case 'n':
      return value.date ? ['d', isoDate(value.v)] : ['n', String(value.v)];
    default:
      return [value.t, value.v];
  }
}

/** Atributele `<sharedItems>`, după tipurile din coloană (valorile implicite se omit). */
function sharedAttrs(column: PivotColumn): Record<string, string> {
  let text = false;
  let number = false;
  let date = false;
  let blank = false;
  let long = false;
  let integers = true;
  let min = Infinity;
  let max = -Infinity;
  let minDate = Infinity;
  let maxDate = -Infinity;
  for (const value of column.values) {
    if (value.t === 'm') blank = true;
    else if (value.t === 'n' && value.date) {
      date = true;
      minDate = Math.min(minDate, value.v);
      maxDate = Math.max(maxDate, value.v);
    } else if (value.t === 'n') {
      number = true;
      integers &&= Number.isInteger(value.v);
      min = Math.min(min, value.v);
      max = Math.max(max, value.v);
    } else {
      text = true;
      if (value.t === 's' && value.v.length > 255) long = true;
    }
  }
  const out: Record<string, string> = {};
  if (!text && !blank) out.containsSemiMixedTypes = '0';
  if (date && !text && !number) out.containsNonDate = '0';
  if (date) out.containsDate = '1';
  if (!text) out.containsString = '0';
  if (blank) out.containsBlank = '1';
  if (Number(text) + Number(number) + Number(date) > 1) out.containsMixedTypes = '1';
  if (number) {
    out.containsNumber = '1';
    if (integers) out.containsInteger = '1';
    out.minValue = String(min);
    out.maxValue = String(max);
  }
  if (date) {
    out.minDate = isoDate(minDate);
    out.maxDate = isoDate(maxDate);
  }
  if (long) out.longText = '1';
  return out;
}

const a1 = (row: number, col: number) => `${colIndexToName(col)}${row + 1}`;

/** `null` = se poate scrie ca pivot adevărat; altfel motivul, pentru om. */
export function fileRefusal(source: PivotSource, result: PivotResult): string | null {
  if (result.values.length === 0) return 'nu are niciun câmp la Valori';
  if (result.includedCount === 0) return 'filtrul nu lasă niciun rând';
  const entries = [...result.rows, ...result.cols, ...result.filters];
  const plain = new Set(entries.filter((e) => !e.field.group || !e.isDate).map((e) => e.column));
  for (const entry of entries) {
    if (!entry.field.group || !entry.isDate) continue;
    if (plain.has(entry.column)) return `„${source.names[entry.column]}” e folosit și grupat, și negrupat`;
    if (source.column(entry.column).values.some((v) => v.t === 'm')) {
      return `coloana „${source.names[entry.column]}”, grupată pe date, are celule goale`;
    }
  }
  for (let c = 0; c < source.names.length; c++) {
    if (BAD_TEXT.test(source.names[c]) || source.names[c].length > 255) return 'un antet are caractere nepermise';
    if (source.column(c).values.some((v) => v.t === 's' && (BAD_TEXT.test(v.v) || v.v.length > 32767))) {
      return 'sursa are texte cu caractere nepermise';
    }
  }
  if (result.values.some((v) => source.column(v.column).values.some((x) => x.t === 'e'))) {
    return 'un câmp din Valori are celule cu erori';
  }
  // Cu câmpuri la Coloane, Excel greșește totalul general pentru „Număr” lângă Minim, Maxim sau Produs.
  const has = (...aggs: string[]) => result.values.some((v) => aggs.includes(v.field.agg));
  if (result.cols.length > 0 && has('count', 'countNums') && has('min', 'max', 'product')) {
    return 'Excel nu calculează corect „Număr” alături de „Minim”, „Maxim” sau „Produs” când sunt câmpuri la Coloane';
  }
  // La egalitate Excel își alege singur ordinea; o putem păstra doar pe primul câmp, ca ordine fixă.
  if (result.tiedSorts.some((e) => e !== result.rows[0] && e !== result.cols[0])) {
    return 'sortarea după valoare are egalități într-un câmp din interior';
  }
  if (result.tiedSorts.some((e) => e.field.group && e.isDate)) {
    return 'sortarea după valoare are egalități între perioade';
  }
  const names = result.cols.length > 0 ? result.table.firstDataCol + result.cols.length + (result.values.length > 1 ? 1 : 0) : 0;
  if (names > result.table.firstDataCol + result.colAxis.length) {
    return 'rezultatul e mai îngust decât antetele de coloană';
  }
  return null;
}

export function buildPivotSpec(
  pivot: SheetPivot,
  sheetName: string,
  source: PivotSource,
  result: PivotResult,
): PivotFileSpec {
  const columnCount = source.names.length;
  const entries = [...result.rows, ...result.cols, ...result.filters];
  const columns = Array.from({ length: columnCount }, (_, i) => source.column(i));

  // Câmpurile derivate (luni, trimestre, ani) vin după coloanele sursei.
  const derived: { column: number; group: (typeof GROUP_ORDER)[number]; entry: PivotEntry }[] = [];
  for (const column of new Set(entries.filter((e) => e.field.group && e.isDate).map((e) => e.column))) {
    for (const group of GROUP_ORDER) {
      const entry = entries.find((e) => e.column === column && e.field.group === group);
      if (entry) derived.push({ column, group, entry });
    }
  }
  const fieldOf = (entry: PivotEntry): number =>
    entry.field.group && entry.isDate
      ? columnCount + derived.findIndex((d) => d.column === entry.column && d.group === entry.field.group)
      : entry.column;
  /** Poziția elementului în lista câmpului (cu „<început” în față la grupări). */
  const places = new Map<PivotEntry, number[]>();
  // Sortare după valoare cu egalități: lista câmpului ia ordinea de pe ecran și rămâne fixă.
  for (const entry of result.tiedSorts) {
    const axis = result.rows[0] === entry ? result.rowAxis : result.colAxis;
    const order = [...new Set(axis.filter((r) => r.path.length > 0).map((r) => r.path[0]))];
    const rest = entry.items.map((_, i) => i).filter((i) => !order.includes(i));
    places.set(entry, [...order, ...rest]);
  }
  const position = (entry: PivotEntry, item: number) =>
    entry.field.group && entry.isDate ? item + 1 : places.get(entry)?.indexOf(item) ?? item;

  const cacheFields: PivotFileSpec['cacheFields'] = [];
  const recordIndex: (Int32Array | null)[] = [];
  const baseItems: (number | null)[] = [];
  for (let c = 0; c < columnCount; c++) {
    const column = columns[c];
    const attrs = sharedAttrs(column);
    const entry = entries.find((e) => e.column === c && !(e.field.group && e.isDate));
    const groups = derived.filter((d) => d.column === c);
    let items: [string, string][] | undefined;
    let index: Int32Array | null = null;
    if (entry) {
      items = entry.items.map((item) => rawValue(item.value));
      index = entry.records;
    } else if (groups.length) {
      const ids = new Map<string, number>();
      items = [];
      index = new Int32Array(source.rowCount);
      for (let i = 0; i < source.rowCount; i++) {
        const value = column.values[i];
        const key = itemKey(value);
        let id = ids.get(key);
        if (id === undefined) {
          id = items.length;
          ids.set(key, id);
          items.push(rawValue(value));
        }
        index[i] = id;
      }
    }
    recordIndex.push(index);
    baseItems.push(groups.length && items ? items.length : null);
    cacheFields.push({
      name: column.name,
      numFmtId: column.isDate ? 14 : 0,
      shared: attrs,
      ...(items ? { items } : {}),
      ...(groups.length ? { par: columnCount + derived.indexOf(groups[groups.length - 1]) } : {}),
    });
  }
  for (const { column, group, entry } of derived) {
    let min = Infinity;
    let max = -Infinity;
    for (const value of columns[column].values) {
      if (value.t !== 'n') continue;
      min = Math.min(min, value.v);
      max = Math.max(max, value.v);
    }
    const start = Math.floor(min);
    const end = Math.floor(max) + 1;
    const label = (serial: number) => {
      const d = serialToDate(serial);
      return `${d.getUTCDate()}.${d.getUTCMonth() + 1}.${d.getUTCFullYear()}`;
    };
    const inner =
      group === 'month'
        ? EXCEL_MONTHS
        : group === 'quarter'
          ? ['Trim1', 'Trim2', 'Trim3', 'Trim4']
          : Array.from(
              { length: groupOf({ t: 'n', v: max }, 'year')! - groupOf({ t: 'n', v: min }, 'year')! + 1 },
              (_, i) => String(groupOf({ t: 'n', v: min }, 'year')! + i),
            );
    cacheFields.push({
      name: entry.name,
      numFmtId: 0,
      group: {
        base: column,
        by: GROUP_BY[group],
        startDate: isoDate(start),
        endDate: isoDate(end),
        items: [`<${label(start)}`, ...inner, `>${label(end)}`],
      },
    });
  }

  const records: (number | [string, string])[][] = Array.from({ length: source.rowCount }, (_, i) =>
    columns.map((column, c) => (recordIndex[c] ? recordIndex[c]![i] : rawValue(column.values[i]))),
  );

  const multi = result.values.length > 1;
  const pageFields: PivotFileSpec['pageFields'] = [];
  const pivotFields: PivotFileSpec['pivotFields'] = cacheFields.map((_, f) => {
    const field: PivotFileSpec['pivotFields'][number] = {};
    if (result.values.some((v) => v.column === f)) field.data = true;
    const entry = entries.find((e) => fieldOf(e) === f);
    if (!entry) {
      // Baza unei grupări își păstrează lista de date, ca în Excel.
      const count = f < columnCount ? baseItems[f] : null;
      if (count !== null) field.items = Array.from({ length: count }, (_, x) => ({ x }));
      return field;
    }
    const axis = result.rows.includes(entry) ? 'row' : result.cols.includes(entry) ? 'col' : 'page';
    field.axis = axis;
    const hidden = new Set(entry.field.hidden ?? []);
    const grouped = Boolean(entry.field.group && entry.isDate);
    const shown = entry.items.map((item, i) => ({ item, i })).filter(({ item }) => !hidden.has(item.key));
    const single = axis === 'page' && hidden.size > 0 && shown.length === 1 && entry.items.length > 1;
    const items = entry.items.map((item, i) => {
      // La grupări, `x` e indicele din lista grupului (ianuarie = 1), indiferent de ordinea de afișare.
      const month = entry.field.group === 'month' ? MONTH_LABELS.indexOf(item.caption) : -1;
      const x = !grouped ? i : Number(item.key.split(':')[1]);
      const groupIndex =
        entry.field.group === 'year' ? cacheFields[f].group!.items.indexOf(item.caption) : x;
      return {
        x: grouped ? groupIndex : i,
        ...(!single && hidden.has(item.key) ? { h: true } : {}),
        ...(month >= 0 ? { n: item.caption } : {}),
      };
    });
    const order = places.get(entry);
    field.items = grouped
      ? [{ x: 0 }, ...items, { x: cacheFields[f].group!.items.length - 1 }]
      : order
        ? order.map((i) => items[i])
        : items;
    if (axis === 'page') {
      const fld = f;
      if (single) pageFields.push({ fld, item: position(entry, shown[0].i) });
      else {
        pageFields.push({ fld });
        if (items.some((item) => item.h)) field.multi = true;
      }
    } else {
      if (!pivot.subtotals) field.noSubtotal = true;
      const sort = entry.field.sort;
      if (sort && sort.by !== 'label' && result.values[sort.by] && !places.has(entry)) {
        field.sortType = sort.desc ? 'descending' : 'ascending';
        field.sortRef = sort.by;
      }
      // Ordinea după etichetă rămâne cea din lista de elemente (cu `sortType`, Excel ar reordona după nume).
    }
    return field;
  });
  pageFields.sort(
    (a, b) =>
      result.filters.findIndex((e) => fieldOf(e) === a.fld) - result.filters.findIndex((e) => fieldOf(e) === b.fld),
  );

  const rowItems: PivotFileSpec['rowItems'] = result.rowAxis.map((row) => {
    if (row.kind === 'grand') return { t: 'grand', x: [0] };
    if (result.rows.length === 0) return { x: [] };
    const level = row.path.length - 1;
    return { r: level, x: [position(result.rows[level], row.path[level])] };
  });

  const colItems: PivotFileSpec['colItems'] = [];
  let previous: number[] = [];
  for (const col of result.colAxis) {
    const i = multi && col.data > 0 ? col.data : undefined;
    if (col.kind === 'grand') colItems.push({ t: 'grand', i, x: [0] });
    else if (col.kind === 'subtotal') {
      const level = col.path.length - 1;
      colItems.push({ t: 'default', r: level, i, x: [position(result.cols[level], col.path[level])] });
      previous = col.path.map((item, l) => position(result.cols[l], item));
    } else {
      const full = col.path.map((item, l) => position(result.cols[l], item));
      if (multi) full.push(col.data);
      let r = 0;
      while (r < full.length - 1 && r < previous.length && previous[r] === full[r]) r++;
      colItems.push({ r, i, x: full.slice(r) });
      previous = full;
    }
  }
  if (result.cols.length === 0 && !multi) colItems.splice(0, colItems.length, { x: [] });

  const { anchor } = pivot;
  const top = anchor.row + result.table.top;
  const src = pivot.source;
  return {
    sheet: sheetName,
    name: pivot.name,
    location: {
      ref: `${a1(top, anchor.col)}:${a1(top + result.table.height - 1, anchor.col + result.table.width - 1)}`,
      firstHeaderRow: result.table.firstHeaderRow,
      firstDataRow: result.table.firstDataRow,
      firstDataCol: result.table.firstDataCol,
      pageCount: result.filters.length,
    },
    source: { sheet: src.sheet, ref: `${a1(src.minRow, src.minCol)}:${a1(src.maxRow, src.maxCol)}` },
    cacheFields,
    records,
    pivotFields,
    rowFields: result.rows.map(fieldOf),
    colFields: [...result.cols.map(fieldOf), ...(multi ? [-2] : [])],
    pageFields,
    dataFields: result.values.map((v) => {
      const showAs = v.field.showAs && v.field.showAs !== 'normal' ? SHOW_AS[v.field.showAs] : undefined;
      return {
        name: v.name,
        fld: v.column,
        ...(v.field.agg !== 'sum' ? { subtotal: v.field.agg } : {}),
        ...(showAs ? { showDataAs: showAs, numFmtId: 10 } : {}),
      };
    }),
    rowItems,
    colItems,
    rowGrand: pivot.rowGrand,
    colGrand: pivot.colGrand,
  };
}

export interface PivotSavePlan {
  /** Registrul de salvat (cu tabelele rămase în urmă recalculate). */
  workbook: SheetWorkbook;
  job: PivotFileJob;
  /** Ce trebuie să afle omul. */
  notes: string[];
}

/**
 * Ce are de făcut salvarea cu tabelele pivot. Cele neschimbate din fișier rămân în original (`keep`
 * doar la rescriere); cele noi sau modificate se scriu (`add`), iar versiunile vechi se scot (`remove`).
 */
export function planPivotSave(
  workbook: SheetWorkbook,
  evaluate: WorkbookEvaluator = createWorkbookEvaluator(workbook.sheets),
): PivotSavePlan {
  let current = workbook;
  const job: PivotFileJob = { add: [], keep: [], remove: [], keepParts: [] };
  const notes: string[] = [];
  for (let s = 0; s < workbook.sheets.length; s++) {
    for (const pivot of workbook.sheets[s].pivots ?? []) {
      const from = pivot.fromFile;
      if (pivot.foreign) continue;
      if (pivot.deleted) {
        if (from) job.remove.push(from.part);
        continue;
      }
      const untouched = from && !from.changed;
      if (untouched && !from.matches) continue;
      if (!untouched && from) job.remove.push(from.part);
      if (isEmptyPivot(pivot)) continue;
      const asValues = (why: string) => {
        if (!untouched) notes.push(`Tabelul „${pivot.name}” s-a salvat doar ca valori: ${why}.`);
      };
      const source = sourceOf(current, pivot, evaluate);
      if ('error' in source) {
        asValues('sursa lui nu mai există sau nu mai are antete bune');
        continue;
      }
      let used = pivot;
      let result = computePivot(used, source);
      if ('error' in result) {
        asValues('nu mai poate fi calculat din sursă');
        continue;
      }
      if (!cellsMatch(current.sheets[s], used, result)) {
        if (untouched) continue;
        const rendered = renderPivot(current, s, used);
        if ('error' in rendered || !rendered.result) {
          asValues('sursa s-a schimbat și tabelul nu mai încape la locul lui');
          continue;
        }
        current = rendered.workbook;
        used = rendered.pivot;
        result = rendered.result;
        notes.push(`Tabelul „${used.name}” a fost actualizat din sursă înainte de salvare.`);
      }
      const why = fileRefusal(source, result);
      if (why) {
        asValues(why);
        continue;
      }
      const spec = buildPivotSpec(used, current.sheets[s].name, source, result);
      (untouched ? job.keep : job.add).push(spec);
      if (from) job.keepParts.push(from.part);
    }
  }
  return { workbook: current, job, notes };
}
