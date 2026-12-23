/**
 * Formatarea condiționată, calculată doar pentru celulele care se desenează. Statisticile unei zone
 * (minim, maxim, medie, dubluri) se fac o singură dată, la prima celulă care le cere.
 */
import type { CellArea, CfDataBar, CfRule, CfStyle, CfValue } from '@shared/sheet-extras';
import type { SheetCellData } from '@shared/types';
import { excelSerialOfDate, shiftFormulaReferences, type CellScalar } from './sheets-engine';
import { isFormulaErrorValue } from './formula-errors';

export interface CfBar {
  /** Procente din lățimea celulei. */
  from: number;
  width: number;
  color: string;
  gradient: boolean;
  border?: string;
  /** Bara merge spre stânga: degradeul se inversează. */
  reverse: boolean;
  axis?: number;
  axisColor?: string;
}

export interface CfCell extends CfStyle {
  bar?: CfBar;
  icon?: { set: string; index: number };
  hideValue?: boolean;
}

export interface CfContext {
  cells: Record<string, SheetCellData>;
  values: Record<string, CellScalar>;
  /** Evaluează o formulă ca și cum ar sta în celula dată. */
  formula: (raw: string, at: { row: number; col: number }) => CellScalar | undefined;
  today?: Date;
}

interface RangeStats {
  ranges: CellArea[];
  numbers: number[];
  sorted?: Float64Array;
  /** Numărate doar când o regulă de dubluri le cere. */
  counts?: Map<string | number, number>;
  min: number;
  max: number;
  sum: number;
}

/** Celulele completate ale unei coloane. */
interface Column {
  rows: number[];
  values: CellScalar[];
}

/** Formulele mutate pe fiecare deplasare: nu se schimbă de la o editare la alta. */
const shifted = new WeakMap<CfRule, Map<string, string>>();

function anchorOf(ranges: CellArea[]) {
  return { row: Math.min(...ranges.map((r) => r.minRow)), col: Math.min(...ranges.map((r) => r.minCol)) };
}

const isBlank = (v: CellScalar) => v === null || v === '';
const rank = (v: CellScalar) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);

/** Ordinea din Excel: numere < texte < logice; celula goală ia tipul celeilalte. */
export function excelCompare(a: CellScalar, b: CellScalar): number {
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') return a.toLowerCase().localeCompare(String(b).toLowerCase(), 'ro-RO');
  return Number(a) - Number(b);
}

export function percentile(sorted: ArrayLike<number>, p: number): number {
  if (sorted.length === 0) return 0;
  const at = (Math.min(100, Math.max(0, p)) / 100) * (sorted.length - 1);
  const low = Math.floor(at);
  return sorted[low] + (sorted[Math.min(sorted.length - 1, low + 1)] - sorted[low]) * (at - low);
}

function mixColor(a: string, b: string, t: number): string {
  return `#${[1, 3, 5]
    .map((i) => {
      const x = parseInt(a.slice(i, i + 2), 16);
      const y = parseInt(b.slice(i, i + 2), 16);
      return Math.round(x + (y - x) * t).toString(16).padStart(2, '0');
    })
    .join('')}`;
}

export function createCfEvaluator(
  rules: CfRule[],
  context: CfContext,
): (row: number, col: number) => CfCell | undefined {
  const stats = new Map<string, RangeStats>();
  const anchors = new Map(rules.map((rule) => [rule, anchorOf(rule.ranges)]));
  let columns: Map<number, Column> | null = null;

  const valueAt = (key: string): CellScalar => context.values[key] ?? context.cells[key]?.value ?? null;

  /** O singură trecere prin foaie, oricâte zone ar avea regulile. */
  const columnsOf = () => {
    if (columns) return columns;
    columns = new Map();
    for (const key in context.cells) {
      const comma = key.indexOf(',');
      const col = Number(key.slice(comma + 1));
      let column = columns.get(col);
      if (!column) columns.set(col, (column = { rows: [], values: [] }));
      column.rows.push(Number(key.slice(0, comma)));
      column.values.push(valueAt(key));
    }
    return columns;
  };

  const eachValue = (ranges: CellArea[], use: (v: CellScalar) => void) => {
    for (const [col, column] of columnsOf()) {
      const areas = ranges.filter((r) => col >= r.minCol && col <= r.maxCol);
      if (areas.length === 0) continue;
      for (let i = 0; i < column.rows.length; i++) {
        const row = column.rows[i];
        if (!areas.some((r) => row >= r.minRow && row <= r.maxRow)) continue;
        const v = column.values[i];
        if (!isBlank(v)) use(v);
      }
    }
  };

  const statsOf = (ranges: CellArea[]): RangeStats => {
    const id = ranges.map((r) => `${r.minRow}.${r.minCol}.${r.maxRow}.${r.maxCol}`).join('|');
    let found = stats.get(id);
    if (found) return found;
    const numbers: number[] = [];
    let min = Infinity;
    let max = -Infinity;
    let sum = 0;
    eachValue(ranges, (v) => {
      if (typeof v !== 'number') return;
      numbers.push(v);
      if (v < min) min = v;
      if (v > max) max = v;
      sum += v;
    });
    found = { ranges, numbers, min: numbers.length ? min : 0, max: numbers.length ? max : 0, sum };
    stats.set(id, found);
    return found;
  };
  const sortedOf = (s: RangeStats) => (s.sorted ??= Float64Array.from(s.numbers).sort());
  const countKey = (v: CellScalar) => (typeof v === 'number' ? v : `${typeof v}:${String(v).toLowerCase()}`);
  const countsOf = (s: RangeStats) => {
    if (s.counts) return s.counts;
    const counts = new Map<string | number, number>();
    eachValue(s.ranges, (v) => counts.set(countKey(v), (counts.get(countKey(v)) ?? 0) + 1));
    return (s.counts = counts);
  };

  const evaluate = (rule: CfRule, raw: string, row: number, col: number): CellScalar | undefined => {
    const anchor = anchors.get(rule)!;
    const dr = row - anchor.row;
    const dc = col - anchor.col;
    let cache = shifted.get(rule);
    if (!cache) shifted.set(rule, (cache = new Map()));
    const id = `${dr},${dc},${raw}`;
    let text = cache.get(id);
    if (text === undefined) {
      text = shiftFormulaReferences(`=${raw.replace(/_xl\w+\./g, '')}`, dr, dc);
      if (cache.size > 20_000) cache.clear();
      cache.set(id, text);
    }
    return context.formula(text, { row, col });
  };

  /** Pragul unui `cfvo`. */
  const threshold = (rule: CfRule, v: CfValue, s: RangeStats): number | undefined => {
    const raw = v.val ?? '';
    let n = Number(raw);
    if (v.type !== 'min' && v.type !== 'max' && v.type !== 'autoMin' && v.type !== 'autoMax' && (raw === '' || !Number.isFinite(n))) {
      const anchor = anchors.get(rule)!;
      const result = evaluate(rule, raw, anchor.row, anchor.col);
      if (typeof result !== 'number') return undefined;
      n = result;
    }
    switch (v.type) {
      case 'min':
        return s.min;
      case 'max':
        return s.max;
      case 'autoMin':
        return Math.min(0, s.min);
      case 'autoMax':
        return Math.max(0, s.max);
      case 'percent':
        return s.min + ((s.max - s.min) * n) / 100;
      case 'percentile':
        return percentile(sortedOf(s), n);
      default:
        return n;
    }
  };

  const colorScale = (rule: CfRule, value: CellScalar): CfCell | null => {
    if (typeof value !== 'number') return null;
    const scale = rule.colorScale!;
    const s = statsOf(rule.ranges);
    const points = scale.values.map((v) => threshold(rule, v, s));
    if (points.some((p) => p === undefined)) return null;
    const stops = points as number[];
    let i = 0;
    while (i < stops.length - 2 && value > stops[i + 1]) i++;
    const span = stops[i + 1] - stops[i];
    const t = span > 0 ? Math.min(1, Math.max(0, (value - stops[i]) / span)) : value >= stops[i + 1] ? 1 : 0;
    return { fill: mixColor(scale.colors[i], scale.colors[i + 1], t) };
  };

  const dataBar = (rule: CfRule, value: CellScalar): CfCell | null => {
    if (typeof value !== 'number') return null;
    const bar: CfDataBar = rule.dataBar!;
    const s = statsOf(rule.ranges);
    const min = threshold(rule, bar.min, s);
    const max = threshold(rule, bar.max, s);
    if (min === undefined || max === undefined) return null;
    const scaled = (t: number) => bar.minLength + (bar.maxLength - bar.minLength) * Math.min(1, Math.max(0, t));
    const base = { color: bar.color, gradient: bar.gradient, border: bar.border, reverse: false };
    let out: CfBar;
    if (bar.extended && min < 0 && bar.axisPosition !== 'none') {
      // Cu valori negative: axă, iar fiecare parte se măsoară de la ea.
      const top = Math.max(0, max);
      const axis = bar.axisPosition === 'middle' ? 50 : (-min / (top - min || 1)) * 100;
      const share = value >= 0 ? (top ? value / top : 0) : min ? value / min : 0;
      const room = value >= 0 ? 100 - axis : axis;
      const reach = bar.axisPosition === 'middle' ? Math.abs(value) / (Math.max(Math.abs(min), top) || 1) : share;
      const width = room * Math.min(1, Math.max(0, reach));
      const negative = value < 0;
      out = {
        ...base,
        from: negative ? axis - width : axis,
        width,
        color: negative ? (bar.negativeColor ?? bar.color) : bar.color,
        border: negative && bar.border ? (bar.negativeBorder ?? bar.border) : bar.border,
        reverse: negative,
        ...(min < 0 && axis > 0 ? { axis, axisColor: bar.axisColor } : {}),
      };
    } else {
      const width = scaled(max > min ? (value - min) / (max - min) : value >= max ? 1 : 0);
      out = { ...base, from: 0, width };
    }
    if (bar.rightToLeft) {
      out = { ...out, from: 100 - out.from - out.width, reverse: !out.reverse };
    }
    return { bar: out, ...(bar.showValue ? {} : { hideValue: true }) };
  };

  const iconSet = (rule: CfRule, value: CellScalar): CfCell | null => {
    if (typeof value !== 'number') return null;
    const icons = rule.iconSet!;
    const s = statsOf(rule.ranges);
    let index = 0;
    for (let i = 1; i < icons.values.length; i++) {
      const limit = threshold(rule, icons.values[i], s);
      if (limit === undefined) return null;
      if (icons.values[i].gte === false ? value > limit : value >= limit) index = i;
    }
    if (icons.reverse) index = icons.values.length - 1 - index;
    const icon = icons.custom?.[index] ?? { set: icons.set, index };
    const none = icon.set === 'NoIcons';
    return { ...(none ? {} : { icon }), ...(icons.showValue ? {} : { hideValue: true }) };
  };

  const period = (kind: string, serial: number): boolean => {
    const today = excelSerialOfDate(context.today ?? new Date());
    const day = Math.floor(serial);
    const asDate = (n: number) => new Date((n - 25569) * 86_400_000);
    const month = (n: number) => asDate(n).getUTCFullYear() * 12 + asDate(n).getUTCMonth();
    const week = today - asDate(today).getUTCDay();
    switch (kind) {
      case 'today':
        return day === today;
      case 'yesterday':
        return day === today - 1;
      case 'tomorrow':
        return day === today + 1;
      case 'last7Days':
        return day > today - 7 && day <= today;
      case 'thisWeek':
        return day >= week && day < week + 7;
      case 'lastWeek':
        return day >= week - 7 && day < week;
      case 'nextWeek':
        return day >= week + 7 && day < week + 14;
      case 'thisMonth':
        return month(day) === month(today);
      case 'lastMonth':
        return month(day) === month(today) - 1;
      case 'nextMonth':
        return month(day) === month(today) + 1;
      default:
        return false;
    }
  };

  const truth = (v: CellScalar | undefined) =>
    v === true || (typeof v === 'number' && v !== 0);

  /** Regulile „da / nu”. */
  const matches = (rule: CfRule, value: CellScalar, row: number, col: number): boolean => {
    const error = isFormulaErrorValue(value);
    const textValue = value === null ? '' : String(value);
    const needle = (rule.text ?? '').toLowerCase();
    switch (rule.type) {
      case 'expression':
        return truth(evaluate(rule, rule.formulas[0] ?? '', row, col));
      case 'cellIs': {
        if (error) return false;
        const a = evaluate(rule, rule.formulas[0] ?? '', row, col);
        const b = rule.formulas[1] !== undefined ? evaluate(rule, rule.formulas[1], row, col) : null;
        if (a === undefined || b === undefined || isFormulaErrorValue(a) || isFormulaErrorValue(b)) return false;
        const vsA = excelCompare(value, a);
        switch (rule.operator) {
          case 'equal':
            return vsA === 0;
          case 'notEqual':
            return vsA !== 0;
          case 'greaterThan':
            return vsA > 0;
          case 'greaterThanOrEqual':
            return vsA >= 0;
          case 'lessThan':
            return vsA < 0;
          case 'lessThanOrEqual':
            return vsA <= 0;
          case 'between':
          case 'notBetween': {
            const [low, high] = excelCompare(a, b) <= 0 ? [a, b] : [b, a];
            const inside = excelCompare(value, low) >= 0 && excelCompare(value, high) <= 0;
            return rule.operator === 'between' ? inside : !inside;
          }
          default:
            return false;
        }
      }
      case 'containsText':
        return !error && textValue.toLowerCase().includes(needle);
      case 'notContainsText':
        return !error && !textValue.toLowerCase().includes(needle);
      case 'beginsWith':
        return !error && textValue.toLowerCase().startsWith(needle);
      case 'endsWith':
        return !error && textValue.toLowerCase().endsWith(needle);
      case 'containsBlanks':
        return !error && textValue.trim() === '';
      case 'notContainsBlanks':
        return error || textValue.trim() !== '';
      case 'containsErrors':
        return error;
      case 'notContainsErrors':
        return !error;
      case 'timePeriod':
        return typeof value === 'number' && period(rule.timePeriod ?? '', value);
      case 'duplicateValues':
      case 'uniqueValues': {
        if (isBlank(value)) return false;
        const count = countsOf(statsOf(rule.ranges)).get(countKey(value)) ?? 0;
        return rule.type === 'duplicateValues' ? count > 1 : count === 1;
      }
      case 'top10': {
        if (typeof value !== 'number') return false;
        const sorted = sortedOf(statsOf(rule.ranges));
        const wanted = rule.rank ?? 10;
        const n = Math.min(sorted.length, Math.max(1, rule.percent ? Math.floor((sorted.length * wanted) / 100) : wanted));
        return rule.bottom ? value <= sorted[n - 1] : value >= sorted[sorted.length - n];
      }
      case 'aboveAverage': {
        if (typeof value !== 'number') return false;
        const s = statsOf(rule.ranges);
        const mean = s.sum / s.numbers.length;
        const above = rule.aboveAverage !== false;
        if (rule.stdDev) {
          const dev = Math.sqrt(s.numbers.reduce((acc, x) => acc + (x - mean) ** 2, 0) / s.numbers.length);
          return above ? value > mean + rule.stdDev * dev : value < mean - rule.stdDev * dev;
        }
        if (rule.equalAverage && value === mean) return true;
        return above ? value > mean : value < mean;
      }
      default:
        return false;
    }
  };

  const memo = new Map<string, CfCell | undefined>();

  return (row, col) => {
    const key = `${row},${col}`;
    if (memo.has(key)) return memo.get(key);
    let out: CfCell | undefined;
    for (const rule of rules) {
      if (!rule.ranges.some((r) => row >= r.minRow && row <= r.maxRow && col >= r.minCol && col <= r.maxCol)) continue;
      const value = valueAt(key);
      let found: CfCell | null = null;
      if (rule.colorScale) found = colorScale(rule, value);
      else if (rule.dataBar) found = dataBar(rule, value);
      else if (rule.iconSet) found = iconSet(rule, value);
      else if (matches(rule, value, row, col)) {
        found = rule.style ?? {};
      } else continue;
      if (found) {
        // Regula cu prioritate mai mare a venit prima: ce a pus ea rămâne.
        const borders = found.borders || out?.borders ? { ...found.borders, ...out?.borders } : undefined;
        out = { ...found, ...out, ...(borders ? { borders } : {}) };
      }
      if (rule.stopIfTrue && found) break;
    }
    memo.set(key, out);
    return out;
  };
}
