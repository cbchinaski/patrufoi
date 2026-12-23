/** Citirea unui grafic clasic (`c:chartSpace`) într-un model simplu, gata de desenat. */
import {
  accent,
  deep,
  flag,
  isDateFormat,
  formatValue,
  kid,
  kids,
  look,
  nameOf,
  num,
  path,
  richText,
  scheme,
  textLook,
  textOf,
  val,
  type ChartStyle,
  type Look,
  type TextLook,
} from './docx-chart-kit';
import { getAttr, type XEl } from './xml-tree';

export type GroupKind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar' | 'stock';

const KINDS: Record<string, GroupKind> = {
  barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area',
  area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'doughnut',
  scatterChart: 'scatter', radarChart: 'radar', stockChart: 'stock',
};

export interface LabelCfg {
  val: boolean;
  cat: boolean;
  ser: boolean;
  percent: boolean;
  format?: string;
  pos?: string;
  separator?: string;
  text: TextLook;
}

export interface Marker {
  symbol: string;
  size: number;
  fill?: string;
  line?: string;
}

export interface Series {
  index: number;
  order: number;
  name: string;
  named: boolean;
  cats: (string | undefined)[];
  values: (number | null)[];
  xs?: (number | null)[];
  format?: string;
  color: string;
  look: Look;
  marker: Marker | null;
  points: Map<number, { look: Look; explosion?: number }>;
  labels: (LabelCfg | null)[];
  explosion: number;
  smooth: boolean;
  invert: boolean;
}

export interface Group {
  kind: GroupKind;
  axes: string[];
  horizontal: boolean;
  grouping?: string;
  gapWidth: number;
  overlap: number;
  vary: boolean;
  series: Series[];
  hole: number;
  firstAngle: number;
  hiLow: Look | null;
  upDown: { up: Look; down: Look; gap: number } | null;
  drop: Look | null;
  filled: boolean;
  lines: boolean;
}

export interface Axis {
  id: string;
  kind: 'cat' | 'val' | 'date';
  position: string;
  deleted: boolean;
  reverse: boolean;
  min?: number;
  max?: number;
  unit?: number;
  format?: string;
  linked: boolean;
  grid: Look | null;
  minorGrid: boolean;
  title?: { text: string; look: TextLook };
  crosses: string;
  crossesAt?: number;
  between: boolean;
  labels: string;
  labelSkip?: number;
  line: Look;
  text: TextLook;
  rotation?: number;
}

export interface Classic {
  groups: Group[];
  axes: Map<string, Axis>;
  title?: { text: string; look: TextLook };
  legend?: { position: string; look: TextLook; hidden: Set<number> };
  blanks: 'gap' | 'zero' | 'span';
  area: Look;
  plot: Look;
  text: TextLook;
  rounded: boolean;
}

/** Punctele unei memorii de valori, așezate după `idx`. */
function cache(holder: XEl | undefined): { values: (string | undefined)[]; format?: string } | null {
  if (!holder) return null;
  const node = ['numCache', 'strCache', 'numLit', 'strLit'].flatMap((name) => deep(holder, name))[0];
  if (!node) return null;
  const points = kids(node, 'pt').map((pt) => ({ idx: Number(getAttr(pt, 'idx') ?? 0), text: textOf(kid(pt, 'v')) }));
  const length = Math.min(4000, Math.max(num(node, 'ptCount') ?? 0, ...points.map((p) => p.idx + 1), 0));
  const values = Array.from<string | undefined>({ length });
  for (const p of points) if (p.idx < length) values[p.idx] = p.text;
  const format = textOf(kid(node, 'formatCode')) || undefined;
  return { values, format };
}

const numbers = (values: (string | undefined)[]): (number | null)[] =>
  values.map((v) => (v === undefined || v.trim() === '' || !Number.isFinite(Number(v)) ? null : Number(v)));

/** Etichetele puse peste cele moștenite; `null` = nimic de scris. Text scris de mână = nedesenabil. */
function labelCfg(node: XEl | undefined, base: LabelCfg, style: ChartStyle): LabelCfg {
  if (!node) return base;
  if (flag(node, 'delete')) return { ...base, val: false, cat: false, ser: false, percent: false };
  if (path(node, 'tx', 'rich') || deep(node, 'datalabelsRange').length || flag(node, 'showBubbleSize')) throw new Error('etichetă proprie');
  const numFmt = kid(node, 'numFmt');
  const separator = kid(node, 'separator');
  return {
    val: flag(node, 'showVal') ?? base.val,
    cat: flag(node, 'showCatName') ?? base.cat,
    ser: flag(node, 'showSerName') ?? base.ser,
    percent: flag(node, 'showPercent') ?? base.percent,
    format: numFmt && getAttr(numFmt, 'sourceLinked') !== '1' ? getAttr(numFmt, 'formatCode') : base.format,
    pos: val(node, 'dLblPos') ?? base.pos,
    separator: separator ? textOf(separator) : base.separator,
    text: textLook(kid(node, 'txPr'), base.text, style),
  };
}

const AUTO_MARKERS = ['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus'];

function marker(ser: XEl, index: number, show: boolean, color: string, style: ChartStyle): Marker | null {
  const node = kid(ser, 'marker');
  let symbol = val(node, 'symbol');
  if (symbol === 'none' || (!symbol && !show)) return null;
  if (!symbol || symbol === 'auto') symbol = AUTO_MARKERS[index % AUTO_MARKERS.length];
  if (symbol === 'picture') throw new Error('marcator imagine');
  const own = look(kid(node, 'spPr'), style);
  return {
    symbol,
    size: ((num(node, 'size') ?? 5) * 4) / 3,
    fill: own.fill === null ? 'none' : (own.fill ?? color),
    line: own.line === null ? 'none' : (own.line ?? color),
  };
}

/** Abscisele unei dispersii; cu text în loc de numere, Word așază punctele pe 1, 2, 3… */
function positions(cached: (string | undefined)[] | undefined, length: number): (number | null)[] {
  const read = cached ? numbers(cached) : [];
  const text = !cached || cached.some((v, i) => v !== undefined && v.trim() !== '' && read[i] === null);
  return Array.from({ length }, (_, i) => (text ? i + 1 : (read[i] ?? null)));
}

function series(ser: XEl, group: XEl, kind: GroupKind, base: LabelCfg, style: ChartStyle): Series {
  // Ce n-am ști desena ar lipsi din grafic.
  if (kid(ser, 'trendline') || kid(ser, 'errBars') || deep(ser, 'multiLvlStrRef').length) throw new Error('nedesenabil');
  const index = num(ser, 'idx') ?? 0;
  const own = look(kid(ser, 'spPr'), style);
  const stroked = kind === 'line' || kind === 'scatter' || kind === 'stock' || (kind === 'radar' && val(group, 'radarStyle') !== 'filled');
  if ((val(ser, 'shape') ?? 'box') !== 'box') throw new Error('formă 3D');
  const color = (stroked ? own.line : own.fill) || own.line || own.fill || accent(index, style);

  const tx = kid(ser, 'tx');
  const name = cache(tx)?.values[0] ?? textOf(kid(tx, 'v'));
  const xy = kind === 'scatter';
  const catNode = kid(ser, xy ? 'xVal' : 'cat');
  const cats = cache(catNode);
  const vals = cache(kid(ser, xy ? 'yVal' : 'val'));
  if (!vals) throw new Error('serie fără valori');

  const points = new Map<number, { look: Look; explosion?: number }>();
  for (const dPt of kids(ser, 'dPt')) {
    points.set(num(dPt, 'idx') ?? -1, { look: look(kid(dPt, 'spPr'), style), explosion: num(dPt, 'explosion') });
  }

  const labelsNode = kid(ser, 'dLbls');
  const merged = labelCfg(labelsNode, base, style);
  const single = new Map(kids(labelsNode, 'dLbl').map((l) => [num(l, 'idx') ?? -1, l]));
  const count = Math.max(vals.values.length, cats?.values.length ?? 0);
  const labels = Array.from({ length: count }, (_, i) => {
    const cfg = labelCfg(single.get(i), merged, style);
    return cfg.val || cfg.cat || cfg.ser || cfg.percent ? cfg : null;
  });

  const scatterStyle = val(group, 'scatterStyle');
  const showMarkers = xy
    ? scatterStyle !== 'line' && scatterStyle !== 'smooth'
    : kind === 'line'
      ? flag(group, 'marker') !== false
      : kind === 'radar'
        ? val(group, 'radarStyle') === 'marker'
        : false;
  const values = numbers(vals.values);
  const length = Math.max(count, values.length);
  while (values.length < length) values.push(null);
  const dates = isDateFormat(cats?.format);
  return {
    index,
    order: num(ser, 'order') ?? index,
    name: name || `Series${index + 1}`,
    named: Boolean(name),
    cats: Array.from({ length }, (_, i) => {
      const v = cats?.values[i];
      if (v === undefined) return cats ? '' : String(i + 1);
      return !xy && cats!.format && Number.isFinite(Number(v)) && catNode && deep(catNode, 'numCache').length
        ? formatValue(Number(v), dates ? cats!.format : cats!.format, style)
        : v;
    }),
    values,
    ...(xy
      ? { xs: positions(cats?.values, length) }
      : {}),
    format: vals.format,
    color,
    look: own,
    marker: marker(ser, index, showMarkers, color, style),
    points,
    labels,
    explosion: num(ser, 'explosion') ?? 0,
    smooth: flag(ser, 'smooth') ?? false,
    invert: flag(ser, 'invertIfNegative') ?? false,
  };
}

/** Datele unei axe de date trebuie să fie la pas egal; altfel Word lasă goluri pe care nu le desenăm. */
function evenDates(node: XEl): boolean {
  const serials = numbers(cache(kid(kid(node, 'ser'), 'cat'))?.values ?? []);
  if (serials.some((v) => v === null)) return false;
  const steps = serials.slice(1).map((v, i) => v! - serials[i]!);
  if (steps.length === 0 || steps.every((s) => s === 1)) return true;
  return steps.every((s) => s >= 28 && s <= 31) || steps.every((s) => s === 365 || s === 366);
}

function group(node: XEl, kind: GroupKind, base: LabelCfg, style: ChartStyle): Group {
  const three = nameOf(node).includes('3D');
  const grouping = val(node, 'grouping');
  const nodes = kids(node, 'ser');
  // În 3D, ariile „standard” stau una în spatele alteia: desenate plat s-ar acoperi.
  if (three && kind === 'area' && nodes.length > 1 && (grouping ?? 'standard') === 'standard') throw new Error('arii 3D în adâncime');
  const groupLabels = labelCfg(kid(node, 'dLbls'), base, style);
  const list = nodes.map((s) => series(s, node, kind, groupLabels, style)).sort((a, b) => a.order - b.order);
  const bars = kid(node, 'upDownBars');
  const bar = (n: XEl | undefined, fill: string, line: string): Look => ({ fill, line, lineW: 1, ...look(kid(n, 'spPr'), style) });
  const hiLow = kid(node, 'hiLowLines');
  const drop = kid(node, 'dropLines');
  const grey = scheme('tx1', style, [['lumMod', 65000], ['lumOff', 35000]]);
  return {
    kind,
    axes: kids(node, 'axId').map((a) => val(a) ?? ''),
    horizontal: kind === 'bar' && val(node, 'barDir') === 'bar',
    grouping,
    gapWidth: num(node, 'gapWidth') ?? 150,
    overlap: num(node, 'overlap') ?? 0,
    vary: flag(node, 'varyColors') ?? (kind === 'pie' || kind === 'doughnut'),
    series: list,
    hole: (num(node, 'holeSize') ?? 10) / 100,
    firstAngle: num(node, 'firstSliceAng') ?? 0,
    hiLow: hiLow ? { line: scheme('tx1', style), lineW: 1, ...look(kid(hiLow, 'spPr'), style) } : null,
    upDown: bars
      ? {
          up: bar(kid(bars, 'upBars'), scheme('lt1', style), grey),
          down: bar(kid(bars, 'downBars'), grey, grey),
          gap: num(bars, 'gapWidth') ?? 150,
        }
      : null,
    drop: drop ? { line: scheme('tx1', style), lineW: 1, ...look(kid(drop, 'spPr'), style) } : null,
    filled: val(node, 'radarStyle') === 'filled',
    lines: val(node, 'scatterStyle') !== 'marker',
  };
}

function axis(node: XEl, common: TextLook, style: ChartStyle): Axis {
  const name = nameOf(node);
  const scaling = kid(node, 'scaling');
  if (kid(scaling, 'logBase') || kid(node, 'dispUnits')) throw new Error('axă nedesenabilă');
  const numFmt = kid(node, 'numFmt');
  const txPr = kid(node, 'txPr');
  const gridNode = kid(node, 'majorGridlines');
  const titleNode = kid(node, 'title');
  const rot = Number(getAttr(kid(txPr, 'bodyPr'), 'rot'));
  return {
    id: val(node, 'axId') ?? '',
    kind: name === 'valAx' ? 'val' : name === 'dateAx' ? 'date' : 'cat',
    position: val(node, 'axPos') ?? 'b',
    deleted: flag(node, 'delete') ?? false,
    reverse: val(scaling, 'orientation') === 'maxMin',
    min: num(scaling, 'min'),
    max: num(scaling, 'max'),
    unit: num(node, 'majorUnit'),
    format: numFmt ? getAttr(numFmt, 'formatCode') : undefined,
    linked: getAttr(numFmt, 'sourceLinked') === '1',
    grid: gridNode ? { line: '#868686', lineW: 1, ...look(kid(gridNode, 'spPr'), style) } : null,
    minorGrid: Boolean(kid(node, 'minorGridlines')),
    title: titleNode
      ? { text: richText(kid(titleNode, 'tx')), look: textLook(kid(titleNode, 'tx') ?? kid(titleNode, 'txPr'), { ...common, bold: true }, style) }
      : undefined,
    crosses: val(node, 'crosses') ?? 'autoZero',
    crossesAt: num(node, 'crossesAt'),
    between: val(node, 'crossBetween') !== 'midCat',
    labels: val(node, 'tickLblPos') ?? 'nextTo',
    labelSkip: num(node, 'tickLblSkip'),
    line: { line: '#868686', lineW: 1, ...look(kid(node, 'spPr'), style) },
    text: textLook(txPr, common, style),
    rotation: Number.isFinite(rot) && Math.abs(rot) <= 5400000 ? rot / 60000 : undefined,
  };
}

export function readClassic(root: XEl, style: ChartStyle): Classic | null {
  const chart = kid(root, 'chart');
  const plotArea = kid(chart, 'plotArea');
  if (!chart || !plotArea || kid(plotArea, 'dTable')) return null;
  const nodes = kids(plotArea).filter((n) => nameOf(n).endsWith('Chart'));
  if (nodes.length === 0 || nodes.some((n) => !KINDS[nameOf(n)])) return null;
  const kinds = nodes.map((n) => KINDS[nameOf(n)]);
  // Împreună se desenează numai barele, liniile și ariile.
  if (nodes.length > 1 && kinds.some((k) => !['bar', 'line', 'area'].includes(k))) return null;
  if (new Set(nodes.map((n) => val(n, 'barDir') === 'bar')).size > 1) return null;

  const styleId = Number(val(deep(root, 'style')[0]) ?? 2) % 100;
  const common = textLook(kid(root, 'txPr'), { size: (10 * 4) / 3, color: scheme('tx1', style), bold: false }, style);
  const base: LabelCfg = { val: false, cat: false, ser: false, percent: false, text: common };
  const groups = nodes.map((n, i) => group(n, kinds[i], base, style));
  const all = groups.flatMap((g) => g.series);
  if (all.length === 0 || all.every((s) => s.values.every((v) => v === null))) return null;
  // Alte stiluri vechi au altă paletă pentru seriile fără culoare scrisă.
  if (styleId !== 2 && nodes.some((n) => kids(n, 'ser').some((s) => !kid(s, 'spPr')))) return null;

  const axes = new Map(
    kids(plotArea)
      .filter((n) => ['catAx', 'valAx', 'dateAx'].includes(nameOf(n)))
      .map((n) => axis(n, common, style))
      .map((a) => [a.id, a]),
  );
  if ([...axes.values()].some((a) => a.kind === 'date' && !a.deleted) && nodes.some((n) => kid(kid(n, 'ser'), 'cat') && !evenDates(n))) {
    return null;
  }

  const titleNode = kid(chart, 'title');
  const titleLook = textLook(
    kid(titleNode, 'tx') ?? kid(titleNode, 'txPr'),
    textLook(kid(titleNode, 'txPr'), { ...common, size: common.size * 1.2, bold: true }, style),
    style,
  );
  let titleText = '';
  if (!flag(chart, 'autoTitleDeleted')) {
    const written = richText(path(titleNode, 'tx', 'rich')) || (cache(kid(titleNode, 'tx'))?.values[0] ?? '');
    titleText = written || (all.length === 1 && all[0].named ? all[0].name : '');
  }

  const legendNode = kid(chart, 'legend');
  const blanks = val(chart, 'dispBlanksAs');
  return {
    groups,
    axes,
    title: titleText ? { text: titleText, look: titleLook } : undefined,
    legend: legendNode
      ? {
          position: val(legendNode, 'legendPos') ?? 'r',
          look: textLook(kid(legendNode, 'txPr'), common, style),
          hidden: new Set(kids(legendNode, 'legendEntry').filter((e) => flag(e, 'delete')).map((e) => num(e, 'idx') ?? -1)),
        }
      : undefined,
    blanks: blanks === 'zero' || blanks === 'span' ? blanks : 'gap',
    area: look(kid(root, 'spPr'), style),
    plot: look(kid(plotArea, 'spPr'), style),
    text: common,
    rounded: flag(root, 'roundedCorners') ?? false,
  };
}
