/**
 * Graficele noi (`cx:chartSpace`): cutie cu mustăți, rază solară, hartă arbore, cascadă, pâlnie,
 * histogramă și coloane. Ce nu e aici (Pareto, hartă geografică) rămâne cu chenar.
 */
import {
  accent,
  axisScale,
  clip,
  colorIn,
  deep,
  formatValue,
  kid,
  kids,
  look,
  num,
  path,
  r2,
  richText,
  scheme,
  tag,
  text,
  textLook,
  textOf,
  textWidth,
  val,
  wrapWords,
  type ChartStyle,
  type TextLook,
} from './docx-chart-kit';
import { drawLegend, drawTitle, frame, type Box, type LegendItem } from './docx-chart-draw';
import { getAttr, type XEl } from './xml-tree';

interface Data {
  /** Nivelurile categoriilor, de la frunză la rădăcină. */
  levels: string[][];
  values: (number | null)[];
  format?: string;
}

interface SeriesEx {
  layout: string;
  name: string;
  data: Data;
  node: XEl;
  color: string;
  labels: { value: boolean; category: boolean; series: boolean; format?: string; text: TextLook; pos?: string } | null;
}

interface AxisEx {
  hidden: boolean;
  grid: boolean;
  min?: number;
  max?: number;
  unit?: number;
  gap?: number;
  format?: string;
  text: TextLook;
  isValue: boolean;
}

const attrNum = (n: XEl | undefined, name: string): number | undefined => {
  const raw = getAttr(n, name);
  const v = Number(raw);
  return raw !== undefined && raw !== 'auto' && Number.isFinite(v) ? v : undefined;
};

function points(level: XEl): string[] {
  const own = kids(level, 'pt').map((p) => ({ idx: Number(getAttr(p, 'idx') ?? 0), text: textOf(p) }));
  const length = Math.min(4000, Math.max(Number(getAttr(level, 'ptCount') ?? 0), ...own.map((p) => p.idx + 1), 0));
  const out = Array.from({ length }, () => '');
  for (const p of own) if (p.idx < length) out[p.idx] = p.text;
  return out;
}

function readData(node: XEl): Data {
  const strings = kids(node, 'strDim').find((d) => getAttr(d, 'type') === 'cat');
  const numbers = kids(node, 'numDim')[0];
  const level = kid(numbers, 'lvl');
  const raw = level ? points(level) : [];
  return {
    // Dimensiunea numerică de categorii (histogramă) n-are `strDim`.
    levels: kids(strings, 'lvl').map(points),
    values: raw.map((v) => (v.trim() === '' || !Number.isFinite(Number(v)) ? null : Number(v))),
    format: getAttr(level, 'formatCode'),
  };
}

function readAxis(node: XEl, common: TextLook, style: ChartStyle): AxisEx {
  const cat = kid(node, 'catScaling');
  const values = kid(node, 'valScaling');
  const units = kid(node, 'units');
  return {
    hidden: getAttr(node, 'hidden') === '1',
    grid: Boolean(kid(node, 'majorGridlines')),
    min: attrNum(values, 'min'),
    max: attrNum(values, 'max'),
    unit: attrNum(values, 'majorUnit') ?? attrNum(units, 'majorUnit'),
    gap: attrNum(cat, 'gapWidth'),
    format: getAttr(kid(node, 'numFmt'), 'formatCode'),
    text: textLook(kid(node, 'txPr'), common, style),
    isValue: Boolean(values),
  };
}

interface Plot {
  series: SeriesEx[];
  valueAxis?: AxisEx;
  catAxis?: AxisEx;
  common: TextLook;
  style: ChartStyle;
  legend?: { position: string; text: TextLook };
}

const distinct = <T>(list: T[]) => [...new Set(list)];

/* ---------- Axa valorilor și a categoriilor, pentru graficele în unghi drept ---------- */

function cartesian(
  plot: Plot,
  box: Box,
  values: number[],
  cats: string[],
  zero: boolean,
  format: string | undefined,
  out: string[],
): { area: Box; y: (v: number) => number; slot: number } {
  const { valueAxis, catAxis, common, style } = plot;
  const vText = valueAxis?.text ?? common;
  const cText = catAxis?.text ?? common;
  const scale = axisScale(values, { zero, min: valueAxis?.min, max: valueAxis?.max, unit: valueAxis?.unit, length: box.h * 0.85 });
  const shown = (t: number) => formatValue(t, valueAxis?.format ?? format, style);
  const left = valueAxis?.hidden ? 6 : Math.max(...scale.ticks.map((t) => textWidth(shown(t), vText))) + 12;
  const inner = box.w - left - 10;
  const slot = inner / Math.max(1, cats.length);
  const wrapped = catAxis?.hidden ? [] : cats.map((c) => wrapWords(c, cText, slot - 4) ?? [clip(c, cText, slot - 4)]);
  const bottom = catAxis?.hidden ? 4 : cText.size * 1.2 * Math.max(1, ...wrapped.map((w) => w.length)) + 8;
  const area = { x: box.x + left, y: box.y + vText.size * 0.5, w: inner, h: Math.max(10, box.h - bottom - vText.size * 0.5) };
  const y = (v: number) => area.y + area.h - ((Math.min(scale.max, Math.max(scale.min, v)) - scale.min) / (scale.max - scale.min)) * area.h;
  const grey = scheme('tx1', style, [['lumMod', 15000], ['lumOff', 85000]]);
  if (!valueAxis?.hidden) {
    for (const t of scale.ticks) {
      if (valueAxis?.grid !== false) out.push(tag('line', { x1: area.x, y1: y(t), x2: area.x + area.w, y2: y(t), stroke: grey }));
      out.push(text(area.x - 6, y(t) + vText.size * 0.34, shown(t), vText, { 'text-anchor': 'end', 'data-tick': '' }));
    }
  }
  // Cascada și coloanele au axa la zero; cutiile, la marginea de jos, cu axa valorilor în stânga.
  const base = zero ? y(Math.max(scale.min, Math.min(0, scale.max))) : area.y + area.h;
  out.push(tag('line', { x1: area.x, y1: base, x2: area.x + area.w, y2: base, stroke: grey }));
  if (!zero && !valueAxis?.hidden) out.push(tag('line', { x1: area.x, y1: area.y, x2: area.x, y2: area.y + area.h, stroke: grey }));
  wrapped.forEach((lines, i) => {
    lines.forEach((line, li) => {
      out.push(text(area.x + (i + 0.5) * slot, area.y + area.h + cText.size * (1.3 + li * 1.2), line, cText, { 'data-catlabel': i }));
    });
  });
  return { area, y, slot };
}

function dataLabel(x: number, y: number, s: SeriesEx, i: number, value: number, category: string, style: ChartStyle): string {
  const cfg = s.labels!;
  const parts = [cfg.series ? s.name : '', cfg.category ? category : '', cfg.value ? formatValue(value, cfg.format ?? s.data.format, style) : ''].filter(Boolean);
  return parts.length ? text(x, y + cfg.text.size * 0.34, parts.join(', '), cfg.text, { 'data-label': i }) : '';
}

/* ---------- Cutie cu mustăți ---------- */

export function quartiles(sorted: number[], exclusive: boolean): [number, number, number] {
  const n = sorted.length;
  const at = (p: number) => {
    const h = Math.min(n, Math.max(1, exclusive ? p * (n + 1) : p * (n - 1) + 1));
    const low = Math.floor(h);
    return sorted[low - 1] + (h - low) * ((sorted[Math.min(n, low + 1) - 1] ?? sorted[low - 1]) - sorted[low - 1]);
  };
  return [at(0.25), at(0.5), at(0.75)];
}

function boxWhisker(plot: Plot, box: Box, out: string[]): boolean {
  const { series, style } = plot;
  const catsOf = (s: SeriesEx) => s.data.levels[0] ?? s.data.values.map(() => '');
  const cats = distinct(series.flatMap(catsOf));
  const all = series.flatMap((s) => s.data.values.filter((v): v is number => v !== null));
  if (all.length === 0) return false;
  const { y, slot, area } = cartesian(plot, box, all, cats, false, series[0].data.format, out);
  const gap = plot.catAxis?.gap ?? 1;
  const groupW = slot / (1 + gap);
  const boxW = groupW / series.length;
  series.forEach((s, si) => {
    const pr = kid(s.node, 'layoutPr');
    const visible = kid(pr, 'visibility');
    const shows = (name: string) => getAttr(visible, name) !== '0';
    const exclusive = getAttr(kid(pr, 'statistics'), 'quartileMethod') !== 'inclusive';
    const own = look(kid(s.node, 'spPr'), style);
    const line = own.line ?? s.color;
    cats.forEach((cat, ci) => {
      const values = s.data.values.filter((v, i): v is number => v !== null && catsOf(s)[i] === cat).sort((a, b) => a - b);
      if (values.length === 0) return;
      const [q1, median, q3] = quartiles(values, exclusive);
      const reach = 1.5 * (q3 - q1);
      const inside = values.filter((v) => v >= q1 - reach && v <= q3 + reach);
      const low = Math.min(q1, ...inside);
      const high = Math.max(q3, ...inside);
      const x = area.x + ci * slot + (slot - groupW) / 2 + si * boxW + boxW * 0.05;
      const w = boxW * 0.9;
      const mid = x + w / 2;
      const stroke = { stroke: line, 'stroke-width': 1 };
      out.push(tag('path', { d: `M${r2(mid)} ${r2(y(high))}V${r2(y(q3))}M${r2(mid)} ${r2(y(q1))}V${r2(y(low))}M${r2(x + w * 0.3)} ${r2(y(high))}H${r2(x + w * 0.7)}M${r2(x + w * 0.3)} ${r2(y(low))}H${r2(x + w * 0.7)}`, fill: 'none', ...stroke }));
      out.push(tag('rect', { x, y: y(q3), width: w, height: y(q1) - y(q3), fill: own.fill === null ? 'none' : s.color, ...stroke, 'data-box': si, 'data-cat': ci, 'data-v': [low, q1, median, q3, high].map((v) => Number(v.toPrecision(10))).join(' ') }));
      // Mediana și media se văd pe cutie: o linie mai închisă.
      out.push(tag('line', { x1: x, y1: y(median), x2: x + w, y2: y(median), stroke: '#000000', 'stroke-opacity': 0.3, 'stroke-width': 1 }));
      if (shows('meanMarker')) {
        const mean = values.reduce((a, b) => a + b, 0) / values.length;
        const m = y(mean);
        out.push(tag('path', { d: `M${r2(mid - 3)} ${r2(m - 3)}l6 6m0 -6l-6 6`, stroke: '#000000', 'stroke-opacity': 0.35, fill: 'none', 'data-mean': Number(mean.toPrecision(6)) }));
      }
      values.forEach((v, i) => {
        const outlier = v < low || v > high;
        if ((outlier && shows('outliers')) || (!outlier && getAttr(visible, 'nonoutliers') === '1')) {
          out.push(tag('circle', { cx: mid, cy: y(v), r: 2, fill: s.color, ...stroke, ...(outlier ? { 'data-outlier': v } : { 'data-point': i }) }));
        }
      });
    });
  });
  return true;
}

/* ---------- Cascadă, coloane, histogramă, pâlnie ---------- */

function waterfall(plot: Plot, box: Box, out: string[]): boolean {
  const s = plot.series[0];
  const cats = s.data.levels[0] ?? [];
  const values = s.data.values.map((v) => v ?? 0);
  const totals = new Set(kids(path(s.node, 'layoutPr', 'subtotals'), 'idx').map((i) => Number(val(i))));
  if (values.length === 0) return false;
  let sum = 0;
  const bars = values.map((v, i) => {
    if (totals.has(i)) {
      sum = v;
      return { from: 0, to: v, kind: 2 };
    }
    const from = sum;
    sum += v;
    return { from, to: sum, kind: v < 0 ? 1 : 0 };
  });
  // Numele pe care le scrie Word în română.
  const names = ['Mărire', 'Micșorare', 'Total'];
  const used = distinct(bars.map((b) => b.kind)).sort();
  let room = box;
  const legend = plot.legend;
  if (legend) {
    room = drawLegend(used.map((k): LegendItem => ({ label: names[k], key: 'box', color: accent(k, plot.style) })), legend.position, legend.text, box, out);
  }
  const { area, y, slot } = cartesian(plot, room, bars.flatMap((b) => [b.from, b.to]), cats, true, s.data.format, out);
  const w = slot / (1 + (plot.catAxis?.gap ?? 0.5));
  const connectors = getAttr(path(s.node, 'layoutPr', 'visibility'), 'connectorLines') === '1';
  bars.forEach((b, i) => {
    const x = area.x + i * slot + (slot - w) / 2;
    out.push(tag('rect', { x, y: Math.min(y(b.from), y(b.to)), width: w, height: Math.abs(y(b.to) - y(b.from)), fill: accent(b.kind, plot.style), 'data-bar': i, 'data-v': `${b.from} ${b.to}`, 'data-kind': names[b.kind] }));
    if (connectors && i < bars.length - 1) out.push(tag('line', { x1: x + w, y1: y(b.to), x2: x + slot, y2: y(b.to), stroke: '#808080', 'stroke-width': 1 }));
    if (!s.labels) return;
    // Scăderile își au eticheta dedesubt.
    const at = b.kind === 1 ? Math.max(y(b.from), y(b.to)) + s.labels.text.size * 0.7 : Math.min(y(b.from), y(b.to)) - s.labels.text.size * 0.7;
    out.push(dataLabel(x + w / 2, at, s, i, values[i], cats[i], plot.style));
  });
  return true;
}

/** Lățimea automată din Excel: regula lui Scott, rotunjită la două cifre semnificative. */
function autoWidth(values: number[]): number | undefined {
  const n = values.length;
  const mean = values.reduce((a, b) => a + b, 0) / n;
  const deviation = Math.sqrt(values.reduce((a, v) => a + (v - mean) ** 2, 0) / Math.max(1, n - 1));
  const width = (3.5 * deviation) / Math.cbrt(n);
  return width > 0 ? Number(width.toPrecision(2)) : undefined;
}

/** Intervalele histogramei; `null` = praguri de margine, pe care nu le desenăm. */
export function bins(values: number[], binning: XEl): { label: [number, number]; count: number }[] | null {
  const size = num(binning, 'binSize');
  const count = num(binning, 'binCount');
  if (getAttr(binning, 'underflow') !== undefined || getAttr(binning, 'overflow') !== undefined) return null;
  const min = Math.min(...values);
  const max = Math.max(...values);
  const width = size ?? (count && count > 0 ? (max - min) / count : autoWidth(values));
  if (!width || width <= 0) return null;
  const rightClosed = getAttr(binning, 'intervalClosed') !== 'l';
  const total = count ?? Math.max(1, Math.ceil((max - min) / width - 1e-9));
  if (total > 200) return null;
  const out = Array.from({ length: total }, (_, i) => ({ label: [min + i * width, min + (i + 1) * width] as [number, number], count: 0 }));
  for (const v of values) {
    const at = (v - min) / width;
    const i = rightClosed ? Math.ceil(at - 1e-9) - 1 : Math.floor(at + 1e-9);
    out[Math.min(total - 1, Math.max(0, i))].count += 1;
  }
  return out;
}

function columns(plot: Plot, box: Box, out: string[]): boolean {
  const s = plot.series[0];
  const binning = path(s.node, 'layoutPr', 'binning');
  let cats: string[];
  let values: number[];
  if (binning) {
    const made = bins(s.data.values.filter((v): v is number => v !== null), binning);
    if (!made) return false;
    const right = getAttr(binning, 'intervalClosed') !== 'l';
    const n = (v: number) => formatValue(v, undefined, plot.style);
    cats = made.map((b, i) => `${i === 0 || !right ? '[' : '('}${n(b.label[0])}, ${n(b.label[1])}${i === made.length - 1 || right ? ']' : ')'}`);
    values = made.map((b) => b.count);
  } else if (kid(kid(s.node, 'layoutPr'), 'aggregation')) {
    const source = s.data.levels[0] ?? [];
    cats = distinct(source);
    values = cats.map((c) => s.data.values.reduce<number>((sum, v, i) => (source[i] === c ? sum + (v ?? 0) : sum), 0));
  } else {
    cats = s.data.levels[0] ?? [];
    values = s.data.values.map((v) => v ?? 0);
  }
  if (values.length === 0) return false;
  const { area, y, slot } = cartesian(plot, box, values, cats, true, binning ? undefined : s.data.format, out);
  const w = slot / (1 + (plot.catAxis?.gap ?? (binning ? 0 : 1.5)));
  values.forEach((v, i) => {
    const x = area.x + i * slot + (slot - w) / 2;
    out.push(tag('rect', { x, y: Math.min(y(v), y(0)), width: w, height: Math.abs(y(v) - y(0)), fill: s.color, stroke: binning ? '#ffffff' : undefined, 'data-bar': i, 'data-v': v }));
    if (s.labels) out.push(dataLabel(x + w / 2, Math.min(y(v), y(0)) - s.labels.text.size * 0.7, s, i, v, cats[i], plot.style));
  });
  return true;
}

function funnel(plot: Plot, box: Box, out: string[]): boolean {
  const s = plot.series[0];
  const cats = s.data.levels[0] ?? [];
  const values = s.data.values.map((v) => Math.max(0, v ?? 0));
  const max = Math.max(...values);
  if (!(max > 0)) return false;
  const t = plot.catAxis?.text ?? plot.common;
  const left = plot.catAxis?.hidden ? 8 : Math.min(box.w * 0.3, Math.max(...cats.map((c) => textWidth(c, t)))) + 14;
  const width = box.w - left - 8;
  const slot = box.h / values.length;
  const h = slot / (1 + (plot.catAxis?.gap ?? 0.06));
  if (!plot.catAxis?.hidden) out.push(tag('line', { x1: box.x + left, y1: box.y, x2: box.x + left, y2: box.y + box.h, stroke: scheme('tx1', plot.style, [['lumMod', 15000], ['lumOff', 85000]]) }));
  values.forEach((v, i) => {
    const w = (v / max) * width;
    const y = box.y + i * slot + (slot - h) / 2;
    out.push(tag('rect', { x: box.x + left + (width - w) / 2, y, width: w, height: h, fill: s.color, 'data-bar': i, 'data-v': v }));
    if (!plot.catAxis?.hidden) out.push(text(box.x + left - 8, y + h / 2 + t.size * 0.34, clip(cats[i] ?? '', t, left - 10), t, { 'text-anchor': 'end', 'data-catlabel': i }));
    if (s.labels) out.push(dataLabel(box.x + left + width / 2, y + h / 2, s, i, v, cats[i] ?? '', plot.style));
  });
  return true;
}

/* ---------- Ierarhii: rază solară și hartă arbore ---------- */

export interface Node {
  name: string;
  value: number;
  /** Ramura de la rădăcină, în ordinea din fișier: dă culoarea. */
  branch: number;
  kids: Node[];
}

/** Arborele din nivelurile categoriilor, cu copiii în ordine descrescătoare, ca în Word. */
export function tree(levels: string[][], values: (number | null)[]): Node {
  const root: Node = { name: '', value: 0, branch: 0, kids: [] };
  const order = [...levels].reverse();
  values.forEach((value, row) => {
    if (value === null || !(value > 0)) return;
    const names = order.map((level) => level[row] ?? '');
    while (names.length && !names[names.length - 1]) names.pop();
    let node = root;
    root.value += value;
    for (const name of names) {
      let next = node.kids.find((k) => k.name === name);
      if (!next) {
        next = { name, value: 0, branch: node === root ? root.kids.length : node.branch, kids: [] };
        node.kids.push(next);
      }
      next.value += value;
      node = next;
    }
  });
  const sort = (n: Node) => {
    n.kids.sort((a, b) => b.value - a.value);
    n.kids.forEach(sort);
  };
  sort(root);
  return root;
}

/** Rândurile unui text într-o lățime dată; un cuvânt prea lung se rupe, ca în Word. */
function hardWrap(value: string, t: TextLook, width: number): string[] {
  const lines: string[] = [];
  for (let word of value.split(/\s+/).filter(Boolean)) {
    const last = lines[lines.length - 1];
    if (last !== undefined && textWidth(`${last} ${word}`, t) <= width) {
      lines[lines.length - 1] = `${last} ${word}`;
      continue;
    }
    while (word.length > 1 && textWidth(word, t) > width) {
      let cut = word.length - 1;
      while (cut > 1 && textWidth(word.slice(0, cut), t) > width) cut -= 1;
      lines.push(word.slice(0, cut));
      word = word.slice(cut);
    }
    lines.push(word);
  }
  return lines;
}

function sunburst(plot: Plot, box: Box, out: string[]): boolean {
  const s = plot.series[0];
  const root = tree(s.data.levels, s.data.values);
  if (!root.kids.length) return false;
  const depth = s.data.levels.length;
  const radius = Math.max(10, Math.min(box.w, box.h) / 2 - 2);
  const ring = radius / (depth + 1);
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const at = (r: number, a: number) => `${r2(cx + r * Math.sin(a))} ${r2(cy - r * Math.cos(a))}`;
  const labels: string[] = [];
  const walk = (node: Node, level: number, start: number, sweep: number) => {
    let angle = start;
    for (const child of node.kids) {
      const own = (child.value / node.value) * sweep;
      const r0 = ring * (level + 1);
      const r1 = r0 + ring;
      const end = angle + Math.min(own, Math.PI * 2 - 0.0001);
      const large = end - angle > Math.PI ? 1 : 0;
      out.push(tag('path', {
        d: `M${at(r1, angle)}A${r2(r1)} ${r2(r1)} 0 ${large} 1 ${at(r1, end)}L${at(r0, end)}A${r2(r0)} ${r2(r0)} 0 ${large} 0 ${at(r0, angle)}Z`,
        fill: accent(child.branch, plot.style), stroke: '#ffffff', 'stroke-width': 1, 'data-node': child.name, 'data-v': child.value, 'data-level': level,
      }));
      if (s.labels && (s.labels.category || s.labels.value)) {
        const t = s.labels.text;
        const value = [s.labels.category ? child.name : '', s.labels.value ? formatValue(child.value, s.labels.format ?? s.data.format, plot.style) : ''].filter(Boolean).join(', ');
        const lines = hardWrap(value, t, ring - 4);
        const mid = angle + own / 2;
        const arc = own * (r0 + ring / 2);
        if (lines.length * t.size * 1.1 <= arc) {
          const x = cx + (r0 + ring / 2) * Math.sin(mid);
          const y = cy - (r0 + ring / 2) * Math.cos(mid);
          // Scris de-a lungul razei, mereu citibil.
          const degrees = (mid * 180) / Math.PI;
          const turn = degrees % 360 < 180 ? degrees - 90 : degrees + 90;
          labels.push(tag('g', { transform: `rotate(${r2(turn)} ${r2(x)} ${r2(y)})` }, lines.map((line, i) => text(x, y + (i - (lines.length - 1) / 2) * t.size * 1.1 + t.size * 0.34, line, t, { 'data-label': '' })).join('')));
        }
      }
      walk(child, level + 1, angle, own);
      angle += own;
    }
  };
  walk(root, 0, 0, Math.PI * 2);
  out.push(...labels);
  return true;
}

/** Așezare „squarified”: dreptunghiuri cât mai pătrate, cu aria proporțională cu valoarea. */
export function squarify(values: number[], box: Box): Box[] {
  const total = values.reduce((a, b) => a + b, 0);
  const areas = values.map((v) => (v / total) * box.w * box.h);
  const out: Box[] = [];
  let free = { ...box };
  let i = 0;
  while (i < areas.length) {
    const side = Math.max(0.001, Math.min(free.w, free.h));
    const worst = (row: number[]) => {
      const sum = row.reduce((a, b) => a + b, 0);
      return Math.max((side * side * Math.max(...row)) / (sum * sum), (sum * sum) / (side * side * Math.min(...row)));
    };
    const row = [areas[i]];
    while (i + row.length < areas.length && worst([...row, areas[i + row.length]]) <= worst(row)) row.push(areas[i + row.length]);
    const sum = row.reduce((a, b) => a + b, 0);
    const thick = sum / side;
    let offset = 0;
    const vertical = free.w >= free.h;
    for (const area of row) {
      const length = area / thick;
      out.push(vertical ? { x: free.x, y: free.y + offset, w: thick, h: length } : { x: free.x + offset, y: free.y, w: length, h: thick });
      offset += length;
    }
    free = vertical ? { x: free.x + thick, y: free.y, w: free.w - thick, h: free.h } : { x: free.x, y: free.y + thick, w: free.w, h: free.h - thick };
    i += row.length;
  }
  return out;
}

function treemap(plot: Plot, box: Box, out: string[]): boolean {
  const s = plot.series[0];
  const root = tree(s.data.levels, s.data.values);
  if (!root.kids.length) return false;
  const deepest = (n: Node): Node[] => (n.kids.length ? n.kids.flatMap(deepest) : [n]);
  const grouped = s.data.levels.length > 1;
  const banner = getAttr(path(s.node, 'layoutPr', 'parentLabelLayout'), 'val') ?? 'overlapping';
  const t = s.labels?.text ?? { ...plot.common, color: '#ffffff' };
  let room = box;
  if (grouped && plot.legend) {
    room = drawLegend([...root.kids].sort((a, b) => a.branch - b.branch).map((k): LegendItem => ({ label: k.name, key: 'box', color: accent(k.branch, plot.style) })), plot.legend.position, plot.legend.text, box, out);
  }
  const branches = grouped ? root.kids : [root];
  const places = squarify(branches.map((b) => b.value), room);
  branches.forEach((branch, i) => {
    let place = places[i];
    if (grouped && banner === 'banner') {
      out.push(tag('rect', { x: place.x, y: place.y, width: place.w, height: t.size * 1.6, fill: accent(branch.branch, plot.style), stroke: '#ffffff' }));
      out.push(text(place.x + 4, place.y + t.size * 1.15, clip(branch.name, t, place.w - 8), t, { 'text-anchor': 'start', 'data-parent': '' }));
      place = { ...place, y: place.y + t.size * 1.6, h: Math.max(1, place.h - t.size * 1.6) };
    }
    const leaves = grouped ? deepest(branch).sort((a, b) => b.value - a.value) : branch.kids;
    squarify(leaves.map((l) => l.value), place).forEach((r, j) => {
      const leaf = leaves[j];
      out.push(tag('rect', { x: r.x, y: r.y, width: r.w, height: r.h, fill: accent(grouped ? leaf.branch : j, plot.style), stroke: '#ffffff', 'stroke-width': 1, 'data-node': leaf.name, 'data-v': leaf.value }));
      if (s.labels) {
        const value = [s.labels.category ? leaf.name : '', s.labels.value ? formatValue(leaf.value, s.labels.format ?? s.data.format, plot.style) : ''].filter(Boolean).join(', ');
        if (value && r.h > t.size * 1.3 && r.w > t.size * 2) out.push(text(r.x + 4, r.y + r.h - 5, clip(value, t, r.w - 8), t, { 'text-anchor': 'start', 'data-label': '' }));
      }
    });
    if (grouped && banner === 'overlapping') out.push(text(places[i].x + 4, places[i].y + t.size * 1.2, clip(branch.name, t, places[i].w - 8), t, { 'text-anchor': 'start', 'data-parent': '' }));
  });
  return true;
}

/* ---------- Intrarea ---------- */

const DRAW: Record<string, (plot: Plot, box: Box, out: string[]) => boolean> = {
  boxWhisker, waterfall, funnel, sunburst, treemap, clusteredColumn: columns,
};

export function drawExtended(root: XEl, width: number, height: number, style: ChartStyle): string | null {
  const chart = kid(root, 'chart');
  const region = path(chart, 'plotArea', 'plotAreaRegion');
  const nodes = kids(region, 'series').filter((n) => getAttr(n, 'hidden') !== '1');
  const layouts = distinct(nodes.map((n) => getAttr(n, 'layoutId') ?? ''));
  if (layouts.length !== 1 || !DRAW[layouts[0]]) return null;
  if (layouts[0] !== 'boxWhisker' && nodes.length !== 1) return null;

  const grey = scheme('tx1', style, [['lumMod', 65000], ['lumOff', 35000]]);
  const common = textLook(kid(root, 'txPr'), { size: 12, color: grey, bold: false }, style);
  const datas = new Map(kids(kid(root, 'chartData'), 'data').map((d) => [getAttr(d, 'id'), readData(d)]));
  const hierarchy = layouts[0] === 'sunburst' || layouts[0] === 'treemap';
  const series = nodes.map((node, i): SeriesEx | null => {
    const data = datas.get(val(kid(node, 'dataId')));
    if (!data) return null;
    const labels = kid(node, 'dataLabels');
    const visible = kid(labels, 'visibility');
    // Excepțiile pe puncte nu le desenăm.
    if (labels && (kids(labels, 'dataLabel').length || kids(labels, 'dataLabelHidden').length)) return null;
    if (kids(node, 'dataPt').length) return null;
    const index = attrNum(node, 'formatIdx') ?? i;
    const own = look(kid(node, 'spPr'), style);
    const onFill = hierarchy || layouts[0] === 'funnel';
    return {
      layout: layouts[0],
      name: textOf(deep(kid(node, 'tx'), 'v')[0]),
      data,
      node,
      color: own.fill || colorIn(kid(kid(node, 'spPr'), 'solidFill'), style) || accent(index, style),
      labels: labels
        ? {
            value: getAttr(visible, 'value') !== '0' && Boolean(visible),
            category: getAttr(visible, 'categoryName') === '1',
            series: getAttr(visible, 'seriesName') === '1',
            format: getAttr(kid(labels, 'numFmt'), 'formatCode'),
            text: textLook(kid(labels, 'txPr'), onFill ? { ...common, color: '#ffffff' } : common, style),
            pos: getAttr(labels, 'pos'),
          }
        : null,
    };
  });
  if (series.some((s) => !s)) return null;

  const axes = kids(path(chart, 'plotArea'), 'axis').map((a) => readAxis(a, common, style));
  const titleNode = kid(chart, 'title');
  const legendNode = kid(chart, 'legend');
  const plot: Plot = {
    series: series as SeriesEx[],
    valueAxis: axes.find((a) => a.isValue),
    catAxis: axes.find((a) => !a.isValue),
    common,
    style,
    legend: legendNode
      ? { position: getAttr(legendNode, 'pos') ?? 't', text: textLook(kid(legendNode, 'txPr'), common, style) }
      : undefined,
  };

  const out: string[] = [frame(width, height, look(kid(root, 'spPr'), style), false, style)];
  let box: Box = { x: 4, y: 6, w: width - 8, h: height - 12 };
  const title = richText(path(titleNode, 'tx', 'rich')) || textOf(deep(kid(titleNode, 'tx'), 'v')[0]);
  if (title) {
    const t = textLook(kid(titleNode, 'tx') ?? kid(titleNode, 'txPr'), textLook(kid(titleNode, 'txPr'), { ...common, size: (14 * 4) / 3 }, style), style);
    box = drawTitle({ text: title, look: t }, box, out);
  }
  if (plot.legend && layouts[0] === 'boxWhisker') {
    box = drawLegend(plot.series.map((s): LegendItem => ({ label: s.name, key: 'box', color: s.color })), plot.legend.position, plot.legend.text, box, out);
  }
  return DRAW[layouts[0]](plot, box, out) ? out.join('') : null;
}
