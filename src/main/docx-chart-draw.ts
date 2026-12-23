/** Desenul unui grafic clasic: cadru, titlu, legendă, axe și serii, ca text SVG. */
import { stackSeries } from '../renderer/modules/sheets/sheet-charts';
import {
  accent,
  axisScale,
  clip,
  formatValue,
  r2,
  scheme,
  tag,
  text,
  textWidth,
  wrapWords,
  type ChartStyle,
  type Look,
  type Scale,
  type TextLook,
} from './docx-chart-kit';
import type { Axis, Classic, Group, LabelCfg, Marker, Series } from './docx-chart-read';

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface LegendItem {
  label: string;
  key: 'box' | 'line' | 'marker' | 'none';
  color: string;
  look?: Look;
  marker?: Marker | null;
}

/** Fundalul și chenarul graficului. */
export function frame(w: number, h: number, area: Look, rounded: boolean, style: ChartStyle): string {
  // Pagina e albă și pe tema întunecată, deci și graficul.
  const fill = area.fill ?? scheme('lt1', style);
  const line = area.line === undefined ? scheme('tx1', style, [['lumMod', 15000], ['lumOff', 85000]]) : area.line;
  return tag('rect', {
    x: 0.5, y: 0.5, width: w - 1, height: h - 1, fill,
    stroke: line ?? undefined, 'stroke-width': line ? (area.lineW ?? 1) : undefined, rx: rounded ? 8 : undefined,
  });
}

export function drawMarker(x: number, y: number, m: Marker): string {
  const s = m.size / 2;
  const paint = { fill: m.fill, stroke: m.line, 'stroke-width': 1 };
  switch (m.symbol) {
    case 'circle': return tag('circle', { cx: x, cy: y, r: s, ...paint });
    case 'square': return tag('rect', { x: x - s, y: y - s, width: 2 * s, height: 2 * s, ...paint });
    case 'diamond': return tag('path', { d: `M${r2(x)} ${r2(y - s)}L${r2(x + s)} ${r2(y)}L${r2(x)} ${r2(y + s)}L${r2(x - s)} ${r2(y)}Z`, ...paint });
    case 'triangle': return tag('path', { d: `M${r2(x)} ${r2(y - s)}L${r2(x + s)} ${r2(y + s)}L${r2(x - s)} ${r2(y + s)}Z`, ...paint });
    case 'dot': return tag('rect', { x, y: y - 1, width: s + 1, height: 2, fill: m.fill });
    case 'dash': return tag('rect', { x: x - s, y: y - 1, width: 2 * s, height: 2, fill: m.fill });
    default: {
      const cross = `M${r2(x - s)} ${r2(y - s)}L${r2(x + s)} ${r2(y + s)}M${r2(x + s)} ${r2(y - s)}L${r2(x - s)} ${r2(y + s)}`;
      const plus = `M${r2(x)} ${r2(y - s)}V${r2(y + s)}M${r2(x - s)} ${r2(y)}H${r2(x + s)}`;
      const d = m.symbol === 'plus' ? plus : m.symbol === 'star' ? `${cross}${plus}` : cross;
      return tag('path', { d, fill: 'none', stroke: m.line === 'none' ? m.fill : m.line, 'stroke-width': 1 });
    }
  }
}

/** Titlul, în partea de sus; întoarce locul rămas. */
export function drawTitle(title: { text: string; look: TextLook } | undefined, box: Box, out: string[]): Box {
  if (!title?.text) return box;
  const { look: t } = title;
  const lines = wrapWords(title.text, t, box.w - 16, 3) ?? [clip(title.text, t, box.w - 16)];
  lines.forEach((line, i) => out.push(text(box.x + box.w / 2, box.y + t.size * (1.05 + i * 1.2), line, t, { 'data-title': '' })));
  const used = t.size * (1.05 + (lines.length - 1) * 1.2) + t.size * 0.6;
  return { x: box.x, y: box.y + used, w: box.w, h: Math.max(10, box.h - used) };
}

/** Legenda la locul ei (`t`, `b`, `l`, `r`, `tr`); întoarce locul rămas. */
export function drawLegend(items: LegendItem[], position: string, t: TextLook, box: Box, out: string[]): Box {
  if (items.length === 0) return box;
  const keyW = items.some((i) => i.key === 'line') ? t.size * 2 : t.size * 0.6;
  const widthOf = (i: LegendItem) => keyW + 4 + textWidth(i.label, t);
  const rowH = t.size * 1.5;
  const entry = (item: LegendItem, x: number, y: number, max: number) => {
    const mid = y + rowH / 2;
    if (item.key === 'box') {
      const s = t.size * 0.6;
      out.push(tag('rect', { x: x + (keyW - s) / 2, y: mid - s / 2, width: s, height: s, fill: item.color, stroke: item.look?.line ?? undefined }));
    } else if (item.key === 'line' || item.key === 'marker') {
      if (item.key === 'line') {
        out.push(tag('line', { x1: x, y1: mid, x2: x + keyW, y2: mid, stroke: item.color, 'stroke-width': item.look?.lineW ?? 3, 'stroke-dasharray': item.look?.dash, 'stroke-linecap': 'round' }));
      }
      if (item.marker) out.push(drawMarker(x + keyW / 2, mid, item.marker));
    }
    out.push(text(x + keyW + 4, mid + t.size * 0.34, clip(item.label, t, max - keyW - 4), t, { 'text-anchor': 'start', 'data-legend': '' }));
  };

  if (position === 't' || position === 'b') {
    const rows: LegendItem[][] = [[]];
    let used = 0;
    for (const item of items) {
      const w = widthOf(item) + t.size;
      if (used + w > box.w - 8 && rows[rows.length - 1].length > 0) {
        rows.push([]);
        used = 0;
      }
      rows[rows.length - 1].push(item);
      used += w;
    }
    const height = rows.length * rowH + 4;
    const top = position === 't' ? box.y : box.y + box.h - height;
    rows.forEach((row, r) => {
      const total = row.reduce((sum, i) => sum + widthOf(i), 0) + (row.length - 1) * t.size;
      let x = box.x + Math.max(4, (box.w - total) / 2);
      for (const item of row) {
        entry(item, x, top + r * rowH, box.w - 8);
        x += widthOf(item) + t.size;
      }
    });
    return { x: box.x, y: position === 't' ? box.y + height : box.y, w: box.w, h: Math.max(10, box.h - height) };
  }
  const width = Math.min(box.w * 0.35, Math.max(...items.map(widthOf)) + 8);
  const shown = items.slice(0, Math.max(1, Math.floor(box.h / rowH)));
  const x = position === 'l' ? box.x + 6 : box.x + box.w - width - 2;
  const top = position === 'tr' ? box.y : box.y + Math.max(0, (box.h - shown.length * rowH) / 2);
  shown.forEach((item, i) => entry(item, x, top + i * rowH, width - 4));
  return { x: position === 'l' ? box.x + width + 8 : box.x, y: box.y, w: Math.max(10, box.w - width - 8), h: box.h };
}

function legendItems(chart: Classic, style: ChartStyle): LegendItem[] {
  const hidden = chart.legend!.hidden;
  const first = chart.groups[0];
  const round = first.kind === 'pie' || first.kind === 'doughnut';
  const byPoint = round ? first.vary : chart.groups.length === 1 && first.series.length === 1 && variedPoints(first);
  if (byPoint) {
    const s = first.series[0];
    return s.cats
      .map((cat, i) => ({ label: cat ?? '', key: 'box' as const, color: pointColor(first, s, i, style), idx: i }))
      .filter((i) => !hidden.has(i.idx));
  }
  return chart.groups.flatMap((g) => {
    const items = g.series.map((s): LegendItem & { idx: number } => {
      const lined = g.kind === 'line' || (g.kind === 'radar' && !g.filled);
      const xy = g.kind === 'scatter';
      const stroke = s.look.line !== null && (!xy || g.lines);
      const key = lined || xy ? (stroke ? 'line' : s.marker ? 'marker' : 'none') : g.kind === 'stock' ? (s.look.line ? 'line' : s.marker ? 'marker' : 'none') : 'box';
      return { label: s.name, key, color: key === 'box' && s.look.fill === null ? 'none' : s.color, look: s.look, marker: s.marker, idx: s.index };
    });
    // Ca în Word: la legenda din lateral, seriile suprapuse se citesc de sus în jos.
    const side = ['r', 'l', 'tr'].includes(chart.legend!.position);
    const stacked = g.grouping === 'stacked' || g.grouping === 'percentStacked';
    // Barele orizontale alăturate se citesc invers oriunde ar sta legenda.
    if (g.horizontal && !stacked) items.reverse();
    else if (side && (g.kind === 'bar' || g.kind === 'area') && stacked && !g.horizontal) items.reverse();
    return items.filter((i) => !hidden.has(i.idx));
  });
}

const variedPoints = (g: Group) => g.vary && g.series.length === 1 && g.series[0].look.fill === undefined;

function pointColor(g: Group, s: Series, i: number, style: ChartStyle): string {
  const own = s.points.get(i)?.look;
  if (own?.fill !== undefined) return own.fill ?? 'none';
  if (g.kind === 'pie' || g.kind === 'doughnut') return g.vary ? accent(i, style) : s.color;
  return variedPoints(g) ? accent(i, style) : s.color;
}

/** Textul unei etichete de date. */
function labelText(cfg: LabelCfg, s: Series, i: number, share: number | undefined, style: ChartStyle): string {
  const parts: string[] = [];
  if (cfg.ser) parts.push(s.name);
  if (cfg.cat) parts.push(s.cats[i] ?? '');
  if (cfg.val) parts.push(formatValue(s.values[i] ?? 0, cfg.format ?? s.format, style));
  if (cfg.percent && share !== undefined) {
    parts.push(formatValue(share, cfg.format?.includes('%') && !cfg.val ? cfg.format : '0%', style));
  }
  return parts.join(cfg.separator ?? (cfg.percent && parts.length === 2 && !cfg.ser ? '\n' : style.decimal === ',' ? '; ' : ', '));
}

function label(x: number, y: number, value: string, cfg: LabelCfg, anchor = 'middle'): string {
  const lines = value.split('\n');
  return lines
    .map((line, i) => text(x, y + (i - (lines.length - 1) / 2) * cfg.text.size * 1.15 + cfg.text.size * 0.34, line, cfg.text, { 'text-anchor': anchor, 'data-label': '' }))
    .join('');
}

/* ---------- Plăcintă și inel ---------- */

function drawRound(chart: Classic, box: Box, style: ChartStyle): string {
  const g = chart.groups[0];
  const rings = g.kind === 'pie' ? g.series.slice(0, 1) : g.series;
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const sliceOf = (s: Series, i: number) => s.points.get(i)?.explosion ?? s.explosion;
  const most = Math.max(0, ...rings.flatMap((s) => s.values.map((_, i) => sliceOf(s, i)))) / 100;
  const outer = Math.max(10, (Math.min(box.w, box.h) / 2 - 6) / (1 + (g.kind === 'pie' ? most : 0)));
  const inner = g.kind === 'doughnut' ? outer * g.hole : 0;
  const band = (outer - inner) / rings.length;
  const at = (x: number, y: number, r: number, a: number) => `${r2(x + r * Math.sin(a))} ${r2(y - r * Math.cos(a))}`;
  const out: string[] = [];
  const labels: string[] = [];
  rings.forEach((s, ring) => {
    const total = s.values.reduce<number>((sum, v) => sum + Math.abs(v ?? 0), 0);
    if (total <= 0) return;
    const r0 = inner + ring * band;
    const r1 = r0 + band;
    let angle = (g.firstAngle * Math.PI) / 180;
    s.values.forEach((v, i) => {
      const share = Math.abs(v ?? 0) / total;
      if (share <= 0) return;
      const sweep = share * Math.PI * 2;
      const mid = angle + sweep / 2;
      const push = g.kind === 'pie' || ring === rings.length - 1 ? (sliceOf(s, i) / 100) * outer : 0;
      const x = cx + push * Math.sin(mid);
      const y = cy - push * Math.cos(mid);
      const end = angle + Math.min(sweep, Math.PI * 2 - 0.0001);
      const large = end - angle > Math.PI ? 1 : 0;
      const d =
        r0 > 0
          ? `M${at(x, y, r1, angle)}A${r2(r1)} ${r2(r1)} 0 ${large} 1 ${at(x, y, r1, end)}L${at(x, y, r0, end)}A${r2(r0)} ${r2(r0)} 0 ${large} 0 ${at(x, y, r0, angle)}Z`
          : `M${r2(x)} ${r2(y)}L${at(x, y, r1, angle)}A${r2(r1)} ${r2(r1)} 0 ${large} 1 ${at(x, y, r1, end)}Z`;
      const look = { ...s.look, ...s.points.get(i)?.look };
      out.push(tag('path', {
        d, fill: pointColor(g, s, i, style), stroke: look.line === null ? undefined : (look.line ?? scheme('lt1', style)),
        'stroke-width': look.line === null ? undefined : (look.lineW ?? 1), 'data-slice': i, 'data-ring': ring, 'data-v': String(v),
      }));
      const cfg = s.labels[i];
      if (cfg) {
        const value = labelText(cfg, s, i, share, style);
        const outside = g.kind === 'pie' && (cfg.pos === 'outEnd' || (cfg.pos === 'bestFit' && sweep < 0.35));
        const r = outside ? r1 + cfg.text.size : g.kind === 'doughnut' ? (r0 + r1) / 2 : cfg.pos === 'inEnd' ? r1 * 0.8 : r1 * 0.65;
        const tx = x + r * Math.sin(mid);
        const anchor = outside ? (Math.sin(mid) > 0.2 ? 'start' : Math.sin(mid) < -0.2 ? 'end' : 'middle') : 'middle';
        labels.push(label(tx, y - r * Math.cos(mid), value, cfg, anchor));
      }
      angle += sweep;
    });
  });
  return out.join('') + labels.join('');
}

/* ---------- Radar ---------- */

function drawRadar(chart: Classic, box: Box, style: ChartStyle): string | null {
  const g = chart.groups[0];
  const catAxis = chart.axes.get(g.axes[0]);
  const valAxis = chart.axes.get(g.axes[1]);
  if (!catAxis || !valAxis || valAxis.reverse) return null;
  const cats = g.series[0].cats.map((c) => c ?? '');
  const count = cats.length;
  if (count < 3) return null;
  const t = catAxis.text;
  const labelW = catAxis.deleted ? 0 : Math.min(box.w * 0.25, Math.max(...cats.map((c) => textWidth(c, t))));
  const angle = (i: number) => (i / count) * Math.PI * 2;
  const low = Math.min(...cats.map((_, i) => -Math.cos(angle(i))));
  const high = Math.max(...cats.map((_, i) => -Math.cos(angle(i))));
  const wide = Math.max(...cats.map((_, i) => Math.abs(Math.sin(angle(i)))));
  const gap = catAxis.deleted ? 2 : t.size * 1.5;
  const radius = Math.max(10, Math.min((box.h - 2 * gap) / (high - low), (box.w / 2 - labelW - 8) / wide));
  const cx = box.x + box.w / 2;
  const cy = box.y + gap - low * radius + (box.h - 2 * gap - (high - low) * radius) / 2;
  const scale = axisScale(g.series.flatMap((s) => s.values.filter((v): v is number => v !== null)), {
    min: valAxis.min, max: valAxis.max, unit: valAxis.unit, length: radius, step: 15, headroom: 0,
  });
  const radiusOf = (v: number) => (Math.max(0, v - scale.min) / (scale.max - scale.min)) * radius;
  const point = (i: number, r: number): [number, number] => [cx + r * Math.sin(angle(i)), cy - r * Math.cos(angle(i))];
  const polygon = (rs: number[]) => rs.map((r, i) => point(i, r).map(r2).join(',')).join(' ');
  const out: string[] = [];
  if (valAxis.grid?.line) {
    for (const tick of scale.ticks.slice(1)) {
      out.push(tag('polygon', { points: polygon(cats.map(() => radiusOf(tick))), fill: 'none', stroke: valAxis.grid.line, 'stroke-width': valAxis.grid.lineW }));
    }
  }
  if (catAxis.grid?.line) {
    cats.forEach((_, i) => {
      const [x, y] = point(i, radius);
      out.push(tag('line', { x1: cx, y1: cy, x2: x, y2: y, stroke: catAxis.grid!.line!, 'stroke-width': catAxis.grid!.lineW }));
    });
  }
  const labels: string[] = [];
  for (const s of g.series) {
    const radii = s.values.map((v) => (v === null && chart.blanks !== 'zero' ? null : radiusOf(v ?? 0)));
    const points = radii.map((r, i) => (r === null ? null : point(i, r)));
    const complete = points.every(Boolean);
    const d = points
      .map((p, i) => (p ? `${i === 0 || !points[i - 1] ? 'M' : 'L'}${r2(p[0])} ${r2(p[1])}` : ''))
      .join('') + (complete ? 'Z' : '');
    out.push(tag('path', {
      d, fill: g.filled && s.look.fill !== null ? s.color : 'none',
      stroke: g.filled ? (s.look.line ?? undefined) : s.look.line === null ? undefined : s.color,
      'stroke-width': s.look.lineW ?? 3, 'stroke-dasharray': s.look.dash, 'stroke-linejoin': 'round',
      'data-series': s.index, 'data-v': s.values.join(' '),
    }));
    points.forEach((p, i) => {
      if (!p) return;
      if (s.marker) out.push(drawMarker(p[0], p[1], s.marker));
      const cfg = s.labels[i];
      if (cfg) labels.push(label(p[0], p[1] - cfg.text.size * 0.8, labelText(cfg, s, i, undefined, style), cfg));
    });
  }
  if (!valAxis.deleted && valAxis.labels !== 'none') {
    for (const tick of scale.ticks) {
      out.push(text(cx - 6, cy - radiusOf(tick) + valAxis.text.size * 0.34, formatValue(tick, valAxis.linked ? g.series[0].format : valAxis.format, style), valAxis.text, { 'text-anchor': 'end', 'data-tick': '' }));
    }
  }
  if (!catAxis.deleted && catAxis.labels !== 'none') {
    cats.forEach((cat, i) => {
      const [x, y] = point(i, radius + 6);
      const side = Math.sin(angle(i));
      const anchor = side > 0.2 ? 'start' : side < -0.2 ? 'end' : 'middle';
      const dy = -Math.cos(angle(i)) < -0.5 ? -2 : -Math.cos(angle(i)) > 0.5 ? t.size : t.size * 0.34;
      out.push(text(x, y + dy, clip(cat, t, labelW + 2), t, { 'text-anchor': anchor, 'data-cat': '' }));
    });
  }
  return out.join('') + labels.join('');
}

/* ---------- Axe în unghi drept ---------- */

interface ValueSide {
  axis: Axis;
  scale: Scale;
  groups: Group[];
  percent: boolean;
  format?: string;
}

const stackedOf = (g: Group) => g.grouping === 'stacked' || g.grouping === 'percentStacked';

function stacks(g: Group, count: number) {
  const percent = g.grouping === 'percentStacked';
  // Barele pozitive și negative se adună separat.
  if (g.kind === 'bar') return stackSeries(g.series.map((s) => ({ name: s.name, values: s.values })), count, percent);
  // Liniile și ariile se adună în șir, cu semn; celulele goale valorează zero.
  const sums = Array.from({ length: count }, () => 0);
  const totals = Array.from({ length: count }, (_, i) => g.series.reduce((sum, s) => sum + Math.abs(s.values[i] ?? 0), 0));
  return g.series.map((s) =>
    sums.map((from, i) => {
      const value = s.values[i] ?? 0;
      sums[i] = from + (percent ? (totals[i] ? (value / totals[i]) * 100 : 0) : value);
      return { from, to: sums[i], value };
    }),
  );
}

function extents(groups: Group[], count: number): number[] {
  return groups.flatMap((g) => {
    if (!stackedOf(g)) return g.series.flatMap((s) => s.values.filter((v): v is number => v !== null));
    return stacks(g, count).flatMap((s) => s.flatMap((seg) => (seg ? [seg.from, seg.to] : [])));
  });
}

/** Linie prin puncte, dreaptă sau netezită. */
function lineD(points: [number, number][], smooth: boolean): string {
  if (!smooth || points.length < 3) return points.map((p, i) => `${i ? 'L' : 'M'}${r2(p[0])} ${r2(p[1])}`).join('');
  let d = `M${r2(points[0][0])} ${r2(points[0][1])}`;
  for (let i = 0; i < points.length - 1; i++) {
    const a = points[Math.max(0, i - 1)];
    const b = points[i];
    const c = points[i + 1];
    const e = points[Math.min(points.length - 1, i + 2)];
    d += `C${r2(b[0] + (c[0] - a[0]) / 6)} ${r2(b[1] + (c[1] - a[1]) / 6)} ${r2(c[0] - (e[0] - b[0]) / 6)} ${r2(c[1] - (e[1] - b[1]) / 6)} ${r2(c[0])} ${r2(c[1])}`;
  }
  return d;
}

function drawCartesian(chart: Classic, box: Box, style: ChartStyle): string | null {
  const scatter = chart.groups[0].kind === 'scatter';
  const horizontal = chart.groups[0].horizontal;
  // Grupurile cu aceleași axe împart o scară; cel mult două perechi (principală și secundară).
  const pairs = [...new Set(chart.groups.map((g) => g.axes.slice(0, 2).join('/')))];
  if (pairs.length > 2) return null;
  const sides = pairs.map((pair) => {
    const groups = chart.groups.filter((g) => g.axes.slice(0, 2).join('/') === pair);
    const axes = pair.split('/').map((id) => chart.axes.get(id));
    return { groups, x: axes[0], y: axes[1] };
  });
  if (sides.some((s) => !s.x || !s.y || s.y.kind !== 'val')) return null;
  const xAxis = sides[0].x!;
  if (sides[1] && !sides[1].x!.deleted) return null;
  if (sides[1] && sides[1].x!.reverse !== xAxis.reverse) return null;

  const count = Math.max(...chart.groups.flatMap((g) => g.series.map((s) => s.values.length)));
  const lead = chart.groups.flatMap((g) => g.series).find((s) => s.cats.some(Boolean)) ?? chart.groups[0].series[0];
  const cats = Array.from({ length: count }, (_, i) => lead.cats[i] ?? '');
  const slots = scatter || chart.groups.some((g) => g.kind === 'bar') || sides[0].y!.between;

  // Locul axelor depinde de etichete, iar scara de lungimea axei: se estimează, apoi se desenează.
  const length = horizontal ? box.w * 0.8 : box.h * 0.75;
  const values: ValueSide[] = sides.map((side) => {
    const axis = side.y!;
    const percent = side.groups.some((g) => g.grouping === 'percentStacked');
    const data = extents(side.groups, count);
    const zero = side.groups.some((g) => g.kind === 'bar' || g.kind === 'area');
    let scale: Scale;
    if (percent) {
      const low = Math.min(0, ...data);
      const max = axis.max !== undefined ? axis.max * 100 : data.some((v) => v > 0) || low === 0 ? 100 : 0;
      const step = horizontal ? 40 : 22;
      const unit = axis.unit ? axis.unit * 100 : axisScale([low, max], { min: low, max, length, step }).unit;
      const min = axis.min !== undefined ? axis.min * 100 : Math.floor(low / unit + 1e-9) * unit;
      scale = axisScale([min, max], { min, max, unit, length, step });
    } else {
      scale = axisScale(data, { zero, min: axis.min, max: axis.max, unit: axis.unit, length, step: horizontal ? 40 : 22 });
    }
    const source = side.groups[0].series[0].format;
    return { axis, scale, groups: side.groups, percent, format: percent ? (axis.linked || !axis.format ? '0%' : axis.format) : axis.linked || !axis.format ? source : axis.format };
  });
  const xs = scatter ? chart.groups.flatMap((g) => g.series.flatMap((s) => s.xs!.filter((v): v is number => v !== null))) : [];
  const xScale = scatter ? axisScale(xs, { min: xAxis.min, max: xAxis.max, unit: xAxis.unit, length: box.w * 0.85, step: 40 }) : undefined;
  const tickText = (side: ValueSide, t: number) => formatValue(side.percent ? t / 100 : t, side.format, style);
  const xFormat = xAxis.linked || !xAxis.format ? undefined : xAxis.format;

  const primary = values[0];
  const catLabelled = !xAxis.deleted && xAxis.labels !== 'none';
  const titleSpace = (axis: Axis) => (!axis.deleted && axis.title?.text ? axis.title.look.size * 1.6 : 0);
  const sideWidth = (side: ValueSide) =>
    side.axis.deleted || side.axis.labels === 'none' ? 0 : Math.max(...side.scale.ticks.map((t) => textWidth(tickText(side, t), side.axis.text))) + 8;

  let left = 6;
  let right = 10;
  let top = 6;
  let bottom = 4;
  let catRows: string[][] | null = null;
  let catRotate = 0;
  let catWidth = 0;
  if (horizontal) {
    catWidth = catLabelled ? Math.min(box.w * 0.4, Math.max(...cats.map((c) => textWidth(c, xAxis.text))) + 2) : 0;
    left += catWidth + (catLabelled ? 6 : 0) + titleSpace(xAxis);
    bottom += sideWidth(primary) ? primary.axis.text.size * 1.5 : 0;
    bottom += titleSpace(primary.axis);
  } else {
    left += sideWidth(primary) + titleSpace(primary.axis);
    if (values[1]) right += sideWidth(values[1]) + titleSpace(values[1].axis);
    const inner = Math.max(20, box.w - left - right);
    const t = xAxis.text;
    if (catLabelled) {
      if (scatter) bottom += t.size * 1.5;
      else {
        const slot = inner / Math.max(1, slots ? count : count - 1);
        const wrapped = cats.map((c) => wrapWords(c, t, slot - 4));
        const free = xAxis.rotation === undefined || xAxis.rotation === 0;
        if (free && wrapped.every((w) => w !== null) && slot > t.size * 1.2) {
          catRows = wrapped as string[][];
          bottom += t.size * 1.2 * Math.max(1, ...catRows.map((r) => r.length)) + 6;
        } else {
          catRotate = xAxis.rotation || -45;
          const widest = Math.max(...cats.map((c) => textWidth(c, t)));
          bottom += Math.min(box.h * 0.35, widest * Math.abs(Math.sin((catRotate * Math.PI) / 180)) + t.size) + 6;
        }
      }
    }
    bottom += titleSpace(xAxis);
    top += primary.axis.deleted ? 0 : primary.axis.text.size * 0.4;
  }
  if (!horizontal && !catRows && !catRotate && !scatter) right += 8;
  const plot: Box = { x: box.x + left, y: box.y + top, w: Math.max(20, box.w - left - right), h: Math.max(20, box.h - top - bottom) };

  /* Poziții */
  const catLength = horizontal ? plot.h : plot.w;
  const slot = catLength / Math.max(1, slots ? count : count - 1);
  /** Distanța de la capătul de început al axei categoriilor, pe ecran. */
  const onCat = (d: number) => {
    const flipped = horizontal !== xAxis.reverse;
    const at = flipped ? catLength - d : d;
    return horizontal ? plot.y + at : plot.x + at;
  };
  const catCenter = (i: number) => onCat(slots ? (i + 0.5) * slot : count === 1 ? catLength / 2 : i * slot);
  const onValue = (side: ValueSide, v: number) => {
    const share = (v - side.scale.min) / (side.scale.max - side.scale.min);
    const at = side.axis.reverse ? 1 - share : share;
    return horizontal ? plot.x + at * plot.w : plot.y + plot.h - at * plot.h;
  };
  const onX = (v: number) => {
    const share = (v - xScale!.min) / (xScale!.max - xScale!.min);
    return plot.x + (xAxis.reverse ? 1 - share : share) * plot.w;
  };
  const clamp = (side: ValueSide, v: number) => Math.min(side.scale.max, Math.max(side.scale.min, v));
  /** Valoarea la care axa categoriilor taie axa valorilor. */
  const crossValue = (side: ValueSide, axis: Axis) =>
    axis.crossesAt !== undefined
      ? clamp(side, side.percent ? axis.crossesAt * 100 : axis.crossesAt)
      : axis.crosses === 'max' ? side.scale.max : axis.crosses === 'min' ? side.scale.min : clamp(side, 0);
  const crossAt = onValue(primary, crossValue(primary, xAxis));

  const out: string[] = [];
  if (chart.plot.fill) out.push(tag('rect', { x: plot.x, y: plot.y, width: plot.w, height: plot.h, fill: chart.plot.fill }));
  const gridLine = (value: number, vertical: boolean, look: Look) =>
    look.line
      ? tag('line', {
          x1: vertical ? value : plot.x, y1: vertical ? plot.y : value,
          x2: vertical ? value : plot.x + plot.w, y2: vertical ? plot.y + plot.h : value,
          stroke: look.line, 'stroke-width': look.lineW, 'stroke-dasharray': look.dash,
        })
      : '';
  if (primary.axis.grid) for (const t of primary.scale.ticks) out.push(gridLine(onValue(primary, t), horizontal, primary.axis.grid));
  if (xAxis.grid) {
    if (scatter) for (const t of xScale!.ticks) out.push(gridLine(onX(t), true, xAxis.grid));
    else for (let i = 0; i <= (slots ? count : count - 1); i++) out.push(gridLine(onCat(i * slot), !horizontal, xAxis.grid));
  }

  /* Seriile: ariile dedesubt, apoi barele, apoi liniile. */
  const labels: string[] = [];
  const rank: Record<string, number> = { area: 0, bar: 1, line: 2, stock: 2, scatter: 2 };
  const ordered = values.flatMap((side) => side.groups.map((g) => ({ g, side }))).sort((a, b) => rank[a.g.kind] - rank[b.g.kind]);
  for (const { g, side } of ordered) {
    const segments = stackedOf(g) ? stacks(g, count) : null;
    const zero = crossValue(side, side === primary ? xAxis : sides[1].x!);
    if (g.kind === 'bar') {
      const lanes = segments || g.grouping === 'standard' ? (segments ? 1 : g.series.length) : g.series.length;
      const overlap = segments ? 100 : g.overlap;
      const barW = slot / (lanes - ((lanes - 1) * (segments ? 0 : overlap)) / 100 + g.gapWidth / 100);
      const step = barW * (1 - (segments ? 0 : overlap) / 100);
      const groupW = barW + step * (lanes - 1);
      g.series.forEach((s, si) => {
        for (let i = 0; i < count; i++) {
          const v = s.values[i];
          if (v === null || v === undefined) continue;
          const seg = segments?.[si][i];
          if (segments && !seg) continue;
          const a = onValue(side, clamp(side, seg ? seg.from : zero));
          const b = onValue(side, clamp(side, seg ? seg.to : v));
          // Seriile alăturate urmează sensul categoriilor.
          const along = (slots ? i * slot : 0) + (slot - groupW) / 2 + (segments ? 0 : si * step);
          const from = Math.min(onCat(along), onCat(along + barW));
          const rect = horizontal
            ? { x: Math.min(a, b), y: from, width: Math.abs(b - a), height: barW }
            : { x: from, y: Math.min(a, b), width: barW, height: Math.abs(b - a) };
          const look = { ...s.look, ...s.points.get(i)?.look };
          let fill = pointColor(g, s, i, style);
          let stroke = look.line ?? undefined;
          if (v < 0 && s.invert && !s.points.get(i)?.look.fill) {
            stroke = fill;
            fill = scheme('lt1', style);
          }
          out.push(tag('rect', { ...rect, fill, stroke, 'stroke-width': stroke ? (look.lineW ?? 1) : undefined, 'fill-opacity': look.alpha, 'data-series': s.index, 'data-cat': i, 'data-v': String(v) }));
          const cfg = s.labels[i];
          if (!cfg) continue;
          const value = labelText(cfg, s, i, undefined, style);
          const pos = cfg.pos ?? (segments ? 'ctr' : 'outEnd');
          const sign = Math.sign(b - a) || (horizontal ? 1 : -1);
          const along2 = from + barW / 2;
          const size = horizontal ? textWidth(value, cfg.text) / 2 + 3 : cfg.text.size * 0.75;
          const at = pos === 'ctr' ? (a + b) / 2 : pos === 'inBase' ? a + sign * size : pos === 'inEnd' ? b - sign * size : b + sign * size;
          labels.push(horizontal ? label(at, along2, value, cfg) : label(along2, at, value, cfg));
        }
      });
      continue;
    }
    g.series.forEach((s, si) => {
      const valueAt = (i: number): number | null => {
        if (segments) return segments[si][i]?.to ?? 0;
        const v = s.values[i];
        if (v !== null && v !== undefined) return v;
        return chart.blanks === 'zero' || g.kind === 'area' ? 0 : null;
      };
      const position = (i: number) => (scatter ? (s.xs![i] === null ? null : onX(clampX(s.xs![i]!))) : catCenter(i));
      const clampX = (v: number) => Math.min(xScale!.max, Math.max(xScale!.min, v));
      const xy = (x: number, y: number): [number, number] => (horizontal ? [y, x] : [x, y]);
      if (g.kind === 'area') {
        const top = Array.from({ length: count }, (_, i) => xy(catCenter(i), onValue(side, clamp(side, valueAt(i)!))));
        const base = Array.from({ length: count }, (_, i) => xy(catCenter(i), onValue(side, clamp(side, segments ? (segments[si][i]?.from ?? 0) : zero)))).reverse();
        const look = s.look;
        out.push(tag('polygon', {
          points: [...top, ...base].map((p) => p.map(r2).join(',')).join(' '), fill: look.fill === null ? 'none' : s.color,
          'fill-opacity': look.alpha, stroke: look.line ?? undefined, 'stroke-width': look.line ? look.lineW : undefined,
          'data-series': s.index, 'data-v': s.values.join(' '),
        }));
        s.labels.forEach((cfg, i) => {
          if (!cfg || s.values[i] === null) return;
          const at = (onValue(side, clamp(side, valueAt(i)!)) + onValue(side, clamp(side, segments ? (segments[si][i]?.from ?? 0) : zero))) / 2;
          labels.push(label(...xy(catCenter(i), at), labelText(cfg, s, i, undefined, style), cfg));
        });
        return;
      }
      const runs: { i: number; p: [number, number] }[][] = [[]];
      for (let i = 0; i < count; i++) {
        const v = i < s.values.length ? valueAt(i) : null;
        const x = v === null ? null : position(i);
        if (v === null || x === null) {
          if (chart.blanks !== 'span' && runs[runs.length - 1].length) runs.push([]);
          continue;
        }
        runs[runs.length - 1].push({ i, p: xy(x, onValue(side, clamp(side, v))) });
      }
      const stroked = s.look.line !== null && (g.kind !== 'scatter' || g.lines) && g.kind !== 'stock';
      const drawStroke = stroked || (g.kind === 'stock' && Boolean(s.look.line));
      if (drawStroke) {
        for (const run of runs) {
          if (run.length < 2) continue;
          out.push(tag('path', {
            d: lineD(run.map((r) => r.p), s.smooth), fill: 'none', stroke: s.color, 'stroke-width': s.look.lineW ?? 3,
            'stroke-dasharray': s.look.dash, 'stroke-linejoin': 'round', 'stroke-linecap': 'round',
            'data-series': s.index, 'data-v': run.map((r) => s.values[r.i] ?? 0).join(' '),
          }));
        }
      }
      for (const { i, p } of runs.flat()) {
        const own = s.points.get(i)?.look.fill;
        if (s.marker) out.push(tag('g', { 'data-point': s.index, 'data-cat': i, 'data-v': String(s.values[i] ?? 0) }, drawMarker(p[0], p[1], own ? { ...s.marker, fill: own } : s.marker)));
        const cfg = s.labels[i];
        if (!cfg) continue;
        const value = labelText(cfg, s, i, undefined, style);
        const pos = cfg.pos ?? 'r';
        const half = textWidth(value, cfg.text) / 2 + 6;
        const [dx, dy] = pos === 't' ? [0, -cfg.text.size] : pos === 'b' ? [0, cfg.text.size] : pos === 'l' ? [-half, 0] : pos === 'ctr' ? [0, 0] : [half, 0];
        labels.push(label(p[0] + dx, p[1] + dy, value, cfg));
      }
    });
    if (g.kind === 'line' || g.kind === 'stock') {
      for (let i = 0; i < count; i++) {
        const present = g.series.map((s) => s.values[i]).filter((v): v is number => v !== null && v !== undefined);
        if (present.length === 0) continue;
        const x = catCenter(i);
        if (g.drop?.line) out.push(tag('line', { x1: x, y1: onValue(side, zero), x2: x, y2: onValue(side, clamp(side, Math.max(...present))), stroke: g.drop.line, 'stroke-width': g.drop.lineW }));
        if (g.hiLow?.line && present.length > 1) {
          out.push(tag('line', {
            x1: x, y1: onValue(side, clamp(side, Math.min(...present))), x2: x, y2: onValue(side, clamp(side, Math.max(...present))),
            stroke: g.hiLow.line, 'stroke-width': g.hiLow.lineW, 'data-hilow': i, 'data-v': `${Math.min(...present)} ${Math.max(...present)}`,
          }));
        }
        const open = g.series[0].values[i];
        const close = g.series[g.series.length - 1].values[i];
        if (g.upDown && g.series.length > 1 && open !== null && close !== null && open !== undefined && close !== undefined) {
          const look = close >= open ? g.upDown.up : g.upDown.down;
          const w = slot / (1 + g.upDown.gap / 100);
          const a = onValue(side, clamp(side, open));
          const b = onValue(side, clamp(side, close));
          out.push(tag('rect', { x: x - w / 2, y: Math.min(a, b), width: w, height: Math.abs(b - a), fill: look.fill ?? 'none', stroke: look.line ?? undefined, 'data-updown': close >= open ? 'up' : 'down', 'data-cat': i }));
        }
      }
      // Marcatorii stau peste linii.
      if (g.kind === 'stock') {
        g.series.forEach((s) => {
          s.values.forEach((v, i) => {
            if (v !== null && s.marker) out.push(drawMarker(catCenter(i), onValue(side, clamp(side, v)), s.marker));
          });
        });
      }
    }
  }

  /* Axele și etichetele lor */
  const axisLine = (look: Look, x1: number, y1: number, x2: number, y2: number) =>
    look.line ? tag('line', { x1, y1, x2, y2, stroke: look.line, 'stroke-width': look.lineW }) : '';
  if (!xAxis.deleted) {
    out.push(horizontal ? axisLine(xAxis.line, crossAt, plot.y, crossAt, plot.y + plot.h) : axisLine(xAxis.line, plot.x, crossAt, plot.x + plot.w, crossAt));
  }
  values.forEach((side, index) => {
    const axis = side.axis;
    if (axis.deleted) return;
    // Capătul axei categoriilor la care stă axa valorilor.
    const atEnd = axis.crosses === 'max';
    const startSide = horizontal !== xAxis.reverse ? 'high' : 'low';
    const high = atEnd ? startSide === 'low' : startSide === 'high';
    const place = horizontal ? (high ? plot.y + plot.h : plot.y) : high ? plot.x + plot.w : plot.x;
    out.push(horizontal ? axisLine(axis.line, plot.x, place, plot.x + plot.w, place) : axisLine(axis.line, place, plot.y, place, plot.y + plot.h));
    if (axis.labels !== 'none') {
      const t = axis.text;
      for (const tick of side.scale.ticks) {
        const p = onValue(side, tick);
        const value = tickText(side, tick);
        out.push(
          horizontal
            ? text(p, high ? plot.y + plot.h + t.size * 1.25 : plot.y - t.size * 0.4, value, t, { 'data-tick': index })
            : text(high ? place + 6 : place - 6, p + t.size * 0.34, value, t, { 'text-anchor': high ? 'start' : 'end', 'data-tick': index }),
        );
      }
    }
    if (axis.title?.text) {
      const t = axis.title.look;
      if (horizontal) out.push(text(plot.x + plot.w / 2, box.y + box.h - t.size * 0.4, axis.title.text, t, { 'data-axis-title': '' }));
      else {
        const x = high ? box.x + box.w - t.size * 0.6 : box.x + t.size * 1.1;
        out.push(text(x, plot.y + plot.h / 2, axis.title.text, t, { transform: `rotate(-90 ${r2(x)} ${r2(plot.y + plot.h / 2)})`, 'data-axis-title': '' }));
      }
    }
  });
  if (catLabelled) {
    const t = xAxis.text;
    // „Lângă axă” înseamnă de partea valorilor mici; `low`/`high` = la marginile graficului.
    const lowSide = horizontal ? (primary.axis.reverse ? plot.x + plot.w : plot.x) : primary.axis.reverse ? plot.y : plot.y + plot.h;
    const highSide = horizontal ? (primary.axis.reverse ? plot.x : plot.x + plot.w) : primary.axis.reverse ? plot.y + plot.h : plot.y;
    const edge = xAxis.labels === 'low' ? lowSide : xAxis.labels === 'high' ? highSide : crossAt;
    const after = (xAxis.labels === 'high') !== primary.axis.reverse;
    if (scatter) {
      for (const tick of xScale!.ticks) {
        out.push(text(onX(tick), after ? edge - t.size * 0.5 : edge + t.size * 1.25, formatValue(tick, xFormat, style), t, { 'data-xtick': '' }));
      }
    } else {
      const every = xAxis.labelSkip ?? Math.max(1, Math.ceil((t.size * 1.15) / slot));
      cats.forEach((cat, i) => {
        if (i % every !== 0) return;
        const c = catCenter(i);
        if (horizontal) {
          out.push(text(after ? edge + 6 : edge - 6, c + t.size * 0.34, clip(cat, t, catWidth + 2), t, { 'text-anchor': after ? 'start' : 'end', 'data-catlabel': i }));
        } else if (catRotate) {
          const y = after ? edge - t.size * 0.5 : edge + t.size;
          const anchor = (catRotate < 0) === !after ? 'end' : 'start';
          out.push(text(c, y, clip(cat, t, box.h * 0.45), t, { 'text-anchor': anchor, transform: `rotate(${catRotate} ${r2(c)} ${r2(y)})`, 'data-catlabel': i }));
        } else {
          const lines = catRows?.[i] ?? [cat];
          lines.forEach((line, li) => {
            const y = after ? edge - t.size * (0.5 + (lines.length - 1 - li) * 1.2) : edge + t.size * (1.25 + li * 1.2);
            out.push(text(c, y, line, t, { 'data-catlabel': i }));
          });
        }
      });
    }
  }
  if (!xAxis.deleted && xAxis.title?.text) {
    const t = xAxis.title.look;
    if (horizontal) {
      const x = box.x + t.size * 1.1;
      out.push(text(x, plot.y + plot.h / 2, xAxis.title.text, t, { transform: `rotate(-90 ${r2(x)} ${r2(plot.y + plot.h / 2)})`, 'data-axis-title': '' }));
    } else out.push(text(plot.x + plot.w / 2, box.y + box.h - t.size * 0.4, xAxis.title.text, t, { 'data-axis-title': '' }));
  }
  return out.join('') + labels.join('');
}

export function drawClassic(chart: Classic, width: number, height: number, style: ChartStyle): string | null {
  const out: string[] = [frame(width, height, chart.area, chart.rounded, style)];
  let box: Box = { x: 4, y: 6, w: width - 8, h: height - 12 };
  box = drawTitle(chart.title, box, out);
  if (chart.legend) box = drawLegend(legendItems(chart, style), chart.legend.position, chart.legend.look, box, out);
  const kind = chart.groups[0].kind;
  const body =
    kind === 'pie' || kind === 'doughnut'
      ? drawRound(chart, box, style)
      : kind === 'radar'
        ? drawRadar(chart, box, style)
        : drawCartesian(chart, box, style);
  return body === null ? null : out.join('') + body;
}
