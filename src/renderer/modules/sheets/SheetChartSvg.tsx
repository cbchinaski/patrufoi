import React from 'react';
import type { SheetChart, SheetChartKind, SlidePaint, SlideShadow } from '@shared/types';
import {
  CHART_SERIES_COLORS,
  effectiveLegend,
  effectiveShowValues,
  formatAxisTick,
  formatChartNumber,
  niceScale,
  stackSeries,
  wrapLabel,
  type ChartScale,
  type ResolvedChartData,
} from './sheet-charts';

export type SheetChartSvgOptions = Pick<
  SheetChart,
  'barDir' | 'grouping' | 'legend' | 'showValues' | 'autoTitle' | 'blanksAs'
>;

interface SheetChartSvgProps {
  kind: SheetChartKind;
  title?: string;
  options?: SheetChartSvgOptions;
  data: ResolvedChartData;
  width?: number;
  height?: number;
  svgTestId?: string;
  className?: string;
  /**
   * Graficul stă pe un slide: culorile nu urmează tema aplicației, ci pe cele primite din fișier.
   * Lipsă = modulul Tabel, neschimbat.
   */
  onSlide?: {
    text?: string;
    title?: string;
    /** Mărimea titlului, în unitățile desenului. */
    titleSize?: number;
    label?: string;
    /** Liniile de grilă ale axei valorilor; lipsă = da. */
    grid?: boolean;
    titleBold?: boolean;
    /** Golul dintre grupurile de bare și suprapunerea, în procente din lățimea unei bare. */
    gapWidth?: number;
    overlap?: number;
    legendSize?: number;
    /** Limitele axei valorilor din fișier. */
    valMax?: number;
    valMin?: number;
    /** Formatul valorilor cu procente (ex. `0%`). */
    format?: string;
    /** Mărimile textului axelor și al etichetelor, în unitățile desenului. */
    axisSize?: number;
    labelSize?: number;
    majorUnit?: number;
    catAxisLine?: boolean;
    valAxisLine?: boolean;
    gridColor?: string;
    /** Legenda din lateral începe la această fracțiune din înălțime. */
    legendY?: number;
    /** Degradeul și umbra fiecărei serii, în ordinea lor. */
    shapes?: ({ paint?: SlidePaint; shadow?: SlideShadow } | undefined)[];
  };
}

// Culorile textului și ale liniilor urmează tema.
const GRID_CLASS = 'stroke-slate-200 dark:stroke-slate-700';
const AXIS_CLASS = 'stroke-slate-400 dark:stroke-slate-500';
const TICK_CLASS = 'fill-slate-500 dark:fill-slate-400';
const LABEL_CLASS = 'fill-slate-600 dark:fill-slate-300';
const GAP_CLASS = 'stroke-white dark:stroke-slate-900';

const colorOf = (i: number) => CHART_SERIES_COLORS[i % CHART_SERIES_COLORS.length];

function truncateLabel(text: string, maxLen: number): string {
  if (text.length <= maxLen) return text;
  return `${text.slice(0, Math.max(1, maxLen - 1)).trimEnd()}…`;
}

interface LegendItem {
  label: string;
  color: string;
}

const HtmlLegend: React.FC<{ items: LegendItem[]; vertical: boolean; color?: string; size?: number; top?: number }> = ({
  items,
  vertical,
  color,
  size,
  top,
}) => (
  <div
    data-testid="pf-chart-legend"
    style={color || size || top !== undefined ? { color, fontSize: size, ...(vertical && top !== undefined ? { justifyContent: 'flex-start', position: 'relative' as const, top: `${top * 100}%` } : {}) } : undefined}
    className={`flex text-[11px] text-ink-2 gap-x-3 gap-y-0.5 px-2 ${
      vertical
        ? 'flex-col justify-center shrink-0 max-w-[30%] overflow-hidden'
        : 'flex-wrap items-center justify-center pb-1 shrink-0'
    }`}
  >
    {items.map((item, i) => (
      <span
        key={`${item.label}-${i}`}
        className={`inline-flex items-center gap-1 min-w-0 ${vertical ? 'max-w-[180px]' : 'max-w-[260px]'}`}
      >
        <span
          className="inline-block w-2.5 h-2.5 rounded-[2px] shrink-0"
          style={{ backgroundColor: item.color }}
        />
        <span className="truncate" title={item.label}>
          {item.label}
        </span>
      </span>
    ))}
  </div>
);

export const SheetChartSvg: React.FC<SheetChartSvgProps> = ({
  kind,
  title,
  options = {},
  data,
  width = 560,
  height = 300,
  svgTestId,
  className,
  onSlide,
}) => {
  const { categories, series } = data;
  const themed = (classes: string) => (onSlide ? classes.replace(/ dark:\S+/g, '') : classes);
  const GRID = themed(GRID_CLASS);
  const AXIS = themed(AXIS_CLASS);
  const TICK_TEXT = themed(TICK_CLASS);
  const LABEL_TEXT = themed(LABEL_CLASS);
  const GAP_STROKE = themed(GAP_CLASS);
  const ink = onSlide?.text ? { fill: onSlide.text } : undefined;
  const seriesColor = (i: number) => series[i]?.color ?? colorOf(i);
  const sliceColor = (i: number) => series[0]?.pointColors?.[i] ?? colorOf(i);
  // Valorile cu format de procent vin ca fracții (0,38 = 38%).
  const decimals = onSlide?.format?.match(/\.(0+)\s*%/)?.[1].length ?? 0;
  const valueText = (v: number) =>
    onSlide?.format?.includes('%') ? `${(v * 100).toFixed(decimals).replace('.', ',')}%` : formatChartNumber(v);
  const axisSize = onSlide?.axisSize;
  const paintId = `pf-ser-${React.useId().replace(/[^a-zA-Z0-9_-]/g, '')}`;
  const shapeOf = (i: number) => onSlide?.shapes?.[i];
  const barFill = (i: number) => (shapeOf(i)?.paint?.type === 'gradient' ? `url(#${paintId}-${i})` : seriesColor(i));
  const barShadow = (i: number) => {
    const s = shapeOf(i)?.shadow;
    return s ? { filter: `drop-shadow(${s.dx}px ${s.dy}px ${s.blur / 2}px ${s.color})` } : undefined;
  };
  const hasAnyNumeric = series.some((s) => s.values.some((v) => v !== null));

  if (!hasAnyNumeric || categories.length === 0) {
    return (
      <div className="w-full h-full flex items-center justify-center text-xs text-ink-2 p-4 text-center">
        Nicio valoare numerică în intervalul graficului.
      </div>
    );
  }

  const W = Math.max(240, width);
  const H = Math.max(160, height);
  const round = kind === 'pie' || kind === 'doughnut';
  const legend = effectiveLegend(kind, options.legend, series.length);
  const showValues = effectiveShowValues(kind, options.showValues, categories.length, series.length);
  const sideLegend = legend === 'left' || legend === 'right';
  const shownTitle =
    title || (options.autoTitle && (series.length === 1 || kind === 'pie') ? series[0].name : '');

  const slicesOf = (values: (number | null)[]) =>
    categories
      .map((label, i) => ({ label, value: values[i] ?? 0, color: sliceColor(i) }))
      .filter((p) => p.value > 0);
  const pieSlices = round ? slicesOf(series[0].values) : [];
  const totalPie = pieSlices.reduce((acc, p) => acc + p.value, 0);
  const pieText = (p: { label: string; value: number }) =>
    `${p.label}: ${formatChartNumber(p.value)} (${Math.round((p.value / totalPie) * 100)}%)`;
  // Inelul cu mai multe serii are o culoare pe categorie, fără valorile unei singure serii.
  const manyRings = kind === 'doughnut' && series.length > 1;
  const legendItems: LegendItem[] = round
    ? (manyRings ? categories.map((label, i) => ({ label, color: sliceColor(i) })) : pieSlices.map((p) => ({ label: pieText(p), color: p.color })))
    : series.map((s, i) => ({ label: s.name, color: seriesColor(i) }));
  // În PowerPoint legenda din lateral urmează ordinea barelor de pe ecran: coloanele suprapuse de sus în jos,
  // barele orizontale alăturate de sus în jos.
  const stackedBars = Boolean(options.grouping && options.grouping !== 'clustered');
  const flipped =
    Boolean(onSlide) &&
    (legend === 'left' || legend === 'right') &&
    (kind === 'bar' || kind === 'area') &&
    stackedBars !== (options.barDir === 'bar');
  const shownItems = flipped ? [...legendItems].reverse() : legendItems;
  // La plăcintă, legenda din lateral stă în desen.
  const svgLegend = round && sideLegend;
  const htmlLegend = (where: string) =>
    !svgLegend && legend === where ? <HtmlLegend items={shownItems} vertical={sideLegend} color={onSlide?.text} size={onSlide?.legendSize} top={onSlide?.legendY} /> : null;

  const renderRound = () => {
    if (totalPie <= 0 && !manyRings) return null;
    const rings = kind === 'doughnut' ? series.map((s) => slicesOf(s.values)) : [pieSlices];
    const r = svgLegend
      ? Math.min(Math.min(W * 0.34, 175) - 20, H / 2 - 18, 105)
      : Math.min(W / 2 - 20, H / 2 - 12, 120);
    let cx = W / 2;
    let legendX = 0;
    if (svgLegend) {
      cx = legend === 'right' ? Math.min(W * 0.34, 175) : W - Math.min(W * 0.34, 175);
      legendX = legend === 'right' ? cx + r + 24 : 10;
    }
    const cy = H / 2;
    // Cât text încape lângă desen.
    const legendWidth = legend === 'right' ? W - legendX - 17 : cx - r - 27;
    const legendChars = Math.max(14, Math.floor(legendWidth / 6));
    const truncateSlice = (full: string, label: string) => {
      const rest = full.slice(label.length);
      return `${truncateLabel(label, Math.max(14, legendChars - rest.length))}${rest}`;
    };
    const inner = kind === 'doughnut' ? r * 0.5 : 0;
    const band = (r - inner) / rings.length;
    const at = (radius: number, angle: number) =>
      `${cx + radius * Math.cos(angle)} ${cy + radius * Math.sin(angle)}`;

    return (
      <>
        {rings.map((ring, ri) => {
          const total = ring.reduce((a, p) => a + p.value, 0);
          const r0 = inner + ri * band;
          const r1 = rings.length === 1 ? r : r0 + band;
          let angle = -Math.PI / 2;
          return ring.map((pt, i) => {
            const sweep = (pt.value / total) * Math.PI * 2;
            // Un cerc întreg se desenează din două arce.
            const end = angle + Math.min(sweep, Math.PI * 2 - 0.0001);
            const large = end - angle > Math.PI ? 1 : 0;
            const d =
              r0 > 0
                ? `M ${at(r1, angle)} A ${r1} ${r1} 0 ${large} 1 ${at(r1, end)} L ${at(r0, end)} A ${r0} ${r0} 0 ${large} 0 ${at(r0, angle)} Z`
                : ring.length === 1
                  ? `M ${at(r1, angle)} A ${r1} ${r1} 0 1 1 ${at(r1, end)} Z`
                  : `M ${cx} ${cy} L ${at(r1, angle)} A ${r1} ${r1} 0 ${large} 1 ${at(r1, end)} Z`;
            const mid = angle + sweep / 2;
            const textR = r0 > 0 ? (r0 + r1) / 2 : r1 * 0.65;
            angle += sweep;
            return (
              <g key={`slice-${ri}-${i}`}>
                <path d={d} fill={pt.color} className={GAP_STROKE} strokeWidth={1.5}>
                  <title>{`${pt.label}: ${formatChartNumber(pt.value)} (${Math.round((pt.value / total) * 100)}%)`}</title>
                </path>
                {showValues && sweep > 0.25 && (
                  <text
                    data-chart-value=""
                    x={cx + textR * Math.cos(mid)}
                    y={cy + textR * Math.sin(mid) + 3.5}
                    textAnchor="middle"
                    fontSize="10"
                    fill={onSlide?.label ?? '#ffffff'}
                  >
                    {valueText(pt.value)}
                  </text>
                )}
              </g>
            );
          });
        })}
        {svgLegend && (
          <g data-testid="pf-chart-legend">
            {legendItems.map((item, i) => {
              const ly = 28 + i * 22;
              if (ly > H - 10) return null;
              return (
                <g key={`pl-${i}`}>
                  <rect x={legendX} y={ly - 9} width={11} height={11} rx={2} fill={item.color} />
                  <text x={legendX + 17} y={ly} fontSize="11" className={LABEL_TEXT} style={ink}>
                    <title>{item.label}</title>
                    {manyRings
                      ? truncateLabel(item.label, legendChars)
                      : truncateSlice(item.label, pieSlices[i].label)}
                  </text>
                </g>
              );
            })}
          </g>
        )}
      </>
    );
  };

  const renderCartesian = () => {
    const horizontal = kind === 'bar' && options.barDir === 'bar';
    const stacking =
      (kind === 'bar' || kind === 'area') && options.grouping && options.grouping !== 'clustered'
        ? options.grouping
        : null;
    const percent = stacking === 'percentStacked';
    const catCount = categories.length;
    const serCount = series.length;
    // La arie, celulele goale valorează zero.
    const plotted =
      kind === 'area'
        ? series.map((s) => ({ ...s, values: categories.map((_, i) => s.values[i] ?? 0) }))
        : series;
    const segments = stacking ? stackSeries(plotted, catCount, percent) : null;
    const allValues = segments
      ? segments.flat().flatMap((s) => (s ? [s.from, s.to] : []))
      : plotted.flatMap((s) => s.values.filter((v): v is number => v !== null));
    const scale: ChartScale = niceScale(
      // La 100% axa e deja fixă; altfel limitele din fișier intră în scală.
      percent ? allValues : [...allValues, ...[onSlide?.valMin, onSlide?.valMax].filter((v): v is number => v !== undefined)],
      kind === 'bar' || kind === 'area',
    );
    const scatter = kind === 'scatter';
    const xValues = data.xValues ?? categories.map((_, i) => i + 1);
    const xScale = scatter
      ? niceScale(xValues.filter((v): v is number => v !== null), false)
      : null;

    const maxLabelLen = categories.reduce((m, c) => Math.max(m, c.length), 0);
    const charW = axisSize ? axisSize * 0.5 : 5.6;
    const lineH = axisSize ? axisSize * 1.15 : 12;
    const padL = horizontal ? Math.max(40, Math.min(W * 0.4, maxLabelLen * (axisSize ? axisSize * 0.55 : 6.2) + 12)) : 54;
    const padR = 18;
    const padT = horizontal ? 10 : 22;
    // Etichetele stau drept, pe unul sau două rânduri, cât încap; altfel se înclină.
    const labelSlot = (W - padL - padR) / (kind === 'bar' ? catCount : Math.max(1, catCount - 1));
    const wrapped =
      horizontal || scatter
        ? null
        : categories.map((c) => wrapLabel(c, Math.floor((labelSlot - (onSlide ? 1 : 4)) / charW), onSlide ? 6 : 3));
    // La linie și arie, prima și ultima etichetă sunt centrate pe marginile graficului.
    const fitsEdges =
      kind === 'bar' || catCount === 1 || maxLabelLen * charW <= Math.min(labelSlot, 2 * padR + 20);
    const upright = wrapped !== null && wrapped.every((l) => l !== null) && fitsEdges;
    const rotate = !horizontal && !scatter && !upright;
    const rows = upright ? Math.max(...wrapped.map((l) => l?.length ?? 1)) : 1;
    const padB = rotate ? 68 : 26 + rows * lineH;
    const plotW = Math.max(60, W - padL - padR);
    const plotH = Math.max(60, H - padT - padB);
    const span = scale.max - scale.min;
    /** Poziția unei valori pe axa valorilor. */
    const vPos = (v: number) =>
      horizontal
        ? padL + ((v - scale.min) / span) * plotW
        : padT + ((scale.max - v) / span) * plotH;
    // Pe slide pasul e cel din fișier; la procente, ca în PowerPoint, cel mai mic „frumos” care încape (până la 10).
    let ticks = scale.ticks;
    if (onSlide && (onSlide.majorUnit || percent || onSlide.format?.includes('%'))) {
      const room = Math.floor((horizontal ? plotW : plotH) / ((axisSize ?? 10) * (horizontal ? 4 : 2)));
      const most = Math.max(2, Math.min(10, room));
      const given = onSlide.majorUnit ? onSlide.majorUnit * (percent ? 100 : 1) : 0;
      const power = 10 ** Math.floor(Math.log10(span / most || 1));
      const step = given > 0 && span / given <= 40 ? given : [1, 2, 2.5, 5, 10].map((m) => m * power).find((v) => span / v <= most + 1e-9)!;
      ticks = Array.from({ length: Math.floor(span / step + 1e-9) + 1 }, (_, i) => Math.round((scale.min + i * step) * 1e10) / 1e10);
    }
    const tickStep = ticks.length > 1 ? ticks[1] - ticks[0] : scale.step;
    const tickText = (t: number) =>
      !percent && onSlide?.format?.includes('%') ? valueText(t) : `${formatAxisTick(t, tickStep)}${percent ? '%' : ''}`;
    const zero = vPos(Math.min(scale.max, Math.max(scale.min, 0)));
    const slot = (horizontal ? plotH : plotW) / catCount;
    // La barele orizontale prima categorie stă jos, ca în Excel.
    const slotStart = (ci: number) =>
      horizontal ? padT + plotH - (ci + 1) * slot : padL + ci * slot;
    const xOf = (ci: number) => {
      if (xScale) return padL + (((xValues[ci] ?? 0) - xScale.min) / (xScale.max - xScale.min)) * plotW;
      return catCount === 1 ? padL + plotW / 2 : padL + (ci / (catCount - 1)) * plotW;
    };
    const pointGap = catCount === 1 ? plotW : plotW / (catCount - 1);
    const labelEvery = upright ? 1 : Math.max(1, Math.ceil(14 / (kind === 'bar' ? slot : pointGap)));

    const valueLabel = (key: string, x: number, y: number, v: number, inside = false, anchor = 'middle') => (
      <text
        key={key}
        data-chart-value=""
        x={x}
        y={y}
        textAnchor={anchor as 'middle' | 'start' | 'end'}
        fontSize={onSlide?.labelSize ?? '9.5'}
        className={inside ? undefined : LABEL_TEXT}
        fill={inside ? (onSlide?.label ?? '#ffffff') : undefined}
        style={!inside && onSlide ? { fill: onSlide.label ?? onSlide.text } : undefined}
      >
        {valueText(v)}
      </text>
    );

    const gridInk = onSlide?.gridColor ? { stroke: onSlide.gridColor } : undefined;
    const grid = ticks.map((t, ti) => {
      const p = vPos(t);
      const lines = onSlide?.grid !== false;
      return horizontal ? (
        <g key={`vt-${ti}`}>
          {lines && <line x1={p} y1={padT} x2={p} y2={padT + plotH} className={GRID} style={gridInk} strokeWidth={1} />}
          <text data-chart-tick="" x={p} y={padT + plotH + 14} textAnchor="middle" fontSize={axisSize ?? '10'} className={TICK_TEXT} style={ink}>
            {tickText(t)}
          </text>
        </g>
      ) : (
        <g key={`vt-${ti}`}>
          {lines && <line x1={padL} y1={p} x2={padL + plotW} y2={p} className={GRID} style={gridInk} strokeWidth={1} />}
          <text data-chart-tick="" x={padL - 6} y={p + 3.5} textAnchor="end" fontSize={axisSize ?? '10'} className={TICK_TEXT} style={ink}>
            {tickText(t)}
          </text>
        </g>
      );
    });

    const categoryLabels = categories.map((cat, ci) => {
      if (ci % labelEvery !== 0) return null;
      if (horizontal) {
        return (
          <text key={`cat-${ci}`} x={padL - 6} y={slotStart(ci) + slot / 2 + 3.5} textAnchor="end" fontSize={axisSize ?? '10.5'} className={LABEL_TEXT} style={ink}>
            <title>{cat}</title>
            {truncateLabel(cat, Math.max(4, Math.floor((padL - 10) / (axisSize ? axisSize * 0.5 : 6.2))))}
          </text>
        );
      }
      const x = kind === 'bar' ? slotStart(ci) + slot / 2 : xOf(ci);
      const y = padT + plotH + (rotate ? 12 : Math.max(16, lineH + 4));
      return (
        <text
          key={`cat-${ci}`}
          x={x}
          y={y}
          textAnchor={rotate ? 'end' : 'middle'}
          transform={rotate ? `rotate(-35 ${x} ${y})` : undefined}
          fontSize={axisSize ?? '10.5'}
          className={LABEL_TEXT}
          style={ink}
        >
          <title>{cat}</title>
          {rotate
            ? // Eticheta înclinată nu trece de marginea din stânga.
              truncateLabel(cat, Math.min(18, Math.floor(x / 5)))
            : wrapped?.[ci]?.map((line, li) => (
                <tspan key={li} x={x} dy={li === 0 ? 0 : lineH}>
                  {li === 0 ? line : ` ${line}`}
                </tspan>
              ))}
        </text>
      );
    });

    const bars = () => {
      const lanes = stacking ? 1 : serCount;
      // Pe slide, lățimea barelor urmează golul și suprapunerea din fișier.
      const fileW =
        onSlide?.gapWidth !== undefined
          ? slot / (lanes - ((lanes - 1) * (onSlide.overlap ?? 0)) / 100 + onSlide.gapWidth / 100)
          : null;
      const groupW = fileW
        ? fileW * (lanes - ((lanes - 1) * (onSlide?.overlap ?? 0)) / 100)
        : Math.max(12, Math.min(slot * 0.78, lanes * 42));
      const gap = fileW ? (-fileW * (onSlide?.overlap ?? 0)) / 100 : lanes > 1 && groupW / lanes > 8 ? 3 : 0;
      const barW = fileW ?? Math.max(1, (groupW - gap * (lanes - 1)) / lanes);
      return categories.map((cat, ci) => (
        <g key={`bars-${ci}`}>
          {series.map((s, si) => {
            const seg = segments?.[si][ci];
            const val = segments ? (seg?.value ?? null) : s.values[ci];
            if (val === null || val === undefined) return null;
            const a = seg ? vPos(seg.from) : zero;
            const b = seg ? vPos(seg.to) : vPos(val);
            const start = Math.min(a, b);
            const len = Math.max(seg ? 0 : 2, Math.abs(b - a));
            const lane = stacking ? 0 : si;
            // Seriile alăturate urmează ordinea categoriilor (de jos în sus la bare).
            const offset = (slot - groupW) / 2 + (horizontal ? lanes - 1 - lane : lane) * (barW + gap);
            const x = horizontal ? start : slotStart(ci) + offset;
            const y = horizontal ? slotStart(ci) + offset : start;
            const w = horizontal ? len : barW;
            const h = horizontal ? barW : len;
            let label: React.ReactNode = null;
            if (showValues) {
              if (stacking) {
                if ((horizontal ? w : h) >= 11) label = valueLabel('v', x + w / 2, y + h / 2 + 3.5, val, true);
              } else if (horizontal) {
                label = valueLabel('v', val >= 0 ? x + w + 3 : x - 3, y + h / 2 + 3.5, val, false, val >= 0 ? 'start' : 'end');
              } else {
                label = valueLabel('v', x + w / 2, val >= 0 ? Math.max(12, y - 4) : Math.min(padT + plotH - 2, y + h + 11), val);
              }
            }
            return (
              <g key={`bar-${si}`}>
                <rect x={x} y={y} width={w} height={h} rx={stacking || onSlide ? 0 : 2} fill={barFill(si)} style={barShadow(si)}>
                  <title>{`${cat} — ${s.name}: ${formatChartNumber(val)}`}</title>
                </rect>
                {label}
              </g>
            );
          })}
        </g>
      ));
    };

    const areas = () =>
      plotted.map((s, si) => {
        const bounds = categories.map((_, ci) => {
          const seg = segments?.[si][ci];
          // La 100% cu total zero nu există segment: aria coboară la zero.
          if (segments) return seg ? { from: seg.from, to: seg.to } : { from: 0, to: 0 };
          return { from: 0, to: s.values[ci] as number };
        });
        const top = bounds.map((b, ci) => `${xOf(ci)},${vPos(b.to)}`);
        const bottom = bounds.map((b, ci) => `${xOf(ci)},${vPos(b.from)}`).reverse();
        return (
          <g key={`area-${si}`}>
            <polygon
              points={[...top, ...bottom].join(' ')}
              fill={seriesColor(si)}
              fillOpacity={stacking ? 0.85 : 0.55}
              stroke={seriesColor(si)}
              strokeWidth={catCount === 1 ? 6 : 1.5}
            >
              <title>{s.name}</title>
            </polygon>
            {showValues &&
              bounds.map((b, ci) =>
                valueLabel(
                  `v-${ci}`,
                  xOf(ci),
                  stacking ? (vPos(b.from) + vPos(b.to)) / 2 + 3.5 : Math.max(12, vPos(b.to) - 6),
                  s.values[ci] as number,
                  Boolean(stacking),
                ),
              )}
          </g>
        );
      });

    const points = () =>
      series.map((s, si) => {
        const color = seriesColor(si);
        // O celulă goală întrerupe linia.
        const runs: { ci: number; x: number; y: number; val: number }[][] = [[]];
        for (let ci = 0; ci < catCount; ci++) {
          const v = s.values[ci] ?? (options.blanksAs === 'zero' ? 0 : null);
          if (v === null || (scatter && xValues[ci] === null)) {
            // „span” = linia trece peste celula goală.
            if (!scatter && options.blanksAs !== 'span' && runs[runs.length - 1].length > 0) runs.push([]);
            continue;
          }
          runs[runs.length - 1].push({ ci, x: xOf(ci), y: vPos(v), val: v });
        }
        return (
          <g key={`ser-${si}`}>
            {!scatter &&
              runs.map((run, ri) =>
                run.length > 1 ? (
                  <polyline
                    key={`run-${ri}`}
                    fill="none"
                    stroke={color}
                    strokeWidth={2.5}
                    points={run.map((p) => `${p.x},${p.y}`).join(' ')}
                  />
                ) : null,
              )}
            {runs.flat().map((p) => (
              <g key={`pt-${p.ci}`}>
                <circle cx={p.x} cy={p.y} r={4} fill={color} className={GAP_STROKE} strokeWidth={1.5}>
                  <title>{`${categories[p.ci]} — ${s.name}: ${formatChartNumber(p.val)}`}</title>
                </circle>
                {showValues && valueLabel('v', p.x, Math.max(12, p.y - 8), p.val)}
              </g>
            ))}
          </g>
        );
      });

    return (
      <>
        <defs>
          {series.map((_, i) => {
            const paint = shapeOf(i)?.paint;
            if (paint?.type !== 'gradient') return null;
            const rad = (paint.angle * Math.PI) / 180;
            return (
              <linearGradient key={i} id={`${paintId}-${i}`} x1={0.5 - Math.cos(rad) / 2} y1={0.5 - Math.sin(rad) / 2} x2={0.5 + Math.cos(rad) / 2} y2={0.5 + Math.sin(rad) / 2}>
                {paint.stops.map((stop, k) => (
                  <stop key={k} offset={stop.pos} stopColor={stop.color} />
                ))}
              </linearGradient>
            );
          })}
        </defs>
        {grid}
        {(horizontal ? onSlide?.catAxisLine : onSlide?.valAxisLine) !== false && (
          <line x1={horizontal ? zero : padL} y1={padT} x2={horizontal ? zero : padL} y2={padT + plotH} className={AXIS} strokeWidth={1} />
        )}
        {(horizontal ? onSlide?.valAxisLine : onSlide?.catAxisLine) !== false && <line
          x1={padL}
          y1={horizontal ? padT + plotH : zero}
          x2={padL + plotW}
          y2={horizontal ? padT + plotH : zero}
          className={AXIS}
          strokeWidth={1}
        />}
        {kind === 'bar' && bars()}
        {kind === 'area' && areas()}
        {(kind === 'line' || kind === 'scatter') && points()}
        {xScale
          ? xScale.ticks.map((t, ti) => (
              <text
                key={`xt-${ti}`}
                data-chart-xtick=""
                x={padL + ((t - xScale.min) / (xScale.max - xScale.min)) * plotW}
                y={padT + plotH + 16}
                textAnchor="middle"
                fontSize="10"
                className={TICK_TEXT}
                style={ink}
              >
                {formatAxisTick(t, xScale.step)}
              </text>
            ))
          : categoryLabels}
      </>
    );
  };

  return (
    <div className={`w-full h-full flex flex-col items-center min-h-0 ${className ?? ''}`}>
      {shownTitle && (
        <div
          data-testid="pf-chart-title"
          className="text-xs font-semibold text-ink truncate max-w-full px-2 pt-1 pb-0.5 text-center shrink-0"
          style={
            onSlide
              ? {
                  color: onSlide.title ?? onSlide.text,
                  ...(onSlide.titleBold !== undefined ? { fontWeight: onSlide.titleBold ? 700 : 400 } : {}),
                  ...(onSlide.titleSize ? { fontSize: onSlide.titleSize, lineHeight: 1.25, whiteSpace: 'normal' } : {}),
                }
              : undefined
          }
          title={shownTitle}
        >
          {shownTitle}
        </div>
      )}
      {htmlLegend('top')}
      <div className="w-full flex-1 min-h-0 flex">
        {htmlLegend('left')}
        <svg
          data-testid={svgTestId}
          viewBox={`0 0 ${W} ${H}`}
          className={`flex-1 min-w-0 h-full${onSlide ? '' : ' bg-white dark:bg-slate-900 rounded'}`}
        >
          {round ? renderRound() : renderCartesian()}
        </svg>
        {htmlLegend('right')}
      </div>
      {htmlLegend('bottom')}
    </div>
  );
};
