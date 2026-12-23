/**
 * Graficele unei prezentări: citirea din `ppt/charts/chartN.xml` (valorile salvate în fișier) și
 * scrierea ca grafic PowerPoint.
 */
import type PptxGenJS from 'pptxgenjs';
import type { SheetChartKind, SlideChartBox, SlideChartData, SlideChartSeries, SlideChartShape } from '../shared/types';
import { all, child, isOn, parseXml, val, type XmlNode } from './ooxml-chart-losses';
import { readChartShape, type ArtContext } from './pptx-art';
import { resolveColor, type PptxStyleContext } from './pptx-style';

const KINDS: Record<string, SheetChartKind> = {
  barChart: 'bar',
  lineChart: 'line',
  areaChart: 'area',
  pieChart: 'pie',
  doughnutChart: 'doughnut',
  scatterChart: 'scatter',
};

const decode = (raw: string): string =>
  raw.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_m, e: string) => {
    if (e.startsWith('#')) return String.fromCodePoint(Number(e.startsWith('#x') ? `0${e.slice(1)}` : e.slice(1)));
    return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e as 'amp'];
  });

/** Punctele dintr-o memorie de valori (`numCache`, `strRef`…), așezate după `idx`. */
function points(holder: XmlNode | undefined): { values: (string | undefined)[]; format?: string } | null {
  if (!holder) return null;
  const cache = ['numCache', 'strCache', 'numLit', 'strLit', 'lvl'].flatMap((name) => all(holder, name))[0];
  if (!cache) return null;
  const pts = all(cache, 'pt').map((pt) => ({
    idx: Number(pt.attrs.match(/\bidx="(\d+)"/)?.[1] ?? 0),
    text: decode(child(pt, 'v')?.text ?? ''),
  }));
  const counted = Number(val(child(cache, 'ptCount')) ?? val(all(holder, 'ptCount')[0]) ?? 0);
  const length = Math.min(4000, Math.max(counted, ...pts.map((p) => p.idx + 1), 0));
  const values = Array.from<string | undefined>({ length });
  for (const p of pts) if (p.idx < length) values[p.idx] = p.text;
  const format = child(cache, 'formatCode')?.text;
  return { values, ...(format && format !== 'General' ? { format: decode(format) } : {}) };
}

const numbers = (values: (string | undefined)[]): (number | null)[] =>
  values.map((v) => (v === undefined || v === '' || !Number.isFinite(Number(v)) ? null : Number(v)));

/** Numărul de zi din Excel, ca dată. */
function excelDate(serial: string): string {
  const d = new Date(Math.round((Number(serial) - 25569) * 86400000));
  return `${String(d.getUTCDate()).padStart(2, '0')}.${String(d.getUTCMonth() + 1).padStart(2, '0')}.${d.getUTCFullYear()}`;
}

const without = (xml: string, ...names: string[]) =>
  names.reduce((s, n) => s.replace(new RegExp(`<c:${n}>[\\s\\S]*?</c:${n}>`, 'g'), ''), xml);

const colorIn = (xml: string | undefined, ctx: PptxStyleContext): string | undefined => {
  const fill = xml?.match(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/)?.[1];
  const hex = fill ? resolveColor(fill, ctx) : undefined;
  return hex ? `#${hex}` : undefined;
};

/** Mărimea (puncte) și culoarea textului dintr-un bloc (`txPr`, `title`). */
function textLook(xml: string | undefined, ctx: PptxStyleContext): { pt?: number; color?: string } {
  // Textul scris bate stilul implicit al paragrafului.
  const run = ['rPr', 'defRPr']
    .map((tag) => xml?.match(new RegExp(`<a:${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</a:${tag}>)`))?.[0])
    .find(Boolean);
  const sz = Number(run?.match(/\bsz="(\d+)"/)?.[1] ?? 0);
  const color = colorIn(run, ctx);
  return { ...(sz > 0 ? { pt: sz / 100 } : {}), ...(color ? { color } : {}) };
}

/** Umplerea și umbra unei serii, când sunt mai mult decât o culoare. */
function richShape(spPr: string | undefined, art: ArtContext | undefined): { shape?: SlideChartShape } {
  if (!spPr || !art || !/<a:(?:gradFill|blipFill|pattFill|outerShdw)\b/.test(spPr)) return {};
  return { shape: readChartShape(`<c:spPr>${spPr}</c:spPr>`, art) };
}

/** `c:spPr`-ul zonei graficului (după `c:chart`), când nu e albă ori goală. */
function areaShape(xml: string, art: ArtContext | undefined): { area?: SlideChartShape } {
  const spPr = xml.match(/<\/c:chart>\s*(<c:spPr>[\s\S]*?<\/c:spPr>)/)?.[1];
  if (!spPr || !art) return {};
  const area = readChartShape(spPr, art);
  const plain = !area.paint || (area.paint.type === 'solid' && /^#ffffff$/i.test(area.paint.color));
  return plain && !area.line && !area.shadow ? {} : { area };
}

/** Ce spun axele și legenda despre pas, linii, grilă și mărimea textului. */
function axisLook(xml: string, ctx: PptxStyleContext): Partial<SlideChartData> {
  const block = (name: string) => xml.match(new RegExp(`<c:${name}>[\\s\\S]*?</c:${name}>`))?.[0] ?? '';
  const valAx = block('valAx');
  const catAx = block('catAx');
  const hasLine = (axis: string) => {
    const ln = axis.replace(/<c:(majorGridlines|minorGridlines|title)>[\s\S]*?<\/c:\1>/g, '').match(/<c:spPr>[\s\S]*?<a:ln\b[^>]*?(?:\/>|>([\s\S]*?)<\/a:ln>)/)?.[1];
    return ln === undefined ? undefined : !/<a:noFill/.test(ln);
  };
  const major = Number(valAx.match(/<c:majorUnit val="([\d.eE+-]+)"/)?.[1] ?? 0);
  const grid = colorIn(valAx.match(/<c:majorGridlines>[\s\S]*?<\/c:majorGridlines>/)?.[0], ctx);
  const catLine = hasLine(catAx);
  const valLine = hasLine(valAx);
  const axisPt = textLook(catAx.replace(/<c:title>[\s\S]*?<\/c:title>/, ''), ctx).pt ?? textLook(valAx.replace(/<c:title>[\s\S]*?<\/c:title>/, ''), ctx).pt;
  const labelPt = textLook(xml.match(/<c:dLbls>[\s\S]*?<\/c:dLbls>/g)?.find((l) => /<c:showVal val="1"/.test(l)), ctx).pt;
  const layout = block('legend').match(/<c:layout>\s*<c:manualLayout>[\s\S]*?<\/c:manualLayout>\s*<\/c:layout>/)?.[0];
  const legendY = Number(layout?.match(/<c:y val="([\d.]+)"/)?.[1] ?? NaN);
  return {
    ...(major > 0 ? { majorUnit: major } : {}),
    ...(catLine !== undefined ? { catAxisLine: catLine } : {}),
    ...(valLine !== undefined ? { valAxisLine: valLine } : {}),
    ...(grid ? { gridColor: grid } : {}),
    ...(axisPt ? { axisPt } : {}),
    ...(labelPt ? { labelPt } : {}),
    ...(layout && Number.isFinite(legendY) ? { legendY, legendLayout: layout } : {}),
  };
}

/** Graficul, dacă îl putem desena și scrie la loc; altfel null. */
export function readSlideChart(
  xml: string,
  ctx: PptxStyleContext,
  art?: ArtContext,
): SlideChartData | null {
  const doc = parseXml(xml);
  const plot = all(doc, 'plotArea')[0];
  // Un singur tip de desen; 3D, radar, combinat, bursă etc. nu au corespondent.
  const types = plot?.children.filter((c) => c.name.endsWith('Chart')) ?? [];
  if (types.length !== 1) return null;
  const type = KINDS[types[0].name];
  if (!type) return null;
  const group = types[0];
  const grouping = val(child(group, 'grouping'));
  const stacked = grouping === 'stacked' || grouping === 'percentStacked' ? grouping : undefined;
  if (type === 'line' && stacked) return null;

  const serNodes = all(group, 'ser');
  const serXml = xml.match(/<c:ser>[\s\S]*?<\/c:ser>/g) ?? [];
  if (serNodes.length === 0 || serNodes.length !== serXml.length) return null;
  if (type === 'scatter') {
    const lines =
      val(child(group, 'scatterStyle')) !== 'marker' &&
      serNodes.some((s) => !child(child(child(s, 'spPr'), 'ln'), 'noFill'));
    const xs = serNodes.map((s) => JSON.stringify(points(child(s, 'xVal'))?.values ?? []));
    if (lines || new Set(xs).size > 1) return null;
  }

  const cat = child(serNodes[0], type === 'scatter' ? 'xVal' : 'cat');
  if (cat && all(cat, 'lvl').length > 1) return null;
  const catPoints = points(cat);
  const read = serNodes.map((s) => points(child(s, type === 'scatter' ? 'yVal' : 'val')));
  if (read.some((r) => !r)) return null;
  const count = Math.max(catPoints?.values.length ?? 0, ...read.map((r) => r!.values.length));
  if (count === 0) return null;
  const isDate = /[dy]/i.test(catPoints?.format?.replace(/"[^"]*"|\[[^\]]*\]/g, '') ?? '');
  const categories = Array.from({ length: count }, (_, i) => {
    const v = catPoints?.values[i];
    if (v === undefined) return catPoints ? '' : String(i + 1);
    return isDate && Number.isFinite(Number(v)) ? excelDate(v) : v;
  });

  const accent = (i: number) => `#${resolveColor(`<a:schemeClr val="accent${(i % 6) + 1}"/>`, ctx) ?? '4472c4'}`;
  const varied = isOn(child(group, 'varyColors'));
  const series: SlideChartSeries[] = serNodes.map((node, i) => {
    const own = without(serXml[i], 'dPt', 'dLbls', 'marker', 'trendline', 'errBars');
    const spPr = own.match(/<c:spPr>([\s\S]*?)<\/c:spPr>/)?.[1];
    const line = spPr?.match(/<a:ln\b[^>]*?(?<!\/)>[\s\S]*?<\/a:ln>/)?.[0];
    const color =
      type === 'line' || type === 'scatter'
        ? (colorIn(line, ctx) ?? colorIn(spPr, ctx))
        : colorIn(line ? spPr!.replace(line, '') : spPr, ctx);
    const tx = child(node, 'tx');
    const name = points(tx)?.values[0] ?? decode(child(tx, 'v')?.text ?? '');
    const values = numbers(read[i]!.values);
    while (values.length < count) values.push(null);

    let pointColors: string[] | undefined;
    const byPoint = type === 'pie' || type === 'doughnut' || (varied && serNodes.length === 1 && !color);
    const overrides = new Map<number, string>();
    for (const dPt of serXml[i].match(/<c:dPt>[\s\S]*?<\/c:dPt>/g) ?? []) {
      const c = colorIn(dPt.match(/<c:spPr>[\s\S]*?<\/c:spPr>/)?.[0], ctx);
      if (c) overrides.set(Number(dPt.match(/<c:idx val="(\d+)"/)?.[1] ?? -1), c);
    }
    if (byPoint || overrides.size > 0) {
      pointColors = categories.map((_, p) => overrides.get(p) ?? (byPoint ? accent(p) : (color ?? accent(i))));
    }
    return {
      name: name || `Seria ${i + 1}`,
      values,
      color: color ?? accent(i),
      ...(pointColors ? { pointColors } : {}),
      ...richShape(spPr, art),
    };
  });

  const chart = all(doc, 'chart')[0] ?? doc;
  const titleXml = without(xml, 'plotArea', 'legend').match(/<c:title>[\s\S]*?<\/c:title>/)?.[0];
  const typed = (titleXml?.match(/<a:p>[\s\S]*?<\/a:p>/g) ?? [])
    .map((p) => [...p.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => decode(m[1])).join(''))
    .join(' ')
    .trim();
  const title =
    titleXml && !isOn(child(chart, 'autoTitleDeleted')) ? typed || (series.length === 1 ? series[0].name : '') : '';

  const legendNode = child(chart, 'legend');
  const legendPos = val(child(legendNode, 'legendPos'));
  const legend = !legendNode
    ? 'none'
    : legendPos === 'b'
      ? 'bottom'
      : legendPos === 't'
        ? 'top'
        : legendPos === 'l'
          ? 'left'
          : 'right';
  const showValues = [group, ...serNodes].some((n) => isOn(child(child(n, 'dLbls'), 'showVal')));
  const blanks = val(child(chart, 'dispBlanksAs'));

  const labelsXml = xml.match(/<c:dLbls>[\s\S]*?<\/c:dLbls>/g)?.find((l) => /<c:showVal val="1"/.test(l));
  const format = labelsXml?.match(/<c:numFmt\b[^>]*\bformatCode="([^"]*)"/)?.[1];
  // Limitele axei puse de mână (ex. „procente până la 100%”, altfel PowerPoint urcă la 120%).
  const scaling = xml.match(/<c:valAx>[\s\S]*?<c:scaling>([\s\S]*?)<\/c:scaling>/)?.[1] ?? '';
  const limit = (name: 'max' | 'min') => scaling.match(new RegExp(`<c:${name} val="([-\\d.eE]+)"`))?.[1];
  const valMax = limit('max');
  const valMin = limit('min');
  const valueFormat = format && format !== 'General' ? decode(format) : read[0]!.format;
  // Textul comun al graficului stă în `txPr`-ul de pe `chartSpace`, în afara lui `c:chart`.
  const common = textLook(xml.replace(/<c:chart>[\s\S]*<\/c:chart>/, '').match(/<c:txPr>[\s\S]*?<\/c:txPr>/)?.[0], ctx);
  const axis = textLook(without(xml, 'title', 'dLbls').match(/<c:(?:catAx|valAx|legend)>[\s\S]*?<c:txPr>([\s\S]*?)<\/c:txPr>/)?.[1], ctx);
  const titleLook = textLook(titleXml, ctx);
  const labels = textLook(labelsXml, ctx);
  const tx1 = resolveColor('<a:schemeClr val="tx1"/>', ctx);
  const textColor = common.color ?? axis.color ?? (tx1 ? `#${tx1}` : undefined);
  const textPt = common.pt ?? axis.pt ?? labels.pt;

  const axisXml = (name: string) => xml.match(new RegExp(`<c:${name}>[\\s\\S]*?</c:${name}>`, 'g'))?.join('') ?? '';
  const gap = Number(val(child(group, 'gapWidth')) ?? NaN);
  const overlap = Number(val(child(group, 'overlap')) ?? NaN);
  const legendPt = textLook(xml.match(/<c:legend>[\s\S]*?<\/c:legend>/)?.[0], ctx).pt;
  const titleRun = titleXml?.match(/<a:(?:rPr|defRPr)\b[^>]*>/)?.[0] ?? '';

  return {
    type,
    ...(title ? { title } : {}),
    ...(type === 'bar' && val(child(group, 'barDir')) === 'bar' ? { barDir: 'bar' as const } : {}),
    ...((type === 'bar' || type === 'area') && stacked ? { grouping: stacked } : {}),
    legend,
    showValues,
    ...(blanks === 'zero' || blanks === 'span' ? { blanksAs: blanks } : {}),
    categories,
    series,
    ...(type === 'scatter' ? { xValues: numbers(categories.map((_, i) => catPoints?.values[i])) } : {}),
    ...(valueFormat ? { format: valueFormat } : {}),
    ...(valMax !== undefined ? { valMax: Number(valMax) } : {}),
    ...(valMin !== undefined ? { valMin: Number(valMin) } : {}),
    gridLines: axisXml('valAx').includes('<c:majorGridlines'),
    catGridLines: axisXml(type === 'scatter' ? 'valAx' : 'catAx').includes('<c:majorGridlines') && type !== 'scatter',
    ...(title ? { titleBold: !/\bb="0"/.test(titleRun) } : {}),
    ...(type === 'bar' && Number.isFinite(gap) ? { gapWidth: gap } : {}),
    ...(type === 'bar' && Number.isFinite(overlap) ? { overlap } : {}),
    ...(legendPt ? { legendPt } : {}),
    ...(titleLook.pt ? { titlePt: titleLook.pt } : {}),
    ...(titleLook.color ? { titleColor: titleLook.color } : {}),
    ...(textPt ? { textPt } : {}),
    ...(textColor ? { textColor } : {}),
    ...(labels.color ? { labelColor: labels.color } : {}),
    ...(art ? { ...axisLook(xml, ctx), ...areaShape(xml, art), font: xml.match(/<c:txPr>[\s\S]*?<a:latin typeface="([^"]+)"/)?.[1] ?? '+mn-lt' } : {}),
  };
}

/** Pune în XML-ul scris de pptxgenjs zona și seriile din fișier. `addMedia` face relația unei imagini. */
export async function restoreChartLook(
  xml: string,
  chart: SlideChartData,
  addMedia: (dataUrl: string) => Promise<string | null>,
): Promise<string> {
  const filled = async (shape: SlideChartShape): Promise<string> => {
    let out = shape.xml;
    for (let i = 0; i < (shape.media?.length ?? 0); i++) {
      const id = await addMedia(shape.media![i]);
      out = id ? out.replace(`r:embed="PFMEDIA${i}"`, `r:embed="${id}"`) : out.replace(/<a:blipFill\b[\s\S]*?<\/a:blipFill>/, '<a:noFill/>');
    }
    return out;
  };
  // pptxgenjs rotunjește colțurile și scrie textul în Arial; fișierul deschis avea altceva.
  let out = chart.font
    ? xml.replace('<c:roundedCorners val="1"/>', '<c:roundedCorners val="0"/>').replace(/<a:(latin|ea|cs) typeface="Arial"\/>/g, (_m, tag: string) => `<a:${tag} typeface="${tag === 'latin' ? chart.font : chart.font!.replace('lt', tag)}"/>`)
    : xml;
  if (chart.legendLayout) out = out.replace(/(<c:legend><c:legendPos [^>]*\/>)(?:<c:layout\/>|<c:layout>[\s\S]*?<\/c:layout>)?/, (_m, head: string) => `${head}${chart.legendLayout}`);
  const series = out.match(/<c:ser>[\s\S]*?<\/c:ser>/g) ?? [];
  for (let i = 0; i < series.length; i++) {
    const shape = chart.series[i]?.shape;
    if (!shape) continue;
    const node = await filled(shape);
    out = out.replace(series[i], () => series[i].replace(/<c:spPr>[\s\S]*?<\/c:spPr>/, () => node));
  }
  if (chart.area) {
    const node = await filled(chart.area);
    out = /<\/c:chart>\s*<c:spPr>/.test(out)
      ? out.replace(/(<\/c:chart>\s*)<c:spPr>[\s\S]*?<\/c:spPr>/, (_m, head: string) => `${head}${node}`)
      : out.replace('</c:chart>', () => `</c:chart>${node}`);
  }
  return out;
}

const bare = (color: string) => color.replace('#', '').toUpperCase();

export function addChartToSlide(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  box: SlideChartBox & { chart: SlideChartData },
  place: { x: number; y: number; w: number; h: number },
): void {
  const { chart } = box;
  const round = chart.type === 'pie' || chart.type === 'doughnut';
  const data =
    chart.type === 'scatter'
      ? [
          { name: 'X', values: (chart.xValues ?? chart.categories.map((_, i) => i + 1)) as number[] },
          ...chart.series.map((s) => ({ name: s.name, values: s.values as number[] })),
        ]
      : chart.series.map((s) => ({ name: s.name, labels: chart.categories, values: s.values as number[] }));
  const first = chart.series[0];
  // La o singură serie de coloane, câte o culoare pe punct doar dacă fișierul avea culori diferite.
  const colors = (
    round
      ? (first.pointColors ?? [])
      : chart.series.length === 1 && first.pointColors
        ? first.pointColors
        : chart.series.map((s) => s.color ?? '#4472c4')
  ).map(bare);
  const textSize = chart.textPt;
  const text = chart.textColor ? bare(chart.textColor) : undefined;
  const format = chart.format ?? 'General';
  const stacked = chart.grouping === 'stacked' || chart.grouping === 'percentStacked';
  const options: Record<string, unknown> = {
    ...place,
    ...(colors.length > 0 ? { chartColors: colors } : {}),
    ...(chart.type === 'bar' ? { barDir: chart.barDir === 'bar' ? 'bar' : 'col' } : {}),
    ...(chart.type === 'bar' || chart.type === 'area'
      ? { barGrouping: chart.grouping ?? (chart.type === 'bar' ? 'clustered' : 'standard') }
      : {}),
    ...(chart.type === 'bar' && (stacked || chart.overlap !== undefined)
      ? { barOverlapPct: stacked ? 100 : chart.overlap }
      : {}),
    ...(chart.gapWidth !== undefined ? { barGapWidthPct: chart.gapWidth } : {}),
    // pptxgenjs desenează grila valorilor dacă nu i se spune altfel.
    ...(chart.gridLines === false ? { valGridLine: { style: 'none' } } : {}),
    catGridLine: chart.catGridLines ? { style: 'solid', color: 'D9D9D9', size: 0.75 } : { style: 'none' },
    ...(chart.title ? { titleBold: chart.titleBold !== false } : {}),
    ...(chart.type === 'scatter' ? { lineSize: 0 } : {}),
    showLegend: chart.legend !== 'none',
    ...(chart.legend !== 'none' ? { legendPos: chart.legend[0] } : {}),
    showValue: chart.showValues,
    showTitle: Boolean(chart.title),
    ...(chart.title ? { title: chart.title } : {}),
    ...(chart.titlePt ? { titleFontSize: chart.titlePt } : {}),
    ...(chart.titleColor ? { titleColor: bare(chart.titleColor) } : {}),
    ...(chart.valMax !== undefined ? { valAxisMaxVal: chart.valMax } : {}),
    ...(chart.valMin !== undefined ? { valAxisMinVal: chart.valMin } : {}),
    ...(chart.majorUnit ? { valAxisMajorUnit: chart.majorUnit } : {}),
    ...(chart.gridColor && chart.gridLines !== false ? { valGridLine: { style: 'solid', color: bare(chart.gridColor), size: 0.75 } } : {}),
    ...(chart.catAxisLine === false ? { catAxisLineShow: false } : {}),
    ...(chart.valAxisLine === false ? { valAxisLineShow: false } : {}),
    dataLabelFormatCode: format,
    valAxisLabelFormatCode: chart.grouping === 'percentStacked' ? '0%' : format,
    ...(chart.labelColor || text ? { dataLabelColor: chart.labelColor ? bare(chart.labelColor) : text } : {}),
    ...(textSize
      ? { dataLabelFontSize: textSize, catAxisLabelFontSize: textSize, valAxisLabelFontSize: textSize, legendFontSize: textSize }
      : {}),
    ...(chart.axisPt ? { catAxisLabelFontSize: chart.axisPt, valAxisLabelFontSize: chart.axisPt } : {}),
    ...(chart.labelPt ? { dataLabelFontSize: chart.labelPt } : {}),
    ...(chart.legendPt ? { legendFontSize: chart.legendPt } : {}),
    ...(text ? { catAxisLabelColor: text, valAxisLabelColor: text, legendColor: text } : {}),
    ...(chart.blanksAs ? { displayBlanksAs: chart.blanksAs } : {}),
  };
  slide.addChart(pptx.ChartType[chart.type], data, options as PptxGenJS.IChartOpts);
}

/** pptxgenjs scrie un punct gol ca valoare vidă; PowerPoint cere să lipsească. */
export function cleanChartXml(xml: string): string {
  return xml.replace(/<c:pt idx="\d+">\s*<c:v(?:\/>|>\s*<\/c:v>)\s*<\/c:pt>/g, '');
}
