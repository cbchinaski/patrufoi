/**
 * Ce se pierde din graficele unui .xlsx la salvare. Regulile de păstrare sunt cele din
 * `native/patrufoi-core/src/xlsx_charts.rs`; ca și acolo, se compară numele fără prefix.
 */

export interface XmlNode {
  name: string;
  attrs: string;
  text: string;
  children: XmlNode[];
}

export function parseXml(xml: string): XmlNode {
  const root: XmlNode = { name: '', attrs: '', text: '', children: [] };
  const stack = [root];
  const tokens = /<!--[\s\S]*?-->|<[?!][^>]*>|<(\/?)([^\s/>]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>|([^<]+)/g;
  for (const [, closing, tag, attrs, selfClosing, text] of xml.matchAll(tokens)) {
    const top = stack[stack.length - 1];
    if (text !== undefined) top.text += text.trim();
    else if (tag === undefined) continue;
    else if (closing) {
      if (stack.length > 1) stack.pop();
    } else {
      const node = { name: tag.slice(tag.indexOf(':') + 1), attrs: attrs ?? '', text: '', children: [] };
      top.children.push(node);
      if (!selfClosing) stack.push(node);
    }
  }
  return root;
}

export const all = (node: XmlNode, name: string): XmlNode[] =>
  node.children.flatMap((c) => [...(c.name === name ? [c] : []), ...all(c, name)]);
export const child = (node: XmlNode | undefined, name: string) => node?.children.find((c) => c.name === name);
export const val = (node: XmlNode | undefined): string | undefined =>
  node?.attrs.match(/(?:^|\s)val\s*=\s*(["'])(.*?)\1/)?.[2];
/** Un element boolean fără `val` înseamnă „da”. */
export const isOn = (node: XmlNode | undefined): boolean =>
  node !== undefined && ['1', 'true', undefined].includes(val(node));

const KEPT = ['barChart', 'lineChart', 'pieChart', 'areaChart', 'doughnutChart', 'scatterChart'];
const PLOT_TYPES = [
  ...KEPT,
  'bar3DChart',
  'line3DChart',
  'pie3DChart',
  'area3DChart',
  'radarChart',
  'surfaceChart',
  'surface3DChart',
  'bubbleChart',
  'stockChart',
  'ofPieChart',
];

/** Intervalul de valori citibil: celule (`Foaie!$B$2:$B$4`), nu numere scrise direct sau nume definite. */
function hasCellRef(holder: XmlNode | undefined): boolean {
  if (!holder) return false;
  return all(holder, 'f').some((f) => {
    const cells = f.text.slice(f.text.lastIndexOf('!') + 1).replace(/[$=]/g, '');
    return /^[A-Z]+0*[1-9]\d*(:[A-Z]+0*[1-9]\d*)?$/i.test(cells);
  });
}

function keeps(doc: XmlNode): boolean {
  const types = PLOT_TYPES.flatMap((name) => all(doc, name));
  if (types.length !== 1 || !KEPT.includes(types[0].name)) return false;
  const [type] = types;
  const series = all(type, 'ser');
  if (series.some((s) => !hasCellRef(child(s, 'val') ?? child(s, 'yVal')))) return false;
  if (type.name === 'lineChart') {
    return !['stacked', 'percentStacked'].includes(val(child(type, 'grouping')) ?? '');
  }
  if (type.name === 'scatterChart') {
    // Punctele unite prin linii nu au echivalent, nici X diferit de la o serie la alta.
    const lines =
      val(child(type, 'scatterStyle')) !== 'marker' &&
      series.some((s) => !child(child(child(s, 'spPr'), 'ln'), 'noFill'));
    const xs = series.map((s) => all(child(s, 'xVal') ?? s, 'f').map((f) => f.text).join());
    const sameX = series.every((s, i) => (child(s, 'xVal') ? xs[i] : '') === (child(series[0], 'xVal') ? xs[0] : ''));
    return !lines && sameX;
  }
  return true;
}

/** Ce se pierde dintr-un grafic care altfel se păstrează. */
export function lostDetails(doc: XmlNode): string[] {
  const out: string[] = [];
  const series = all(doc, 'ser');
  const colors = ['srgbClr', 'prstClr', 'scrgbClr', 'hslClr'];
  if (series.some((s) => colors.some((name) => all(s, name).length > 0))) out.push('culorile alese manual');
  const axes = ['catAx', 'valAx', 'dateAx', 'serAx'].flatMap((name) => all(doc, name));
  if (axes.some((axis) => child(axis, 'title'))) out.push('titlurile axelor');
  if (all(doc, 'trendline').length > 0) out.push('liniile de tendință');
  if (all(doc, 'errBars').length > 0) out.push('barele de eroare');
  const labels = all(doc, 'dLbls').flatMap((l) => [l, ...all(l, 'dLbl')]);
  const anyOn = (name: string) => labels.some((l) => isOn(child(l, name)));
  if (anyOn('showPercent')) out.push('etichetele cu procente');
  if (anyOn('showCatName') || anyOn('showSerName')) out.push('etichetele cu nume');

  const groupOn = PLOT_TYPES.flatMap((name) => all(doc, name)).some((t) =>
    isOn(child(child(t, 'dLbls'), 'showVal')),
  );
  const seriesOn = series.map((s) => {
    const own = child(s, 'dLbls');
    return own ? isOn(child(own, 'showVal')) : groupOn;
  });
  const somePoints = series.some((s, i) =>
    all(s, 'dLbl').some((l) => (isOn(child(l, 'delete')) ? seriesOn[i] : isOn(child(l, 'showVal')) !== seriesOn[i])),
  );
  if (somePoints || new Set(seriesOn).size > 1) out.push('etichetele puse doar pe unele valori');
  return out;
}

/** Câte grafice se pierd cu totul și ce detalii pierd cele păstrate (fiecare o singură dată). */
export function chartLosses(xmlParts: string[]): { lost: number; details: string[] } {
  const docs = xmlParts.map(parseXml);
  const kept = docs.filter(keeps);
  return { lost: docs.length - kept.length, details: [...new Set(kept.flatMap(lostDetails))] };
}
