/**
 * Graficul unui document, desenat ca imagine SVG din valorile salvate în `word/charts/…xml`.
 * Nu se execută nimic și nu se citește foaia de date. Întoarce `null` când desenul n-ar fi fidel:
 * atunci rămâne chenarul cu explicația.
 */
import { drawClassic } from './docx-chart-draw';
import { drawExtended } from './docx-chart-ex';
import { chartStyle, kid, nameOf, svgDataUrl, type ChartStyle } from './docx-chart-kit';
import { readClassic } from './docx-chart-read';
import { els, parseXml } from './xml-tree';

export { chartStyle, type ChartStyle };

export function chartImage(xml: string, width: number, height: number, style: ChartStyle): string | null {
  try {
    const root = els(parseXml(xml))[0];
    if (!root || nameOf(root) !== 'chartSpace') return null;
    const w = Math.max(60, Math.round(width));
    const h = Math.max(40, Math.round(height));
    let body: string | null;
    if (kid(root, 'chartData')) body = drawExtended(root, w, h, style);
    else {
      const chart = readClassic(root, style);
      body = chart ? drawClassic(chart, w, h, style) : null;
    }
    return body === null || /NaN|Infinity/.test(body) ? null : svgDataUrl(w, h, style, body);
  } catch {
    return null;
  }
}
