import { describe, expect, it } from 'vitest';
import { chartImage, chartStyle } from '../../src/main/docx-chart';

const style = chartStyle(undefined, 'ro-RO');
/** `uri` poate fi și base64. */
const draw = (xml: string) => {
  const uri = chartImage(xml, 576, 336, style);
  if (uri === null) return null;
  const data = uri.slice(uri.indexOf(',') + 1);
  return /;base64,/.test(uri) ? Buffer.from(data, 'base64').toString('utf8') : decodeURIComponent(data);
};
const read = draw;
const all = (s: string, re: RegExp) => [...s.matchAll(re)].map((m) => m[1]);

const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const cache = (tag: string, values: (string | number)[], type: 'num' | 'str') =>
  `<c:${tag}><c:${type}Ref><c:f>A</c:f><c:${type}Cache><c:ptCount val="${values.length}"/>${values
    .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
    .join('')}</c:${type}Cache></c:${type}Ref></c:${tag}>`;
const ser = (i: number, values: number[], extra = '', cats: (string | number)[] = ['a', 'b', 'c'], xy = false) =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i}</c:v></c:tx>${extra}${cache(xy ? 'xVal' : 'cat', cats, xy ? 'num' : 'str')}${cache(xy ? 'yVal' : 'val', values, 'num')}</c:ser>`;
const axes = (scaling = '') =>
  `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>` +
  `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/>${scaling}</c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>`;
const chart = (plot: string, extra = '') => `<c:chartSpace ${C}><c:chart>${extra}<c:plotArea>${plot}</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
const xyAxes = axes().replace('<c:catAx>', '<c:valAx>').replace('</c:catAx>', '</c:valAx>');
const group = (tag: string, inner: string, ax = true) => `<c:${tag}>${inner}${ax ? '<c:axId val="1"/><c:axId val="2"/>' : ''}</c:${tag}>`;

describe('grafice .docx: valorile și ordinea lor în desen', () => {
  const two = ser(0, [4, -2, 3]) + ser(1, [1, 5, 2]);

  for (const [name, dir, grouping] of [['coloane', 'col', 'clustered'], ['bare', 'bar', 'clustered'], ['coloane stivuite', 'col', 'stacked'], ['100%', 'col', 'percentStacked']]) {
    it(name, () => {
      const out = read(chart(group('barChart', `<c:barDir val="${dir}"/><c:grouping val="${grouping}"/>${two}`) + axes()))!;
      const bars = [...out.matchAll(/data-series="(\d)" data-cat="(\d)" data-v="([^"]+)"/g)].map((m) => `${m[1]}:${m[2]}:${m[3]}`);
      expect(bars.sort()).toEqual(['0:0:4', '0:1:-2', '0:2:3', '1:0:1', '1:1:5', '1:2:2']);
    });
  }

  for (const tag of ['lineChart', 'areaChart', 'radarChart']) {
    it(tag, () => {
      const out = read(chart(group(tag, two) + axes()))!;
      expect(all(out, /data-series="\d" data-v="([^"]+)"/g)).toEqual(['4 -2 3', '1 5 2']);
    });
  }

  it('plăcintă și inel: feliile în ordinea categoriilor', () => {
    for (const tag of ['pieChart', 'doughnutChart']) {
      const out = read(chart(group(tag, ser(0, [3, 1, 6]), false)))!;
      expect(all(out, /data-slice="\d+" data-ring="0" data-v="([^"]+)"/g)).toEqual(['3', '1', '6']);
    }
  });

  it('dispersie: punctele după valori', () => {
    const out = read(chart(group('scatterChart', `<c:scatterStyle val="lineMarker"/>${ser(0, [2, 9, 4], '', [1, 2, 5], true)}`) + xyAxes))!;
    expect(all(out, /data-point="0" data-cat="\d" data-v="([^"]+)"/g)).toEqual(['2', '9', '4']);
  });

  it('combinație bară + linie și grafic bursier', () => {
    const combo = read(chart(group('barChart', `<c:barDir val="col"/>${ser(0, [1, 2, 3])}`) + group('lineChart', ser(1, [3, 2, 1])) + axes()))!;
    expect(all(combo, /data-series="0" data-cat="\d" data-v="([^"]+)"/g)).toEqual(['1', '2', '3']);
    expect(all(combo, /data-series="1" data-v="([^"]+)"/g)).toEqual(['3 2 1']);
    const stock = read(chart(group('stockChart', ser(0, [9, 8, 7]) + ser(1, [1, 2, 3]) + ser(2, [5, 6, 4]) + '<c:hiLowLines/>') + axes()))!;
    expect(all(stock, /data-hilow="\d" data-v="([^"]+)"/g)).toEqual(['1 9', '2 8', '3 7']);
  });

  it('limitele axei din fișier și titlul', () => {
    const title = '<c:title><c:tx><c:rich><a:p><a:r><a:t>Vânzări &lt;2026&gt;</a:t></a:r></a:p></c:rich></c:tx></c:title>';
    const out = read(chart(group('barChart', `<c:barDir val="col"/>${two}`) + axes('<c:max val="20"/><c:min val="-10"/>'), title))!;
    expect(out).toContain('Vânzări &lt;2026&gt;');
    const ticks = all(out, /data-tick="[^"]*"[^>]*>([^<]*)</g);
    expect(ticks[0]).toBe('-10');
    expect(ticks[ticks.length - 1]).toBe('20');
  });

  it('ce n-ar ieși fidel nu se desenează', () => {
    const bars = `<c:barDir val="col"/>${two}`;
    expect(read(chart(group('surfaceChart', two) + axes()))).toBeNull();
    expect(read(chart(group('bubbleChart', two) + axes()))).toBeNull();
    expect(read(chart(group('barChart', bars) + axes('<c:logBase val="10"/>')))).toBeNull();
    expect(read(chart(group('barChart', `<c:barDir val="col"/>${ser(0, [1, 2, 3], '<c:trendline><c:trendlineType val="linear"/></c:trendline>')}`) + axes()))).toBeNull();
    expect(read('<c:chartSpace')).toBeNull();
  });
});

const dim = (type: 'str' | 'num', values: (string | number)[], name = type === 'str' ? 'cat' : 'val') =>
  `<cx:${type}Dim type="${name}"><cx:lvl ptCount="${values.length}">${values.map((v, i) => `<cx:pt idx="${i}">${v}</cx:pt>`).join('')}</cx:lvl></cx:${type}Dim>`;
const extended = (layout: string, data: string, layoutPr = '') =>
  `<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cx:chartData><cx:data id="0">${data}</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="${layout}"><cx:dataId val="0"/>${layoutPr}</cx:series></cx:plotAreaRegion><cx:axis id="0"><cx:catScaling/></cx:axis><cx:axis id="1"><cx:valScaling/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>`;

describe('grafice noi (cx:)', () => {
  const data = dim('str', ['x', 'y', 'z']) + dim('num', [10, -4, 6]);

  it('cascadă și pâlnie: valorile în ordine', () => {
    const water = read(extended('waterfall', data))!;
    expect(all(water, /data-bar="\d" data-v="([^"]+)"/g)).toEqual(['0 10', '10 6', '6 12']);
    const funnel = read(extended('funnel', dim('str', ['x', 'y', 'z']) + dim('num', [9, 5, 2])))!;
    expect(all(funnel, /data-bar="\d" data-v="([^"]+)"/g)).toEqual(['9', '5', '2']);
  });

  it('histogramă cu lățime fixă', () => {
    const out = read(extended('clusteredColumn', dim('num', [1, 2, 3, 11, 12, 25]), '<cx:layoutPr><cx:binning intervalClosed="r"><cx:binSize val="10"/></cx:binning></cx:layoutPr>'))!;
    expect(all(out, /data-bar="\d" data-v="([^"]+)"/g)).toEqual(['4', '1', '1']);
  });

  it('pareto și harta rămân nedesenate', () => {
    expect(read(extended('paretoLine', data))).toBeNull();
    expect(read(extended('regionMap', data))).toBeNull();
  });
});
