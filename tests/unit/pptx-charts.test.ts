import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideBox, SlideChartBox, SlideDeck, SlideShapeBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { listOoxmlLosses } from '../../src/main/ooxml-losses';
import { cleanChartXml, readSlideChart } from '../../src/main/pptx-chart';

const E = 9525;
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (items: [string, string, string][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const CTX = { theme: { colors: { accent1: '4f81bd', accent2: 'c0504d', accent3: '9bbb59', tx1: '000000' } }, clrMap: {} };

const cache = (tag: 'str' | 'num', values: (string | number | null)[], format = '') =>
  `<c:${tag}Ref><c:f>F!A1</c:f><c:${tag}Cache>${format ? `<c:formatCode>${format}</c:formatCode>` : ''}<c:ptCount val="${values.length}"/>${values
    .map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`))
    .join('')}</c:${tag}Cache></c:${tag}Ref>`;
const ser = (name: string, values: (number | null)[], spPr = '', extra = '', cats = ['Unu', 'Doi &amp; trei', 'Patru']) =>
  `<c:ser><c:idx val="0"/><c:tx>${cache('str', [name])}</c:tx>${spPr}${extra}<c:cat>${cache('str', cats)}</c:cat><c:val>${cache('num', values, 'General')}</c:val></c:ser>`;
const chartXml = (plot: string, title = '', legend = '<c:legend><c:legendPos val="b"/></c:legend>') =>
  `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${NS}><c:chart>${title}<c:plotArea>${plot}</c:plotArea>${legend}<c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
const BAR = chartXml(
  `<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/>${ser(
    'Femei',
    [0.25, null, 0.5],
    '<c:spPr><a:solidFill><a:srgbClr val="004990"/></a:solidFill></c:spPr>',
  )}${ser('Bărbați', [0.75, 1, 0.5])}<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:showVal val="1"/></c:dLbls></c:barChart><c:valAx><c:scaling><c:max val="1"/></c:scaling></c:valAx>`,
  '<c:title><c:tx><c:rich><a:p><a:pPr><a:defRPr sz="2200"/></a:pPr><a:r><a:t>Tip </a:t></a:r><a:r><a:t>instituție:</a:t></a:r></a:p></c:rich></c:tx></c:title><c:autoTitleDeleted val="0"/>',
);
const RADAR = chartXml(`<c:radarChart>${ser('R', [1, 2, 3])}</c:radarChart>`);

const frame = (id: number, x: number, uri: string, inner: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="F${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${x * E}" y="${100 * E}"/><a:ext cx="${400 * E}" cy="${300 * E}"/></p:xfrm><a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></p:graphicFrame>`;
const chartRef = (id: string) => `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${id}"/>`;
const DSP =
  '<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/>' +
  `<dsp:sp><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="${10 * E}" y="${20 * E}"/><a:ext cx="${40 * E}" cy="${200 * E}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr vert="vert270"/><a:lstStyle/><a:p><a:r><a:t>Vertical</a:t></a:r></a:p></dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>`;

async function deckFile(dir: string): Promise<string> {
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels([['rId1', 'slide', 'slides/slide1.xml']]));
  const CHART_URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${NS}><p:cSld><p:spTree>${frame(2, 0, CHART_URI, chartRef('rId2'))}${frame(3, 400, CHART_URI, chartRef('rId3'))}${frame(
      4,
      800,
      'http://schemas.openxmlformats.org/drawingml/2006/diagram',
      '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId4"/>',
    )}</p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    rels([
      ['rId2', 'chart', '../charts/chart1.xml'],
      ['rId3', 'chart', '../charts/chart2.xml'],
      ['rId4', 'diagramData', '../diagrams/data1.xml'],
      ['rId5', 'diagramDrawing', '../diagrams/drawing1.xml'],
    ]),
  );
  zip.file('ppt/charts/chart1.xml', BAR);
  zip.file('ppt/charts/chart2.xml', RADAR);
  zip.file(
    'ppt/diagrams/data1.xml',
    '<dgm:dataModel xmlns:dgm="d" xmlns:dsp="s"><dsp:dataModelExt relId="rId5"/></dgm:dataModel>',
  );
  zip.file('ppt/diagrams/drawing1.xml', DSP);
  const file = path.join(dir, 'grafice.pptx');
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return file;
}

describe('pptx: grafice și diagrame SmartArt', () => {
  let dir = '';
  let source = '';
  let saved = '';
  let deck: SlideDeck;
  let again: SlideDeck;

  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-charts-'));
    source = await deckFile(dir);
    deck = (await importPptxToDeck(source)).deck;
    saved = path.join(dir, 'salvat.pptx');
    await exportSlidesToPptx(saved, deck);
    again = (await importPptxToDeck(saved)).deck;
  });

  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  const charts = (d: SlideDeck) => d.slides[0].boxes.filter((b): b is SlideChartBox => b.kind === 'chart');

  it('citește tipul, gruparea, seriile, culorile, titlul și limita axei', () => {
    const chart = charts(deck)[0].chart!;
    expect(chart).toMatchObject({
      type: 'bar',
      barDir: 'bar',
      grouping: 'stacked',
      legend: 'bottom',
      showValues: true,
      format: '0%',
      valMax: 1,
      title: 'Tip instituție:',
      titlePt: 22,
      categories: ['Unu', 'Doi & trei', 'Patru'],
    });
    expect(chart.series).toEqual([
      { name: 'Femei', values: [0.25, null, 0.5], color: '#004990' },
      { name: 'Bărbați', values: [0.75, 1, 0.5], color: '#4472c4' }, // fără temă în fișier
    ]);
  });

  it('citește celelalte tipuri și le refuză pe cele fără corespondent', () => {
    const read = (plot: string) => readSlideChart(chartXml(plot), CTX);
    for (const [tag, type] of [['lineChart', 'line'], ['areaChart', 'area'], ['doughnutChart', 'doughnut']] as const) {
      expect(read(`<c:${tag}>${ser('S', [1, 2, 3])}</c:${tag}>`)?.type).toBe(type);
    }
    const pie = read(
      `<c:pieChart>${ser('S', [1, 2, 3], '', '<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></c:spPr></c:dPt>')}</c:pieChart>`,
    )!;
    expect(pie.series[0].pointColors).toEqual(['#4f81bd', '#abcdef', '#9bbb59']);
    const bar = `<c:barChart>${ser('S', [1, 2, 3])}</c:barChart>`;
    expect(read(`<c:bar3DChart>${ser('S', [1, 2, 3])}</c:bar3DChart>`)).toBeNull();
    expect(read(`${bar}<c:lineChart>${ser('S', [1, 2, 3])}</c:lineChart>`)).toBeNull();
    expect(read(`<c:lineChart><c:grouping val="stacked"/>${ser('S', [1, 2, 3])}</c:lineChart>`)).toBeNull();
    expect(read(`<c:stockChart>${ser('S', [1, 2, 3])}</c:stockChart>`)).toBeNull();
    expect(charts(deck)[1].chart).toBeUndefined();
  });

  it('importă diagrama ca forme, cu textul vertical culcat și rotit', () => {
    const shape = deck.slides[0].boxes.find((b): b is SlideShapeBox | Extract<SlideBox, { kind: 'text' }> => b.kind !== 'chart')!;
    expect([shape.x, shape.y, shape.w, shape.h, shape.rot]).toEqual([730, 200, 200, 40, 270]);
  });

  it('scrie un grafic PowerPoint adevărat și o casetă cu mesaj pentru cel care nu se poate', async () => {
    const zip = await JSZip.loadAsync(await fs.readFile(saved));
    const parts = Object.keys(zip.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    expect(parts).toHaveLength(1);
    const chart = await zip.file(parts[0])!.async('string');
    expect(chart).toContain('<c:barDir val="bar"/>');
    expect(chart).toContain('<c:grouping val="stacked"/>');
    expect(chart).toContain('<c:max val="1"/>');
    expect(chart).toContain('004990');
    expect(chart).not.toMatch(/<c:v><\/c:v>|<c:v\/>/);
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect(slide).toContain('Grafic care nu poate fi afișat');
    const ids = [...slide.matchAll(/<p:cNvPr\b[^>]*?\sid="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it('redeschide graficul salvat cu aceleași date', () => {
    const [before] = charts(deck);
    const [after] = charts(again);
    const data = ({ type, barDir, grouping, legend, showValues, categories, series, title, valMax, format }: NonNullable<SlideChartBox['chart']>) => ({
      type, barDir, grouping, legend, showValues, categories, series, title, valMax, format,
    });
    expect(data(after.chart!)).toEqual(data(before.chart!));
    expect([after.x, after.y, after.w, after.h]).toEqual([before.x, before.y, before.w, before.h]);
  });

  it('scoate punctele goale din XML-ul graficului', () => {
    expect(cleanChartXml('<c:pt idx="0"><c:v></c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>')).toBe('<c:pt idx="1"><c:v>2</c:v></c:pt>');
  });

  it('anunță fundalul graficului, dar nu și unul alb', async () => {
    const lost = async (fill: string) => {
      const zip = new JSZip();
      zip.file('ppt/slides/slide1.xml', '<p:sld><c:chart r:id="rId1"/></p:sld>');
      zip.file('ppt/charts/chart1.xml', BAR.replace('</c:chart>', `</c:chart><c:spPr>${fill}</c:spPr>`));
      const list = await listOoxmlLosses(await zip.generateAsync({ type: 'nodebuffer' }), '.pptx');
      return list.join().includes('fundalul graficului');
    };
    expect(await lost('<a:blipFill><a:blip r:embed="rId1"/></a:blipFill>')).toBe(true);
    expect(await lost('<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>')).toBe(false);
    expect(await lost('<a:noFill/>')).toBe(false);
  });

  it('anunță numai graficul care dispare și detaliile celui păstrat', async () => {
    expect(await listOoxmlLosses(await fs.readFile(source), '.pptx')).toEqual([
      'un grafic',
      'detalii ale graficelor (fonturile, umbrele și degradeurile, culoarea și grosimea liniilor)',
      'o diagramă SmartArt (devine un grup de forme obișnuite)',
    ]);
  });
});
