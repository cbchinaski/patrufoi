import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideShapeBox, SlideTextBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { readSlideChart } from '../../src/main/pptx-chart';
import { moveLimits, resizeRotated } from '../../src/renderer/modules/slides/slide-geometry';
import { SheetChartSvg } from '../../src/renderer/modules/sheets/SheetChartSvg';

const E = 9525;
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (id: string, type: string, target: string) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/></Relationships>`;
const sp = (x: number, y: number, w: number, h: number, geom: string, body = '', rot = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${rot}><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>${geom}<a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></p:spPr>${body}</p:sp>`;
const geom = (prst: string, adj?: number) =>
  `<a:prstGeom prst="${prst}"><a:avLst>${adj === undefined ? '' : `<a:gd name="adj" fmla="val ${adj}"/>`}</a:avLst></a:prstGeom>`;
const text = (t: string, pPr = '') =>
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${pPr}<a:r><a:t>${t}</a:t></a:r></a:p></p:txBody>`;

const TURNED = ' rot="5400000"';
const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const SHAPES = [
  sp(-80, 300, 200, 40, geom('rect'), '', TURNED),
  sp(-80, 400, 200, 40, geom('rect'), text('Rotit'), TURNED),
  sp(300, -30, 100, 200, geom('ellipse'), '', TURNED),
  sp(400, 100, 200, 100, geom('roundRect', 10000)),
  sp(700, 100, 200, 100, geom('roundRect', 10000), text('Colț mic')),
  sp(700, 300, 200, 100, geom('roundRect'), text('Colț implicit')),
  sp(400, 500, 300, 100, geom('rect'), text('Bulină', '<a:pPr marL="171450" indent="-171450"><a:buChar char="•"/></a:pPr>')),
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="D"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${900 * E}" y="${400 * E}"/><a:ext cx="${300 * E}" cy="${200 * E}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="d" r:dm="rId4"/></a:graphicData></a:graphic></p:graphicFrame>`,
].join('');

// O diagramă SmartArt cu buline scrise pe nivelul 1, ca în PowerPoint.
const item = '<a:p><a:pPr marL="171450" lvl="1" indent="-171450"><a:buChar char="•"/></a:pPr><a:r><a:t>Punct</a:t></a:r></a:p>';
const DRAWING = `<dsp:drawing xmlns:dsp="s" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/><dsp:sp><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * E}" cy="${150 * E}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></dsp:spPr><dsp:txBody><a:bodyPr lIns="41910" tIns="41910" rIns="41910" bIns="41910"/><a:lstStyle/>${item}${item}</dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>`;

describe('pptx: rectificarea B7-B8', () => {
  let dir = '';
  let deck: SlideDeck;
  let saved = '';
  let again: SlideDeck;

  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-r1-'));
    const zip = new JSZip();
    zip.file(
      'ppt/presentation.xml',
      `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
    );
    zip.file('ppt/_rels/presentation.xml.rels', rels('rId1', 'slide', 'slides/slide1.xml'));
    zip.file('ppt/slides/slide1.xml', `<p:sld ${NS}><p:cSld><p:spTree>${SHAPES}</p:spTree></p:cSld></p:sld>`);
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId4" Type="${T}/diagramData" Target="../diagrams/data1.xml"/><Relationship Id="rId5" Type="${T}/diagramDrawing" Target="../diagrams/drawing1.xml"/></Relationships>`,
    );
    zip.file('ppt/diagrams/data1.xml', '<dgm:dataModel xmlns:dgm="d" xmlns:dsp="s"><dsp:dataModelExt relId="rId5"/></dgm:dataModel>');
    zip.file('ppt/diagrams/drawing1.xml', DRAWING);
    const source = path.join(dir, 'r1.pptx');
    await fs.writeFile(source, await zip.generateAsync({ type: 'nodebuffer' }));
    deck = (await importPptxToDeck(source)).deck;
    const file = path.join(dir, 'salvat.pptx');
    await exportSlidesToPptx(file, deck);
    saved = await (await JSZip.loadAsync(await fs.readFile(file))).file('ppt/slides/slide1.xml')!.async('string');
    again = (await importPptxToDeck(file)).deck;
  });

  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  const places = (d: SlideDeck) => d.slides[0].boxes.map((b) => [b.x, b.y, b.w, b.h].map(Math.round));

  it('salvează casetele rotite la locul lor, cu x sau y negativ', () => {
    expect(places(deck).slice(0, 3)).toEqual([
      [-80, 300, 200, 40],
      [-80, 400, 200, 40],
      [300, -30, 100, 200],
    ]);
    expect(places(again)).toEqual(places(deck));
    expect(saved).toContain(`<a:off x="${-80 * E}"`);
    expect(saved).toContain(`y="${-30 * E}"`);
  });

  it('salvează și căsuțele din fundal rotite la locul lor', async () => {
    const backdrop = structuredClone(deck);
    const [band] = backdrop.slides[0].boxes;
    backdrop.slides[0].boxes = [];
    const number = { id: 'n', kind: 'text', x: -12, y: -6, w: 100, h: 30, html: '<p>‹#›</p>' } as SlideTextBox;
    backdrop.slides[0].backdrop = [band, number];
    const file = path.join(dir, 'fundal.pptx');
    await exportSlidesToPptx(file, backdrop);
    const zip = await JSZip.loadAsync(await fs.readFile(file));
    const parts = await Promise.all(
      zip.file(/ppt\/slide(Masters|Layouts)\/[^/]+\.xml$/).map((f) => f.async('string')),
    );
    expect(parts.join('')).toContain(`<a:off x="${-80 * E}"`);
    expect(parts.join('')).toContain(`<a:off x="${-12 * E}" y="${-6 * E}"/>`);
  });

  it('nu mută imaginile rotite care încep în afara slide-ului', async () => {
    const withImage = structuredClone(deck);
    withImage.slides[0].boxes = [
      { id: 'i', kind: 'image', x: -60, y: -20, w: 200, h: 80, rot: 90, src: `data:image/png;base64,${PNG}` },
    ];
    const file = path.join(dir, 'imagine.pptx');
    await exportSlidesToPptx(file, withImage);
    const xml = await (await JSZip.loadAsync(await fs.readFile(file))).file('ppt/slides/slide1.xml')!.async('string');
    expect(xml).toContain(`<a:off x="${-60 * E}" y="${-20 * E}"/>`);
  });

  it('păstrează raza colțurilor la forme și la casetele cu text', () => {
    const radius = (d: SlideDeck) =>
      d.slides[0].boxes.slice(3, 6).map((b) => (b as SlideShapeBox | SlideTextBox).cornerRadius);
    expect(radius(deck)).toEqual([10, 10, undefined]);
    expect(radius(again).slice(0, 2)).toEqual([10, 10]);
    expect(saved.match(/name="adj" fmla="val 10000"/g)).toHaveLength(2);
  });

  it('păstrează retragerea proprie a bulinelor', () => {
    expect((deck.slides[0].boxes[6] as SlideTextBox).bulletIndent).toBeUndefined();
    // Cele două buline ale diagramei și cea a casetei obișnuite își păstrează retragerea proprie.
    expect(saved.match(/indent="-171450"/g)).toHaveLength(3);
  });

  it('diagrama: bulinele de nivel 1 devin nivelul de bază, cu retragerea și marginile din fișier', () => {
    const box = deck.slides[0].boxes[7] as SlideTextBox;
    expect(box.html.match(/<ul/g)).toHaveLength(1);
    expect(box.bulletIndent).toBe(18);
    // 41910 EMU = 4,4 px; în lateral cu o jumătate de px mai puțin.
    expect(box.insets).toEqual([4.4, 3.9, 4.4, 3.9]);
    expect(saved).toContain('marL="171450" indent="-171450"');
    expect(Number(saved.match(/lIns="(\d+)"/g)!.at(-1)!.match(/\d+/)![0])).toBeLessThan(41910);
  });

  it('limitele de mutare și redimensionare ale casetelor rotite', () => {
    const plain = { x: 0, y: 0, w: 200, h: 40 };
    expect(moveLimits(plain, 1280, 720)).toEqual({ minX: 0, maxX: 1080, minY: 0, maxY: 680 });
    // Rotită la 90°, se vede de 40 × 200: poate ajunge cu marginea văzută în colțul slide-ului.
    expect(moveLimits({ ...plain, x: -80, y: 80, rot: 90 }, 1280, 720)).toEqual({ minX: -80, maxX: 1160, minY: 80, maxY: 600 });
    const grown = resizeRotated({ x: 100, y: 100, w: 200, h: 40, rot: 90 }, 0, 50, 10, 10, false);
    // Trasul în jos lungește latura care se vede verticală; colțul opus rămâne pe loc.
    expect(grown).toEqual({ x: 75, y: 125, w: 250, h: 40 });
  });
});

describe('grafice: ce se păstrează din aspect', () => {
  const chart = (bar: string, axes: string, legend = '', title = '') =>
    readSlideChart(
      `<c:chartSpace xmlns:c="c" ${NS}><c:chart>${title}<c:plotArea><c:barChart><c:barDir val="col"/>${bar}</c:barChart>${axes}</c:plotArea><c:legend><c:legendPos val="r"/>${legend}</c:legend></c:chart></c:chartSpace>`,
      { theme: { colors: {} }, clrMap: {} },
    )!;
  const ser = (name: string) =>
    `<c:ser><c:tx><c:v>${name}</c:v></c:tx><c:cat><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>`;

  it('citește grila, titlul neîngroșat, golul dintre bare și mărimea legendei', async () => {
    const read = chart(
      `${ser('Unu')}<c:gapWidth val="219"/><c:overlap val="-27"/>`,
      '<c:catAx/><c:valAx><c:txPr><a:p><a:pPr><a:defRPr sz="900"/></a:pPr></a:p></c:txPr></c:valAx>',
      '<c:txPr><a:p><a:pPr><a:defRPr sz="1600"/></a:pPr></a:p></c:txPr>',
      '<c:title><c:tx><c:rich><a:p><a:pPr><a:defRPr b="0"/></a:pPr><a:r><a:t>T</a:t></a:r></a:p></c:rich></c:tx></c:title>',
    );
    expect(read).toMatchObject({ gridLines: false, titleBold: false, gapWidth: 219, overlap: -27, legendPt: 16 });

    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-r1c-'));
    try {
      const file = path.join(dir, 'g.pptx');
      await exportSlidesToPptx(file, {
        title: 'g',
        themeId: 'default',
        slides: [{ id: 's', notes: '', boxes: [{ id: 'c', kind: 'chart', x: 0, y: 0, w: 600, h: 400, chart: read }] }],
      } as unknown as SlideDeck);
      const zip = await JSZip.loadAsync(await fs.readFile(file));
      const xml = await zip.file(/ppt\/charts\/chart\d+\.xml$/)[0].async('string');
      expect(xml).not.toContain('<c:majorGridlines');
      expect(xml).toContain('<c:gapWidth val="219"/>');
      expect(xml).toContain('<c:overlap val="-27"/>');
      expect(xml).toMatch(/<c:title>[\s\S]*?\bb="0"/);
      expect(xml.match(/<c:legend>[\s\S]*?<\/c:legend>/)![0]).toContain('sz="1600"');
      // Iar titlul îngroșat rămâne îngroșat.
      await exportSlidesToPptx(file, {
        title: 'g',
        themeId: 'default',
        slides: [{ id: 's', notes: '', boxes: [{ id: 'c', kind: 'chart', x: 0, y: 0, w: 600, h: 400, chart: { ...read, titleBold: true } }] }],
      } as unknown as SlideDeck);
      const bold = await (await JSZip.loadAsync(await fs.readFile(file))).file(/ppt\/charts\/chart\d+\.xml$/)[0].async('string');
      expect(bold).toMatch(/<c:title>[\s\S]*?\bb="1"/);
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });

  it('desenează legenda din dreapta ca PowerPoint și grila doar când fișierul o are', () => {
    const draw = (barDir: 'col' | 'bar', grouping: 'stacked' | 'clustered', grid: boolean) =>
      renderToStaticMarkup(
        React.createElement(SheetChartSvg, {
          kind: 'bar',
          title: 'T',
          options: { barDir, grouping, legend: 'right' },
          data: { categories: ['A'], series: [{ name: 'Prima', values: [1] }, { name: 'Adoua', values: [2] }] },
          width: 600,
          height: 400,
          onSlide: { grid },
        }),
      );
    const order = (html: string) => (html.lastIndexOf('Prima') < html.lastIndexOf('Adoua') ? 'ca seriile' : 'invers');
    expect(order(draw('col', 'stacked', true))).toBe('invers');
    expect(order(draw('bar', 'clustered', true))).toBe('invers');
    expect(order(draw('col', 'clustered', true))).toBe('ca seriile');
    expect(order(draw('bar', 'stacked', true))).toBe('ca seriile');
    const lines = (html: string) => (html.match(/<line\b/g) ?? []).length;
    expect(lines(draw('col', 'clustered', true))).toBeGreaterThan(lines(draw('col', 'clustered', false)));
  });
});
