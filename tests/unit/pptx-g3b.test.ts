import { promises as fs } from 'fs';
import os from 'os';
import path from 'path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { listOoxmlLosses } from '../../src/main/ooxml-losses';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { walkSpTree } from '../../src/main/pptx-tree';
import type { SlideBox, SlideChartBox, SlideDeck, SlideShapeBox, SlideTextBox } from '../../src/shared/types';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const ns =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const E = 9525;
const rel = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
const rels = (...items: string[]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
const xfrm = (x: number, y: number, w: number, h: number) => `<a:xfrm><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`;
const solid = (hex: string) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const rect = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
let id = 2;
const sp = (spPr: string, body = '', nvPr = '', attrs = '') =>
  `<p:sp${attrs}><p:nvSpPr><p:cNvPr id="${++id}" name="s${id}"/><p:cNvSpPr/><p:nvPr>${nvPr}</p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr>${body}</p:sp>`;
const txt = (paras: string) => `<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody>`;

const BULLETS = txt(
  '<a:p><a:pPr marL="342900" indent="-342900"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="1200"/></a:spcBef><a:buClr><a:srgbClr val="7030A0"/></a:buClr><a:buSzPct val="80000"/><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:pPr><a:r><a:rPr sz="2000" spc="-50"/><a:t>Unu</a:t></a:r></a:p>' +
    '<a:p><a:pPr marL="342900" indent="-342900"><a:spcBef><a:spcPts val="1200"/></a:spcBef><a:buClr><a:srgbClr val="7030A0"/></a:buClr><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:pPr><a:r><a:rPr sz="2000"><a:ln w="19050">' +
    solid('800000') +
    '</a:ln></a:rPr><a:t>Doi</a:t></a:r></a:p>',
);
const HANGING = txt('<a:p><a:pPr marL="342900" indent="-342900"><a:buNone/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Agatat</a:t></a:r></a:p>');
const GROUP =
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="Echipa"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${500 * E}" y="${300 * E}"/><a:ext cx="${400 * E}" cy="${200 * E}"/><a:chOff x="0" y="0"/><a:chExt cx="${200 * E}" cy="${100 * E}"/></a:xfrm></p:grpSpPr>` +
  // Traseu fără w/h: coordonatele sunt în EMU-ii formei.
  sp(`${xfrm(0, 0, 100, 100)}<a:custGeom><a:avLst/><a:pathLst><a:path><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="${100 * E}" y="${100 * E}"/></a:lnTo><a:lnTo><a:pt x="0" y="${100 * E}"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>${solid('00AA00')}`) +
  sp(`${xfrm(100, 0, 100, 100)}<a:prstGeom prst="star5"><a:avLst/></a:prstGeom>${solid('AA0000')}`) +
  '</p:grpSp>';
const RECT_GRADIENT =
  '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:path path="rect"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>';
const TREE = [
  sp(`${xfrm(40, 40, 400, 200)}${rect}`, BULLETS),
  GROUP,
  sp(`${xfrm(500, 140, 300, 80)}${rect}`, HANGING),
  sp(`${xfrm(40, 300, 200, 100)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${solid('112233')}`, '', '', ' useBgFill="1"'),
  sp(`${xfrm(40, 420, 300, 100)}<a:prstGeom prst="star5"><a:avLst/></a:prstGeom>${RECT_GRADIENT}`),
  sp(`${xfrm(500, 40, 300, 80)}${solid('40A060')}`, txt('<a:p><a:endParaRPr/></a:p>'), '<p:ph type="body" idx="7"/>'),
].join('');
const CHART =
  `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${ns}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>` +
  `<c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0">${'<a:srgbClr val="FF8800"/>'}</a:gs><a:gs pos="100000"><a:srgbClr val="FFDD00"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill></c:spPr>` +
  '<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:majorGridlines/><c:crossAx val="1"/><c:majorUnit val="2.5"/></c:valAx></c:plotArea></c:chart>' +
  `<c:spPr>${solid('EEEEFF')}<a:ln w="12700">${solid('333333')}</a:ln></c:spPr></c:chartSpace>`;
const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="80" name="Grafic"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${500 * E}" y="0"/><a:ext cx="${300 * E}" cy="${200 * E}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame>`;

async function deckFile(dir: string): Promise<string> {
  const zip = new JSZip();
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml')));
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:bg><p:bgPr>${solid('FFF2CC')}<a:effectLst/></p:bgPr></p:bg><p:spTree>${TREE}${frame}</p:spTree></p:cSld></p:sld>`);
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels(rel('rId2', 'chart', '../charts/chart1.xml')));
  zip.file('ppt/charts/chart1.xml', CHART);
  const file = path.join(dir, 'g3b.pptx');
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return file;
}

describe('G3 runda 2: buline, spațiere, grupuri, grafice', () => {
  let dir = '';
  let source = '';
  let deck: SlideDeck;
  let again: SlideDeck;
  let slideXml = '';
  let chartXml = '';
  const of = <T extends SlideBox>(d: SlideDeck, pick: (b: SlideBox) => boolean) => d.slides[0].boxes.find(pick) as T;
  const bulletBox = (d: SlideDeck) => of<SlideTextBox>(d, (b) => b.kind === 'text' && b.html.includes('Unu'));

  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-g3b-'));
    source = await deckFile(dir);
    deck = (await importPptxToDeck(source)).deck;
    const saved = path.join(dir, 'salvat.pptx');
    await exportSlidesToPptx(saved, deck);
    const zip = await JSZip.loadAsync(await fs.readFile(saved));
    slideXml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    chartXml = await zip.file(/^ppt\/charts\/chart\d+\.xml$/)[0].async('string');
    again = (await importPptxToDeck(saved)).deck;
  });
  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  it('bulina are caracterul din fontul de simboluri, culoarea, mărimea și retragerea', () => {
    const html = bulletBox(deck).html;
    expect(html).toContain('--pf-bu-font: \'Wingdings\'');
    expect(html).toContain('--pf-bu-color: #7030a0');
    expect(html).toContain('--pf-bu-mar: 36px');
    expect(html).toContain('margin-top');
    expect(html).toContain('letter-spacing');
    expect(html).toContain('-webkit-text-stroke');
  });

  it('scrie la loc bulina, spațierea și conturul literelor', () => {
    expect(slideXml).toMatch(/<a:buFont typeface="Wingdings"/);
    expect(slideXml).toContain('<a:buChar char="§"/>');
    expect(slideXml).toMatch(/<a:buClr><a:srgbClr val="7030A0"\/>/);
    expect(slideXml).toContain('<a:spcBef>');
    expect(slideXml).toMatch(/\sspc="-\d+"/);
    expect(slideXml).toMatch(/<a:ln w="19050">/);
    expect(bulletBox(again).html).toContain('--pf-bu-color: #7030a0');
  });

  it('paragraful fără bulină își păstrează retragerea agățată, pe ecran și în fișier', () => {
    const html = of<SlideTextBox>(deck, (b) => b.kind === 'text' && b.html.includes('Agatat')).html;
    expect(html).toContain('margin-left: 36px');
    expect(html).toContain('text-indent: -36px');
    expect(slideXml).toMatch(/<a:pPr[^>]*marL="342900" indent="-342900"[^>]*>(?:(?!<\/a:p>)[\s\S])*Agatat/);
  });

  it('grupul rămâne grup, cu mărimea scalată a traseului fără w/h', async () => {
    expect(walkSpTree(slideXml).elements.filter((e) => e.group)).toHaveLength(2);
    expect(slideXml).toContain('name="Echipa"');
    expect(await listOoxmlLosses(await fs.readFile(source), '.pptx')).not.toContain('grup');
    const free = of<SlideShapeBox>(deck, (b) => 'art' in b && b.art?.custom !== undefined);
    expect(free.w).toBe(200);
    expect(free.art!.custom!.paths[0]).toMatchObject({ w: 100 * E, h: 100 * E });
    expect(slideXml).toContain(`<a:path w="${100 * E}" h="${100 * E}">`);
  });

  it('degradeul dreptunghiular, fundalul moștenit și substituentul gol se văd', () => {
    const boxes = deck.slides[0].boxes;
    const star = boxes.find((b) => 'art' in b && (b.art?.fill as { kind?: string } | undefined)?.kind === 'rect');
    expect(star).toBeDefined();
    expect(of<SlideShapeBox>(deck, (b) => b.kind === 'shape' && b.shape === 'circle').fillColor.toLowerCase()).toBe('#fff2cc');
    expect(boxes.some((b) => b.kind === 'shape' && b.fillColor.toLowerCase() === '#40a060')).toBe(true);
    expect(slideXml).toContain('<a:path path="rect">');
  });

  it('graficul își păstrează zona, degradeul seriei și pasul axei', () => {
    const chart = of<SlideChartBox>(deck, (b) => b.kind === 'chart').chart!;
    expect(chart.majorUnit).toBe(2.5);
    expect(chart.area?.xml).toContain('EEEEFF');
    expect(chart.series[0].shape?.paint).toBeDefined();
    expect(chartXml).toContain('<c:majorUnit val="2.5"/>');
    expect(chartXml).toContain('<a:gradFill');
    expect(chartXml).toContain('EEEEFF');
  });
});
