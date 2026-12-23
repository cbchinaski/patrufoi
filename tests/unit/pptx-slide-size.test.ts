import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideImageBox, SlideTextBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { createSlideFromLayout, findFreeShapePosition } from '../../src/renderer/modules/slides/slides-model';

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

let dir: string;

/** O casetă în colțul din dreapta-jos (un sfert × un sfert din slide) și o imagine pe tot slide-ul, în 18 pt. */
async function deckOfSize(cx: number, cy: number, type = ''): Promise<SlideDeck> {
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="${cx}" cy="${cy}"${type ? ` type="${type}"` : ''}/></p:presentation>`,
  );
  const rel = (id: string, kind: string, target: string) =>
    `<Relationship Id="${id}" Type="${T}/${kind}" Target="${target}"/>`;
  const rels = (inner: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${inner}</Relationships>`;
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml')));
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels(rel('rId2', 'image', '../media/i.png')));
  zip.file('ppt/media/i.png', Buffer.from(PNG, 'base64'));
  const xfrm = (x: number, y: number, w: number, h: number) =>
    `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${NS}><p:cSld><p:spTree><p:pic><p:blipFill><a:blip r:embed="rId2"/></p:blipFill><p:spPr>${xfrm(0, 0, cx, cy)}</p:spPr></p:pic><p:sp><p:nvSpPr><p:cNvPr id="3" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm((cx * 3) / 4, (cy * 3) / 4, cx / 4, cy / 4)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"/><a:t>Colț</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  );
  const file = path.join(dir, `in-${cx}x${cy}.pptx`);
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return (await importPptxToDeck(file)).deck;
}

async function saved(deck: SlideDeck): Promise<{ sldSz: string; slide: string; again: SlideDeck }> {
  const file = path.join(dir, 'out.pptx');
  await exportSlidesToPptx(file, deck);
  const zip = await JSZip.loadAsync(await fs.readFile(file));
  return {
    sldSz: (await zip.file('ppt/presentation.xml')!.async('string')).match(/<p:sldSz[^>]*>/)![0],
    slide: await zip.file('ppt/slides/slide1.xml')!.async('string'),
    again: (await importPptxToDeck(file)).deck,
  };
}

const image = (d: SlideDeck) => d.slides[0].boxes[0] as SlideImageBox;
const text = (d: SlideDeck) => d.slides[0].boxes[1] as SlideTextBox;
const rect = ({ x, y, w, h }: { x: number; y: number; w: number; h: number }) => [x, y, w, h];

describe('mărimea slide-ului', () => {
  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-size-'));
  });
  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  it('4:3 umple planșa 1280 × 960, fără benzi, și își păstrează mărimea, pozițiile și punctele', async () => {
    const deck = await deckOfSize(9144000, 6858000, 'screen4x3');
    expect(deck.size).toEqual({ w: 1280, h: 960, cx: 9144000, cy: 6858000, type: 'screen4x3' });
    expect(rect(image(deck))).toEqual([0, 0, 1280, 960]);
    expect(rect(text(deck))).toEqual([960, 720, 320, 240]);
    expect(text(deck).html).toContain('font-size: 32px');
    const out = await saved(deck);
    expect(out.sldSz).toBe('<p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>');
    expect(out.slide).toContain('<a:off x="6858000" y="5143500"/><a:ext cx="2286000" cy="1714500"/>');
    expect(out.slide).toContain('sz="1800"');
    expect(out.again.size).toEqual(deck.size);
    expect(rect(text(out.again))).toEqual(rect(text(deck)));
  });

  it('16:9 de 10 in rămâne fără câmp de mărime', async () => {
    const deck = await deckOfSize(9144000, 5143500);
    expect(deck).not.toHaveProperty('size');
    expect((await saved(deck)).sldSz).toBe('<p:sldSz cx="9144000" cy="5143500"/>');
  });

  it('16:9 de 13,333 in are același model de slide, dar se salvează cu mărimea lui', async () => {
    const wide = await deckOfSize(12192000, 6858000);
    expect(wide.size).toEqual({ w: 1280, h: 720, cx: 12192000, cy: 6858000 });
    expect(rect(text(wide))).toEqual([960, 540, 320, 180]);
    // 18 pt × 1,333 = 24 px, mărimea implicită a aplicației.
    expect(text(wide).html).toBe('<p>Colț</p>');
    const out = await saved(wide);
    expect(out.sldSz).toBe('<p:sldSz cx="12192000" cy="6858000"/>');
    expect(out.slide).toContain('sz="1800"');
    expect(out.slide).toContain('<a:off x="9144000" y="5143500"/>');
  });

  it('un raport apropiat de 16:9 rămâne 720; unul portret se întinde în înălțime', async () => {
    expect((await deckOfSize(12188825, 6858000)).size?.h).toBe(720);
    // 720,6 px: un px în plus din rotunjire nu schimbă planșa.
    expect((await deckOfSize(12182000, 6858000)).size?.h).toBe(720);
    const portrait = await deckOfSize(6858000, 9906000);
    expect(portrait.size?.h).toBe(1849);
    expect(rect(image(portrait))).toEqual([0, 0, 1280, 1849]);
    expect((await saved(portrait)).sldSz).toBe('<p:sldSz cx="6858000" cy="9906000"/>');
  });

  it('slide-urile și formele noi folosesc înălțimea prezentării', () => {
    const standard = createSlideFromLayout('title-body');
    const tall = createSlideFromLayout('title-body', 960);
    expect(standard.boxes.map((b) => [b.y, b.h])).toEqual([[54, 96], [175, 460]]);
    expect(tall.boxes.map((b) => [b.y, b.h])).toEqual([[72, 128], [233, 613]]);
    expect(findFreeShapePosition([], 240, 180)).toEqual({ x: 520, y: 270 });
    expect(findFreeShapePosition([], 240, 180, 960)).toEqual({ x: 520, y: 390 });
  });
});
