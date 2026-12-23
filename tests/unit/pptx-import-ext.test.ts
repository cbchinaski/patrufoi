import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideBox, SlideDeck } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';

// PowerPoint (2010+) writes <a:ext uri="…"> extensions inside <a:blip> and <p:cNvPr>, before <a:xfrm>.
// The importer must take position and size from <a:xfrm>, not from the first <a:ext> it meets.
const PNG_1PX =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const DECK: SlideDeck = {
  title: 'Extensii.pptx',
  themeId: 'classic-blue',
  slides: [
    {
      id: 'slide-1',
      layout: 'title-body',
      boxes: [
        { id: 't1', kind: 'text', x: 100, y: 120, w: 800, h: 200, html: '<p>Text cu extensii</p>', role: 'body' },
        { id: 'i1', kind: 'image', x: 200, y: 360, w: 320, h: 240, src: PNG_1PX, alt: '' },
      ],
    },
  ],
};

const BLIP_EXT =
  '<a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}">' +
  '<a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" val="0"/>' +
  '</a:ext></a:extLst>';
const CNVPR_EXT =
  '<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">' +
  '<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{00000000-0000-0000-0000-000000000001}"/>' +
  '</a:ext></a:extLst>';

let tempDir = '';
let boxes: SlideBox[] = [];
let injectedBlip = 0;
let injectedCnvPr = 0;

const near = (actual: number, expected: number): void => {
  expect(Math.abs(actual - expected), `actual ${actual}, expected ${expected}`).toBeLessThanOrEqual(1);
};

describe('pptx-io: import with PowerPoint <a:ext> extensions before <a:xfrm>', () => {
  beforeAll(async () => {
    tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-ext-'));
    const filePath = path.join(tempDir, 'extensii.pptx');
    await exportSlidesToPptx(filePath, DECK);

    const zip = await JSZip.loadAsync(await fs.readFile(filePath));
    const slidePath = 'ppt/slides/slide1.xml';
    let xml = await zip.file(slidePath)!.async('string');
    xml = xml.replace(/<a:blip\b([^>]*?)\/>/g, (_m, attrs: string) => {
      injectedBlip++;
      return `<a:blip${attrs}>${BLIP_EXT}</a:blip>`;
    });
    xml = xml.replace(/<a:blip\b([^>]*[^/])>/g, (m) => {
      if (m.includes('extLst')) return m;
      injectedBlip++;
      return `${m}${BLIP_EXT}`;
    });
    xml = xml.replace(/<p:cNvPr\b([^>]*[^/])>/g, (m) => {
      injectedCnvPr++;
      return `${m}${CNVPR_EXT}`;
    });
    zip.file(slidePath, xml);
    await fs.writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }));

    boxes = (await importPptxToDeck(filePath)).deck.slides[0]?.boxes ?? [];
  });

  afterAll(async () => {
    if (tempDir !== '') await fs.rm(tempDir, { recursive: true, force: true });
  });

  it('E0: the fixture really contains the extensions (the test is not empty)', () => {
    expect(injectedBlip).toBeGreaterThanOrEqual(1);
    expect(injectedCnvPr).toBeGreaterThanOrEqual(2);
  });

  it('E1: the image is imported', () => {
    const img = boxes.find((b) => b.kind === 'image');
    expect(img).toBeDefined();
    expect(img && img.kind === 'image' ? img.src.startsWith('data:image/png;base64,') : false).toBe(true);
  });

  it('E2: the image keeps its position and size', () => {
    const img = boxes.find((b) => b.kind === 'image');
    expect(img).toBeDefined();
    near(img!.x, 200);
    near(img!.y, 360);
    near(img!.w, 320);
    near(img!.h, 240);
  });

  it('E3: the text box keeps its own position and size, not a fallback', () => {
    const text = boxes.find((b) => b.kind === 'text' && b.html.includes('Text cu extensii'));
    expect(text).toBeDefined();
    near(text!.x, 100);
    near(text!.y, 120);
    near(text!.w, 800);
    near(text!.h, 200);
  });
});
