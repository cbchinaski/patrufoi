import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideTextBox } from '../../src/shared/types';
import {
  SLIDE_NUMBER_TOKEN,
  exportSlidesToPptx,
  importPptxToDeck,
  isSlideNumberFieldOnly,
  withSlideNumberToken,
} from '../../src/main/pptx-io';

// Hand-crafted 4:3 deck:
// - layout1 (white background): a leftover white number on white (invisible), an orange rectangle with a
//   white number on it (visible), and a sldNum placeholder
// - slide1: a justified paragraph + a sldNum placeholder holding only the field (cached "1")
// - slide2: a sldNum placeholder reused for plain text (a tagline), which must stay a normal box

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (items: [string, string, string][]): string =>
  `<Relationships ${REL_NS}>${items
    .map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`)
    .join('')}</Relationships>`;
const xfrm = (x: number, y: number, cx: number, cy: number): string =>
  `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
const fld = (text: string): string =>
  `<a:fld id="{06454078-FBCE-4758-9F4C-1C7F78520755}" type="slidenum"><a:rPr lang="en-GB"/><a:t>${text}</a:t></a:fld>`;

const PRESENTATION = `<p:presentation ${NS}>
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst>
<p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>
</p:presentation>`;
const MASTER = `<p:sldMaster ${NS}><p:cSld><p:spTree></p:spTree></p:cSld></p:sldMaster>`;
const whiteFld = `<a:fld id="{A1}" type="slidenum"><a:rPr lang="en-GB"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>‹#›</a:t></a:fld>`;
const LAYOUT = `<p:sldLayout ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:bgPr></p:bg><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="8" name="Ascuns"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xfrm(4407549, 3275112, 328903, 230832)}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/>${whiteFld}</a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="9" name="Portocaliu"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xfrm(586440, 6400800, 328903, 457200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="E05A28"/></a:solidFill></p:spPr></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="15" name="Numar"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xfrm(586440, 6473505, 328903, 230832)}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/>${whiteFld}</a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="5" name="SN"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(6457950, 6356351, 2057400, 365125)}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${fld('‹#›')}</a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sldLayout>`;
const SLIDE_1 = `<p:sld ${NS}><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200, 952500, 8229600, 952500)}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="just"/><a:r><a:rPr lang="ro-RO"/><a:t>Paragraf aliniat la ambele margini</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="5" name="SN"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr><p:spPr/>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${fld('1')}<a:endParaRPr lang="en-GB"/></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>`;
const SLIDE_2 = `<p:sld ${NS}><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="5" name="SN"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr><p:spPr/>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB"/><a:t>CALITATE. PRODUCTIVITATE.</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>`;

let tempDir = '';
let deck: SlideDeck;

const texts = (boxes: { kind: string }[] | undefined): SlideTextBox[] =>
  (boxes ?? []).filter((b): b is SlideTextBox => b.kind === 'text');

describe('pptx-io: slide-number field and justified alignment', () => {
  beforeAll(async () => {
    tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-sldnum-'));
    const zip = new JSZip();
    zip.file('ppt/presentation.xml', PRESENTATION);
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      rels([
        ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
        ['rId2', 'slide', 'slides/slide1.xml'],
        ['rId3', 'slide', 'slides/slide2.xml'],
      ]),
    );
    for (const [n, xml] of [
      [1, SLIDE_1],
      [2, SLIDE_2],
    ] as const) {
      zip.file(`ppt/slides/slide${n}.xml`, xml);
      zip.file(`ppt/slides/_rels/slide${n}.xml.rels`, rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]));
    }
    zip.file('ppt/slideLayouts/slideLayout1.xml', LAYOUT);
    zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]));
    zip.file('ppt/slideMasters/slideMaster1.xml', MASTER);
    const filePath = path.join(tempDir, 'numar.pptx');
    await fs.writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }));
    deck = (await importPptxToDeck(filePath)).deck;
  });

  afterAll(async () => {
    if (tempDir) await fs.rm(tempDir, { recursive: true, force: true });
  });

  it('detects field-only slide-number shapes and swaps the cached number for the token', () => {
    const fieldOnly = `<p:sp><p:txBody><a:p>${fld('7')}</a:p></p:txBody></p:sp>`;
    const withText = `<p:sp><p:txBody><a:p><a:r><a:t>Pagina </a:t></a:r>${fld('7')}</a:p></p:txBody></p:sp>`;
    expect(isSlideNumberFieldOnly(fieldOnly)).toBe(true);
    expect(isSlideNumberFieldOnly(withText)).toBe(false);
    expect(isSlideNumberFieldOnly('<p:sp><p:txBody><a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>')).toBe(false);
    expect(withSlideNumberToken(fieldOnly)).toContain(`<a:t>${SLIDE_NUMBER_TOKEN}</a:t>`);
  });

  it('reads the layout field as a locked backdrop box with the token', () => {
    const bd = texts(deck.slides[0].backdrop);
    const layoutNumber = bd.find((b) => Math.round(b.x) < 300 && b.html.includes(SLIDE_NUMBER_TOKEN));
    expect(layoutNumber, JSON.stringify(bd.map((b) => b.html))).toBeDefined();
    expect(layoutNumber!.html).toContain('text-align: center');
  });

  it('moves a field-only sldNum placeholder to the backdrop, but keeps a tagline in it as a box', () => {
    const s1Boxes = texts(deck.slides[0].boxes);
    expect(s1Boxes.some((b) => /\b1\b/.test(b.html.replace(/<[^>]+>/g, '')) && !b.html.includes('Paragraf'))).toBe(false);
    const s1Bd = texts(deck.slides[0].backdrop).filter((b) => b.html.includes(SLIDE_NUMBER_TOKEN));
    expect(s1Bd).toHaveLength(3);
    const s2Boxes = texts(deck.slides[1].boxes);
    expect(s2Boxes.some((b) => b.html.includes('CALITATE. PRODUCTIVITATE.'))).toBe(true);
  });

  it('imports algn="just" as text-align: justify', () => {
    const para = texts(deck.slides[0].boxes).find((b) => b.html.includes('Paragraf'));
    expect(para?.html).toContain('text-align: justify');
  });

  it('exports justify and a real slide-number field, and re-imports the number into the backdrop', async () => {
    const outPath = path.join(tempDir, 'export.pptx');
    await exportSlidesToPptx(outPath, deck);
    const zip = await JSZip.loadAsync(await fs.readFile(outPath));
    const slide1 = (await zip.file('ppt/slides/slide1.xml')?.async('string')) ?? '';
    const slide2 = (await zip.file('ppt/slides/slide2.xml')?.async('string')) ?? '';
    expect(slide1).toContain('algn="just"');
    expect(slide1).toMatch(/<a:fld\b[^>]*type="slidenum"[^>]*>[\s\S]*?<a:t>1<\/a:t>/);
    expect(slide1).not.toContain(SLIDE_NUMBER_TOKEN);
    expect(slide2).not.toContain(SLIDE_NUMBER_TOKEN);

    const re = (await importPptxToDeck(outPath)).deck;
    // The visible number (white on the orange rectangle, left) is exported, not the white-on-white one (centre).
    const reNumbers = texts(re.slides[0].backdrop).filter((b) => b.html.includes(SLIDE_NUMBER_TOKEN));
    expect(reNumbers).toHaveLength(1);
    expect(reNumbers[0].x + reNumbers[0].w / 2).toBeLessThan(400);
    expect(texts(re.slides[0].boxes).some((b) => b.html.includes(SLIDE_NUMBER_TOKEN))).toBe(false);
    expect(texts(re.slides[0].boxes).find((b) => b.html.includes('Paragraf'))?.html).toContain('text-align: justify');
  });
});
