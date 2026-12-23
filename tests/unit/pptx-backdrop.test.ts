import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideImageBox, SlideShapeBox, SlideTextBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { createShapeBox } from '../../src/renderer/modules/slides/slides-model';

// Hand-crafted 4:3 deck:
// - master1: an image (logo) + a connector line (<p:cxnSp>) + an unsupported object (<p:graphicFrame>)
// - layout1: a fixed text box (slogan using theme schemeClr) + solid <p:bg>
// - layout2: showMasterSp="0" + a different fixed text box
// - slide1 & slide2 use layout1; slide3 uses layout2.
// 4:3 = 9144000 × 6858000 EMU; pe planșa de 1280 × 960: scale = 1280 / 9144000, fără benzi.

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const PNG_1PX_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

const rels = (items: [string, string, string][]): string =>
  `<Relationships ${REL_NS}>${items
    .map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`)
    .join('')}</Relationships>`;

const xfrm = (x: number, y: number, cx: number, cy: number): string =>
  `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;

const PRESENTATION = `<p:presentation ${NS}>
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst>
  <p:sldId id="256" r:id="rId2"/>
  <p:sldId id="257" r:id="rId3"/>
  <p:sldId id="258" r:id="rId4"/>
</p:sldIdLst>
<p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>
<p:defaultTextStyle><a:lvl1pPr algn="l"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle>
</p:presentation>`;

const THEME = `<a:theme ${NS} name="T"><a:themeElements><a:clrScheme name="T">
<a:dk1><a:srgbClr val="112233"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="334455"/></a:dk2><a:lt2><a:srgbClr val="F4F1EA"/></a:lt2>
<a:accent1><a:srgbClr val="C0392B"/></a:accent1><a:accent2><a:srgbClr val="2980B9"/></a:accent2>
</a:clrScheme><a:fontScheme name="F"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>
</a:themeElements></a:theme>`;

// Master coordinates (4:3, scale = 1280/9144000 = 1/7143.75):
// Image: x=457200 (64), y=285750 (40), cx=1143000 (160), cy=571500 (80)
// Line:  x=457200 (64), y=5715000 (800), cx=8229600 (1152), cy=0
const MASTER = `<p:sldMaster ${NS}><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(457200, 952500, 8229600, 952500)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>
<p:pic><p:nvPicPr><p:cNvPr id="3" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(457200, 285750, 1143000, 571500)}</p:spPr></p:pic>
<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="Linie"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(457200, 5715000, 8229600, 0)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="25400"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln></p:spPr></p:cxnSp>
<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Obiect"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"/></a:graphic></p:graphicFrame>
</p:spTree></p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
</p:sldMaster>`;

// Layout 1: solid <p:bg> (#f4f1ea from bg2 -> lt2) + fixed slogan text using accent2 (#2980b9)
// Slogan: x=457200 (64), y=6000750 (840), cx=5715000 (800), cy=476250 (67)
const LAYOUT_1 = `<p:sldLayout ${NS}><p:cSld>
<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg2"/></a:solidFill></p:bgPr></p:bg>
<p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="10" name="Slogan"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200, 6000750, 5715000, 476250)}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1600"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>
<a:p><a:r><a:rPr lang="ro-RO"/><a:t>Subsol fix din aranjament</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sldLayout>`;

// Layout 2: showMasterSp="0", different fixed text
const LAYOUT_2 = `<p:sldLayout ${NS} showMasterSp="0"><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="20" name="DoarLayout"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200, 6000750, 4762500, 476250)}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ro-RO"/><a:t>Doar aranjament fără model</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sldLayout>`;

const makeSlide = (title: string): string => `<p:sld ${NS}><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Titlu"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(457200, 952500, 8229600, 952500)}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ro-RO"/><a:t>${title}</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>`;

const near = (actual: number, expected: number, label: string): void => {
  expect(Math.abs(actual - expected), `${label}: actual ${actual}, expected ${expected}`).toBeLessThanOrEqual(1);
};

let tempDir = '';
let importedDeck: SlideDeck;
let importedWarnings: string[] = [];

describe('pptx-io: layout and master artwork imported as locked backdrop', () => {
  beforeAll(async () => {
    tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-backdrop-'));
    const zip = new JSZip();
    zip.file('ppt/presentation.xml', PRESENTATION);
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      rels([
        ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
        ['rId2', 'slide', 'slides/slide1.xml'],
        ['rId3', 'slide', 'slides/slide2.xml'],
        ['rId4', 'slide', 'slides/slide3.xml'],
        ['rId5', 'theme', 'theme/theme1.xml'],
      ]),
    );
    zip.file('ppt/slides/slide1.xml', makeSlide('Slide unu'));
    zip.file('ppt/slides/_rels/slide1.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]));
    zip.file('ppt/slides/slide2.xml', makeSlide('Slide doi'));
    zip.file('ppt/slides/_rels/slide2.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]));
    zip.file('ppt/slides/slide3.xml', makeSlide('Slide trei'));
    zip.file('ppt/slides/_rels/slide3.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout2.xml']]));
    zip.file('ppt/slideLayouts/slideLayout1.xml', LAYOUT_1);
    zip.file(
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    );
    zip.file('ppt/slideLayouts/slideLayout2.xml', LAYOUT_2);
    zip.file(
      'ppt/slideLayouts/_rels/slideLayout2.xml.rels',
      rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    );
    zip.file('ppt/slideMasters/slideMaster1.xml', MASTER);
    zip.file(
      'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      rels([
        ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
        ['rId2', 'theme', '../theme/theme1.xml'],
        ['rId3', 'image', '../media/logo.png'],
      ]),
    );
    zip.file('ppt/media/logo.png', Buffer.from(PNG_1PX_B64, 'base64'));
    zip.file('ppt/theme/theme1.xml', THEME);

    const filePath = path.join(tempDir, 'fundal.pptx');
    await fs.writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }));
    const res = await importPptxToDeck(filePath);
    importedDeck = res.deck;
    importedWarnings = res.warnings;
  });

  afterAll(async () => {
    if (tempDir !== '') await fs.rm(tempDir, { recursive: true, force: true });
  });

  it('B1: slides 1 and 2 receive master image + line and layout fixed text in backdrop (in order, ±1px, theme color)', () => {
    expect(importedDeck.slides).toHaveLength(3);
    for (const sIdx of [0, 1]) {
      const slide = importedDeck.slides[sIdx];
      const bd = slide.backdrop ?? [];
      expect(bd).toHaveLength(3);
      expect(bd[0].kind).toBe('image');
      expect(bd[1].kind).toBe('shape');
      expect(bd[2].kind).toBe('text');

      const img = bd[0] as SlideImageBox;
      expect(img.src.startsWith('data:image/png;base64,')).toBe(true);
      near(img.x, 64, 'img.x');
      near(img.y, 40, 'img.y');
      near(img.w, 160, 'img.w');
      near(img.h, 80, 'img.h');

      const line = bd[1] as SlideShapeBox;
      expect(line.shape).toBe('line');
      expect(line.strokeColor).toBe('#c0392b');
      near(line.x, 64, 'line.x');
      near(line.y + line.h / 2, 800, 'line visual y');
      near(line.w, 1152, 'line.w');

      const txt = bd[2] as SlideTextBox;
      expect(txt.html).toContain('Subsol fix din aranjament');
      expect(txt.html).toContain('color: #2980b9');
      near(txt.x, 64, 'txt.x');
      near(txt.y, 840, 'txt.y');
      near(txt.w, 800, 'txt.w');
      near(txt.h, 67, 'txt.h');

      // Background from layout <p:bg>
      expect(slide.backgroundColor).toBe('#f4f1ea');

      // Slide boxes contain only the slide's own title, nothing from backdrop
      expect(slide.boxes).toHaveLength(1);
      expect(slide.boxes[0].kind === 'text' && slide.boxes[0].html.includes('Subsol fix')).toBe(false);
    }

    // Distinct IDs per slide
    const ids1 = new Set((importedDeck.slides[0].backdrop ?? []).map((b) => b.id));
    const ids2 = new Set((importedDeck.slides[1].backdrop ?? []).map((b) => b.id));
    for (const id of ids1) expect(ids2.has(id)).toBe(false);
  });

  it('B2: slide 3 with showMasterSp="0" gets only the layout text, not master artwork', () => {
    const slide3 = importedDeck.slides[2];
    const bd = slide3.backdrop ?? [];
    expect(bd).toHaveLength(1);
    expect(bd[0].kind).toBe('text');
    expect((bd[0] as SlideTextBox).html).toContain('Doar aranjament fără model');
    expect(slide3.boxes).toHaveLength(1);
  });

  it('B3: unsupported object in master is counted in the import simplification warning', () => {
    expect(importedWarnings.some((w) => w.includes('Importul a simplificat 1'))).toBe(true);
  });

  it('B4: export then reimport keeps backdrop once per slide (no duplication)', async () => {
    const outPath = path.join(tempDir, 'reexport.pptx');
    await exportSlidesToPptx(outPath, importedDeck);
    const reimported = await importPptxToDeck(outPath);

    expect(reimported.deck.slides).toHaveLength(3);
    for (const sIdx of [0, 1]) {
      const sl = reimported.deck.slides[sIdx];
      expect(sl.backdrop ?? []).toHaveLength(3);
      expect(sl.backgroundColor).toBe('#f4f1ea');
      expect(sl.boxes).toHaveLength(1);
    }
    const sl3 = reimported.deck.slides[2];
    expect(sl3.backdrop ?? []).toHaveLength(1);
    expect(sl3.boxes).toHaveLength(1);
  });
});

describe('pptx-io: rectangle cornerRadius from master vs PatruFoi shapes (V093.1-R3)', () => {
  it('B5: master prst="rect" gets cornerRadius: 0, prst="roundRect" keeps default rounding, and createShapeBox omits cornerRadius', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-rect-'));
    try {
      const zip = new JSZip();
      zip.file(
        'ppt/presentation.xml',
        `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>`,
      );
      zip.file(
        'ppt/_rels/presentation.xml.rels',
        rels([
          ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
          ['rId2', 'slide', 'slides/slide1.xml'],
        ]),
      );
      zip.file(
        'ppt/slideMasters/slideMaster1.xml',
        `<p:sldMaster ${NS}><p:cSld><p:spTree>
          <p:sp><p:nvSpPr><p:cNvPr id="3" name="Banda"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200, 6000000, 1143000, 400000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DC5C2B"/></a:solidFill></p:spPr></p:sp>
          <p:sp><p:nvSpPr><p:cNvPr id="4" name="Pastila"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(2000000, 6000000, 1143000, 400000)}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2980B9"/></a:solidFill></p:spPr></p:sp>
        </p:spTree></p:cSld></p:sldMaster>`,
      );
      zip.file(
        'ppt/slideMasters/_rels/slideMaster1.xml.rels',
        rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
      );
      zip.file('ppt/slideLayouts/slideLayout1.xml', `<p:sldLayout ${NS}><p:cSld><p:spTree/></p:cSld></p:sldLayout>`);
      zip.file(
        'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
        rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
      );
      zip.file('ppt/slides/slide1.xml', makeSlide('Rect test'));
      zip.file(
        'ppt/slides/_rels/slide1.xml.rels',
        rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
      );
      const filePath = path.join(dir, 'rect.pptx');
      await fs.writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }));

      const { deck } = await importPptxToDeck(filePath);
      const shapes = (deck.slides[0].backdrop ?? []).filter((b): b is SlideShapeBox => b.kind === 'shape');
      expect(shapes).toHaveLength(2);
      expect(shapes[0].shape).toBe('rect');
      expect(shapes[0].cornerRadius).toBe(0);
      expect(shapes[1].shape).toBe('rect');
      expect(shapes[1].cornerRadius).toBeUndefined();

      const drawnInApp = createShapeBox('rect');
      expect('cornerRadius' in drawnInApp).toBe(false);
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });
});
