import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideTextBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';

// A minimal 4:3 deck written by hand: slide → layout → master → theme.
// Expected values follow ECMA-376 inheritance: run → shape lstStyle → layout placeholder → master
// placeholder → master titleStyle/bodyStyle → presentation defaultTextStyle; theme fonts and colors.
// 4:3 = 9144000 × 6858000 EMU; the board is 1280 × 960 and the slide 720 pt wide: 1 pt = 1280/720 px = 1.778 px.

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const xfrm = (x: number, y: number, cx: number, cy: number): string =>
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></p:spPr>`;

const PRESENTATION = `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>
<p:defaultTextStyle><a:lvl1pPr algn="l"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle>
</p:presentation>`;

const THEME = `<a:theme ${NS} name="T"><a:themeElements><a:clrScheme name="T">
<a:dk1><a:srgbClr val="222222"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
<a:accent1><a:srgbClr val="FF0000"/></a:accent1><a:accent2><a:srgbClr val="DC5C2B"/></a:accent2>
</a:clrScheme><a:fontScheme name="F"><a:majorFont><a:latin typeface="Cambria"/></a:majorFont><a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme>
</a:themeElements></a:theme>`;

const MASTER = `<p:sldMaster ${NS}><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>${xfrm(457200, 274638, 8229600, 1143000)}<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="3" name="B"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>${xfrm(457200, 1600200, 8229600, 4525963)}<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Body</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:txStyles>
<p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>
<p:bodyStyle><a:lvl1pPr><a:defRPr sz="3200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>
<a:lvl2pPr algn="ctr"><a:defRPr sz="3000"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl2pPr></p:bodyStyle>
<p:otherStyle><a:lvl1pPr><a:defRPr sz="1000"/></a:lvl1pPr></p:otherStyle>
</p:txStyles></p:sldMaster>`;

const LAYOUT = `<p:sldLayout ${NS}><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>
<a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="3600" b="1"><a:solidFill><a:srgbClr val="AA0B19"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>
<a:p><a:r><a:rPr lang="en-US"/><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sldLayout>`;

const SLIDE = `<p:sld ${NS}><p:cSld><p:spTree>
<p:sp><p:nvSpPr><p:cNvPr id="2" name="Titlu"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>${xfrm(457200, 274638, 8229600, 1143000)}
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ro-RO" dirty="0"/><a:t>Titlu moștenit</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="3" name="Corp"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>${xfrm(457200, 1600200, 8229600, 2000000)}
<p:txBody><a:bodyPr/><a:lstStyle/>
<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="ro-RO"/><a:t>Nivel doi</a:t></a:r></a:p>
<a:p><a:r><a:rPr lang="ro-RO"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Ales explicit</a:t></a:r></a:p>
</p:txBody></p:sp>
<p:sp><p:nvSpPr><p:cNvPr id="4" name="Caseta"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>${xfrm(457200, 4000000, 4000000, 600000)}
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ro-RO"/><a:t>Casetă liberă</a:t></a:r></a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>`;

const rels = (items: [string, string, string][]): string =>
  `<Relationships ${REL_NS}>${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

let tempDir = '';
let boxes: SlideTextBox[] = [];
const byText = (needle: string): SlideTextBox | undefined => boxes.find((b) => b.html.includes(needle));
const spanFor = (html: string, needle: string): string => {
  const idx = html.indexOf(needle);
  const open = html.lastIndexOf('<span', idx);
  return open >= 0 ? html.slice(open, html.indexOf('>', open) + 1) : '';
};

describe('pptx-io: inherited font, color and size from layout, master and theme', () => {
  beforeAll(async () => {
    tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-inherit-'));
    const zip = new JSZip();
    zip.file('ppt/presentation.xml', PRESENTATION);
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      rels([
        ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
        ['rId2', 'slide', 'slides/slide1.xml'],
        ['rId3', 'theme', 'theme/theme1.xml'],
      ]),
    );
    zip.file('ppt/slides/slide1.xml', SLIDE);
    zip.file('ppt/slides/_rels/slide1.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]));
    zip.file('ppt/slideLayouts/slideLayout1.xml', LAYOUT);
    zip.file(
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    );
    zip.file('ppt/slideMasters/slideMaster1.xml', MASTER);
    zip.file(
      'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      rels([
        ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
        ['rId2', 'theme', '../theme/theme1.xml'],
      ]),
    );
    zip.file('ppt/theme/theme1.xml', THEME);
    const filePath = path.join(tempDir, 'mostenire.pptx');
    await fs.writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }));
    boxes = (await importPptxToDeck(filePath)).deck.slides[0].boxes.filter(
      (b): b is SlideTextBox => b.kind === 'text',
    );
  });

  afterAll(async () => {
    if (tempDir !== '') await fs.rm(tempDir, { recursive: true, force: true });
  });

  it('I1: title takes color, size, bold and alignment from the layout, font from the master + theme', () => {
    const title = byText('Titlu moștenit');
    expect(title).toBeDefined();
    const span = spanFor(title!.html, 'Titlu moștenit');
    expect(span).toContain('color: #aa0b19');
    expect(span).toContain('font-size: 64px'); // 36 pt × 1.778
    expect(span).toContain("font-family: 'Cambria'");
    expect(title!.html).toContain('<strong>Titlu moștenit</strong>');
    expect(title!.html).toContain('text-align: right');
  });

  it('I2: body level 2 takes size, color (tx2 → dk2), font and alignment from the master bodyStyle', () => {
    const body = byText('Nivel doi');
    expect(body).toBeDefined();
    const span = spanFor(body!.html, 'Nivel doi');
    expect(span).toContain('font-size: 53px'); // 30 pt × 1.778
    expect(span).toContain('color: #1f497d');
    expect(span).toContain("font-family: 'Verdana'");
    expect(body!.html).toMatch(/<p style="text-align: center"><span[^>]*>Nivel doi/);
  });

  it('I3: an explicit run color and font win over everything inherited', () => {
    const body = byText('Ales explicit');
    const span = spanFor(body!.html, 'Ales explicit');
    expect(span).toContain('color: #00ff00');
    expect(span).toContain("font-family: 'Arial'");
    expect(span).toContain('font-size: 57px'); // level 1 body: 32 pt × 1.778 = 56.9
  });

  it('I4: a free text box uses the presentation default style (accent1 at 50% lightness, minor font)', () => {
    const box = byText('Casetă liberă');
    expect(box).toBeDefined();
    const span = spanFor(box!.html, 'Casetă liberă');
    expect(span).toContain('color: #800000');
    expect(span).toContain("font-family: 'Verdana'");
    // 18 pt × 1.778 = 32 px
    expect(span).toContain('font-size: 32px');
  });
});

describe('pptx-io: export keeps run colors and fonts; PatruFoi files keep following their theme', () => {
  const DECK: SlideDeck = {
    title: 'Culori.pptx',
    themeId: 'classic-blue',
    slides: [
      {
        id: 's1',
        layout: 'title-body',
        boxes: [
          {
            id: 't1',
            kind: 'text',
            x: 100,
            y: 120,
            w: 800,
            h: 200,
            role: 'body',
            html: `<p><span style="color: #aa0b19; font-family: 'Georgia', serif">Roșu ales</span> text obișnuit</p>`,
          },
        ],
      },
    ],
  };
  let slideXml = '';
  let reimported: SlideTextBox | undefined;

  beforeAll(async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-color-'));
    const filePath = path.join(dir, 'culori.pptx');
    await exportSlidesToPptx(filePath, DECK);
    const zip = await JSZip.loadAsync(await fs.readFile(filePath));
    slideXml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    reimported = (await importPptxToDeck(filePath)).deck.slides[0].boxes.find(
      (b): b is SlideTextBox => b.kind === 'text',
    );
    await fs.rm(dir, { recursive: true, force: true });
  });

  it('X1: the chosen color and font are written to the .pptx run', () => {
    expect(slideXml).toMatch(/<a:srgbClr val="AA0B19"\/>/i);
    expect(slideXml).toMatch(/<a:latin typeface="Georgia"/);
  });

  it('X2: after reopening, the chosen color and font come back', () => {
    const span = spanFor(reimported!.html, 'Roșu ales');
    expect(span).toContain('color: #aa0b19');
    expect(span).toContain("font-family: 'Georgia'");
  });

  it('X3: text without a chosen color gets no explicit color or font (it keeps following the theme)', () => {
    const html = reimported!.html;
    const idx = html.indexOf('text obișnuit');
    expect(idx).toBeGreaterThan(-1);
    const open = html.lastIndexOf('<span', idx);
    const close = html.lastIndexOf('</span>', idx);
    const insideSpan = open > close ? html.slice(open, html.indexOf('>', open) + 1) : '';
    expect(insideSpan).not.toContain('color:');
    expect(insideSpan).not.toContain('font-family:');
  });
});

describe('pptx-io: vertical text anchor (bodyPr anchor -> valign) (V093.1-R5)', () => {
  it('V1: inherits anchor from layout when slide omits it, lets slide anchor win, and preserves bottom on round-trip', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-valign-'));
    try {
      const zip = new JSZip();
      zip.file('ppt/presentation.xml', PRESENTATION);
      zip.file(
        'ppt/_rels/presentation.xml.rels',
        rels([
          ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
          ['rId2', 'slide', 'slides/slide1.xml'],
          ['rId3', 'theme', 'theme/theme1.xml'],
        ]),
      );
      zip.file('ppt/theme/theme1.xml', THEME);
      zip.file(
        'ppt/slideMasters/slideMaster1.xml',
        `<p:sldMaster ${NS}><p:cSld><p:spTree>
          <p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>${xfrm(457200, 274638, 8229600, 1500000)}<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>
          <p:sp><p:nvSpPr><p:cNvPr id="3" name="B"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>${xfrm(457200, 2000000, 8229600, 2500000)}<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:t>Body</a:t></a:r></a:p></p:txBody></p:sp>
        </p:spTree></p:cSld></p:sldMaster>`,
      );
      zip.file(
        'ppt/slideMasters/_rels/slideMaster1.xml.rels',
        rels([
          ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
          ['rId2', 'theme', '../theme/theme1.xml'],
        ]),
      );
      // Layout sets anchor="b" on title placeholder
      zip.file(
        'ppt/slideLayouts/slideLayout1.xml',
        `<p:sldLayout ${NS}><p:cSld><p:spTree>
          <p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr anchor="b"/><a:lstStyle/><a:p><a:r><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>
        </p:spTree></p:cSld></p:sldLayout>`,
      );
      zip.file(
        'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
        rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
      );
      // Slide: title omits anchor (inherits "b" from layout); body overrides with anchor="t" (wins over master "ctr")
      zip.file(
        'ppt/slides/slide1.xml',
        `<p:sld ${NS}><p:cSld><p:spTree>
          <p:sp><p:nvSpPr><p:cNvPr id="2" name="Titlu"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>${xfrm(457200, 274638, 8229600, 1500000)}<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Titlu jos</a:t></a:r></a:p></p:txBody></p:sp>
          <p:sp><p:nvSpPr><p:cNvPr id="3" name="Corp"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>${xfrm(457200, 2000000, 8229600, 2500000)}<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:r><a:t>Corp sus</a:t></a:r></a:p></p:txBody></p:sp>
        </p:spTree></p:cSld></p:sld>`,
      );
      zip.file(
        'ppt/slides/_rels/slide1.xml.rels',
        rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
      );

      const inPath = path.join(dir, 'valign-in.pptx');
      await fs.writeFile(inPath, await zip.generateAsync({ type: 'nodebuffer' }));
      const imported = await importPptxToDeck(inPath);
      const tbs = imported.deck.slides[0].boxes.filter((b): b is SlideTextBox => b.kind === 'text');
      const titleBox = tbs.find((b) => b.html.includes('Titlu jos'));
      const bodyBox = tbs.find((b) => b.html.includes('Corp sus'));

      expect(titleBox?.valign).toBe('bottom');
      // Slide anchor="t" beats master anchor="ctr" (default top -> omitted)
      expect(bodyBox?.valign).toBeUndefined();

      // Round-trip export -> reimport preserves bottom
      const outPath = path.join(dir, 'valign-out.pptx');
      await exportSlidesToPptx(outPath, imported.deck);
      const reimported = await importPptxToDeck(outPath);
      const reTitle = reimported.deck.slides[0].boxes.find(
        (b): b is SlideTextBox => b.kind === 'text' && b.html.includes('Titlu jos'),
      );
      expect(reTitle?.valign).toBe('bottom');
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });
});
