import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideBox, SlideDeck, SlideShapeBox, SlideTableBox, SlideImageBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { listOoxmlLosses } from '../../src/main/ooxml-losses';
import { applyGroup, walkSpTree, type GroupXfrm } from '../../src/main/pptx-tree';

// 16:9, 12192000 × 6858000 EMU: un px de planșă = 9525 EMU.
const E = 9525;
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (items: [string, string, string][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

const xfrm = (x: number, y: number, w: number, h: number, attrs = '') =>
  `<a:xfrm${attrs}><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`;
const rect = (name: string, geo: string, fill = '<a:grpFill/>') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="9" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${geo}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr></p:sp>`;
const group = (
  off: [number, number, number, number],
  ch: [number, number, number, number],
  inner: string,
  attrs = '',
  fill = '',
) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="8" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm${attrs}><a:off x="${off[0] * E}" y="${off[1] * E}"/><a:ext cx="${off[2] * E}" cy="${off[3] * E}"/><a:chOff x="${ch[0] * E}" y="${ch[1] * E}"/><a:chExt cx="${ch[2] * E}" cy="${ch[3] * E}"/></a:xfrm>${fill}</p:grpSpPr>${inner}</p:grpSp>`;
const connector = (geo: string, prst: string, ends: string, extra = '') =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="7" name="C"/><p:cNvCxnSpPr>${extra}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${geo}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:ln w="38100"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill>${ends}</a:ln></p:spPr></p:cxnSp>`;
const cell = (text: string, attrs = '', tcPr = '<a:tcPr/>') =>
  `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ro-RO" sz="1400"/><a:t>${text}</a:t></a:r></a:p></a:txBody>${tcPr}</a:tc>`;
const row = (cells: string) => `<a:tr h="${40 * E}">${cells}</a:tr>`;

const TABLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="Tabel"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${100 * E}" y="${520 * E}"/><a:ext cx="${600 * E}" cy="${120 * E}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="${200 * E}"/><a:gridCol w="${200 * E}"/><a:gridCol w="${200 * E}"/></a:tblGrid>${row(
  cell('Antet unit', ' gridSpan="2"') + cell('', ' hMerge="1"') + cell('Trei'),
)}${row(cell('Pe două rânduri', ' rowSpan="2"') + cell('a') + cell('b', '', '<a:tcPr anchor="ctr"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:tcPr>'))}${row(
  cell('', ' vMerge="1"') + cell('c') + cell('d'),
)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const PIC = `<p:pic><p:nvPicPr><p:cNvPr id="5" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:srcRect l="25000" r="25000" t="-10000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(900, 520, 200, 100, ' rot="5400000" flipH="1"')}</p:spPr></p:pic>`;

const TREE = [
  // Grup scalat de două ori, cu un grup oglindit înăuntru; umplerea vine de la grupul de sus.
  group(
    [100, 100, 400, 200],
    [0, 0, 200, 100],
    rect('A', xfrm(0, 0, 100, 50)) + group([100, 50, 100, 50], [0, 0, 100, 50], rect('B', xfrm(0, 0, 50, 50)), ' flipH="1"'),
    '',
    '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>',
  ),
  // Grup rotit cu 90°: copilul din stânga ajunge sus.
  group([640, 50, 200, 100], [640, 50, 200, 100], rect('R', xfrm(640, 50, 100, 100), '<a:solidFill><a:srgbClr val="0000FF"/></a:solidFill>'), ' rot="5400000"'),
  connector(xfrm(200, 400, 200, 100, ' flipV="1"'), 'straightConnector1', '<a:tailEnd type="triangle"/>', '<a:stCxn id="9" idx="1"/>'),
  connector(xfrm(600, 400, 0, 100), 'bentConnector3', '<a:headEnd type="triangle"/>'),
  connector(xfrm(700, 400, 100, 0), 'line', ''),
  TABLE,
  // Forma din rezervă intră o singură dată.
  `<mc:AlternateContent><mc:Choice Requires="a14">${rect('X', xfrm(1100, 100, 100, 100), '<a:solidFill><a:srgbClr val="123456"/></a:solidFill>')}</mc:Choice><mc:Fallback>${rect('X', xfrm(1100, 100, 100, 100), '<a:solidFill><a:srgbClr val="123456"/></a:solidFill>')}</mc:Fallback></mc:AlternateContent>`,
  PIC,
].join('');

const THEME = `<a:theme ${NS} name="T"><a:themeElements><a:clrScheme name="T"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2></a:clrScheme></a:themeElements></a:theme>`;

async function deckFile(dir: string): Promise<string> {
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels([['rId1', 'slide', 'slides/slide1.xml']]));
  zip.file('ppt/slides/slide1.xml', `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${TREE}</p:spTree></p:cSld></p:sld>`);
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    rels([
      ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
      ['rId2', 'image', '../media/image1.png'],
    ]),
  );
  zip.file('ppt/slideLayouts/slideLayout1.xml', `<p:sldLayout ${NS}><p:cSld><p:spTree/></p:cSld></p:sldLayout>`);
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]));
  zip.file('ppt/slideMasters/slideMaster1.xml', `<p:sldMaster ${NS}><p:cSld><p:spTree/></p:cSld></p:sldMaster>`);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([['rId1', 'theme', '../theme/theme1.xml']]));
  zip.file('ppt/theme/theme1.xml', THEME);
  zip.file('ppt/media/image1.png', PNG, { base64: true });
  const file = path.join(dir, 'obiecte.pptx');
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return file;
}

const place = (b: SlideBox) => [b.x, b.y, b.w, b.h];

describe('pptx: grupuri, conectori, tabele și decupare', () => {
  let dir = '';
  let source = '';
  let saved = '';
  let deck: SlideDeck;
  let again: SlideDeck;

  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-objects-'));
    source = await deckFile(dir);
    deck = (await importPptxToDeck(source)).deck;
    saved = path.join(dir, 'salvat.pptx');
    await exportSlidesToPptx(saved, deck);
    again = (await importPptxToDeck(saved)).deck;
  });

  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  const boxes = () => deck.slides[0].boxes;
  const shapes = () => boxes().filter((b): b is SlideShapeBox => b.kind === 'shape');
  const table = () => boxes().find((b): b is SlideTableBox => b.kind === 'table')!;

  it('transformă coordonatele copiilor: scalare, oglindire, rotire, grupuri imbricate, umplerea grupului', () => {
    const [a, b, r] = shapes();
    expect([place(a), a.fillColor]).toEqual([[100, 100, 200, 100], '#ff0000']);
    expect([place(b), b.fillColor]).toEqual([[400, 200, 100, 100], '#ff0000']);
    expect([place(r), r.fillColor, r.rot]).toEqual([[690, 0, 100, 100], '#0000ff', 90]);
    expect(shapes().filter((s) => s.fillColor === '#123456')).toHaveLength(1);
  });

  it('un copil rotit la 90° își schimbă scările între ele', () => {
    const g: GroupXfrm = { x: 0, y: 0, cx: 400, cy: 100, chX: 0, chY: 0, chCx: 100, chCy: 100, rot: 0, flipH: false, flipV: false };
    const out = applyGroup({ x: 0, y: 0, cx: 40, cy: 20, rot: 90, flipH: false, flipV: false }, g);
    expect([out.cx, out.cy, out.x + out.cx / 2, out.y + out.cy / 2]).toEqual([40, 80, 80, 10]);

    // Un grup oglindit întoarce și copilul: un conector din el își schimbă direcția.
    const mirrored = applyGroup({ x: 0, y: 0, cx: 40, cy: 20, rot: 30, flipH: false, flipV: true }, { ...g, flipH: true });
    expect([mirrored.flipH, mirrored.flipV, mirrored.rot, mirrored.x]).toEqual([true, true, 330, 240]);
  });

  it('parcurge o singură dată, în ordinea din fișier', () => {
    const walk = walkSpTree(`<p:spTree>${TREE}</p:spTree>`);
    expect(walk.elements.map((e) => e.kind)).toEqual(['sp', 'sp', 'sp', 'cxnSp', 'cxnSp', 'cxnSp', 'graphicFrame', 'sp', 'pic']);
    expect(walk.groups).toBe(3);
  });

  it('citește conectorii cu direcția, culoarea din temă și vârfurile lor', () => {
    const lines = shapes().filter((s) => s.shape === 'line' || s.shape === 'arrow');
    expect(lines).toHaveLength(3);
    const [up, down, flat] = lines;
    expect([up.shape, place(up), up.lineEnds, up.strokeColor, up.strokeWidth]).toEqual(['arrow', [200, 400, 200, 100], [0, 1, 1, 0], '#c0504d', 3]);
    // Al doilea e cotit: de la G3 își păstrează geometria în loc să devină linie dreaptă.
    expect([down.shape, down.headArrow, place(down), down.art?.prst]).toEqual(['line', true, [592, 400, 16, 100], 'bentConnector3']);
    expect([flat.lineEnds, place(flat)]).toEqual([undefined, [700, 380, 100, 40]]);
  });

  it('citește tabelul: grila, unirile, stilul implicit din PowerPoint și umplerea proprie', () => {
    const t = table();
    expect([place(t), t.cols]).toEqual([[100, 520, 600, 120], [200, 200, 200]]);
    const [head, second, third] = t.rows.map((r) => r.cells);
    expect([head[0].colSpan, head[1].covered, second[0].rowSpan, third[0].covered]).toEqual([2, true, 2, true]);
    expect([head[0].fill, head[0].color]).toEqual(['#4f81bd', '#ffffff']);
    expect(head[0].html).toContain('<strong>Antet unit</strong>');
    // band1H = 40% din accent, calculat în lumină liniară (ca PowerPoint).
    expect(second[1].fill).toBe('#d0d8e8');
    expect([second[2].fill, second[2].valign]).toEqual(['#00ff00', 'middle']);
    expect(head[2].borders?.[2]).toEqual({ color: '#ffffff', width: 4 });
  });

  it('citește decuparea, rotirea și oglindirea imaginii', () => {
    const img = boxes().find((b): b is SlideImageBox => b.kind === 'image')!;
    expect([img.crop, img.rot, img.flipH, place(img)]).toEqual([{ l: 0.25, t: -0.1, r: 0.25, b: 0 }, 90, true, [900, 520, 200, 100]]);
  });

  it('scrie un tabel PowerPoint adevărat, liniile întoarse și decuparea, cu id-uri diferite', async () => {
    const zip = await JSZip.loadAsync(await fs.readFile(saved));
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect(xml.match(/<a:tbl>/g)).toHaveLength(1);
    expect(xml).toContain('gridSpan="2"');
    expect(xml).toContain('rowSpan="2"');
    expect(xml.match(/<a:gridCol w="1905000"\/>/g)).toHaveLength(3);
    expect(xml).toContain('<a:srcRect l="25000" t="-10000" r="25000" b="0"/>');
    expect(xml).not.toContain('PFCrop');
    expect(xml).toContain('<a:headEnd type="triangle"/>');
    expect(xml).toMatch(/<a:xfrm flipV="1">/);
    const ids = [...xml.matchAll(/<p:cNvPr\b[^>]*?\sid="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it('scrie grupurile la loc, cu copiii pe coordonatele lor', async () => {
    const xml = await (await JSZip.loadAsync(await fs.readFile(saved))).file('ppt/slides/slide1.xml')!.async('string');
    const walk = walkSpTree(xml);
    expect(walk.groups).toBeGreaterThan(0);
    expect(walk.elements.filter((e) => e.group).length).toBe(walkSpTree(`<p:spTree>${TREE}</p:spTree>`).elements.filter((e) => e.group).length);
    expect(xml).toMatch(/<a:chOff x="(\d+)" y="(\d+)"\/>/);
    const moved = structuredClone(deck);
    const member = moved.slides[0].boxes.find((b) => b.group)!;
    member.x += 10;
    const target = path.join(dir, 'mutat.pptx');
    await exportSlidesToPptx(target, moved);
    const after = (await importPptxToDeck(target)).deck.slides[0].boxes;
    expect(after.filter((b) => b.group).map((b) => b.x)).toEqual(moved.slides[0].boxes.filter((b) => b.group).map((b) => b.x));
  });

  it('redeschide ce a salvat la fel', () => {
    const bare = (d: SlideDeck) =>
      d.slides[0].boxes.map((b) => {
        const { id: _id, ...rest } = b;
        if (rest.kind === 'table') {
          return { ...rest, rows: rest.rows.map((r) => ({ h: r.h, cells: r.cells.map(({ html: _h, color: _c, ...c }) => c) })) };
        }
        return rest;
      });
    expect(bare(again)).toEqual(bare(deck));
    const t = again.slides[0].boxes.find((b): b is SlideTableBox => b.kind === 'table')!;
    expect(t.rows[0].cells[0].html).toContain('Antet unit');
    expect(t.rows[0].cells[0].html).toContain('color: #ffffff');
    expect(t.rows[0].cells[0].html).toContain('<strong>');
  });

  it('anunță ce se pierde, nu și tabelele sau obiectele din grupuri', async () => {
    expect(await listOoxmlLosses(await fs.readFile(source), '.pptx')).toEqual([
      'legăturile conectorilor cu formele',
      'stilul tabelelor (rămâne ca formatare a celulelor)',
    ]);
  });
});
