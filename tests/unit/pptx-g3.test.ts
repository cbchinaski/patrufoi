import { execFile } from 'child_process';
import { existsSync, promises as fs } from 'fs';
import os from 'os';
import path from 'path';
import { promisify } from 'util';
import { gzipSync } from 'zlib';
import JSZip from 'jszip';
import { Document, ImageRun, Packer, Paragraph } from 'docx';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { importDocxToHtml } from '../../src/main/docx-io';
import { listOoxmlLosses } from '../../src/main/ooxml-losses';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { smoothStops } from '../../src/renderer/modules/slides/ShapeArt';
import { evaluateGeometry } from '../../src/renderer/modules/slides/geom/evaluate';
import { PRESET_NAMES, presetGeometry } from '../../src/renderer/modules/slides/geom/presets';
import type { SlideBox, SlideDeck } from '../../src/shared/types';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const ns =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const E = 9525;
const rel = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
const rels = (...items: string[]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
const xfrm = (x: number, y: number, w: number, h: number) => `<a:xfrm><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`;
const solid = (hex: string) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const sp = (name: string, spPr: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${name.length + 2}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}</p:spPr></p:sp>`;

const CUSTOM =
  '<a:custGeom><a:avLst/><a:gdLst><a:gd name="mid" fmla="*/ w 1 2"/></a:gdLst><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>' +
  '<a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="0"/></a:lnTo><a:cubicBezTo><a:pt x="100" y="50"/><a:pt x="50" y="100"/><a:pt x="0" y="100"/></a:cubicBezTo><a:close/></a:path>' +
  '<a:path fill="none"><a:moveTo><a:pt x="mid" y="t"/></a:moveTo><a:arcTo wR="mid" hR="hd2" stAng="3cd4" swAng="cd4"/></a:path></a:pathLst></a:custGeom>';
const GRADIENT =
  '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="2700000" scaled="0"/></a:gradFill>';
const SHADOW =
  '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>';

const TREE = [
  sp('Libera', `${xfrm(50, 50, 200, 200)}${CUSTOM}${solid('00AA00')}`),
  sp('Degrade', `${xfrm(300, 50, 200, 100)}<a:prstGeom prst="star5"><a:avLst/></a:prstGeom>${GRADIENT}${SHADOW}`),
  sp('Model', `${xfrm(550, 50, 200, 100)}<a:prstGeom prst="chevron"><a:avLst><a:gd name="adj" fmla="val 30000"/></a:avLst></a:prstGeom><a:pattFill prst="ltUpDiag"><a:fgClr><a:srgbClr val="112233"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill><a:ln w="25400">${solid('000000')}<a:prstDash val="dash"/></a:ln>`),
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="20" name="Cot"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(100, 400, 300, 100)}<a:prstGeom prst="bentConnector3"><a:avLst/></a:prstGeom><a:ln w="28575">${solid('FF00FF')}<a:tailEnd type="stealth"/></a:ln></p:spPr></p:cxnSp>`,
  `<p:pic><p:nvPicPr><p:cNvPr id="21" name="Meta"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(600, 300, 200, 150)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`,
].join('');

/** Un WMF cu un dreptunghi de 100 × 80. */
function wmf(): Buffer {
  const record = (fn: number, ...args: number[]) => {
    const b = Buffer.alloc(6 + args.length * 2);
    b.writeUInt32LE(3 + args.length, 0);
    b.writeUInt16LE(fn, 4);
    args.forEach((v, i) => b.writeInt16LE(v, 6 + i * 2));
    return b;
  };
  const body = Buffer.concat([record(0x020b, 0, 0), record(0x020c, 80, 100), record(0x041b, 70, 90, 10, 10), record(0)]);
  const head = Buffer.alloc(18);
  head.writeUInt16LE(1, 0);
  head.writeUInt16LE(9, 2);
  head.writeUInt16LE(0x0300, 4);
  head.writeUInt32LE((18 + body.length) / 2, 6);
  head.writeUInt32LE(7, 12);
  return Buffer.concat([head, body]);
}

async function deckFile(dir: string): Promise<string> {
  const zip = new JSZip();
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml')));
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:bg><p:bgPr>${GRADIENT}<a:effectLst/></p:bgPr></p:bg><p:spTree>${TREE}</p:spTree></p:cSld></p:sld>`);
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels(rel('rId2', 'image', '../media/image1.wmf')));
  zip.file('ppt/media/image1.wmf', wmf());
  const file = path.join(dir, 'g3.pptx');
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return file;
}

const render = async () => Buffer.from(PNG, 'base64');
type ArtBox = Extract<SlideBox, { kind: 'shape' }>;
const artOf = (deck: SlideDeck, name: string) =>
  deck.slides[0].boxes.find((b) => 'art' in b && b.art?.name === name) as ArtBox & { art: NonNullable<ArtBox['art']> };

describe('G3: geometriile', () => {
  it('toate formele predefinite dau căi cu numere, și în casete înguste', () => {
    expect(PRESET_NAMES.length).toBeGreaterThan(170);
    const bad: string[] = [];
    for (const name of PRESET_NAMES) {
      for (const [w, h] of [[200, 100], [20, 300]]) {
        const out = evaluateGeometry(presetGeometry(name)!, w, h);
        const d = out.paths.map((p) => p.d).join(' ');
        if (!d || /NaN|Infinity|undefined/.test(d) || out.text.some((v) => !Number.isFinite(v))) bad.push(name);
      }
    }
    expect(bad).toEqual([]);
  });

  it('săgeata ia vârful din avLst', () => {
    const d = (adj2: number) => evaluateGeometry(presetGeometry('rightArrow', { adj2: `val ${adj2}` })!, 200, 100).paths[0].d;
    expect(d(50000)).toContain('150 ');
    expect(d(100000)).toContain('100 ');
  });

  it('degradeul primește opriri intermediare în lumină liniară', () => {
    const stops = smoothStops([
      { pos: 0, color: '#000000' },
      { pos: 1, color: '#ffffff' },
    ]);
    expect(stops.length).toBeGreaterThan(5);
    // La mijloc: 50% lumină, adică mult peste griul sRGB #808080.
    expect(stops.find((s) => s.pos === 0.5)!.color).toBe('#bcbcbc');
  });
});

describe('G3: .pptx cu forme, degradeuri, modele, umbre și metafișiere', () => {
  let dir = '';
  let source = '';
  let deck: SlideDeck;
  let again: SlideDeck;
  let xml = '';
  let zip: JSZip;

  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-g3-'));
    source = await deckFile(dir);
    deck = (await importPptxToDeck(source, { renderMetafile: render })).deck;
    const saved = path.join(dir, 'salvat.pptx');
    await exportSlidesToPptx(saved, deck);
    zip = await JSZip.loadAsync(await fs.readFile(saved));
    xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    again = (await importPptxToDeck(saved, { renderMetafile: render })).deck;
  });

  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  it('citește geometria, umplerile, conturul și umbra', () => {
    expect(artOf(deck, 'Libera').art.custom?.paths).toHaveLength(2);
    expect(artOf(deck, 'Degrade').art).toMatchObject({ prst: 'star5', fill: { type: 'gradient', kind: 'linear', angle: 45 } });
    expect(artOf(deck, 'Degrade').art.shadow).toBeDefined();
    expect(artOf(deck, 'Model').art).toMatchObject({ prst: 'chevron', fill: { type: 'pattern', preset: 'ltUpDiag' }, line: { dash: 'dash' } });
    expect(artOf(deck, 'Cot').art).toMatchObject({ connector: true, line: { tail: { type: 'stealth' } } });
    expect(deck.slides[0].backgroundFill?.paint.type).toBe('gradient');
    const picture = deck.slides[0].boxes.find((b) => b.kind === 'image')!;
    expect(picture).toMatchObject({ src: `data:image/png;base64,${PNG}`, original: expect.stringMatching(/^data:image\/x-wmf;/) });
  });

  it('scrie la loc obiectele reale, nu imagini', async () => {
    expect(xml).toContain('<a:custGeom>');
    expect(xml).toContain('<a:arcTo');
    expect(xml).toContain('prst="star5"');
    expect(xml).toContain('<a:gradFill');
    expect(xml).toContain('<a:outerShdw');
    expect(xml).toContain('<a:pattFill prst="ltUpDiag">');
    expect(xml).toContain('<a:prstDash val="dash"/>');
    expect(xml).toMatch(/<p:cxnSp>[\s\S]*bentConnector3[\s\S]*type="stealth"/);
    expect(xml.match(/<p:pic>/g)).toHaveLength(1);
    // Metafișierul original, cu extensia și tipul lui.
    const media = Object.keys(zip.files).find((n) => /^ppt\/media\/.*\.wmf$/.test(n))!;
    expect((await zip.file(media)!.async('nodebuffer')).equals(wmf())).toBe(true);
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('Extension="wmf"');
  });

  it('la redeschidere arată la fel', () => {
    for (const name of ['Libera', 'Degrade', 'Model', 'Cot']) {
      const { xml: _a, ...first } = artOf(deck, name).art;
      const { xml: _b, ...second } = artOf(again, name).art;
      expect(second, name).toEqual(first);
    }
    expect(again.slides[0].backgroundFill?.paint).toEqual(deck.slides[0].backgroundFill?.paint);
  });

  it('nu mai anunță pierderea formelor, a conectorilor cotiți sau a vârfurilor', async () => {
    expect(await listOoxmlLosses(await fs.readFile(source), '.pptx')).toEqual([]);
  });

  it('o culoare aleasă de om ia locul degradeului', async () => {
    const boxes = deck.slides[0].boxes.map((b) => ('art' in b && b.art?.name === 'Degrade' ? ({ ...b, fillColor: '#123456' } as SlideBox) : b));
    const out = path.join(dir, 'schimbat.pptx');
    await exportSlidesToPptx(out, { ...deck, slides: [{ ...deck.slides[0], boxes }] });
    const slide = await (await JSZip.loadAsync(await fs.readFile(out))).file('ppt/slides/slide1.xml')!.async('string');
    const star = (slide.match(/<p:sp>[\s\S]*?<\/p:sp>/g) ?? []).find((s) => s.includes('prst="star5"'))!;
    expect(star).toContain('<a:srgbClr val="123456"/>');
    expect(star).not.toContain('<a:gradFill');
  });

  it('în Scriitor WMF se desenează, iar originalul rămâne în spate', async () => {
    const file = path.join(dir, 'meta.docx');
    const image = new ImageRun({ type: 'png', data: Buffer.from(PNG, 'base64'), transformation: { width: 100, height: 80 } });
    const docx = await JSZip.loadAsync(await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph({ children: [image] })] }] })));
    const media = Object.keys(docx.files).find((n) => /^word\/media\/.*\.png$/.test(n))!;
    const renamed = media.replace(/png$/, 'wmf');
    docx.file(renamed, wmf());
    docx.remove(media);
    const docRels = await docx.file('word/_rels/document.xml.rels')!.async('string');
    docx.file('word/_rels/document.xml.rels', docRels.replace(media.slice('word/'.length), renamed.slice('word/'.length)));
    const types = await docx.file('[Content_Types].xml')!.async('string');
    docx.file('[Content_Types].xml', types.replace('<Default ', '<Default Extension="wmf" ContentType="image/x-wmf"/><Default '));
    await fs.writeFile(file, await docx.generateAsync({ type: 'nodebuffer' }));

    expect((await importDocxToHtml(file)).html).toContain('PatruFoi nu o poate desena');
    const drawn = await importDocxToHtml(file, undefined, render);
    expect(drawn.html).toContain(`src="data:image/png;base64,${PNG}"`);
    expect(drawn.html).toContain('data-pf-original="data:image/x-wmf;base64,');
  });
});

const core = path.join(__dirname, '..', '..', 'native', 'patrufoi-core', 'dist', 'x64', 'patrufoi-core.exe');

describe.skipIf(process.platform !== 'win32' || !existsSync(core))('G3: comanda nativă pentru metafișiere', () => {
  let dir = '';
  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-g3-meta-'));
  });
  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  const run = async (name: string, data: Buffer) => {
    const input = path.join(dir, name);
    await fs.writeFile(input, data);
    const output = `${input}.png`;
    await promisify(execFile)(core, ['image', 'metafile', input, output, '400'], { timeout: 20_000 });
    return fs.readFile(output);
  };

  it('desenează WMF și varianta comprimată .wmz', async () => {
    for (const [name, data] of [['a.wmf', wmf()], ['b.wmz', gzipSync(wmf())]] as const) {
      const png = await run(name, data);
      expect(png.subarray(1, 4).toString(), name).toBe('PNG');
    }
  });

  it('un fișier stricat dă eroare, fără PNG', async () => {
    await expect(run('rau.emf', Buffer.from('nu sunt un metafisier'))).rejects.toThrow();
    expect(existsSync(path.join(dir, 'rau.emf.png'))).toBe(false);
  });
});
