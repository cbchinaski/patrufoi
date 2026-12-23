import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideItem, SlideTextBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { listOoxmlLosses } from '../../src/main/ooxml-losses';
import { duplicateSlideItem } from '../../src/renderer/modules/slides/slides-model';

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (items: [string, string, string][]): string =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

const sp = (ph: string, body: string, bodyPr = '<a:bodyPr/>', spPr = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr><p:txBody>${bodyPr}<a:lstStyle/>${body}</p:txBody></p:sp>`;
const r = (text: string, rPr = '<a:rPr lang="ro-RO"/>'): string => `<a:r>${rPr}<a:t>${text}</a:t></a:r>`;
const slide = (shapes: string): string => `<p:sld ${NS}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`;
const notesPage = (body: string, extra = ''): string =>
  `<p:notes ${NS}><p:cSld><p:spTree>${sp('<p:ph type="sldImg"/>', '<a:p/>')}${sp('<p:ph type="hdr" sz="quarter"/>', `<a:p>${r('ANTET')}</a:p>`)}${sp('<p:ph type="body" idx="1"/>', body)}${sp('<p:ph type="sldNum" sz="quarter" idx="10"/>', '<a:p><a:fld id="{1}" type="slidenum"><a:t>7</a:t></a:fld></a:p>')}${extra}</p:spTree></p:cSld></p:notes>`;

const box = (x: number, y: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1000000" cy="500000"/></a:xfrm>`;

async function sourcePptx(file: string): Promise<void> {
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    rels([
      ['rId1', 'slide', 'slides/slide1.xml'],
      ['rId2', 'slide', 'slides/slide2.xml'],
    ]),
  );
  zip.file(
    'ppt/slides/slide1.xml',
    slide(
      sp('', `<a:p>${r('versus')}</a:p>`, '<a:bodyPr wrap="none"/>', box(1000000, 1000000)) +
        sp('', `<a:p>${r('centrat')}</a:p>`, '<a:bodyPr wrap="none" anchorCtr="1"/>', box(3000000, 1000000)) +
        sp('', `<a:p><a:pPr marL="457200"/>${r('Indentat')}</a:p>`, '<a:bodyPr wrap="square"/>', box(5000000, 1000000)),
    ),
  );
  zip.file('ppt/slides/slide2.xml', slide(sp('', `<a:p>${r('Al doilea')}</a:p>`, '<a:bodyPr/>', box(1000000, 1000000))));
  // Numele paginii de note nu urmează numărul slide-ului: contează relația.
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels([['rId9', 'notesSlide', '../notesSlides/notesSlide7.xml']]));
  zip.file(
    'ppt/notesSlides/notesSlide7.xml',
    notesPage(
      `<a:p/><a:p>${r('Ședință &amp; țară &lt;1&gt;')}<a:br><a:rPr lang="ro-RO"/></a:br>${r('rândul doi &#x21D2;')}</a:p><a:p><a:pPr/><a:endParaRPr lang="ro-RO"/></a:p><a:p>${r('Pagina ')}<a:fld id="{2}" type="slidenum"><a:t>7</a:t></a:fld></a:p><a:p/>`,
    ),
  );
  zip.file('ppt/notesSlides/notesSlide1.xml', notesPage(`<a:p>${r('NU E A NIMĂNUI')}</a:p>`));
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
}

const NOTES = '\nȘedință & țară <1>\nrândul doi ⇒\n\nPagina ';

describe('notele vorbitorului și rândurile care nu se rup', () => {
  let dir: string;
  let deck: SlideDeck;
  let out: JSZip;
  let again: SlideDeck;

  beforeAll(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-notes-'));
    await sourcePptx(path.join(dir, 'in.pptx'));
    deck = (await importPptxToDeck(path.join(dir, 'in.pptx'))).deck;
    await exportSlidesToPptx(path.join(dir, 'out.pptx'), deck);
    out = await JSZip.loadAsync(await fs.readFile(path.join(dir, 'out.pptx')));
    again = (await importPptxToDeck(path.join(dir, 'out.pptx'))).deck;
  });
  afterAll(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  const part = async (name: string): Promise<string> => (await out.file(name)?.async('string')) ?? '';
  const texts = (d: SlideDeck) => d.slides[0].boxes as SlideTextBox[];

  it('citește doar caseta body a paginii legate de slide, cu rândurile ei', () => {
    expect(deck.slides[0].notes).toBe(NOTES.replace(/\s+$/, ''));
    expect(deck.slides[1]).not.toHaveProperty('notes');
  });

  it('scrie un paragraf pe rând și nu lasă pagini de note goale', async () => {
    const xml = await part('ppt/notesSlides/notesSlide1.xml');
    const body = xml.match(/<p:ph type="body"[\s\S]*?<\/p:sp>/)![0];
    expect(body.match(/<a:p>/g)).toHaveLength(5);
    expect(body).toContain('<a:t>Ședință &amp; țară &lt;1&gt;</a:t>');
    expect(body).toContain('<a:p><a:endParaRPr lang="ro-RO" dirty="0"/></a:p>');
    expect(out.file('ppt/notesSlides/notesSlide2.xml')).toBeNull();
    expect(await part('ppt/slides/_rels/slide2.xml.rels')).not.toContain('notesSlide');
    expect(await part('[Content_Types].xml')).not.toContain('notesSlide2.xml');
    expect(await part('[Content_Types].xml')).toContain('notesSlide1.xml');
    expect(again.slides[0].notes).toBe(deck.slides[0].notes);
    expect(again.slides[1]).not.toHaveProperty('notes');
  });

  it('curăță din note caracterele pe care XML nu le primește', async () => {
    const file = path.join(dir, 'ctrl.pptx');
    const slideItem: SlideItem = { ...deck.slides[1], notes: 'unu\u000Bdoi\u0001\r\ntrei   \n\n' };
    await exportSlidesToPptx(file, { ...deck, slides: [slideItem] });
    expect((await importPptxToDeck(file)).deck.slides[0].notes).toBe('unu\ndoi\ntrei');
  });

  it('copia unui slide ia și notele', () => {
    expect(duplicateSlideItem(deck.slides[0]).notes).toBe(deck.slides[0].notes);
    expect(duplicateSlideItem(deck.slides[1])).not.toHaveProperty('notes');
  });

  it('wrap="none" și anchorCtr rămân după salvare', async () => {
    for (const d of [deck, again]) {
      const [versus, centred, indented] = texts(d);
      expect(versus.noWrap).toBe(true);
      expect(versus).not.toHaveProperty('anchorCtr');
      expect(centred).toMatchObject({ noWrap: true, anchorCtr: true });
      expect(indented).not.toHaveProperty('noWrap');
    }
    const xml = await part('ppt/slides/slide1.xml');
    const bodies = xml.match(/<a:bodyPr[^>]*>/g)!;
    expect(bodies[0]).toContain('wrap="none"');
    expect(bodies[0]).not.toContain('anchorCtr');
    expect(bodies[1]).toContain('anchorCtr="1"');
    expect(bodies[1]).toContain('wrap="none"');
    expect(bodies[2]).toContain('wrap="square"');
    expect(xml).not.toMatch(/[\uE000-\uF8FF]/);
  });

  it('marginea din stânga a unui paragraf fără bulină se vede și se păstrează', async () => {
    // 0,5 in pe un slide de 10 in lățime = 64 px din 1280.
    for (const d of [deck, again]) expect(texts(d)[2].html).toContain('margin-left: 64px');
    expect(await part('ppt/slides/slide1.xml')).toMatch(/<a:pPr[^>]* marL="457200" indent="0"/);
  });

  it('anunță formatarea notelor, nu și textul păstrat', async () => {
    const losses = async (body: string, extra = '') => {
      const zip = new JSZip();
      zip.file('ppt/notesSlides/notesSlide1.xml', notesPage(body, extra));
      return listOoxmlLosses(await zip.generateAsync({ type: 'nodebuffer' }), '.pptx');
    };
    expect(await losses(`<a:p>${r('simplu', '<a:rPr lang="ro-RO" b="0" u="none" baseline="0"/>')}<a:endParaRPr b="1"/></a:p>`)).toEqual([]);
    for (const rPr of ['<a:rPr b="1"/>', '<a:rPr i="1"/>', '<a:rPr u="sng"/>', '<a:rPr><a:solidFill/></a:rPr>']) {
      expect(await losses(`<a:p>${r('x', rPr)}</a:p>`)).toEqual(['formatarea notelor vorbitorului']);
    }
    expect(await losses(`<a:p><a:pPr><a:buChar char="•"/></a:pPr>${r('punct')}</a:p>`)).toEqual([
      'formatarea notelor vorbitorului',
    ]);
    // O casetă de text adăugată pe pagina de note nu se păstrează.
    expect(await losses(`<a:p>${r('simplu')}</a:p>`, sp('', `<a:p>${r('în plus')}</a:p>`))).toEqual([
      'notele vorbitorului (la un slide)',
    ]);
  });
});
