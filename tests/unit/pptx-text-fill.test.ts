import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideShapeBox, SlideTextBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { slideHtmlForDisplay, smallestExplicitFontPx } from '../../src/shared/slide-text';

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (items: [string, string, string][]): string =>
  `<Relationships ${REL_NS}>${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

const THEME = `<a:theme ${NS} name="T"><a:themeElements><a:clrScheme name="T">
<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
<a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>
</a:clrScheme><a:fontScheme name="T"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`;

const xfrm = (y: number): string => `<a:xfrm><a:off x="457200" y="${y}"/><a:ext cx="4000000" cy="700000"/></a:xfrm>`;
const geom = (prst: string): string => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`;
const sp = (opts: { ph?: string; spPr?: string; style?: string; body?: string; name?: string }): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="${opts.name ?? 'S'}"/><p:cNvSpPr/><p:nvPr>${opts.ph ?? ''}</p:nvPr></p:nvSpPr><p:spPr>${opts.spPr ?? ''}</p:spPr>${opts.style ?? ''}${
    opts.body !== undefined ? `<p:txBody><a:bodyPr/><a:lstStyle/>${opts.body}</p:txBody>` : ''
  }</p:sp>`;
const r = (text: string, rPr = '<a:rPr lang="en-US"/>'): string => `<a:r>${rPr}<a:t>${text}</a:t></a:r>`;
const p = (inner: string, pPr = ''): string => `<a:p>${pPr}${inner}</a:p>`;

const style = (fillIdx: number, lnIdx: number): string =>
  `<p:style><a:lnRef idx="${lnIdx}"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="${fillIdx}"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>`;

const MASTER = `<p:sldMaster ${NS}><p:cSld><p:spTree>
${sp({ name: 'masterArt', spPr: `${xfrm(6000000)}${geom('rect')}<a:solidFill><a:srgbClr val="111111"/></a:solidFill>` })}
${sp({ ph: '<p:ph type="title"/>', spPr: xfrm(200000) })}
${sp({ ph: '<p:ph type="body" idx="1"/>', spPr: `${xfrm(1200000)}<a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill>` })}
</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"/>
<p:txStyles><p:titleStyle><a:lvl1pPr><a:buNone/><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle>
<p:bodyStyle><a:lvl1pPr><a:buChar char="•"/><a:defRPr sz="1800"/></a:lvl1pPr><a:lvl2pPr><a:buChar char="–"/><a:defRPr sz="1800"/></a:lvl2pPr></p:bodyStyle></p:txStyles></p:sldMaster>`;

const layout = (rootAttr: string, titleDef: string): string => `<p:sldLayout ${NS}${rootAttr}><p:cSld><p:spTree>
${sp({ name: 'layoutArt', spPr: `${xfrm(5000000)}${geom('rect')}<a:solidFill><a:srgbClr val="222222"/></a:solidFill>` })}
<p:sp><p:nvSpPr><p:cNvPr id="3" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr${titleDef}/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp>
</p:spTree></p:cSld></p:sldLayout>`;

const title = (body: string): string => sp({ ph: '<p:ph type="title"/>', body });
const bodyPh = (body: string, spPr = ''): string => sp({ ph: '<p:ph idx="1"/>', spPr, body });
const slide = (shapes: string, rootAttr = ''): string => `<p:sld ${NS}${rootAttr}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`;

const lum = '<a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>';

const SLIDES: { xml: string; layout: 1 | 2 }[] = [
  // 1: rânduri, paragrafe goale, buline, niveluri, numerotare
  {
    layout: 1,
    xml: slide(
      title(p(`<a:br/>${r('Titlu')}<a:br><a:rPr lang="en-US"/></a:br>${r('pe două')}`)) +
        bodyPh(
          p('') +
            p(r('Unu')) +
            p(r('Doi'), '<a:pPr lvl="1"/>') +
            p('') +
            p(r('Fara'), '<a:pPr><a:buNone/></a:pPr>') +
            p(r('Prim'), '<a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr>') +
            p('') +
            p(r('Al doilea'), '<a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr>') +
            p(''),
        ),
    ),
  },
  // 2: slide cu grafica ascunsă
  { layout: 1, xml: slide(title(p(r('Ascuns'))), ' showMasterSp="0"') },
  // 3: aranjament care ascunde doar modelul; majuscule din aranjament; titlu îngroșat
  {
    layout: 2,
    xml: slide(
      title(p(r('mare') + r(' Normal', '<a:rPr lang="en-US" cap="none"/>'))) +
        bodyPh(p(r('mic', '<a:rPr lang="en-US" cap="small"/>'), '<a:pPr><a:buNone/></a:pPr>')),
    ),
  },
  // 4: umpleri
  {
    layout: 1,
    xml: slide(
      sp({ spPr: `${xfrm(100000)}${geom('rect')}`, style: style(1, 2), body: p(r('Din stil', '<a:rPr lang="en-US" b="1"/>')) }) +
        sp({ spPr: `${xfrm(900000)}${geom('ellipse')}<a:solidFill>${lum}</a:solidFill>`, body: p(r('Tema')) }) +
        sp({
          spPr: `${xfrm(1700000)}${geom('roundRect')}<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill>`,
          body: p(r('Degrade')),
        }) +
        sp({ spPr: `${xfrm(2500000)}${geom('rect')}<a:noFill/>`, style: style(1, 0), body: p(r('Fara umplere')) }) +
        sp({ spPr: `${xfrm(3300000)}${geom('cloud')}<a:solidFill>${lum}</a:solidFill>`, body: p(r('Nor')) }) +
        sp({ spPr: `${xfrm(4100000)}${geom('rect')}`, style: style(1, 0) }) +
        bodyPh(p(r('Mostenit'), '<a:pPr><a:buNone/></a:pPr>')),
    ),
  },
  // 5: noFill pe placeholder oprește moștenirea din model
  { layout: 1, xml: slide(bodyPh(p(r('Oprit')), '<a:noFill/>')) },
];

async function buildDeck(file: string): Promise<void> {
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldIdLst>${SLIDES.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('')}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels(SLIDES.map((_, i) => [`rId${i + 1}`, 'slide', `slides/slide${i + 1}.xml`])));
  SLIDES.forEach((s, i) => {
    zip.file(`ppt/slides/slide${i + 1}.xml`, s.xml);
    zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, rels([['rId1', 'slideLayout', `../slideLayouts/slideLayout${s.layout}.xml`]]));
  });
  zip.file('ppt/slideLayouts/slideLayout1.xml', layout('', ''));
  zip.file('ppt/slideLayouts/slideLayout2.xml', layout(' showMasterSp="0"', ' b="1" cap="all"'));
  for (const n of [1, 2]) {
    zip.file(`ppt/slideLayouts/_rels/slideLayout${n}.xml.rels`, rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]));
  }
  zip.file('ppt/slideMasters/slideMaster1.xml', MASTER);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([['rId1', 'theme', '../theme/theme1.xml']]));
  zip.file('ppt/theme/theme1.xml', THEME);
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
}

let dir = '';
let first: SlideDeck;
let second: SlideDeck;
let exported: string[] = [];

const texts = (deck: SlideDeck, i: number): SlideTextBox[] =>
  deck.slides[i].boxes.filter((b): b is SlideTextBox => b.kind === 'text');
const box = (deck: SlideDeck, i: number, needle: string): SlideTextBox => {
  const found = texts(deck, i).find((b) => b.html.includes(needle));
  if (!found) throw new Error(`lipsește caseta ${needle}`);
  return found;
};
const fills = (deck: SlideDeck, i: number): string[] =>
  (deck.slides[i].backdrop ?? []).map((b) => (b.kind === 'shape' ? (b.fillColor ?? '') : b.kind));

beforeAll(async () => {
  dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-textfill-'));
  const src = path.join(dir, 'sursa.pptx');
  const out = path.join(dir, 'salvat.pptx');
  await buildDeck(src);
  first = (await importPptxToDeck(src)).deck;
  await exportSlidesToPptx(out, first);
  second = (await importPptxToDeck(out)).deck;
  const zip = await JSZip.loadAsync(await fs.readFile(out));
  exported = await Promise.all(SLIDES.map((_, i) => zip.file(`ppt/slides/slide${i + 1}.xml`)!.async('string')));
});

afterAll(async () => {
  await fs.rm(dir, { recursive: true, force: true });
});

describe('P6: ruperi de rând și paragrafe goale', () => {
  it('<a:br> devine <br>, inclusiv la începutul paragrafului', () => {
    expect(box(first, 0, 'Titlu').html.replace(/<span[^>]*>|<\/span>/g, '')).toBe('<h2><br>Titlu<br>pe două</h2>');
  });

  it('la export rămâne rupere de rând în același paragraf', () => {
    const titleSp = exported[0].match(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?Titlu[\s\S]*?<\/p:sp>/)![0];
    expect(titleSp.match(/<a:p>/g)).toHaveLength(1);
    expect(titleSp.match(/<a:br>/g)).toHaveLength(2);
    expect(exported.join('')).not.toMatch(/[\uE000-\uE002]/);
    expect(box(second, 0, 'Titlu').html).toBe(box(first, 0, 'Titlu').html);
  });

  it('afișarea adaugă rândul de după un <br> final', () => {
    expect(slideHtmlForDisplay('<p>a<br></p>')).toBe('<p>a<br>\u200b</p>');
    expect(slideHtmlForDisplay('<p>a<br>b</p>')).toBe('<p>a<br>b</p>');
  });
});

describe('P7: buline moștenite, niveluri, numerotare', () => {
  const expected =
    '<ul><li><p>Unu</p><ul><li><p>Doi</p></li></ul></li></ul><p></p><p>Fara</p>' +
    '<ol><li><p>Prim</p></li></ol><p></p><ol start="2"><li><p>Al doilea</p></li></ol>';

  it('bulina vine din model, buNone o oprește, paragrafele goale rămân doar între texte', () => {
    const html = box(first, 0, 'Unu').html.replace(/ data-bu="[^"]*" style="[^"]*"/g, '').replace(/<span[^>]*>|<\/span>/g, '');
    expect(html).toBe(expected);
  });

  it('titlul nu primește bulină', () => {
    expect(box(first, 0, 'Titlu').html).not.toContain('<li>');
  });

  it('dus-întors păstrează listele, nivelurile și numerotarea', () => {
    expect(box(second, 0, 'Unu').html).toBe(box(first, 0, 'Unu').html);
    expect(exported[0]).toContain('lvl="1"');
    expect(exported[0]).toMatch(/<a:buAutoNum[^>]*startAt="2"/);
    for (const para of exported[0].match(/<a:p>[\s\S]*?<\/a:p>/g)!) {
      expect((para.match(/<a:pPr\b/g) ?? []).length).toBeLessThanOrEqual(1);
    }
  });
});

describe('P9: showMasterSp', () => {
  it('pe slide ascunde și formele aranjamentului', () => {
    expect(fills(first, 0)).toEqual(['#111111', '#222222']);
    expect(fills(first, 1)).toEqual([]);
  });

  it('pe aranjament ascunde doar modelul', () => {
    expect(fills(first, 2)).toEqual(['#222222']);
  });
});

describe('P13: majuscule din stil', () => {
  it('se afișează fără să schimbe textul; cap="none" le anulează', () => {
    const html = box(first, 2, 'mare').html;
    expect(html).toContain('text-transform: uppercase');
    expect(html).toContain('data-cap="all">');
    expect(html).toMatch(/<\/span><strong> Normal<\/strong>|<span(?![^>]*uppercase)[^>]*><strong> Normal/);
    expect(box(first, 2, 'mic').html).toContain('data-cap="small"');
  });

  it('se scriu la loc ca atribut cap, cu textul neschimbat', () => {
    expect(exported[2]).toMatch(/<a:rPr[^>]*cap="all"[^>]*>(?:(?!<a:t>)[\s\S])*<a:t>mare<\/a:t>/);
    expect(exported[2]).toMatch(/<a:rPr[^>]*cap="small"[^>]*>(?:(?!<a:t>)[\s\S])*<a:t>mic<\/a:t>/);
    expect(box(second, 2, 'mare').html).toContain('data-cap="all"');
    expect(box(second, 2, 'mic').html).toContain('data-cap="small"');
  });
});

describe('P11: titluri îngroșate doar dacă fișierul o cere', () => {
  it('titlul neîngroșat primește plainTitle și rămâne așa după salvare', () => {
    expect(box(first, 0, 'Titlu').plainTitle).toBe(true);
    expect(box(second, 0, 'Titlu').plainTitle).toBe(true);
    expect(exported[0]).not.toMatch(/ b="1"/);
  });

  it('titlul îngroșat de aranjament rămâne fără câmp', () => {
    expect(box(first, 2, 'mare').plainTitle).toBeUndefined();
    expect(box(second, 2, 'mare').plainTitle).toBeUndefined();
  });

  it('o prezentare PatruFoi rămâne cu titlul îngroșat', async () => {
    const file = path.join(dir, 'patrufoi.pptx');
    await exportSlidesToPptx(file, {
      title: 'x.pptx',
      themeId: 'classic-blue',
      slides: [{ id: 's', layout: 'title', boxes: [{ id: 't', kind: 'text', role: 'title', x: 72, y: 40, w: 900, h: 100, html: '<h2>Al meu</h2>' }] }],
    });
    const back = (await importPptxToDeck(file)).deck;
    expect(box(back, 0, 'Al meu').plainTitle).toBeUndefined();
  });
});

describe('P5: umpleri și contururi', () => {
  const look = (deck: SlideDeck, needle: string) => {
    const b = box(deck, 3, needle);
    return { fill: b.fillColor, stroke: b.strokeColor, width: b.strokeWidth, geometry: b.geometry };
  };

  it('p:style dă umplerea, conturul și culoarea textului, iar formatarea rămâne', () => {
    expect(look(first, 'Din stil')).toEqual({ fill: '#4f81bd', stroke: '#c0504d', width: 2, geometry: undefined });
    const html = box(first, 3, 'Din stil').html;
    expect(html).toContain('<strong>Din stil</strong>');
    expect(html).toContain('color: #ffffff');
  });

  it('schemeClr cu lumMod și geometria elipsei', () => {
    expect(look(first, 'Tema')).toMatchObject({ fill: '#254061', geometry: 'ellipse' });
  });

  it('degradeul devine media opririlor', () => {
    expect(look(first, 'Degrade')).toMatchObject({ fill: '#808080', geometry: 'roundRect' });
  });

  it('noFill oprește stilul și moștenirea; idx 0 înseamnă fără contur', () => {
    expect(box(first, 3, 'Fara umplere').fillColor).toBeUndefined();
    expect(box(first, 3, 'Fara umplere').strokeColor).toBeUndefined();
    expect(box(first, 4, 'Oprit').fillColor).toBeUndefined();
  });

  it('placeholder-ul moștenește umplerea din model; norul se desenează cu geometria lui', () => {
    expect(box(first, 3, 'Mostenit').fillColor).toBe('#eeeeee');
    // Până la G3 norul nu era desenat și textul rămânea fără fundal.
    expect(box(first, 3, 'Nor')).toMatchObject({ fillColor: '#254061', art: { prst: 'cloud' } });
  });

  it('textul unei forme ia fontul cerut de fontRef', () => {
    expect(first.slides.flatMap((sl) => sl.boxes).find((b) => b.kind === 'text' && b.html.includes('Din stil'))).toMatchObject({
      html: expect.stringContaining('Verdana'),
    });
  });

  it('forma fără text rămâne formă', () => {
    const shapes = first.slides[3].boxes.filter((b): b is SlideShapeBox => b.kind === 'shape');
    expect(shapes.map((s) => [s.shape, s.fillColor, s.strokeColor])).toEqual([['rect', '#4f81bd', 'none']]);
  });

  it('dus-întors păstrează umplerea, conturul și geometria', () => {
    for (const needle of ['Din stil', 'Tema', 'Degrade', 'Mostenit']) {
      expect(look(second, needle), needle).toEqual(look(first, needle));
    }
  });

  it('o formă PatruFoi cu text pe două rânduri rămâne formă, cu rândurile ei', async () => {
    const file = path.join(dir, 'forma.pptx');
    const shape: SlideShapeBox = { id: 'f', kind: 'shape', shape: 'rect', x: 100, y: 100, w: 300, h: 200, fillColor: '#dbeafe', strokeColor: '#0b57d0', strokeWidth: 3, text: 'unu\ndoi' };
    await exportSlidesToPptx(file, { title: 'x.pptx', themeId: 'classic-blue', slides: [{ id: 's', layout: 'title-body', boxes: [shape] }] });
    const back = (await importPptxToDeck(file)).deck;
    expect(back.slides[0].boxes).toMatchObject([{ kind: 'shape', text: 'unu\ndoi', fillColor: '#dbeafe' }]);
  });
});

describe('ordinea de desenare și textul care depășește', () => {
  it('imaginea și formele rămân în ordinea din fișier, iar casetele importate nu taie textul', async () => {
    const zip = new JSZip();
    zip.file('ppt/presentation.xml', `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', rels([['rId1', 'slide', 'slides/slide1.xml']]));
    const pic = `<p:pic><p:blipFill><a:blip r:embed="rId1"/></p:blipFill><p:spPr>${xfrm(100000)}</p:spPr></p:pic>`;
    zip.file('ppt/slides/slide1.xml', slide(pic + sp({ spPr: `${xfrm(100000)}${geom('rect')}`, body: p(r('Peste imagine')) })));
    zip.file('ppt/slides/_rels/slide1.xml.rels', rels([['rId1', 'image', '../media/i.png']]));
    zip.file('ppt/media/i.png', Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64'));
    const file = path.join(dir, 'ordine.pptx');
    await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
    const boxes = (await importPptxToDeck(file)).deck.slides[0].boxes;
    expect(boxes.map((b) => b.kind)).toEqual(['image', 'text']);
    expect(boxes[1]).toMatchObject({ showOverflow: true });
  });
});

describe('R1: normAutofit, margini și interlinie', () => {
  const EMU_PT = 12700;
  let a: SlideDeck;
  let b: SlideDeck;
  let xml = '';

  const withBody = (bodyPr: string, paras: string, ph = ''): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${xfrm(100000)}</p:spPr><p:txBody>${bodyPr}<a:lstStyle/>${paras}</p:txBody></p:sp>`;
  const sized = (text: string): string => p(r(text, '<a:rPr lang="en-US" sz="2000"/>'));

  beforeAll(async () => {
    const zip = new JSZip();
    zip.file('ppt/presentation.xml', `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', rels([['rId1', 'slide', 'slides/slide1.xml']]));
    zip.file(
      'ppt/slides/slide1.xml',
      slide(
        withBody('<a:bodyPr><a:normAutofit fontScale="50000" lnSpcReduction="20000"/></a:bodyPr>', sized('Explicit')) +
          withBody('<a:bodyPr/>', sized('Mostenit'), '<p:ph type="body" idx="1"/>') +
          withBody('<a:bodyPr><a:noAutofit/></a:bodyPr>', sized('Oprit'), '<p:ph type="body" idx="1"/>') +
          withBody('<a:bodyPr><a:normAutofit/></a:bodyPr>', sized('Fara scara')) +
          withBody('<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:normAutofit fontScale="50000"/></a:bodyPr>', p(r('Fara marime'))) +
          withBody('<a:bodyPr/>', p(r('Rar'), '<a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr>')),
      ),
    );
    zip.file('ppt/slides/_rels/slide1.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]));
    zip.file(
      'ppt/slideLayouts/slideLayout1.xml',
      `<p:sldLayout ${NS}><p:cSld><p:spTree>${withBody('<a:bodyPr lIns="182880"><a:normAutofit fontScale="80000"/></a:bodyPr>', '<a:p/>', '<p:ph idx="1"/>')}</p:spTree></p:cSld></p:sldLayout>`,
    );
    const src = path.join(dir, 'autofit.pptx');
    const out = path.join(dir, 'autofit-salvat.pptx');
    await fs.writeFile(src, await zip.generateAsync({ type: 'nodebuffer' }));
    a = (await importPptxToDeck(src)).deck;
    await exportSlidesToPptx(out, a);
    b = (await importPptxToDeck(out)).deck;
    xml = await (await JSZip.loadAsync(await fs.readFile(out))).file('ppt/slides/slide1.xml')!.async('string');
  });

  const sizeOf = (deck: SlideDeck, needle: string): string | undefined =>
    box(deck, 0, needle).html.match(/font-size: (\d+)px/)?.[1];
  // 20 pt pe un slide de 960 pt lățime = 27 px.
  it('fontScale micșorează textul, se moștenește din aranjament și noAutofit îl oprește', () => {
    expect(sizeOf(a, 'Explicit')).toBe('13');
    expect(sizeOf(a, 'Mostenit')).toBe('21');
    // Nemicșorate rămân la mărimea implicită a casetei (27 ≈ 26), deci fără font-size.
    expect(sizeOf(a, 'Oprit')).toBeUndefined();
    expect(sizeOf(a, 'Fara scara')).toBeUndefined();
  });

  it('textul fără mărime proprie se micșorează de la mărimea implicită', () => {
    expect(sizeOf(a, 'Fara marime')).toBe('12');
  });

  it('interlinia scade cu lnSpcReduction și respectă lnSpc', () => {
    expect(box(a, 0, 'Explicit').lineHeight).toBe(0.96);
    expect(box(a, 0, 'Oprit').lineHeight).toBe(1.2);
    expect(box(a, 0, 'Rar').lineHeight).toBe(1.08);
  });

  it('marginile: implicite, moștenite și zero', () => {
    expect(box(a, 0, 'Explicit').insets).toEqual([5, 10, 5, 10]);
    expect(box(a, 0, 'Mostenit').insets).toEqual([5, 10, 5, 19]);
    expect(box(a, 0, 'Fara marime').insets).toEqual([0, 0, 0, 0]);
  });

  it('la salvare rămân mărimile micșorate, marginile și interlinia, fără a doua micșorare', () => {
    for (const needle of ['Explicit', 'Mostenit', 'Oprit', 'Fara marime', 'Rar']) {
      expect(sizeOf(b, needle), needle).toBe(sizeOf(a, needle));
      expect(box(b, 0, needle).insets, needle).toEqual(box(a, 0, needle).insets);
      expect(box(b, 0, needle).lineHeight, needle).toBe(box(a, 0, needle).lineHeight);
    }
    expect(xml).not.toContain('normAutofit');
    // Fișierul are 13,333 in lățime și o păstrează: 96 px pe inch.
    expect(xml).toContain(`lIns="${Math.round(((19 * 72) / 96) * EMU_PT)}"`);
  });

  it('o casetă PatruFoi salvată și redeschisă nu primește margini sau interlinie', async () => {
    const file = path.join(dir, 'nativ.pptx');
    await exportSlidesToPptx(file, {
      title: 'x.pptx',
      themeId: 'classic-blue',
      slides: [{ id: 's', layout: 'title-body', boxes: [{ id: 't', kind: 'text', role: 'body', x: 72, y: 180, w: 900, h: 100, html: '<p>Al meu</p>' }] }],
    });
    const native = box((await importPptxToDeck(file)).deck, 0, 'Al meu');
    expect(native.insets).toBeUndefined();
    expect(native.lineHeight).toBeUndefined();
  });

  it('mărimea de bază a casetei e cea mai mică, doar dacă tot textul are mărime', () => {
    expect(smallestExplicitFontPx('<p><span style="font-size: 30px">a<strong>b</strong></span></p><p><span style="font-size: 18px">c</span></p>')).toBe(18);
    expect(smallestExplicitFontPx('<p><span style="font-size: 18px">a</span> b</p><p>c</p>')).toBeUndefined();
  });
});
