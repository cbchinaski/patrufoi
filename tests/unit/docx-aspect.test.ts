import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { exportDocToDocx, importDocxToHtml } from '../../src/main/docx-io';
import { docStyleCssVars, lineFactor, paraCssDeclarations, readParaFormat } from '../../src/shared/doc-style';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

let dir = '';
let n = 0;
beforeAll(async () => {
  dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-aspect-'));
});
afterAll(async () => {
  await fs.rm(dir, { recursive: true, force: true });
});

interface Parts {
  body: string;
  styles?: string;
  extra?: Record<string, string>;
}

async function open({ body, styles = '', extra = {} }: Parts) {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W} ${R}><w:body>${body}</w:body></w:document>`);
  zip.file('word/styles.xml', `<w:styles ${W}>${styles}</w:styles>`);
  for (const [name, xml] of Object.entries(extra)) zip.file(name, xml);
  const file = path.join(dir, `in-${++n}.docx`);
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return importDocxToHtml(file);
}

const p = (text: string, pPr = '', rPr = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${text ? `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>` : ''}</w:p>`;
const style = (id: string, inner: string, type = 'paragraph', extra = '') =>
  `<w:style w:type="${type}" w:styleId="${id}" ${extra}><w:name w:val="${id}"/>${inner}</w:style>`;
const defaults = (rPr = '', pPr = '') =>
  `<w:docDefaults><w:rPrDefault><w:rPr>${rPr}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>${pPr}</w:pPr></w:pPrDefault></w:docDefaults>`;

/** Blocurile din HTML, cu atributele și textul lor. */
function blocks(html: string): { attrs: string; inner: string; text: string }[] {
  return [...html.matchAll(/<(p|h[1-6])\b([^>]*)>(.*?)<\/\1>/g)].map((m) => ({
    attrs: m[2],
    inner: m[3],
    text: m[3].replace(/<[^>]+>/g, ''),
  }));
}
const para = (attrs: string) => readParaFormat(attrs.match(/data-pf-para='([^']*)'/)?.[1]);

describe('potrivire prin semne, nu după text', () => {
  it('rânduri goale și repetate, tabel și listă: fiecare bloc primește formatarea lui', async () => {
    const color = (c: string) => `<w:color w:val="${c}"/>`;
    const spacing = (v: number) => `<w:spacing w:before="${v}"/>`;
    const body =
      p('Repetat', spacing(20), color('FF0000')) +
      p('', spacing(40)) +
      p('', spacing(60)) +
      p('Repetat', spacing(80), color('00FF00')) +
      `<w:tbl><w:tr><w:tc>${p('Repetat', spacing(100), color('0000FF'))}${p('', spacing(120))}</w:tc></w:tr></w:tbl>` +
      p('Repetat', spacing(140));
    const { html } = await open({ body });
    const got = blocks(html);
    expect(got.map((b) => para(b.attrs)?.before)).toEqual([1, 2, 3, 4, 5, 6, 7]);
    expect(got.map((b) => b.inner.match(/color: (#\w+)/)?.[1] ?? '')).toEqual([
      '#ff0000', '', '', '#00ff00', '#0000ff', '', '',
    ]);
    expect(html).not.toContain('_pfm_');
    expect(html).not.toContain('<a ');
  });

  it('secvențele cu același text își păstrează fiecare aspectul', async () => {
    const run = (t: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
    const { html } = await open({ body: `<w:p>${run('da ')}${run('da ', '<w:color w:val="FF0000"/>')}${run('da')}</w:p>` });
    expect(html).toBe('<p>da <span style="color: #ff0000">da</span> da</p>');
  });

  it('elementele de listă primesc atributele pe paragraful lor, iar semnele de carte ale autorului rămân', async () => {
    const numbering = `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const li = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:after="200"/>';
    const { html } = await open({
      body: `${p('unu', li)}<w:p><w:bookmarkStart w:id="1" w:name="semn"/><w:r><w:t>aici</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`,
      extra: { 'word/numbering.xml': numbering },
    });
    // Retragerea vine din nivelul listei (72 pt), nu de pe paragraf.
    expect(html).toMatch(/<li><p data-pf-para='\{"after":10,"list":"L1"\}'[^>]*>unu<\/p><\/li>/);
    expect(html).toContain('<a id="semn"></a>');
  });

  it('textul de după o pagină nouă din același paragraf își păstrează aspectul', async () => {
    const body = `<w:p><w:pPr><w:spacing w:before="100"/></w:pPr><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>unu</w:t><w:br w:type="page"/><w:t>doi</w:t></w:r></w:p>`;
    const { html } = await open({ body });
    expect(html.match(/color: #ff0000/g)).toHaveLength(2);
    expect(html.match(/margin-top: 5pt/g)).toHaveLength(2);
    expect(html).toContain('pf-manual-break');
  });
});

describe('rezolvarea stilurilor', () => {
  const styles =
    defaults('<w:sz w:val="20"/>', '<w:spacing w:after="100"/>') +
    style('Normal', '<w:rPr><w:sz w:val="24"/></w:rPr><w:pPr><w:jc w:val="both"/></w:pPr>', 'paragraph', 'w:default="1"') +
    style('Baza', '<w:basedOn w:val="Copil"/><w:rPr><w:b/><w:color w:val="112233"/></w:rPr><w:pPr><w:spacing w:after="300"/></w:pPr>') +
    style('Copil', '<w:basedOn w:val="Baza"/><w:rPr><w:sz w:val="32"/></w:rPr>') +
    style('Accent', '<w:rPr><w:i/><w:color w:val="445566"/></w:rPr>', 'character') +
    style('Grila', '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>', 'table');

  it('implicite → Normal: documentul ia ce e implicit, iar pe text nu rămân marcaje', async () => {
    const { html, pageSettings } = await open({ body: p('text'), styles });
    expect(pageSettings?.docStyle?.base).toMatchObject({ font: 'Times New Roman', sizePt: 12, after: 5 });
    expect(html).toBe('<p style="text-align: justify">text</p>');
  });

  it('lanțul basedOn cu ciclu se oprește; stilul de caracter și formatarea directă vin după', async () => {
    const run = (t: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
    const body =
      `<w:p><w:pPr><w:pStyle w:val="Copil"/></w:pPr>${run('stil ')}${run('caracter ', '<w:rStyle w:val="Accent"/>')}` +
      `${run('direct', '<w:rStyle w:val="Accent"/><w:color w:val="FF0000"/><w:b w:val="0"/>')}</w:p>`;
    const { html } = await open({ body, styles });
    const [block] = blocks(html);
    expect(para(block.attrs)?.after).toBe(15);
    expect(block.inner).toContain('<strong><span style="font-size: 16pt; color: #112233">stil </span></strong>');
    expect(block.inner).toContain('<em><strong><span style="font-size: 16pt; color: #445566">caracter </span></strong></em>');
    // `w:b w:val="0"` anulează aldinul din stil.
    expect(block.inner).toContain('<em><span style="font-size: 16pt; color: #ff0000">direct</span></em>');
  });

  it('stilul de tabel dă spațierea doar în tabel', async () => {
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="Grila"/></w:tblPr><w:tr><w:tc>${p('celulă')}</w:tc></w:tr></w:tbl>`;
    const { html } = await open({ body: tbl + p('afară'), styles });
    const [inside, outside] = blocks(html);
    expect(para(inside.attrs)).toMatchObject({ after: 0 });
    expect(para(outside.attrs)).toBeNull();
  });

  it('titlul cu aldinul anulat de text nu rămâne aldin', async () => {
    const h = style('heading 1', '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr>');
    const { html } = await open({ body: p('Titlu', '<w:pStyle w:val="heading 1"/>', '<w:b w:val="0"/>'), styles: styles + h });
    expect(html).toContain('font-weight: 400');
    expect(html).not.toContain('<strong>');
  });
});

describe('fonturi', () => {
  it('fontul de temă și cel direct; numele lipsă din calculator rămâne', async () => {
    const theme = `<a:theme ${A}><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Cambria"/></a:majorFont><a:minorFont><a:latin typeface="Georgia"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`;
    const styles = defaults('<w:rFonts w:asciiTheme="minorHAnsi"/><w:sz w:val="22"/>');
    const body =
      p('temă') +
      p('titlu', '', '<w:rFonts w:asciiTheme="majorHAnsi"/>') +
      p('rar', '', '<w:rFonts w:ascii="Font Inexistent" w:hAnsi="Font Inexistent"/>');
    const { html, pageSettings } = await open({ body, styles, extra: { 'word/theme/theme1.xml': theme } });
    expect(pageSettings?.docStyle?.base.font).toBe('Georgia');
    const [a, b, c] = blocks(html);
    expect(a.inner).toBe('temă');
    expect(b.inner).toContain("font-family: 'Cambria', serif");
    expect(c.inner).toContain("font-family: 'Font Inexistent', sans-serif");
  });
});

describe('spațiere și retrageri', () => {
  it('auto, exact, atLeast, autospațiere, spațiu contextual și retrageri', async () => {
    const styles = defaults('<w:sz w:val="22"/>');
    const body =
      p('a', '<w:spacing w:line="360" w:lineRule="auto" w:beforeAutospacing="1"/><w:contextualSpacing/>') +
      p('b', '<w:spacing w:line="300" w:lineRule="exact"/><w:ind w:left="720" w:hanging="360"/>') +
      p('c', '<w:spacing w:line="280" w:lineRule="atLeast"/><w:ind w:start="200" w:end="400" w:firstLine="100"/>');
    const { html } = await open({ body, styles });
    const [a, b, c] = blocks(html).map((x) => para(x.attrs));
    expect(a).toMatchObject({ line: 1.5, lineRule: 'auto', autoBefore: true, contextual: true });
    expect(b).toMatchObject({ line: 15, lineRule: 'exact', left: 36, first: -18 });
    expect(c).toMatchObject({ line: 14, lineRule: 'atLeast', left: 10, right: 20, first: 5 });
  });

  it('„1,0” pe ecran este rândul natural al fontului, nu line-height 1', () => {
    const vars = docStyleCssVars({ base: { font: 'Calibri', sizePt: 11, line: 1 }, headings: {} });
    expect(vars['--pf-doc-line']).toBe(`calc(1 * ${lineFactor('Calibri')})`);
    expect(lineFactor('Calibri')).toBeGreaterThan(1.1);
    expect(paraCssDeclarations({ line: 14, lineRule: 'exact' })).toContainEqual(['line-height', '14pt']);
  });
});

describe('antet și subsol', () => {
  const hdr = (tag: string, text: string, pPr = '', rPr = '') =>
    `<w:${tag} ${W}><w:p><w:pPr>${pPr}</w:pPr><w:r><w:rPr>${rPr}</w:rPr><w:t>${text}</w:t></w:r></w:p></w:${tag}>`;

  it('se citesc cele ale secțiunii folosite, cu aspectul lor; fără `w:jc` = stânga', async () => {
    const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="x" Target="${target}"/>`;
    const extra = {
      'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('h9', 'header9.xml')}${rel('f9', 'footer9.xml')}</Relationships>`,
      'word/header1.xml': hdr('hdr', 'Primul după nume'),
      'word/header9.xml': hdr('hdr', 'Antetul secțiunii', '', '<w:rFonts w:ascii="Cambria"/><w:sz w:val="28"/><w:color w:val="FF0000"/>'),
      'word/footer9.xml': hdr('ftr', 'Subsol', '<w:jc w:val="right"/>'),
    };
    const sect = '<w:sectPr><w:headerReference w:type="default" r:id="h9"/><w:footerReference w:type="default" r:id="f9"/></w:sectPr>';
    const { pageSettings } = await open({ body: p('x') + sect, extra });
    expect(pageSettings).toMatchObject({
      headerText: 'Antetul secțiunii',
      headerStyle: { align: 'left', font: 'Cambria', sizePt: 14, color: '#ff0000' },
      footerText: 'Subsol',
      footerStyle: { align: 'right', font: 'Times New Roman', sizePt: 10 },
    });

    const out = path.join(dir, 'antet.docx');
    await exportDocToDocx(out, { ...pageSettings, doc: { type: 'doc', content: [{ type: 'paragraph' }] } });
    const again = await importDocxToHtml(out);
    expect(again.pageSettings).toMatchObject({
      headerStyle: pageSettings!.headerStyle,
      footerStyle: pageSettings!.footerStyle,
    });
  });
});

describe('salvarea', () => {
  const doc = {
    type: 'doc',
    content: [
      { type: 'heading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Titlu' }] },
      { type: 'paragraph', content: [{ type: 'text', text: 'Corp' }] },
      { type: 'paragraph' },
      { type: 'paragraph', attrs: { lineHeight: '1.15', indent: 2 }, content: [{ type: 'text', text: 'Ales' }] },
    ],
  };

  async function parts(file: string) {
    const zip = await JSZip.loadAsync(await fs.readFile(file));
    const get = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
    return {
      zip,
      styles: await get('word/styles.xml'),
      body: await get('word/document.xml'),
      custom: await get('docProps/custom.xml'),
    };
  }

  it('un document nou scrie Calibri 11 și spațierea aplicației și se redeschide ca pe ecran', async () => {
    const out = path.join(dir, 'nou.docx');
    await exportDocToDocx(out, { doc });
    const x = await parts(out);
    const dd = x.styles.match(/<w:docDefaults>.*?<\/w:docDefaults>/s)![0];
    expect(dd).toContain('w:ascii="Calibri"');
    expect(dd).toContain('<w:sz w:val="22"/>');
    expect(dd).toMatch(/w:after="140"[^>]*w:line="276"/);
    expect(x.custom).toContain('PatruFoiAspect');
    const back = await importDocxToHtml(out);
    expect(back.pageSettings?.docStyle).toBeUndefined();
    expect(back.html).toBe(
      '<h1>Titlu</h1><p>Corp</p><p></p><p data-line-height="1.15" data-indent="2" style="line-height: 1.15; margin-left: 72px">Ales</p>',
    );
  });

  it('documentul vechi al aplicației, fără font în fișier, arată ca până acum și se îndreaptă', async () => {
    const out = path.join(dir, 'vechi.docx');
    await exportDocToDocx(out, { doc: { type: 'doc', content: [doc.content[1]] } });
    const x = await parts(out);
    // Ca versiunile de dinainte: fără semn, fără font în implicite, spațierea pe fiecare paragraf.
    x.zip.remove('docProps/custom.xml');
    x.zip.file('word/styles.xml', x.styles.replace(/<w:docDefaults>.*?<\/w:docDefaults>/s, defaults('<w:lang w:val="ro-RO"/>')));
    x.zip.file('word/document.xml', x.body.replace('<w:p>', '<w:p><w:pPr><w:spacing w:after="140" w:line="276"/></w:pPr>'));
    await fs.writeFile(out, await x.zip.generateAsync({ type: 'nodebuffer' }));
    const back = await importDocxToHtml(out);
    expect(back.pageSettings?.docStyle).toBeUndefined();
    expect(back.html).toBe('<p>Corp</p>');
  });

  it('un fișier străin fără font arată cum îl arată Word: Times New Roman 10', async () => {
    const { pageSettings } = await open({ body: p('x') });
    expect(pageSettings?.docStyle?.base).toMatchObject({ font: 'Times New Roman', sizePt: 10, after: 0, line: 1 });
  });

  it('deschis–salvat–deschis dă același model, cu implicitele scrise în docDefaults', async () => {
    const styles =
      defaults('<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="23"/>', '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>') +
      style('Normal', '<w:pPr><w:ind w:firstLine="720"/><w:jc w:val="both"/></w:pPr>', 'paragraph', 'w:default="1"') +
      `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240"/></w:pPr><w:rPr><w:sz w:val="32"/><w:color w:val="2E74B5"/></w:rPr></w:style>`;
    const body =
      p('Titlu', '<w:pStyle w:val="Heading1"/>') +
      p('Corp') +
      p('') +
      p('', '<w:spacing w:after="0"/><w:rPr><w:sz w:val="16"/></w:rPr>') +
      p('Alt aspect', '<w:spacing w:line="300" w:lineRule="exact"/><w:ind w:left="1000" w:hanging="200"/><w:contextualSpacing/>', '<w:rFonts w:ascii="Arial"/><w:sz w:val="18"/>') +
      `<w:tbl><w:tr><w:tc>${p('celulă', '<w:spacing w:after="0"/>')}</w:tc></w:tr></w:tbl>` +
      p('gata');
    const first = await open({ body, styles });
    expect(first.pageSettings?.docStyle?.base).toMatchObject({ font: 'Georgia', sizePt: 11.5, after: 8 });

    // Modelul editorului, construit din HTML-ul citit, ca la salvare.
    const nodes = blocks(first.html).map((b, i) => {
      const heading = i === 0;
      const attrs: Record<string, unknown> = {
        docxPara: para(b.attrs),
        textAlign: b.attrs.match(/text-align: (\w+)/)?.[1],
        ...(heading ? { level: 1 } : {}),
      };
      const marks: { type: string; attrs?: Record<string, unknown> }[] = [];
      const font = b.inner.match(/font-family: '([^']+)'/)?.[1];
      const size = b.inner.match(/font-size: ([\d.]+pt)/)?.[1];
      if (font || size) marks.push({ type: 'textStyle', attrs: { fontFamily: font, fontSize: size } });
      return {
        type: heading ? 'heading' : 'paragraph',
        attrs,
        content: b.text ? [{ type: 'text', text: b.text, ...(marks.length ? { marks } : {}) }] : [],
      };
    });
    // Atributele tabelului, ca pe cele citite de editor din HTML.
    const json = (name: string) => JSON.parse(first.html.match(new RegExp(`${name}='([^']*)'`))![1]) as unknown;
    const colwidth = [Number(first.html.match(/colwidth="(\d+)"/)![1])];
    nodes.splice(5, 1, {
      type: 'table',
      attrs: { docxTable: json('data-pf-table') },
      content: [
        {
          type: 'tableRow',
          attrs: { docxRow: json('data-pf-row') },
          content: [{ type: 'tableCell', attrs: { docxCell: json('data-pf-cell'), colwidth }, content: [nodes[5]] }],
        },
      ],
    } as never);
    const out = path.join(dir, 'fix.docx');
    await exportDocToDocx(out, { ...first.pageSettings, doc: { type: 'doc', content: nodes } });
    const x = await parts(out);
    const dd = x.styles.match(/<w:docDefaults>.*?<\/w:docDefaults>/s)![0];
    expect(dd).toContain('w:ascii="Georgia"');
    expect(dd).toContain('<w:sz w:val="23"/>');
    expect(x.custom).not.toContain('PatruFoiAspect');
    // Spațierea implicită nu se repetă pe fiecare paragraf.
    expect(x.body.match(/w:after="160"/g)).toBeNull();

    const second = await importDocxToHtml(out);
    expect(second.html).toBe(first.html);
    expect(second.pageSettings?.docStyle).toEqual(first.pageSettings?.docStyle);
  });
});
