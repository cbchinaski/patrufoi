import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { exportDocToDocx, importDocxToHtml } from '../../src/main/docx-io';
import { paraCssDeclarations, listLabel, readParaFormat as readPara, readTableFormat, readCellFormat, readRowFormat } from '../../src/shared/doc-style';
import { listOoxmlLosses } from '../../src/main/ooxml-losses';
import { getMarginsTwips } from '../../src/shared/page-setup';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

let dir = '';
let n = 0;
beforeAll(async () => {
  dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-c2-'));
});
afterAll(async () => {
  await fs.rm(dir, { recursive: true, force: true });
});

async function open(body: string, extra: Record<string, string | Buffer> = {}) {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W} ${R}><w:body>${body}</w:body></w:document>`);
  zip.file('word/styles.xml', `<w:styles ${W}></w:styles>`);
  for (const [name, data] of Object.entries(extra)) zip.file(name, data);
  const file = path.join(dir, `in-${++n}.docx`);
  await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
  return importDocxToHtml(file);
}

async function save(payload: Record<string, unknown>, content: unknown[]) {
  const out = path.join(dir, `out-${++n}.docx`);
  await exportDocToDocx(out, { ...payload, doc: { type: 'doc', content } } as never);
  const zip = await JSZip.loadAsync(await fs.readFile(out));
  const read = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  return {
    zip,
    body: await read('word/document.xml'),
    numbering: await read('word/numbering.xml'),
    types: await read('[Content_Types].xml'),
  };
}

const p = (text: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const json = (html: string, name: string) => html.match(new RegExp(`${name}='([^']*)'`))?.[1] ?? '';
const textNode = (text: string) => ({ type: 'text', text });

describe('pagina din document (A3)', () => {
  const sect =
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="284" w:footer="0" w:gutter="100"/></w:sectPr>';

  it('marginile, antetul, subsolul și gutter se citesc exact și se scriu la loc', async () => {
    const { pageSettings } = await open(p('unu') + sect);
    expect(pageSettings?.margins).toBe('document');
    expect(pageSettings?.page).toMatchObject({ topTw: 1134, rightTw: 850, bottomTw: 1134, leftTw: 1701, headerTw: 284, footerTw: 0, gutterTw: 100 });
    const { body } = await save(pageSettings as never, [{ type: 'paragraph', content: [textNode('unu')] }]);
    const mar = body.match(/<w:pgMar [^>]*>/)![0];
    for (const [k, v] of Object.entries({ top: 1134, right: 850, bottom: 1134, left: 1701, header: 284, footer: 0, gutter: 100 })) {
      expect(mar).toContain(`w:${k}="${v}"`);
    }
  });

  it('foaia pe lat se scrie cu lățimea mai mare decât înălțimea', async () => {
    const { pageSettings } = await open(p('unu') + '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1000" w:right="900" w:bottom="800" w:left="700"/></w:sectPr>');
    for (const settings of [pageSettings, { orientation: 'landscape', pageSize: 'A4' }]) {
      const { body } = await save(settings as never, [{ type: 'paragraph', content: [textNode('unu')] }]);
      const size = body.match(/<w:pgSz [^>]*>/)![0];
      expect(Number(size.match(/w:w="(\d+)"/)![1])).toBeGreaterThan(16800);
      expect(Number(size.match(/w:h="(\d+)"/)![1])).toBeLessThan(11950);
    }
  });

  it('o presetare aleasă din meniu câștigă în fața foii din fișier', () => {
    const page = { shortTw: 11906, longTw: 16838, topTw: 111, rightTw: 111, bottomTw: 111, leftTw: 111, headerTw: 0, footerTw: 0, gutterTw: 0 };
    expect(getMarginsTwips('document', page).top).toBe(111);
    expect(getMarginsTwips('narrow', page).top).not.toBe(111);
  });
});

describe('liste (A1, A2)', () => {
  const lvl = (i: number, fmt: string, text: string, left: number, hanging: number, font = '') =>
    `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr>${font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/></w:rPr>` : ''}</w:lvl>`;
  const numbering = `<w:numbering ${W}><w:abstractNum w:abstractNumId="0">${lvl(0, 'bullet', '\uF0FC', 1057, 360, 'Wingdings')}</w:abstractNum><w:abstractNum w:abstractNumId="1">${lvl(0, 'lowerLetter', '%1)', 900, 300)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
  const li = (id: number, ind = '') => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>${ind}`;

  it('semnul, formatul și retragerea nivelului ajung în model și înapoi în numbering.xml', async () => {
    const { html, pageSettings } = await open(p('bifă', li(1)) + p('literă', li(2)), { 'word/numbering.xml': numbering });
    const lists = pageSettings!.docStyle!.lists!;
    const [bullet, letter] = Object.values(lists);
    expect(bullet[0]).toMatchObject({ text: '\uF0FC', font: 'Wingdings', left: 52.85, first: -18 });
    expect(listLabel(bullet, 0, [1])).toMatchObject({ glyph: '✓' });
    expect(listLabel(letter, 0, [2])).toMatchObject({ glyph: 'b)' });
    expect(html).toContain('"list":"L1"');

    const item = (key: string, text: string) => ({
      type: 'listItem',
      content: [{ type: 'paragraph', attrs: { docxPara: { list: key } }, content: [textNode(text)] }],
    });
    const [a, b] = Object.keys(lists);
    const saved = await save(pageSettings as never, [
      { type: 'bulletList', content: [item(a, 'bifă')] },
      { type: 'orderedList', attrs: { start: 1 }, content: [item(b, 'literă')] },
    ]);
    expect(saved.numbering).toMatch(/<w:lvlText w:val="\uF0FC"\/>/);
    expect(saved.numbering).toMatch(/w:left="1057" w:hanging="360"/);
    expect(saved.numbering).toMatch(/<w:numFmt w:val="lowerLetter"\/><w:lvlText w:val="%1\)"\/>/);
    // Retragerea rămâne în numerotare, nu pe paragraf.
    expect(saved.body).not.toContain('<w:ind ');
  });
});

describe('rândul și rupturile (A5, A6)', () => {
  it('spațierea unui paragraf lasă factorul secvențelor să decidă înălțimea rândului', () => {
    const css = Object.fromEntries(paraCssDeclarations({ line: 1.5, lineRule: 'auto' }, 'Arial'));
    expect(css['--pf-lm']).toBe('1.5');
    expect(css['--pf-exact']).toBe('initial');
    const exact = Object.fromEntries(paraCssDeclarations({ line: 15, lineRule: 'exact' }, 'Arial'));
    expect(exact['--pf-exact']).toBe('15pt');
  });

  it('un paragraf numai cu rupturi de rând își ține mărimea', async () => {
    const run = '<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:br/></w:r>';
    const { html } = await open(`${p('a')}<w:p>${run}${run}</w:p>`);
    expect(html).toContain('"markSize":8');
    const { body } = await save({}, [
      { type: 'paragraph', attrs: { docxPara: { markSize: 8 } }, content: [{ type: 'hardBreak' }, { type: 'hardBreak' }] },
    ]);
    expect(body.match(/<w:sz w:val="16"\/>/g)!.length).toBeGreaterThanOrEqual(3);
  });
});

describe('tabele (B)', () => {
  const border = (edge: string, val: string, sz: number, color: string) => `<w:${edge} w:val="${val}" w:sz="${sz}" w:color="${color}"/>`;
  const tbl =
    '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/>' +
    '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:right w:w="20" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2007"/><w:gridCol w:w="3993"/></w:tblGrid>' +
    '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="500" w:hRule="exact"/><w:tblHeader/></w:trPr>' +
    `<w:tc><w:tcPr><w:tcBorders>${border('top', 'double', 12, 'auto')}${border('left', 'single', 4, 'FF0000')}</w:tcBorders><w:shd w:val="clear" w:fill="FFFF00"/><w:vAlign w:val="center"/></w:tcPr>${p('a')}</w:tc>` +
    `<w:tc>${p('b')}</w:tc></w:tr></w:tbl>`;

  it('grila, chenarele (și „auto”), umplerea, marginile și rândul trec prin model și înapoi', async () => {
    const { html } = await open(tbl + p('gata'));
    const table = readTableFormat(json(html, 'data-pf-table'))!;
    expect(table).toMatchObject({ grid: [2007, 3993], widthType: 'dxa', width: 6000, jc: 'center', fixed: true });
    const cell = readCellFormat(json(html, 'data-pf-cell'))!;
    expect(cell).toMatchObject({ fill: '#ffff00', vAlign: 'center', margins: [40, 20, 0, 100] });
    expect(cell.borders.top).toEqual({ style: 'double', size: 12, color: 'auto' });
    expect(cell.borders.bottom).toBeUndefined();
    const row = readRowFormat(json(html, 'data-pf-row'))!;
    expect(row).toMatchObject({ height: 500, exact: true, header: true, cantSplit: true });

    const tc = (look: unknown, width: number, text: string) => ({
      type: 'tableCell',
      attrs: { docxCell: look, colwidth: [width] },
      content: [{ type: 'paragraph', content: [textNode(text)] }],
    });
    const saved = await save({}, [
      {
        type: 'table',
        attrs: { docxTable: table },
        content: [{ type: 'tableRow', attrs: { docxRow: row }, content: [tc(cell, 134, 'a'), tc(cell, 266, 'b')] }],
      },
    ]);
    expect(saved.body).toContain('<w:gridCol w:w="2007"/><w:gridCol w:w="3993"/>');
    expect(saved.body).toMatch(/<w:top w:val="double" w:color="auto" w:sz="12"\/>/);
    expect(saved.body).toMatch(/<w:bottom w:val="nil"/);
    expect(saved.body).toContain('w:fill="FFFF00"');
    expect(saved.body).toContain('<w:trHeight w:val="500" w:hRule="exact"/>');
    expect(saved.body).toContain('<w:tblHeader/>');
    expect(saved.body).toContain('<w:cantSplit/>');
    expect(saved.body).toContain('<w:tblLayout w:type="fixed"/>');
    expect(saved.body).toContain('<w:jc w:val="center"/>');
  });

  it('o coloană trasă de om își schimbă lățimea, cealaltă o păstrează pe cea exactă', async () => {
    const cell = { borders: {}, margins: [0, 108, 0, 108] };
    const tc = (width: number) => ({ type: 'tableCell', attrs: { docxCell: cell, colwidth: [width] }, content: [{ type: 'paragraph' }] });
    const saved = await save({}, [
      { type: 'table', attrs: { docxTable: { grid: [2007, 3993], widthType: 'dxa', width: 6000 } }, content: [{ type: 'tableRow', content: [tc(200), tc(266)] }] },
    ]);
    expect(saved.body).toContain('<w:gridCol w:w="3000"/><w:gridCol w:w="3993"/>');
  });
});

describe('ce nu putem desena (C)', () => {
  it('imaginea WMF arată un loc rezervat și se scrie înapoi cu aceiași octeți și aceeași mărime', async () => {
    const wmf = Buffer.from('d7cdc69a0000deadbeef', 'hex');
    const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const drawing = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1906270" cy="953135"/><wp:docPr id="1" name="i"/><a:graphic ${A}><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const { html } = await open(drawing, {
      'word/media/image1.wmf': wmf,
      'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.wmf"/></Relationships>',
      '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="wmf" ContentType="image/x-wmf"/></Types>',
    });
    const attr = (name: string) => html.match(new RegExp(` ${name}="([^"]*)"`))?.[1] ?? '';
    expect(attr('src')).toMatch(/^data:image\/svg\+xml/);
    expect(attr('alt')).toContain('Imagine WMF');
    const original = attr('data-pf-original');
    expect(original).toContain('base64,');

    const saved = await save({}, [
      {
        type: 'paragraph',
        content: [{ type: 'image', attrs: { src: attr('src'), original, width: attr('width'), naturalWidth: attr('data-natural-width'), naturalHeight: attr('data-natural-height') } }],
      },
    ]);
    const media = Object.keys(saved.zip.files).filter((f) => f.startsWith('word/media/') && f.endsWith('.wmf'));
    expect(media).toHaveLength(1);
    expect(await saved.zip.file(media[0])!.async('nodebuffer')).toEqual(wmf);
    expect(saved.body).toMatch(/<wp:extent cx="1906270" cy="953135"\/>/);
    expect(saved.types).toContain('Extension="wmf" ContentType="image/x-wmf"');
  });

  it('graficul fără imagine de rezervă lasă un loc cu titlul lui', async () => {
    const chart = '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Vânzări</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart></c:chartSpace>';
    const drawing = '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1905000" cy="952500"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId5"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const { html } = await open(drawing, {
      'word/charts/chart1.xml': chart,
      'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>',
    });
    expect(html).toMatch(/alt="Grafic „Vânzări”[^"]*nu se păstrează la salvare/);
  });

  it('căsuțele din câmpuri, din w14 și din Wingdings apar ca ☐ și ☒', async () => {
    const field = (checked: string) =>
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox><w:sizeAuto/><w:default w:val="${checked}"/></w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const sym = (font: string, char: string) => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`;
    const { html } = await open(`<w:p>${field('0')}${field('1')}${sym('Wingdings', 'F0A8')}${sym('Wingdings', 'F0FD')}${sym('Symbol', 'F094')}</w:p>`);
    expect(html.replace(/<[^>]+>/g, '')).toBe('☐☒☐☒☐');
  });
});

describe('stilul de tabel și suprascrierile de listă (B, A1)', () => {
  it('rândul de antet și benzile vin din tblStylePr, după tblLook', async () => {
    const fill = (c: string) => `<w:tcPr><w:shd w:val="clear" w:fill="${c}"/></w:tcPr>`;
    const styles = `<w:styles ${W}><w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblStylePr w:type="firstRow">${fill('111111')}</w:tblStylePr><w:tblStylePr w:type="band1Horz">${fill('222222')}</w:tblStylePr></w:style></w:styles>`;
    const row = (t: string) => `<w:tr><w:tc>${p(t)}</w:tc></w:tr>`;
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${row('antet')}${row('unu')}${row('doi')}</w:tbl>`;
    const { html } = await open(tbl, { 'word/styles.xml': styles });
    const fills = [...html.matchAll(/data-pf-cell='([^']*)'/g)].map((m) => (JSON.parse(m[1]) as { fill?: string }).fill ?? '');
    expect(fills).toEqual(['#111111', '#222222', '']);
  });

  it('lvlOverride din numerotare înlocuiește nivelul definiției', async () => {
    const lvl = (text: string, left: number) =>
      `<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="${text}"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`;
    const numbering = `<w:numbering ${W}><w:abstractNum w:abstractNumId="0">${lvl('o', 720)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0">${lvl('-', 1440)}</w:lvlOverride></w:num></w:numbering>`;
    const { pageSettings } = await open(p('x', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), { 'word/numbering.xml': numbering });
    expect(Object.values(pageSettings!.docStyle!.lists!)[0][0]).toMatchObject({ text: '-', left: 72, first: -18 });
  });
});

describe('rectificări C-2R', () => {
  it('în tabel: docDefaults, apoi stilul de tabel, apoi Normal, apoi stilul paragrafului', async () => {
    const styles =
      `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="200"/></w:pPr></w:pPrDefault></w:docDefaults>` +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="40"/></w:pPr><w:rPr><w:sz w:val="28"/></w:rPr></w:style>' +
      '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:pPr><w:spacing w:after="0" w:before="100"/></w:pPr><w:rPr><w:rFonts w:ascii="Verdana"/><w:sz w:val="18"/></w:rPr></w:style></w:styles>';
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${p('celulă')}</w:tc></w:tr></w:tbl>`;
    const { html, pageSettings } = await open(p('afară') + tbl, { 'word/styles.xml': styles });
    expect(pageSettings?.docStyle?.base).toMatchObject({ after: 2, sizePt: 14, font: 'Arial' });
    const cell = html.match(/<td[^>]*><p([^>]*)>(.*?)<\/p>/)!;
    // Normal câștigă la spațierea de după și la mărime; ce nu spune vine din stilul de tabel.
    expect(cell[1]).not.toContain('"after"');
    expect(cell[1]).toContain('"before":5');
    expect(cell[2]).toContain('Verdana');
    expect(cell[2]).not.toContain('font-size');
  });

  const lvl = (i: number) =>
    `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
  const numbering = `<w:numbering ${W}><w:abstractNum w:abstractNumId="0">${lvl(0)}${lvl(1)}${lvl(2)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const li = (level: number) => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>`;

  it('un element de nivel 2 sau 3 fără părinte nu aduce o bulină goală și își ține nivelul', async () => {
    const { html, pageSettings } = await open(
      p('simplu') + p('trei', li(2)) + p('sub trei', li(2)) + p('unu', li(0)) + p('gata') + p('doi', li(1)),
      { 'word/numbering.xml': numbering },
    );
    expect(html).not.toMatch(/<li><(?:ul|ol)>/);
    expect(html.match(/<li>/g)).toHaveLength(4);
    const offsets = [...html.matchAll(/<li><p data-pf-para='([^']*)'/g)].map((m) => readPara(m[1])?.levelOffset ?? 0);
    expect(offsets).toEqual([2, 2, 0, 1]);

    const item = (levelOffset: number, text: string) => ({
      type: 'listItem',
      content: [{ type: 'paragraph', attrs: { docxPara: { list: 'L1', levelOffset } }, content: [textNode(text)] }],
    });
    const saved = await save(pageSettings as never, [{ type: 'bulletList', content: [item(2, 'trei'), item(1, 'doi')] }]);
    expect([...saved.body.matchAll(/<w:ilvl w:val="(\d)"\/>/g)].map((m) => m[1])).toEqual(['2', '1']);
    expect(saved.body.match(/<w:p>|<w:p /g)).toHaveLength(2);
  });

  it('linia orizontală din Word devine linie, se scrie și se redeschide', async () => {
    const hr = '<w:p><w:r><w:pict><v:rect style="width:0;height:3pt" o:hr="t" fillcolor="#a0a0a0" stroked="f"/></w:pict></w:r></w:p>';
    const own = '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:color="CBD5E1" w:sz="6" w:space="1"/></w:pBdr></w:pPr></w:p>';
    const wrapped = `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"></mc:Choice><mc:Fallback><w:pict><v:rect style="height:1.5pt" o:hr="t" fillcolor="red"/></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
    const { html } = await open(p('sus') + hr + p('mijloc') + wrapped + own + p('jos'));
    expect([...html.matchAll(/<hr[^>]*>/g)].map((m) => m[0])).toEqual([
      `<hr data-pf-hr='{"color":"#a0a0a0","pt":3}'>`,
      `<hr data-pf-hr='{"color":"#ff0000","pt":1.5}'>`,
      '<hr>',
    ]);
    expect(html).not.toContain('<p></p>');
    const saved = await save({}, [{ type: 'horizontalRule', attrs: { ruleLook: { color: '#a0a0a0', pt: 3 } } }]);
    expect(saved.body).toMatch(/<w:bottom w:val="single" w:color="A0A0A0" w:sz="24"/);
    const again = await importDocxToHtml(path.join(dir, `out-${n}.docx`));
    expect(again.html).toBe(`<hr data-pf-hr='{"color":"#a0a0a0","pt":3}'>`);
  });

  it('formele desenate sunt spuse în avertisment, o dată, fără liniile orizontale', async () => {
    const shape = '<w:drawing><wps:wsp/></w:drawing>';
    const vml = '<w:pict><v:shapetype/><v:line/></w:pict>';
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      `<w:document><mc:AlternateContent><mc:Choice>${shape}</mc:Choice><mc:Fallback>${vml}</mc:Fallback></mc:AlternateContent>${vml}<w:pict><v:rect o:hr="t"/></w:pict><w:pict><v:shape><v:imagedata/></v:shape></w:pict></w:document>`,
    );
    expect(await listOoxmlLosses(await zip.generateAsync({ type: 'nodebuffer' }), '.docx')).toEqual(['2 forme și casete desenate']);
  });
});

describe('rupturi de pagină lângă liste (C-2R)', () => {
  it('ruptura dintr-un element de listă stă între liste și se scrie în același paragraf', async () => {
    const numbering = `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const li = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const br = '<w:r><w:br w:type="page"/></w:r>';
    const { html } = await open(
      `<w:p><w:pPr>${li}</w:pPr><w:r><w:t>c</w:t></w:r>${br}</w:p><w:p><w:pPr>${li}</w:pPr>${br}<w:r><w:t>f</w:t></w:r></w:p>`,
      { 'word/numbering.xml': numbering },
    );
    expect(html).not.toContain('\u200B');
    expect([...html.matchAll(/data-pf-join="(\w+)"/g)].map((m) => m[1])).toEqual(['previous', 'next']);
    const para = (text: string) => ({ type: 'paragraph', content: [textNode(text)] });
    const list = (text: string) => ({ type: 'bulletList', content: [{ type: 'listItem', content: [para(text)] }] });
    const { body } = await save({}, [
      list('c'),
      { type: 'pageBreak', attrs: { join: 'previous' } },
      { type: 'pageBreak', attrs: { join: 'next' } },
      list('f'),
    ]);
    expect(body.match(/<w:p>|<w:p /g)).toHaveLength(2);
    expect(body.match(/w:type="page"/g)).toHaveLength(2);
  });
});

describe('grila veche a tabelului (C-3)', () => {
  const table = (grid: number[], cells: number[], layout = '') =>
    `<w:tbl><w:tblPr>${layout}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid><w:tr>${cells
      .map((w) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${p('x')}</w:tc>`)
      .join('')}</w:tr></w:tbl>`;
  const gridOf = async (xml: string) => readTableFormat(json((await open(xml)).html, 'data-pf-table'))?.grid;
  const fixed = '<w:tblLayout w:type="fixed"/>';

  it('coloanele egale din grilă cedează în fața lățimilor din celule; grila calculată de Word rămâne', async () => {
    expect(await gridOf(table([3000, 3000, 3000], [900, 6700, 1400]))).toEqual([900, 6700, 1400]);
    // Automat și prea lat: se strânge în pagină. Fix: rămâne cum e scris.
    expect(await gridOf(table([3000, 3000, 3000], [2000, 6000, 10000]))).toEqual([1000, 3000, 5000]);
    expect(await gridOf(table([3000, 3000, 3000], [2000, 6000, 10000], fixed))).toEqual([2000, 6000, 10000]);
    expect(await gridOf(table([4900, 1500, 1800], [5040, 1580, 1900]))).toEqual([4900, 1500, 1800]);
    expect(await gridOf(table([2000, 2000], [2010, 1990]))).toEqual([2000, 2000]);
  });
});

describe('așezarea pe pagini și taburile (C-3)', () => {
  it('paragraful fără spațiu față de vecinii cu același stil ia stilul elementelor de listă', async () => {
    const { body } = await save({}, [
      { type: 'paragraph', attrs: { docxPara: { contextual: true } }, content: [textNode('a')] },
      { type: 'paragraph', content: [textNode('b')] },
    ]);
    expect(body.match(/<w:pStyle w:val="ListParagraph"\/>/g)).toHaveLength(1);
    expect(body).toContain('<w:contextualSpacing/>');
  });

  const styles = `<w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="N"><w:pPr><w:tabs><w:tab w:val="left" w:pos="1000"/><w:tab w:val="right" w:pos="9000" w:leader="dot"/></w:tabs></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Cap"><w:basedOn w:val="N"/><w:pPr><w:keepNext/><w:pageBreakBefore/></w:pPr></w:style></w:styles>`;

  it('„pagină nouă înainte”, „împreună cu” și opritoarele vin și din stil, se anulează direct și se salvează', async () => {
    const { html } = await open(
      p('capitol', '<w:pStyle w:val="Cap"/><w:keepLines/>') +
        p('fără', '<w:pStyle w:val="Cap"/><w:pageBreakBefore w:val="0"/><w:tabs><w:tab w:val="clear" w:pos="1000"/><w:tab w:val="center" w:pos="4000"/></w:tabs>'),
      { 'word/styles.xml': styles },
    );
    expect([...html.matchAll(/data-pf-flow="([^"]*)"/g)].map((m) => m[1])).toEqual(['page next lines', 'next']);
    const paras = [...html.matchAll(/data-pf-para='([^']*)'/g)].map((m) => readPara(m[1])?.tabs);
    expect(paras).toEqual([
      [{ pos: 1000, type: 'left' }, { pos: 9000, type: 'right', leader: 'dot' }],
      [{ pos: 4000, type: 'center' }, { pos: 9000, type: 'right', leader: 'dot' }],
    ]);
    const { body } = await save({}, [
      { type: 'paragraph', attrs: { docxFlow: { page: true, next: true, lines: true }, docxPara: { tabs: paras[1] } }, content: [textNode('a\tb')] },
      { type: 'paragraph', content: [textNode('c')] },
    ]);
    for (const tag of ['keepNext', 'keepLines', 'pageBreakBefore']) expect(body.match(new RegExp(`<w:${tag}/>`, 'g'))).toHaveLength(1);
    expect(body).toMatch(/<w:tab w:val="center" w:pos="4000"\/>/);
    expect(body).toMatch(/<w:tab w:val="right" w:pos="9000" w:leader="dot"\/>/);
    expect(body).toMatch(/a<\/w:t><w:tab\/><w:t[^>]*>b/);
  });
});

describe('blocuri fără semn în elementele de listă (C5-A)', () => {
  const para = (text: string) => ({ type: 'paragraph', content: [textNode(text)] });
  const table = { type: 'table', content: [{ type: 'tableRow', content: [{ type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: [para('în tabel')] }] }] };
  const item = (...content: unknown[]) => ({ type: 'listItem', content });

  it('exportul pune al doilea paragraf și tabelul la retragerea textului, iar redeschiderea le ia înapoi', async () => {
    const saved = await save({}, [
      {
        type: 'orderedList',
        content: [item(para('unu'), para('restul'), table), item(para('doi'), { type: 'bulletList', content: [item(para('sub'), para('rest sub'))] })],
      },
      para('după'),
    ]);
    expect(saved.body).toContain('<w:tblInd w:type="dxa" w:w="720"/>');
    const usable = Number(saved.body.match(/w:pgSz w:w="(\d+)"/)![1]) - 2 * Number(saved.body.match(/w:pgMar [^>]*w:left="(\d+)"/)![1]);
    const grid = [...saved.body.matchAll(/<w:gridCol w:w="(\d+)"/g)].reduce((a, m) => a + Number(m[1]), 0);
    expect(720 + grid).toBeLessThanOrEqual(usable + 15);
    expect(saved.body).toMatch(/<w:ind w:left="1440"\/>(?:(?!<\/w:p>).)*>rest sub</);

    const { html } = await importDocxToHtml(path.join(dir, `out-${n}.docx`));
    const flat = html.replace(/ (?!data-pf-from)[a-z-]+(=("[^"]*"|'[^']*'))/g, '');
    expect(flat).toMatch(/<li>unu<p>restul<\/p><table>.*<\/table><\/li><li>/);
    expect(flat).toMatch(/<li>sub<p>rest sub<\/p><\/li><\/ul><\/li><\/ol><p>după<\/p>/);
    // Retragerea o dă lista: pe paragraf nu rămâne a doua.
    expect(html).not.toContain('data-indent');
    expect(html).not.toContain('margin-left');
  });

  it('tabelul cu o listă în celulă rămâne în elementul lui la redeschidere', async () => {
    const inner = { type: 'table', content: [{ type: 'tableRow', content: [{ type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: [{ type: 'bulletList', content: [item(para('în celulă'))] }] }] }] };
    await save({}, [{ type: 'orderedList', content: [item(para('unu'), inner)] }, para('după')]);
    const { html } = await importDocxToHtml(path.join(dir, `out-${n}.docx`));
    const flat = html.replace(/ (?!data-pf-from)[a-z-]+(=("[^"]*"|'[^']*'))/g, '');
    expect(flat).toMatch(/<li>unu<table>.*<\/table><\/li><\/ol><p>după<\/p>/);
  });
});
