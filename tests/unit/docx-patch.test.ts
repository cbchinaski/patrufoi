import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { getSchema, Mark as TiptapMark, Node as TiptapNode } from '@tiptap/core';
import Table from '@tiptap/extension-table';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import TableRow from '@tiptap/extension-table-row';
import { EditorState, TextSelection } from '@tiptap/pm/state';
import {
  CellSelection,
  TableMap,
  addColumnAfter,
  addColumnBefore,
  addRowAfter,
  deleteColumn,
  deleteRow,
  mergeCells,
  splitCell,
} from '@tiptap/pm/tables';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { buildDocxBuffer, importDocxToHtml } from '../../src/main/docx-io';
import { patchDocx } from '../../src/main/docx-patch';
import { problems } from '../../src/main/docx-patch-check';
import { decodeXml, getAttr, isEl, parseXml, serializeXml, type XEl } from '../../src/main/xml-tree';

const TAG = 'abcd1234';
const NS = [
  'w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'v="urn:schemas-microsoft-com:vml"',
  'o="urn:schemas-microsoft-com:office:office"',
  'wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'c="http://schemas.openxmlformats.org/drawingml/2006/chart"',
  'm="http://schemas.openxmlformats.org/officeDocument/2006/math"',
]
  .map((x) => `xmlns:${x}`)
  .join(' ');
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpD3wAAAABJRU5ErkJggg==', 'base64');

let dir = '';
let n = 0;
beforeAll(async () => {
  dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-patch-'));
});
afterAll(async () => {
  await fs.rm(dir, { recursive: true, force: true });
});

/** JSON-ul pe care l-ar da editorul pentru HTML-ul din import, cât folosesc fixturile. */
type Node = { type: string; attrs?: Record<string, any>; content?: Node[]; marks?: any[]; text?: string };

function toDoc(html: string): Node {
  const root = parseXml(html.replace(/<(br|img|hr)\b([^>]*?)\/?>/g, '<$1$2/>'));
  const at = (e: XEl, name: string) => getAttr(e, name);
  const json = (e: XEl, name: string) => (at(e, name) ? JSON.parse(at(e, name)!) : null);
  const inline = (kids: (XEl | string)[], marks: any[]): Node[] =>
    kids.flatMap((kid): Node[] => {
      if (!isEl(kid)) return [{ type: 'text', text: decodeXml(kid), ...(marks.length ? { marks } : {}) }];
      const add = (type: string, attrs?: object) => inline(kid.kids, [...marks, { type, ...(attrs ? { attrs } : {}) }]);
      if (kid.name === 'br') return [{ type: 'hardBreak' }];
      if (kid.name === 'img') {
        return [{ type: 'image', attrs: { src: at(kid, 'src'), width: at(kid, 'width') ?? null } }];
      }
      if (kid.name === 'strong') return add('bold');
      if (kid.name === 'em') return add('italic');
      if (kid.name === 'u') return add('underline');
      if (kid.name === 'sup') return add('superscript');
      if (kid.name === 'a') return at(kid, 'href') ? add('link', { href: at(kid, 'href') }) : inline(kid.kids, marks);
      if (kid.name === 'span') {
        const color = at(kid, 'style')?.match(/(?:^|; )color: ([^;]+)/)?.[1];
        return color ? add('textStyle', { color }) : inline(kid.kids, marks);
      }
      return inline(kid.kids, marks);
    });
  const blocks = (kids: (XEl | string)[]): Node[] =>
    kids.flatMap((kid): Node[] => {
      if (!isEl(kid)) return [];
      const from = at(kid, 'data-pf-from') ?? null;
      if (/^(p|h[1-6])$/.test(kid.name)) {
        const attrs = {
          docxFrom: from,
          textAlign: at(kid, 'style')?.match(/text-align: (\w+)/)?.[1] ?? null,
          docxPara: json(kid, 'data-pf-para'),
          ...(kid.name === 'p' ? {} : { level: Number(kid.name[1]) }),
        };
        return [{ type: kid.name === 'p' ? 'paragraph' : 'heading', attrs, content: inline(kid.kids, []) }];
      }
      if (kid.name === 'hr') return [{ type: 'horizontalRule', attrs: { docxFrom: from } }];
      if (kid.name === 'div') return [{ type: 'pageBreak', attrs: { docxFrom: from, join: at(kid, 'data-pf-join') ?? null } }];
      if (kid.name === 'ul' || kid.name === 'ol') {
        return [{ type: kid.name === 'ul' ? 'bulletList' : 'orderedList', content: blocks(kid.kids) }];
      }
      if (kid.name === 'li') return [{ type: 'listItem', content: blocks(kid.kids) }];
      if (kid.name === 'table') return [{ type: 'table', content: blocks(kid.kids) }];
      if (kid.name === 'tr') return [{ type: 'tableRow', content: blocks(kid.kids) }];
      if (kid.name === 'td' || kid.name === 'th') {
        const colwidth = at(kid, 'colwidth')?.split(',').map(Number) ?? null;
        return [{ type: 'tableCell', attrs: { colspan: Number(at(kid, 'colspan') ?? 1), rowspan: Number(at(kid, 'rowspan') ?? 1), colwidth }, content: blocks(kid.kids) }];
      }
      return blocks(kid.kids);
    });
  return { type: 'doc', content: blocks(root.kids) };
}

const p = (text: string, pPr = '', rPr = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const SECT = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';
const STYLES = `<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Titlu1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style></w:styles>`;

interface Opened {
  file: Buffer;
  doc: Node;
  settings: Record<string, any>;
}

async function open(body: string, extra: Record<string, string | Buffer> = {}, rels = '', ns = NS, styles = STYLES): Promise<Opened> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/></Types>');
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document ${ns}><w:body>${body}${SECT}</w:body></w:document>`);
  zip.file('word/styles.xml', styles);
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`);
  zip.file('docProps/app.xml', '<Properties><Application>Microsoft Office Word</Application></Properties>');
  for (const [name, data] of Object.entries(extra)) zip.file(name, data);
  // Ca la Word: fără intrări de folder.
  for (const name of Object.keys(zip.files)) if (zip.files[name].dir) delete zip.files[name];
  const file = await zip.generateAsync({ type: 'nodebuffer' });
  const source = path.join(dir, `in-${++n}.docx`);
  await fs.writeFile(source, file);
  const { html, pageSettings } = await importDocxToHtml(source, TAG);
  return { file, doc: toDoc(html), settings: pageSettings as Record<string, any> };
}

async function save(o: Opened, edit: (doc: Node) => void, settings: Record<string, any> = {}, unsign = false) {
  const current = structuredClone(o.doc);
  edit(current);
  const merged = { ...o.settings, ...settings };
  const result = await patchDocx({
    original: o.file,
    base: o.doc as never,
    current: current as never,
    tag: TAG,
    baseSettings: o.settings as never,
    settings: merged as never,
    unsign,
    generate: (content, s) => buildDocxBuffer({ ...s, doc: { type: 'doc', content } } as never),
  });
  if (result.status !== 'patched') throw new Error(result.reason);
  const zip = await JSZip.loadAsync(result.data);
  const read = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  const body = await read('word/document.xml');
  parseXml(body);
  return { result, zip, read, body };
}

const paras = (doc: Node): Node[] =>
  doc.type === 'paragraph' || doc.type === 'heading' ? [doc] : (doc.content ?? []).flatMap(paras);
const textOf = (node: Node) => (node.content ?? []).map((c) => c.text ?? '').join('');
const find = (doc: Node, text: string) => paras(doc).find((x) => textOf(x).includes(text))!;
/** Schimbă un cuvânt în nodul de text care îl conține. */
const replace = (doc: Node, from: string, to: string) => {
  const node = find(doc, from).content!.find((c) => c.text?.includes(from))!;
  node.text = node.text!.replace(from, to);
};
const texts = (xml: string) => [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((t) => t[1]).join(''));
const newPara = (from: string | null, text: string): Node => ({ type: 'paragraph', attrs: { docxFrom: from }, content: text ? [{ type: 'text', text }] : [] });

describe('arborele XML', () => {
  it('scrie la loc caracter cu caracter', () => {
    const xml = '<?xml version="1.0"?>\r\n<a:x  y="1>2" z=\'&amp;\' ><b/><c></c><!-- d --><d />text&#10;</a:x >'.replace('</a:x >', '</a:x>');
    expect(serializeXml(parseXml(xml))).toBe(xml);
  });
});

describe('peticul .docx: paragrafe', () => {
  it('fără editare fișierul e identic octet cu octet', async () => {
    const o = await open(p('unu') + p('doi'));
    const { result } = await save(o, () => {});
    expect(result.status === 'patched' && result.data.equals(o.file)).toBe(true);
  });

  it('o literă schimbată lasă restul paragrafului și celelalte paragrafe neatinse', async () => {
    const other = `<w:p><w:bookmarkStart w:id="1" w:name="x"/>${run('doi', '<w:caps/>')}<w:bookmarkEnd w:id="1"/></w:p>`;
    const o = await open(`<w:p>${run('Ana are ')}${run('mere', '<w:b/><w:caps/>')}${run(' rosii')}</w:p>` + other);
    const { body } = await save(o, (d) => replace(d, 'rosii', 'roșii'));
    expect(body).toContain(other);
    expect(body).toContain(run('mere', '<w:b/><w:caps/>'));
    expect(texts(body)[0]).toBe('Ana are mere roșii');
  });

  it('comentariul, câmpul, modificările urmărite și ecuația rămân la locul lor', async () => {
    const comment = '<w:commentRangeStart w:id="0"/>';
    const end = '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>';
    const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('azi')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const tracked = `<w:ins w:id="2" w:author="X">${run(' nou')}</w:ins><w:del w:id="3" w:author="X"><w:r><w:delText>vechi</w:delText></w:r></w:del>`;
    const math = '<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>';
    const o = await open(`<w:p>${comment}${run('text ')}${end}${field}${tracked}${math}${run(' gata')}</w:p>`);
    const { body } = await save(o, (d) => replace(d, 'gata', 'gatat'));
    for (const part of [comment, end, field, tracked, math]) expect(body).toContain(part);
    expect(body).toContain('gatat');
  });

  it('textul scris după o inserare urmărită ori după rezultatul unui câmp nu intră în ele', async () => {
    const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('7')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const tracked = `<w:ins w:id="2" w:author="X">${run('nou')}</w:ins>`;
    for (const [last, part] of [['7', field], ['nou', tracked]]) {
      const o = await open(`<w:p>${run('pag ')}${part}</w:p>`);
      const { body } = await save(o, (d) => {
        find(d, last).content!.push({ type: 'text', text: ' x' });
      });
      expect(body).toContain(`${part}<w:r><w:t xml:space="preserve"> x</w:t></w:r></w:p>`);
    }
  });

  it('câmpul al cărui rezultat e șters tot dispare întreg', async () => {
    const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('azi')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const o = await open(`<w:p>${run('data: ')}${field}${run('.')}</w:p>`);
    const { body } = await save(o, (d) => {
      find(d, 'data').content = [{ type: 'text', text: 'data: .' }];
    });
    expect(body).not.toContain('fldChar');
    expect(texts(body)[0]).toBe('data: .');
  });

  it('aldin pus și scos, și când vine din stil', async () => {
    const o = await open(p('simplu', '', '<w:sz w:val="28"/>') + p('Titlu', '<w:pStyle w:val="Titlu1"/>'));
    const added = await save(o, (d) => {
      find(d, 'simplu').content![0].marks = [...(find(d, 'simplu').content![0].marks ?? []), { type: 'bold' }];
    });
    expect(added.body).toContain('<w:rPr><w:b/><w:bCs/><w:sz w:val="28"/></w:rPr>');

    const styled = await open(`<w:p><w:pPr><w:pStyle w:val="Titlu1"/></w:pPr>${run('Tit', '<w:i/>')}</w:p>`);
    const removed = await save(styled, (d) => {
      const node = find(d, 'Tit').content![0];
      node.marks = (node.marks ?? []).filter((m: any) => m.type !== 'italic');
    });
    expect(removed.body).toContain('<w:i w:val="0"/>');
  });

  it('alinierea schimbă doar w:jc din pPr', async () => {
    const o = await open(p('text', '<w:keepNext/><w:spacing w:after="300"/>'));
    const { body } = await save(o, (d) => {
      find(d, 'text').attrs!.textAlign = 'center';
    });
    expect(body).toContain('<w:pPr><w:keepNext/><w:spacing w:after="300"/><w:jc w:val="center"/></w:pPr>');
  });

  it('Enter în mijloc rupe paragraful, cu obiectele fiecare de partea lui', async () => {
    const mark = '<w:bookmarkStart w:id="4" w:name="b"/><w:bookmarkEnd w:id="4"/>';
    const o = await open(`<w:p><w:pPr><w:jc w:val="right"/></w:pPr>${run('prima parte ')}${run('a doua', '<w:caps/>')}${mark}</w:p>`);
    const { body } = await save(o, (d) => {
      const first = find(d, 'prima');
      const second = structuredClone(first);
      first.content = [{ type: 'text', text: 'prima parte ' }];
      second.content = [{ type: 'text', text: 'a doua' }];
      d.content!.splice(1, 0, second);
    });
    expect(texts(body)).toEqual(['prima parte ', 'a doua']);
    expect(body.match(/<w:jc w:val="right"\/>/g)).toHaveLength(2);
    expect(body).toContain(run('a doua', '<w:caps/>'));
    expect(body.split(mark)).toHaveLength(2);
  });

  it('paragraf nou, șters, mutat și copiat de două ori', async () => {
    const two = `<w:p><w:bookmarkStart w:id="7" w:name="doi"/>${run('doi')}<w:bookmarkEnd w:id="7"/></w:p>`;
    const o = await open(p('unu') + two + p('trei') + p('patru', '<w:jc w:val="center"/>'));
    const { body } = await save(o, (d) => {
      const [a, b, , e] = d.content!;
      // „trei” șters, „patru” mutat primul, „doi” copiat de două ori, plus unul nou după „unu”.
      d.content = [e, a, newPara(a.attrs!.docxFrom, 'nou'), b, structuredClone(b), structuredClone(b)];
    });
    expect(texts(body)).toEqual(['patru', 'unu', 'nou', 'doi', 'doi', 'doi']);
    expect(body).toContain(two);
    expect(body.match(/w:name="doi"/g)).toHaveLength(1);
    expect(body).toContain('<w:jc w:val="center"/>');
    expect(body.indexOf('<w:sectPr')).toBeGreaterThan(body.lastIndexOf('<w:p>'));
  });

  it('paragraful lipit din alt document nu se potrivește cu cele de aici', async () => {
    const o = await open(p('unu', '<w:jc w:val="center"/>'));
    const { body } = await save(o, (d) => {
      d.content!.push(newPara('99999999-0', 'strain'));
    });
    expect(body).toContain(p('unu', '<w:jc w:val="center"/>'));
    expect(texts(body)).toEqual(['unu', 'strain']);
    expect(body.match(/w:val="center"/g)).toHaveLength(1);
  });

  it('o a doua salvare și Undo până la original pornesc tot din fișierul de la deschidere', async () => {
    const o = await open(p('unu') + p('doi'));
    const first = await save(o, (d) => replace(d, 'doi', 'doi!'));
    const second = await save(o, (d) => replace(d, 'doi', 'doi!!'));
    expect(texts(first.body)).toEqual(['unu', 'doi!']);
    expect(texts(second.body)).toEqual(['unu', 'doi!!']);
    const undone = await save(o, () => {});
    expect(undone.result.status === 'patched' && undone.result.changed).toBe(false);
  });
});

const drawing = (inner: string) =>
  `<w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="x"/><a:graphic><a:graphicData>${inner}</a:graphicData></a:graphic></wp:inline></w:drawing>`;
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const PIC_REL = `<Relationship Id="rId9" Type="${REL}image" Target="media/a.png"/>`;
const picture = drawing('<pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>');

describe('peticul .docx: obiecte, note, casete', () => {
  it('forma fără imagine, graficul și imaginea rămân când se scrie lângă ele', async () => {
    const shape = `<w:r>${drawing('<wps:wsp/>')}</w:r>`;
    const chart = `<w:r>${drawing('<c:chart r:id="rId8"/>')}</w:r>`;
    const image = `<w:r>${picture}</w:r>`;
    const o = await open(
      `<w:p>${shape}${run('lângă formă ')}${chart}${image}${run(' gata')}</w:p>`,
      { 'word/media/a.png': PNG, 'word/charts/chart1.xml': '<c:chartSpace/>' },
      `${PIC_REL}<Relationship Id="rId8" Type="${REL}chart" Target="charts/chart1.xml"/>`,
    );
    const { body, zip } = await save(o, (d) => replace(d, 'gata', 'gata!'));
    for (const part of [shape, chart, image]) expect(body).toContain(part);
    expect(await zip.file('word/charts/chart1.xml')!.async('string')).toBe('<c:chartSpace/>');
  });

  it('imaginea mutată în alt paragraf își ia obiectul original', async () => {
    const o = await open(`<w:p>${run('a')}<w:r>${picture}</w:r></w:p>${p('b')}`, { 'word/media/a.png': PNG }, PIC_REL);
    const { body } = await save(o, (d) => {
      const [first, second] = d.content!;
      const image = first.content!.pop()!;
      second.content!.push(image);
    });
    expect(body).toContain(picture);
    expect(body.indexOf(picture)).toBeGreaterThan(body.indexOf('>a</w:t>'));
    expect(body.match(/<w:drawing>/g)).toHaveLength(1);
  });

  it('legenda pusă pe o imagine din fișier ajunge în document, iar imaginea rămâne a ei', async () => {
    const o = await open(`<w:p><w:r>${picture}</w:r></w:p>`, { 'word/media/a.png': PNG }, PIC_REL);
    const { body } = await save(o, (d) => {
      paras(d)[0].content![0].attrs!.caption = 'Figura 1. Schemă';
    });
    expect(body).toContain(picture);
    expect(body).toContain('<w:pStyle w:val="Caption"/>');
    expect(texts(body)).toEqual(['', 'Figura 1. Schemă']);
  });

  it('nota de subsol rămâne notă adevărată, și textul ei se poate schimba', async () => {
    const notes = `<w:footnotes ${NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${run(' nota veche')}</w:p></w:footnote></w:footnotes>`;
    const ref = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const o = await open(`<w:p>${run('corp')}${ref}${run(' aici')}</w:p>`, { 'word/footnotes.xml': notes }, `<Relationship Id="rId5" Type="${REL}footnotes" Target="footnotes.xml"/>`);
    const { body, read } = await save(o, (d) => {
      replace(d, 'aici', 'acolo');
      replace(d, 'veche', 'nouă');
    });
    expect(body).toContain(ref);
    expect(body).not.toContain('nota');
    const after = await read('word/footnotes.xml');
    expect(after).toContain('nota nouă');
    expect(after).toContain('<w:footnoteRef/>');
    expect(after).toContain('<w:separator/>');
  });

  it('textul scris lipit de trimiterea notei sau de „↑” nu se pierde', async () => {
    const notes = `<w:footnotes ${NS}><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${run(' nota')}</w:p></w:footnote></w:footnotes>`;
    const ref = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const o = await open(`<w:p>${ref}${run(' corp')}</w:p>`, { 'word/footnotes.xml': notes }, `<Relationship Id="rId5" Type="${REL}footnotes" Target="footnotes.xml"/>`);
    const { body, read } = await save(o, (d) => {
      const all = paras(d);
      const first = all[0].content!.find((c) => c.text === '[1]')!;
      first.text = 'Xx [1]';
      const back = all[all.length - 1].content!.find((c) => c.text?.includes('↑'))!;
      back.text = '↑ proba';
    });
    expect(texts(body)[0]).toBe('Xx  corp');
    expect(body).toContain(ref);
    expect(await read('word/footnotes.xml')).toContain('proba');
  });

  it('linia orizontală din fișier rămâne a ei, fără paragraf nou', async () => {
    const rule = '<w:r><w:pict><v:rect style="width:0;height:1.5pt" o:hr="t" fillcolor="#a0a0a0"/></w:pict></w:r>';
    for (const framed of [`<w:p>${rule}</w:p>`, `<w:p>${run('cu linie')}${rule}</w:p>`]) {
      const o = await open(framed + p('jos'));
      expect(o.doc.content!.map((c) => c.type)).toContain('horizontalRule');
      const { body } = await save(o, (d) => replace(d, 'jos', 'josul'));
      expect(body.match(/<w:p>/g)).toHaveLength(2);
      expect(body).toContain(framed);
    }
  });

  it('textul din casetă se schimbă în ambele variante', async () => {
    const box = (tag: string) => `<w:txbxContent>${p(`în casetă ${tag}`.replace(tag, 'veche'))}</w:txbxContent>`;
    const shape = `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${drawing(`<wps:wsp><wps:txbx>${box('veche')}</wps:txbx></wps:wsp>`)}</mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>${box('veche')}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
    const o = await open(`<w:p>${run('gazdă')}${shape}</w:p>` + p('după'));
    const { body } = await save(o, (d) => replace(d, 'veche', 'nouă'));
    expect(body.match(/în casetă nouă/g)).toHaveLength(2);
    expect(body).toContain('<wps:txbx>');
    expect(body).toContain(p('după'));
  });
});

describe('peticul .docx: document semnat digital', () => {
  const signed = {
    '_xmlsignatures/origin.sigs': '',
    '_xmlsignatures/sig1.xml': '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>',
    '_xmlsignatures/_rels/origin.sigs.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>',
  };

  it('neatins rămâne semnat; modificat cere acordul', async () => {
    const o = await open(p('unu') + p('doi'), signed);
    const same = await save(o, () => {});
    expect(same.zip.file('_xmlsignatures/sig1.xml')).not.toBeNull();
    await expect(save(o, (d) => replace(d, 'unu', 'unul'))).rejects.toThrow(/semnătură digitală/);
  });

  it('cu acord se scoate doar semnătura', async () => {
    const o = await open(p('unu') + p('doi'), signed);
    const { body, zip, read } = await save(o, (d) => replace(d, 'unu', 'unul'), {}, true);
    expect(texts(body)).toEqual(['unul', 'doi']);
    expect(Object.keys(zip.files).some((n) => n.startsWith('_xmlsignatures'))).toBe(false);
    expect(await read('_rels/.rels')).not.toContain('digital-signature');
    expect(await read('_rels/.rels')).toContain('word/document.xml');
  });
});

describe('peticul .docx: tabele, conținut nou, pagină', () => {
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr>${p(text)}</w:tc>`;
  const table = `<w:tbl><w:tblPr><w:tblStyle w:val="Grila"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('a1')}${cell('b1')}</w:tr><w:tr>${cell('a2')}${cell('b2')}</w:tr></w:tbl>`;

  it('în aceeași formă se peticesc doar paragrafele din celule', async () => {
    const o = await open(p('sus') + table + p('jos'));
    const { body } = await save(o, (d) => replace(d, 'a2', 'a2x'));
    expect(body).toContain(table.replace('>a2<', '>a2x<'));
  });

  it('rând adăugat: cele vechi rămân, cel nou ia aspectul vecinului', async () => {
    const o = await open(table + p('jos'));
    const { body } = await save(o, (d) => {
      const rows = d.content![0].content!;
      const added = structuredClone(rows[1]);
      added.content!.forEach((c, i) => {
        c.content = [newPara(null, i ? 'b3' : 'a3')];
      });
      rows.push(added);
    });
    expect(body.match(/<w:tr>/g)).toHaveLength(3);
    expect(body).toContain(`<w:tr>${cell('a1')}${cell('b1')}</w:tr><w:tr>${cell('a2')}${cell('b2')}</w:tr>`);
    expect(body.match(/w:fill="FF0000"/g)).toHaveLength(6);
    expect(texts(body).slice(-3)).toEqual(['a3', 'b3', 'jos']);
  });

  it('coloană nouă într-un tabel cu grilă egală: lățimile adevărate, din celule, rămân în proporție', async () => {
    const tc = (t: string, w: number) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${p(t)}</w:tc>`;
    const uneven = `<w:tbl><w:tblPr><w:tblW w:type="auto" w:w="0"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${tc('nr', 1000)}${tc('text', 7000)}</w:tr></w:tbl>`;
    const o = await open(uneven + p('jos'));
    const { body } = await save(o, (d) => {
      const row = d.content![0].content![0];
      const extra = structuredClone(row.content![1]);
      extra.content = [newPara(null, '')];
      row.content!.push(extra);
    });
    const cells = [...body.matchAll(/<w:tcW w:w="(\d+)"/g)].map((m) => Number(m[1]));
    const grid = [...body.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    expect(cells).toHaveLength(3);
    expect(cells).toEqual(grid);
    expect(cells[1] / cells[0]).toBeCloseTo(7, 1);
  });

  it('coloană nouă și Enter într-o celulă: formele și câmpurile din tabel rămân', async () => {
    const field = '<w:p><w:r><w:t>nr</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const shape = '<w:p><w:r><w:t>linie</w:t></w:r><w:r><w:pict><v:line id="l1" from="0,0" to="9pt,0"/></w:pict></w:r></w:p>';
    const rich = table.replace(p('a1'), field).replace(p('b2'), shape);
    const o = await open(rich + p('jos'));
    const { body } = await save(o, (d) => {
      for (const row of d.content![0].content!) {
        const extra = structuredClone(row.content![1]);
        extra.content = [newPara(null, '')];
        row.content!.push(extra);
      }
      const cellNode = d.content![0].content![1].content![0];
      const whole = cellNode.content![0];
      const second = structuredClone(whole);
      whole.content = [{ type: 'text', text: 'a' }];
      second.content = [{ type: 'text', text: '2' }];
      cellNode.content = [whole, second];
    });
    expect(body).toContain(field);
    expect(body).toContain(shape);
    expect(body.match(/<w:tc>/g)).toHaveLength(6);
    expect(texts(body).filter(Boolean)).toEqual(['nr', 'b1', 'a', '2', 'linie', 'jos']);
  });

  it('rând șters', async () => {
    const o = await open(table + p('jos'));
    const { body } = await save(o, (d) => {
      d.content![0].content!.splice(0, 1);
    });
    expect(texts(body)).toEqual(['a2', 'b2', 'jos']);
  });

  it('imagine, link și listă noi, cu relațiile și numerotarea lor', async () => {
    const o = await open(p('unu'));
    const { body, read } = await save(o, (d) => {
      d.content!.push(
        { type: 'paragraph', content: [{ type: 'image', attrs: { src: `data:image/png;base64,${PNG.toString('base64')}`, width: '40px' } }] },
        { type: 'paragraph', content: [{ type: 'text', text: 'site', marks: [{ type: 'link', attrs: { href: 'https://example.org/' } }] }] },
        { type: 'bulletList', content: [{ type: 'listItem', content: [newPara(null, 'punct')] }, { type: 'listItem', content: [newPara(null, 'alt punct')] }] },
      );
    });
    const rels = await read('word/_rels/document.xml.rels');
    const used = [...body.matchAll(/r:(?:id|embed)="([^"]+)"/g)].map((m) => m[1]);
    expect(used.length).toBeGreaterThanOrEqual(2);
    for (const id of used) expect(rels).toContain(`Id="${id}"`);
    expect(rels).toContain('Target="https://example.org/" TargetMode="External"');
    const nums = [...body.matchAll(/<w:numId w:val="(\d+)"/g)].map((m) => m[1]);
    expect(nums).toHaveLength(2);
    expect(await read('word/numbering.xml')).toContain(`w:numId="${nums[0]}"`);
    expect(body).toContain(p('unu'));
    expect(texts(body).slice(-2)).toEqual(['punct', 'alt punct']);
  });

  it('link pus pe text existent și scos', async () => {
    const o = await open(p('vezi pagina noastră'));
    const linked = await save(o, (d) => {
      find(d, 'vezi').content = [
        { type: 'text', text: 'vezi ' },
        { type: 'text', text: 'pagina', marks: [{ type: 'link', attrs: { href: 'https://example.org/' } }] },
        { type: 'text', text: ' noastră' },
      ];
    });
    expect(linked.body).toMatch(/<w:hyperlink r:id="rIdPf1"><w:r>.*>pagina<\/w:t><\/w:r><\/w:hyperlink>/);
    expect(texts(linked.body)).toEqual(['vezi pagina noastră']);
  });

  it('element nou într-o listă din fișier folosește aceeași numerotare', async () => {
    const numbering = `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const item = (t: string) => p(t, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>');
    const o = await open(item('unu') + item('doi'), { 'word/numbering.xml': numbering });
    const { body, read } = await save(o, (d) => {
      const list = d.content![0];
      const extra = structuredClone(list.content![1]);
      extra.content![0].content = [{ type: 'text', text: 'trei' }];
      list.content!.push(extra);
    });
    expect(body).toContain(item('unu') + item('doi') + item('trei'));
    expect(await read('word/numbering.xml')).toBe(numbering);
  });

  it('antetul neschimbat nu se atinge; cel schimbat devine parte nouă', async () => {
    const header = `<w:hdr ${NS}>${p('antet vechi')}</w:hdr>`;
    const body = p('corp');
    const rel = `<Relationship Id="rId3" Type="${REL}header" Target="header1.xml"/>`;
    const o = await open(`${body}<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId3"/></w:sectPr></w:pPr></w:p>`, { 'word/header1.xml': header }, rel);
    const kept = await save(o, (d) => replace(d, 'corp', 'corpul'));
    expect(await kept.read('word/header1.xml')).toBe(header);
    const changed = await save(o, () => {}, { headerText: 'antet nou' });
    expect(await changed.read('word/header1.xml')).toBe(header);
    expect(await changed.read('word/headerPF1.xml')).toContain('antet nou');
    expect(changed.body).toContain(body);
    expect(changed.body).not.toContain('r:id="rId3"');
  });

  it('marginile schimbate modifică doar atributele din sectPr', async () => {
    const o = await open(p('corp'));
    const { body } = await save(o, () => {}, { margins: 'narrow' });
    expect(body).toContain('<w:pgSz w:w="11906" w:h="16838"/>');
    expect(body).toMatch(/<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="708"/);
    expect(body).toContain(p('corp'));
  });
});

/** Ce ar respinge Word: prefixe nedeclarate, ordine greșită, id-uri dublate. */
async function broken(zip: JSZip): Promise<string[]> {
  const out: string[] = [];
  for (const name of Object.keys(zip.files).filter((f) => f.endsWith('.xml') || f.endsWith('.rels'))) {
    const xml = await zip.file(name)?.async('string');
    if (xml) out.push(...problems(parseXml(xml)).map((p) => `${name}: ${p}`));
  }
  return out;
}

describe('peticul .docx: fișierul rămâne valid pentru Word', () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const list = (d: Node) => {
    d.content!.push(
      { type: 'bulletList', content: [{ type: 'listItem', content: [newPara(null, 'punct')] }] },
      { type: 'orderedList', content: [{ type: 'listItem', content: [newPara(null, 'număr')] }] },
    );
  };

  it('listă nouă într-un document fără numbering.xml', async () => {
    const { zip, read } = await save(await open(p('unu'), {}, '', W), list);
    expect(await broken(zip)).toEqual([]);
    expect(await read('word/numbering.xml')).toContain('<w:abstractNum ');
    expect(Object.keys(zip.files)).not.toContain('word/');
  });

  it('listă nouă într-un numbering.xml care nu declară w15', async () => {
    const numbering = `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const { zip } = await save(await open(p('unu'), { 'word/numbering.xml': numbering }, '', W), list);
    expect(await broken(zip)).toEqual([]);
  });

  it('tabel și imagine noi într-un document cu rădăcina minimă', async () => {
    const { zip, body } = await save(await open(p('unu'), {}, '', W), (d) => {
      const cell = { type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: [newPara(null, 'celulă')] };
      d.content!.push(
        { type: 'table', content: [{ type: 'tableRow', content: [cell, cell] }] },
        { type: 'paragraph', content: [{ type: 'image', attrs: { src: `data:image/png;base64,${PNG.toString('base64')}`, width: '40px' } }] },
      );
    });
    expect(await broken(zip)).toEqual([]);
    expect(body).toContain('<w:tbl>');
    expect(body).toContain('xmlns:wp=');
  });

  it('paragraful nou nu moștenește „justify” din stilul Normal', async () => {
    const styles = `<w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr></w:style></w:styles>`;
    const { body } = await save(await open(p('unu'), {}, '', NS, styles), (d) => {
      d.content!.push(newPara(null, 'nou'));
    });
    expect(body).toContain('<w:p><w:pPr><w:jc w:val="left"/></w:pPr>');
  });
});

describe('peticul .docx: rectificările de după audit', () => {
  const numbered = (t: string, level: number) => p(t, `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>`);
  const lvl = (i: number, fmt: string) => `<w:lvl w:ilvl="${i}"><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%1."/></w:lvl>`;
  const numbering = `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0">${lvl(0, 'bullet')}${lvl(1, 'decimal')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;

  it('listă scoasă când numerotarea vine din stil', async () => {
    const styles = `<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="LB"><w:name w:val="List Bullet"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Mine"><w:name w:val="Punctele mele"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:style></w:styles>`;
    for (const [style, expected] of [['LB', '<w:p><w:pPr></w:pPr>'], ['Mine', '<w:pStyle w:val="Mine"/><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="0" w:firstLine="0"/>']]) {
      const o = await open(p('punct', `<w:pStyle w:val="${style}"/>`), { 'word/numbering.xml': numbering }, '', NS, styles);
      const { body } = await save(o, (d) => {
        d.content = [paras(d)[0]];
      });
      expect(body).toContain(expected);
    }
  });

  it('element de nivel 2 trecut pe buline nu ia numerotarea care la nivelul lui are numere', async () => {
    const o = await open(numbered('sus', 0) + p('jos'), { 'word/numbering.xml': numbering });
    const { body, read } = await save(o, (d) => {
      const [list, plain] = d.content!;
      list.content![0].content!.push({ type: 'bulletList', content: [{ type: 'listItem', content: [plain] }] });
      d.content = [list];
    });
    const num = body.match(/>jos<|<w:numId w:val="(\d+)"\/><\/w:numPr>(?:(?!<\/w:p>).)*>jos</)![1];
    expect(num).not.toBe('1');
    expect(await read('word/numbering.xml')).toContain(`w:numId="${num}"`);
  });

  it('titlu făcut din paragraf: rămâne pe secvențe doar aspectul pe care îl arată editorul', async () => {
    const o = await open(`<w:p>${run('Capitol', '<w:color w:val="333333"/><w:sz w:val="22"/>')}</w:p>`);
    const { body } = await save(o, (d) => {
      const node = paras(d)[0];
      node.type = 'heading';
      node.attrs!.level = 2;
      node.content![0].marks = [{ type: 'textStyle', attrs: { color: '#333333' } }];
    });
    expect(body).toContain('<w:rPr><w:color w:val="333333"/></w:rPr>');
    expect(body).not.toContain('w:sz ');
  });

  it('cuvânt scris lângă un text cu sedile nu pare pierdut', async () => {
    const o = await open(p('producţia'));
    const { body } = await save(o, (d) => {
      paras(d)[0].content![0].text = 'Nouproducția';
    });
    expect(body).toContain('>Nouproducţia<');
  });

  it('tabel pus într-o celulă: celula se încheie cu paragraf', async () => {
    const o = await open(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>celulă</w:t></w:r></w:p></w:tc></w:tr></w:tbl>${p('jos')}`);
    const { zip } = await save(o, (d) => {
      d.content![0].content![0].content![0].content!.push({
        type: 'table',
        content: [{ type: 'tableRow', content: [{ type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: [newPara(null, 'în')] }] }],
      });
    });
    expect(await broken(zip)).toEqual([]);
  });

  it('titlu făcut dintr-o bucată de după Enter își pierde aspectul vechi', async () => {
    const o = await open(`<w:p>${run('unudoi', '<w:sz w:val="22"/>')}</w:p>`);
    const { body } = await save(o, (d) => {
      const first = paras(d)[0];
      const second = structuredClone(first);
      first.content![0].text = 'unu';
      second.content![0] = { type: 'text', text: 'doi' };
      second.type = 'heading';
      second.attrs!.level = 2;
      d.content = [first, second];
    });
    expect(texts(body)).toEqual(['unu', 'doi']);
    expect(body.slice(body.indexOf('Heading2'))).not.toContain('<w:sz ');
  });

  it('titlu: o secvență care începe cu spațiu își păstrează culoarea', async () => {
    const o = await open(`<w:p>${run('unu', '<w:color w:val="0000FF"/>')}${run(' doi', '<w:color w:val="0000FF"/><w:caps/>')}</w:p>`);
    const { body } = await save(o, (d) => {
      const node = paras(d)[0];
      node.type = 'heading';
      node.attrs!.level = 2;
    });
    expect(body).toMatch(/<w:caps\/><w:color w:val="0000FF"\/><\/w:rPr><w:t[^>]*> doi</);
  });

  it('text adăugat după un spațiu neformatat ia formatarea literei dinainte', async () => {
    const o = await open(`<w:p>${run('text', '<w:i w:val="0"/>')}${run(' ')}</w:p>`);
    const { body } = await save(o, (d) => {
      paras(d)[0].content = [{ type: 'text', text: 'text nou' }];
    });
    expect(body).toMatch(/<w:i w:val="0"\/><\/w:rPr><w:t[^>]*>nou</);
  });
});

describe('peticul .docx: obiecte copiate', () => {
  const chart = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="G"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId7"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const rels = '<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>';

  it('grafic lipit a doua oară: copia are partea ei și alt id de desen', async () => {
    const o = await open(`<w:p>${chart}</w:p>${p('jos')}`, { 'word/charts/chart1.xml': '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>' }, rels);
    const { body, zip } = await save(o, (d) => {
      d.content!.push(structuredClone(d.content![0]));
    });
    expect([...body.matchAll(/<c:chart [^>]*r:id="(\w+)"/g)].map((m) => m[1])).toEqual(['rId7', 'rIdPf1']);
    expect(new Set([...body.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1])).size).toBe(2);
    expect(zip.file('word/charts/chart2.xml')).not.toBeNull();
  });
});

/** Tabelul din editor cu schema și comenzile adevărate ale lui ProseMirror. */
const attr = (names: string[]) => Object.fromEntries(names.map((n) => [n, { default: null }]));
const schema = getSchema([
  TiptapNode.create({ name: 'doc', topNode: true, content: 'block+' }),
  TiptapNode.create({ name: 'paragraph', group: 'block', content: 'inline*', addAttributes: () => attr(['docxFrom', 'textAlign', 'docxPara']) }),
  TiptapNode.create({ name: 'text', group: 'inline' }), TiptapNode.create({ name: 'heading', group: 'block', content: 'inline*', addAttributes: () => attr(['docxFrom', 'textAlign', 'docxPara', 'level']) }), TiptapNode.create({ name: 'bulletList', group: 'block', content: 'listItem+' }), TiptapNode.create({ name: 'listItem', content: 'paragraph block*' }),
  Table,
  TableRow,
  TableCell,
  TableHeader, TiptapMark.create({ name: 'bold' }),
]);

/** Selectează celulele (rând, coloană) ale primului tabel și rulează comanda. */
function table(doc: Node, command: any, from: [number, number], to: [number, number] = from): void {
  const at = doc.content!.findIndex((n) => n.type === 'table');
  let state = EditorState.create({ doc: schema.nodeFromJSON(doc) });
  let start = 0;
  for (let i = 0; i < at; i++) start += state.doc.child(i).nodeSize;
  const node = state.doc.child(at);
  const map = TableMap.get(node);
  const pos = ([r, c]: [number, number]) => start + 1 + map.map[r * map.width + c];
  const selection =
    pos(from) === pos(to) && command !== mergeCells
      ? TextSelection.near(state.doc.resolve(pos(from) + 1))
      : CellSelection.create(state.doc, pos(from), pos(to));
  state = state.apply(state.tr.setSelection(selection));
  expect(command(state, (tr: any) => (state = state.apply(tr)))).toBe(true);
  doc.content = (state.doc.toJSON() as Node).content;
}

describe('peticul .docx: tabel cu altă formă, pe grila din fișier', () => {
  const W = 3000;
  const tc = (text: string, fill: string, extra = '', width = W) =>
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${extra}<w:shd w:val="clear" w:fill="${fill}"/></w:tcPr>${p(text, '<w:spacing w:after="0"/>', '<w:b/>')}</w:tc>`;
  const tblPr = '<w:tblPr><w:tblStyle w:val="Grila"/><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders><w:top w:val="double" w:sz="12" w:color="00FF00"/></w:tblBorders><w:tblLook w:val="04A0"/></w:tblPr>';
  const tblGrid = `<w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(3)}</w:tblGrid>`;
  const tr = (r: number, cells: string) => `<w:tr><w:trPr><w:trHeight w:val="${300 + r}"/></w:trPr>${cells}</w:tr>`;
  const plain = (r: number) => ['a', 'b', 'c'].map((c, i) => tc(`${c}${r}`, `${r}0000${i}`)).join('');
  const simple = `<w:tbl>${tblPr}${tblGrid}${tr(1, plain(1))}${tr(2, plain(2))}${tr(3, plain(3))}</w:tbl>`;

  async function run(tbl: string, edit: (doc: Node) => void) {
    const o = await open(tbl + p('jos'));
    const saved = await save(o, edit);
    expect(saved.result.status === 'patched' && saved.result.regenerated).toBe(0);
    expect(await broken(saved.zip)).toEqual([]);
    return { ...saved, o };
  }
  const grid = (body: string) => [...body.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
  const rowsIn = (body: string) => [...body.matchAll(/<w:tr>[\s\S]*?<\/w:tr>/g)].map((m) => m[0]);
  const cellsIn = (row: string) => [...row.matchAll(/<w:tc>[\s\S]*?<\/w:tc>/g)].map((m) => m[0]);

  it('coloană nouă la mijloc: gridCol în loc, celulele vechi neschimbate în afară de lățime, totalul nu crește', async () => {
    const { body } = await run(simple, (d) => table(d, addColumnAfter, [0, 0]));
    expect(body).toContain(tblPr.replace('w:w="9000"', 'w:w="9072"'));
    const widths = grid(body);
    expect(widths).toHaveLength(4);
    // 9000 încap pe foaie (11906 − 2 × 1417 = 9072); 12000 nu.
    expect(widths.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(9072);
    rowsIn(body).forEach((row, r) => {
      expect(row).toContain(`<w:trHeight w:val="${301 + r}"/>`);
      const cells = cellsIn(row);
      expect(cells).toHaveLength(4);
      expect(cells.map((c) => c.match(/w:fill="(\w+)"/)![1])).toEqual([`${r + 1}00000`, `${r + 1}00000`, `${r + 1}00001`, `${r + 1}00002`]);
      expect(cells[1]).toContain('<w:spacing w:after="0"/>');
      expect(cells[1]).not.toMatch(/<w:t[ >]/);
    });
  });

  it('coloană nouă înainte de prima și un cuvânt în ea ia formatarea vecinului', async () => {
    const { body } = await run(simple, (d) => {
      table(d, addColumnBefore, [0, 0]);
      const cellNode = d.content![0].content![0].content![0];
      cellNode.content![0].content = [{ type: 'text', text: 'nou' }];
    });
    expect(cellsIn(rowsIn(body)[0])[0]).toMatch(/<w:spacing w:after="0"\/><\/w:pPr><w:r>.*>nou</);
    expect(grid(body)).toHaveLength(4);
  });

  it('coloană ștearsă: celulele rămase sunt cele din fișier', async () => {
    const { body } = await run(simple, (d) => table(d, deleteColumn, [0, 1]));
    expect(grid(body)).toEqual([3000, 3000]);
    rowsIn(body).forEach((row, r) => {
      expect(row).toContain(tc(`a${r + 1}`, `${r + 1}00000`) + tc(`c${r + 1}`, `${r + 1}00002`));
    });
    expect(body).toContain('<w:tblW w:w="6000" w:type="dxa"/>');
  });

  it('unire pe orizontală, pe verticală și amândouă', async () => {
    const wide = await run(simple, (d) => table(d, mergeCells, [0, 0], [0, 1]));
    const first = cellsIn(rowsIn(wide.body)[0]);
    expect(first).toHaveLength(2);
    expect(first[0]).toContain('<w:tcW w:w="6000" w:type="dxa"/><w:gridSpan w:val="2"/><w:shd w:val="clear" w:fill="100000"/>');
    expect(texts(first[0])).toEqual(['a1', 'b1']);
    expect(wide.body).toContain(tr(2, plain(2)) + tr(3, plain(3)));

    const tall = await run(simple, (d) => table(d, mergeCells, [0, 0], [1, 0]));
    const rows = rowsIn(tall.body);
    expect(cellsIn(rows[0])[0]).toContain('<w:vMerge w:val="restart"/>');
    expect(cellsIn(rows[1])[0]).toContain('<w:vMerge/><w:shd w:val="clear" w:fill="100000"/>');
    expect(rows[1]).toContain(tc('b2', '200001') + tc('c2', '200002'));

    const both = await run(simple, (d) => table(d, mergeCells, [1, 1], [2, 2]));
    const merged = rowsIn(both.body);
    expect(cellsIn(merged[1])[1]).toMatch(/<w:gridSpan w:val="2"\/><w:vMerge w:val="restart"\/>/);
    expect(cellsIn(merged[2])[1]).toMatch(/<w:gridSpan w:val="2"\/><w:vMerge\/>/);
    expect(cellsIn(merged[2])).toHaveLength(2);
    expect(texts(cellsIn(merged[1])[1])).toEqual(['b2', 'c2', 'b3', 'c3']);
    expect(merged[0]).toBe(tr(1, plain(1)));
  });

  const spanned =
    `<w:tbl>${tblPr}${tblGrid}` +
    tr(1, tc('A', '111111', '<w:vMerge w:val="restart"/>') + tc('BC', '222222', '<w:gridSpan w:val="2"/>', 6000)) +
    tr(2, `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/><w:shd w:val="clear" w:fill="333333"/></w:tcPr><w:p/></w:tc>` + tc('e', '444444') + tc('f', '555555')) +
    tr(3, tc('g', '666666') + tc('h', '777777') + tc('i', '888888')) +
    '</w:tbl>';

  it('despărțirea celulelor unite își folosește celulele din continuare', async () => {
    const down = await run(spanned, (d) => table(d, splitCell, [0, 0]));
    expect(down.body).not.toContain('vMerge');
    expect(cellsIn(rowsIn(down.body)[1])[0]).toContain('w:fill="333333"');
    const across = await run(spanned, (d) => table(d, splitCell, [0, 1]));
    const first = cellsIn(rowsIn(across.body)[0]);
    expect(first).toHaveLength(3);
    expect(across.body).not.toContain('gridSpan');
    expect(first[1]).toContain('<w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:fill="222222"/>');
  });

  it('rând nou și rând șters într-un tabel cu celule unite pe verticală', async () => {
    const added = await run(spanned, (d) => table(d, addRowAfter, [1, 1]));
    expect(rowsIn(added.body)).toHaveLength(4);
    expect(added.body).toContain(spanned.slice(spanned.indexOf('<w:tr>'), spanned.lastIndexOf('<w:tr>')));
    expect(cellsIn(rowsIn(added.body)[2])).toHaveLength(3);
    const removed = await run(spanned, (d) => table(d, deleteRow, [1, 1]));
    expect(rowsIn(removed.body)).toHaveLength(2);
    expect(rowsIn(removed.body)[1]).toBe(tr(3, tc('g', '666666') + tc('h', '777777') + tc('i', '888888')));
    expect(texts(removed.body)).toEqual(['A', 'BC', 'g', 'h', 'i', 'jos']);
    // Primul rând al celulei unite pe verticală: unirea se scurtează, conținutul rămâne.
    const head = await run(spanned, (d) => table(d, deleteRow, [0, 1]));
    expect(rowsIn(head.body)).toHaveLength(2);
    expect(head.body).not.toContain('restart');
  });

  it('coloană nouă peste celule unite: se lărgesc, iar continuările au și ele celula nouă', async () => {
    const { body } = await run(spanned, (d) => table(d, addColumnAfter, [2, 0]));
    const rows = rowsIn(body);
    expect(grid(body)).toHaveLength(4);
    expect(cellsIn(rows[0])).toHaveLength(3);
    expect(cellsIn(rows[1])).toHaveLength(4);
    expect(cellsIn(rows[1])[0]).toContain('<w:vMerge/>');
    const inside = await run(spanned, (d) => table(d, addColumnAfter, [1, 1]));
    expect(cellsIn(rowsIn(inside.body)[0])[1]).toContain('<w:gridSpan w:val="3"/>');
  });

  it('semne de carte dintre celule, sdt pe celulă și pe rând, tblPrEx și tabel imbricat rămân', async () => {
    const mark = '<w:bookmarkStart w:id="5" w:name="intre"/><w:bookmarkEnd w:id="5"/>';
    const wrapped = `<w:sdt><w:sdtPr><w:tag w:val="c"/></w:sdtPr><w:sdtContent>${tc('s', 'AAAAAA')}</w:sdtContent></w:sdt>`;
    const nested = `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p('adânc')}</w:tc></w:tr></w:tbl>${p('după')}</w:tc>`;
    const row = `<w:sdt><w:sdtContent><w:tr><w:tblPrEx><w:tblBorders/></w:tblPrEx>${tc('x', 'BBBBBB')}${nested}${tc('z', 'CCCCCC')}</w:tr></w:sdtContent></w:sdt>`;
    const source = `<w:tbl>${tblPr}${tblGrid}<w:tr>${wrapped}${mark}${tc('t', 'DDDDDD')}${tc('u', 'EEEEEE')}</w:tr>${row}</w:tbl>`;
    const added = await run(source, (d) => table(d, addColumnAfter, [0, 0]));
    for (const part of [mark, '<w:tag w:val="c"/>', '<w:tblPrEx><w:tblBorders/></w:tblPrEx>', '<w:sdtContent><w:tr>']) {
      expect(added.body).toContain(part);
    }
    expect(added.body).toContain('>adânc<');
    const cut = await run(source, (d) => table(d, deleteColumn, [0, 0]));
    expect(cut.body).not.toContain('<w:tag w:val="c"/>');
    expect(cut.body).toContain(mark);
    expect(texts(cut.body).filter(Boolean)).toEqual(['t', 'u', 'adânc', 'după', 'z', 'jos']);
  });

  it('celula de completare pe care editorul o are de la deschidere nu ajunge în fișier', async () => {
    const short = `<w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>${tc('m', '123456')}${tc('n', '654321')}</w:tr>`;
    const o = await open(`<w:tbl>${tblPr}${tblGrid}${tr(1, plain(1))}${short}</w:tbl>${p('jos')}`);
    o.doc.content![0].content![1].content!.push({ type: 'tableCell', attrs: { colspan: 1, rowspan: 1, colwidth: null }, content: [newPara(null, '')] });
    const saved = await save(o, (d) => table(d, addColumnAfter, [0, 0]));
    expect(saved.result.status === 'patched' && saved.result.regenerated).toBe(0);
    const rows = rowsIn(saved.body);
    expect(cellsIn(rows[0])).toHaveLength(4);
    expect(cellsIn(rows[1])).toHaveLength(3);
    expect(rows[1]).toContain('<w:gridAfter w:val="1"/>');
  });

  it('celula goală nouă nu ia titlul, lista sau alinierea pe care editorul nu le arată', async () => {
    const styled = (t: string) => `<w:tc>${p(t, '<w:pStyle w:val="Titlu1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:jc w:val="center"/>')}</w:tc>`;
    const numbering = `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const o = await open(`<w:tbl>${tblPr}<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${styled('x')}</w:tr></w:tbl>${p('jos')}`, { 'word/numbering.xml': numbering });
    const { body } = await save(o, (d) => {
      table(d, addColumnAfter, [0, 0]);
    });
    const added = cellsIn(rowsIn(body)[0])[1];
    expect(added).not.toContain('Titlu1');
    expect(added).not.toContain('w:jc');
    expect(added).not.toContain('<w:numId w:val="1"/>');
  });

  it('gridBefore rămâne: rândul mai scurt nu primește celula de completare a editorului', async () => {
    const short = `<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>${tc('m', '123456')}${tc('n', '654321')}</w:tr>`;
    const { body } = await run(`<w:tbl>${tblPr}${tblGrid}${tr(1, plain(1))}${short}</w:tbl>`, (d) => {
      const rows = d.content![0].content!;
      // Editorul nu știe de gridBefore: completează la capăt la prima modificare.
      rows[1].content!.push({ type: 'tableCell', attrs: { colspan: 1, rowspan: 1, colwidth: null }, content: [newPara(null, '')] });
      table(d, addRowAfter, [0, 0]);
    });
    const rows = rowsIn(body);
    expect(rows).toHaveLength(3);
    expect(rows[2]).toContain('<w:gridBefore w:val="1"/>');
    expect(cellsIn(rows[2])).toHaveLength(2);
  });
});

describe('peticul .docx: paragrafe și tabele fără semn din elementele de listă', () => {
  const lvl = (i: number, fmt: string) =>
    `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%${i + 1}."/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
  const numbering = `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0">${lvl(0, 'decimal')}${lvl(1, 'lowerLetter')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const item = (t: string, level = 0) => p(t, `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>`);
  const under = (t: string, left = 720) => p(t, `<w:ind w:left="${left}"/>`);
  const cellTable = (ind: number, width = 4000) =>
    `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:tblInd w:w="${ind}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid><w:tr><w:tc>${p('celulă')}</w:tc></w:tr></w:tbl>`;
  const openList = (body: string) => open(body, { 'word/numbering.xml': numbering });
  /** Forma documentului: listele cu elementele lor, fiecare cu blocurile din el. */
  const shape = (node: Node): string =>
    node.type === 'paragraph' || node.type === 'heading'
      ? textOf(node)
      : node.type === 'listItem' || node.type === 'bulletList' || node.type === 'orderedList'
        ? `${node.type === 'listItem' ? 'li' : 'L'}(${node.content!.map(shape).join(' ')})`
        : node.type === 'table'
          ? 'tabel'
          : (node.content ?? []).map(shape).join(' ');

  const body =
    item('unu') + under('continuare') + under('și încă una') + cellTable(720) + item('doi') +
    item('a', 1) + under('sub a', 1440) + under('iar sub doi') + item('b', 1) + item('trei') + under('altă retragere', 900) +
    p('prima linie', '<w:ind w:left="720" w:firstLine="200"/>') + item('patru') + cellTable(300) + p('gata');

  it('intră în element la deschidere, listele de după rămân aceeași listă', async () => {
    const o = await openList(body);
    expect(shape(o.doc)).toBe(
      'L(li(unu continuare și încă una tabel) li(doi L(li(a sub a)) iar sub doi L(li(b))) li(trei)) altă retragere prima linie L(li(patru)) tabel gata',
    );
    // „patru” continuă numărătoarea după cele două paragrafe care nu intră.
    expect(o.doc.content!.filter((n) => n.type === 'orderedList')).toHaveLength(2);
    const { result } = await save(o, () => {});
    expect(result.status === 'patched' && result.data.equals(o.file)).toBe(true);
  });

  it('un cuvânt schimbat în continuare schimbă numai paragraful acela', async () => {
    const o = await openList(body);
    const saved = await save(o, (d) => replace(d, 'continuare', 'continuarea'));
    const original = await (await JSZip.loadAsync(o.file)).file('word/document.xml')!.async('string');
    expect(saved.body).toBe(original.replace('>continuare<', '>continuarea<'));
  });

  it('paragraful adus în element rămâne fără semn, la retragerea textului nivelului', async () => {
    const o = await openList(item('unu') + item('a', 1) + p('jos') + item('doi') + p('mutat', '<w:keepNext/>'));
    const saved = await save(o, (d) => {
      const all = paras(d);
      const list = d.content![0];
      const deep = list.content![0].content![1].content![0];
      // „jos” intră sub „a”, „mutat” sub „doi”.
      deep.content!.push(all.find((x) => textOf(x) === 'jos')!);
      d.content![2].content![0].content!.push(all.find((x) => textOf(x) === 'mutat')!);
      d.content = d.content!.filter((n) => n.type !== 'paragraph');
    });
    expect(saved.body).toContain(p('jos', '<w:ind w:left="1440" w:firstLine="0"/>'));
    expect(saved.body).toContain(p('mutat', '<w:keepNext/><w:ind w:left="720" w:firstLine="0"/>'));
    const again = await openList(saved.body.slice(saved.body.indexOf('<w:body>') + 8, saved.body.indexOf('<w:sectPr')));
    expect(shape(again.doc)).toContain('li(a jos)');
    expect(shape(again.doc)).toContain('li(doi mutat)');
  });

  it('Backspace: elementul lipit de cel dinainte își pierde numărul și ia retragerea textului', async () => {
    const o = await openList(item('unu') + item('doi') + item('trei'));
    const saved = await save(o, (d) => {
      const items = d.content![0].content!;
      items[0].content!.push(...items.splice(1, 1)[0].content!);
    });
    expect(saved.body).toContain(p('doi', '<w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="720" w:firstLine="0"/>'));
    expect(saved.body).toContain(item('unu'));
    expect(saved.body).toContain(item('trei'));
  });

  it('paragraf nou și tabel nou într-un element din fișier: fără număr, la retragerea textului', async () => {
    const o = await openList(item('unu') + item('a', 1));
    const saved = await save(o, (d) => {
      const deep = d.content![0].content![0].content![1].content![0];
      deep.content!.push(newPara(null, 'nou'), {
        type: 'table',
        content: [{ type: 'tableRow', content: [{ type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: [newPara(null, 'în')] }] }],
      });
    });
    expect(await broken(saved.zip)).toEqual([]);
    const added = saved.body.match(/<w:p>(?:(?!<\/w:p>).)*>nou<\/w:t>/)![0];
    expect(added).not.toContain('<w:numId w:val="1"/>');
    expect(added).toContain('w:left="1440"');
    expect(added).toContain('w:firstLine="0"');
    expect(saved.body).toContain('<w:tblInd w:w="1440" w:type="dxa"/>');
    const widths = [...saved.body.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    expect(1440 + widths.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(9072);
  });
});
