import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { markComments, wrapComments } from '../../src/main/docx-comments';
import { buildDocxBuffer, importDocxToHtml, readDocxComments } from '../../src/main/docx-io';
import { patchDocx } from '../../src/main/docx-patch';

const TAG = 'abcd1234';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const comment = (id: number, author: string, paraId: string, text: string) =>
  `<w:comment w:id="${id}" w:author="${author}" w:date="2026-03-05T14:07:00Z" w:initials="A"><w:p w14:paraId="${paraId}">${run(text)}</w:p></w:comment>`;

const BODY =
  `<w:p>${run('inainte ')}${start(0)}${run('text comentat')}${end(0)}${run(' dupa')}</w:p>` +
  `<w:p>${run('fara interval aici')}<w:r><w:commentReference w:id="2"/></w:r></w:p>` +
  `<w:p>${run('alt paragraf')}</w:p>`;
const COMMENTS = `<w:comments ${W}>${comment(2, 'Dan', '00000003', 'al doilea')}${comment(0, 'Ana &lt;b&gt;', '00000001', 'primul &amp; cu semne')}${comment(1, 'Ion', '00000002', 'raspuns')}</w:comments>`;
const EXTENDED = `<w15:commentsEx ${W}><w15:commentEx w15:paraId="00000001" w15:done="1"/><w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="0"/><w15:commentEx w15:paraId="00000003" w15:done="0"/></w15:commentsEx>`;

let dir = '';
let file = '';
let bytes: Buffer;
beforeAll(async () => {
  dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-comments-'));
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>');
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document ${W}><w:body>${BODY}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`);
  zip.file('word/comments.xml', COMMENTS);
  zip.file('word/commentsExtended.xml', EXTENDED);
  zip.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
  for (const name of Object.keys(zip.files)) if (zip.files[name].dir) delete zip.files[name];
  bytes = await zip.generateAsync({ type: 'nodebuffer' });
  file = path.join(dir, 'c.docx');
  await fs.writeFile(file, bytes);
});
afterAll(async () => {
  await fs.rm(dir, { recursive: true, force: true });
});

/** Paragrafele din HTML ca JSON de editor, cu marcajul de comentariu ca în `CommentMark`. */
function toDoc(html: string) {
  const content = [...html.matchAll(/<p\b([^>]*)>([\s\S]*?)<\/p>/g)].map(([, attrs, inner]) => {
    const kids: { type: string; text: string; marks?: unknown[] }[] = [];
    let id: string | undefined;
    for (const [token] of inner.matchAll(/<[^>]+>|[^<]+/g)) {
      if (token.startsWith('<span data-pf-comment')) id = token.match(/="(\d+)"/)![1];
      else if (token === '</span>') id = undefined;
      else if (!token.startsWith('<')) kids.push({ type: 'text', text: token, ...(id ? { marks: [{ type: 'docxComment', attrs: { id } }] } : {}) });
    }
    return { type: 'paragraph', attrs: { docxFrom: attrs.match(/data-pf-from="([^"]*)"/)?.[1] ?? null }, content: kids };
  });
  return { type: 'doc', content };
}

async function save(edit: (doc: ReturnType<typeof toDoc>) => void) {
  const { html, pageSettings } = await importDocxToHtml(file, TAG);
  const base = toDoc(html);
  const current = structuredClone(base);
  edit(current);
  const result = await patchDocx({
    original: bytes,
    base: base as never,
    current: current as never,
    tag: TAG,
    baseSettings: pageSettings,
    settings: pageSettings as never,
    generate: (content, s) => buildDocxBuffer({ ...s, doc: { type: 'doc', content } } as never),
  });
  if (result.status !== 'patched') throw new Error(result.reason);
  const zip = await JSZip.loadAsync(result.data);
  return { data: result.data, body: await zip.file('word/document.xml')!.async('string'), comments: await zip.file('word/comments.xml')!.async('string') };
}

describe('comentarii .docx', () => {
  it('citește autorul, data, textul, răspunsurile și „rezolvat”, în ordinea documentului', async () => {
    const list = await readDocxComments(file);
    expect(list.map((c) => [c.id, c.author, c.text, c.done, c.anchored])).toEqual([
      ['0', 'Ana <b>', 'primul & cu semne', true, true],
      ['2', 'Dan', 'al doilea', false, true],
    ]);
    expect(list[0].date).toBe('2026-03-05T14:07:00Z');
    expect(list[0].replies).toEqual([{ author: 'Ion', date: '2026-03-05T14:07:00Z', text: 'raspuns' }]);
  });

  it('marchează textul din interval, iar fără interval cuvântul de lângă trimitere', async () => {
    const { html } = await importDocxToHtml(file, TAG);
    expect(html).toContain('<span data-pf-comment="0">text comentat</span>');
    expect(html).toContain('<span data-pf-comment="2">aici</span>');
    expect(html).not.toMatch(/\uE001/);
    // Fără original comentariile nu se păstrează, deci nu se marchează.
    expect((await importDocxToHtml(file)).html).not.toContain('data-pf-comment');
  });

  it('intervalele peste mai multe paragrafe și formatări rămân HTML corect', () => {
    const xml = `<w:p>${start(5)}${run('un')}</w:p><w:p>${run('doi')}${end(5)}</w:p>`;
    expect(markComments(xml, ['5']).xml).toContain('\uE001S5\uE001un');
    expect(wrapComments('<p>\uE001S5\uE001<strong>un</strong></p><p>doi\uE001E5\uE001 rest</p>')).toBe(
      '<p><strong><span data-pf-comment="5">un</span></strong></p><p><span data-pf-comment="5">doi</span> rest</p>',
    );
  });

  it('salvat fără editare: fișier identic octet cu octet', async () => {
    const saved = await save(() => {});
    expect(saved.data.equals(bytes)).toBe(true);
  });

  it('un cuvânt schimbat în paragraful comentat: se schimbă doar el, comentariul rămâne', async () => {
    const saved = await save((d) => {
      const last = d.content[0].content.at(-1)!;
      last.text = last.text.replace('dupa', 'apoi');
    });
    expect(saved.body).toContain(`${start(0)}${run('text comentat')}${end(0)}`);
    expect(saved.body).toContain(run('alt paragraf'));
    expect(saved.body).toContain('apoi');
    expect(saved.body).not.toContain('dupa');
    expect(saved.comments).toBe(COMMENTS);
  });
});
