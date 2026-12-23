import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { importDocxToHtml } from '../../src/main/docx-io';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const MARK = '<w:rPr><w:color w:val="FF0000"/><w:sz w:val="40"/><w:highlight w:val="yellow"/></w:rPr>';

async function docx(body: string, styles = ''): Promise<Buffer> {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${body}</w:body></w:document>`);
  zip.file('word/styles.xml', `<w:styles ${NS}>${styles}</w:styles>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function importedHtml(buffer: Buffer): Promise<string> {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-mark-'));
  try {
    const file = path.join(dir, 'a.docx');
    await fs.writeFile(file, buffer);
    return (await importDocxToHtml(file)).html;
  } finally {
    await fs.rm(dir, { recursive: true, force: true });
  }
}

describe('paragraph mark formatting (w:pPr/w:rPr) is not applied to text', () => {
  it('M1: paragraph-mark color, size and highlight do not leak onto plain text', async () => {
    const body = `<w:p><w:pPr>${MARK}</w:pPr><w:r><w:t>Text simplu</w:t></w:r></w:p>`;
    const buffer = await docx(body);

    const result = await importedHtml(buffer);

    expect(result).toBe('<p>Text simplu</p>');
  });

  it('M2: run-level colors are kept while the paragraph mark stays ignored', async () => {
    const body =
      `<w:p><w:pPr>${MARK}</w:pPr>` +
      `<w:r><w:t xml:space="preserve">Unu </w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="0000FF"/></w:rPr><w:t>doi</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve"> trei</w:t></w:r>` +
      `</w:p>`;
    const buffer = await docx(body);

    const result = await importedHtml(buffer);

    expect(result).toBe(
      '<p>Unu <span style="color: #0000ff">doi</span> <span style="color: #ff0000">trei</span></p>',
    );
  });

  it('M3: paragraph style still applies when the paragraph mark is formatted', async () => {
    const styles =
      '<w:style w:type="paragraph" w:styleId="Verde">' +
      '<w:rPr><w:color w:val="00AA00"/><w:sz w:val="28"/></w:rPr>' +
      '</w:style>';
    const body =
      `<w:p><w:pPr><w:pStyle w:val="Verde"/>${MARK}</w:pPr>` +
      `<w:r><w:t>Din stil</w:t></w:r></w:p>`;
    const buffer = await docx(body, styles);

    const result = await importedHtml(buffer);

    expect(result).toBe('<p><span style="font-size: 14pt; color: #00aa00">Din stil</span></p>');
  });
});
