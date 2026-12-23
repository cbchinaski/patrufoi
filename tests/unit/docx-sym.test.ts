import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { importDocxToHtml } from '../../src/main/docx-io';
import { replaceTextSymbols } from '../../src/main/docx-sym';

const sym = (font: string, char: string) => `<w:sym w:font="${font}" w:char="${char}"/>`;

describe('docx-sym: letters stored as w:sym survive the import (V094 A6)', () => {
  it('turns ordinary fonts into text and leaves pictogram fonts to mammoth', () => {
    expect(replaceTextSymbols(sym('Times New Roman', '0103'))).toBe('<w:t xml:space="preserve">&#259;</w:t>');
    expect(replaceTextSymbols(sym('Calibri', 'F041'))).toBe('<w:t xml:space="preserve">&#65;</w:t>');
    for (const tag of [
      sym('Wingdings', 'F0FC'),
      sym('Symbol', '0061'),
      sym('Webdings', 'F061'),
      sym('Arial', 'E123'),
      sym('Arial', 'D800'),
      sym('Arial', 'zz'),
      '<w:sym w:char="0103"/>',
    ]) {
      expect(replaceTextSymbols(tag)).toBe(tag);
    }
  });

  it('imports the whole Romanian sentence, with its colours, and without warnings', async () => {
    const run = (inner: string) => `<w:r><w:rPr><w:color w:val="0000FF"/></w:rPr>${inner}</w:r>`;
    const letter = (hex: string) => run(sym('Times New Roman', hex));
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    );
    zip.file(
      '_rels/.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    );
    zip.file(
      'word/document.xml',
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${run('<w:t>facturat</w:t>')}${letter('0103')}${run('<w:t xml:space="preserve"> </w:t>')}${letter('015F')}${run('<w:t xml:space="preserve">i expediat</w:t>')}${letter('0103')}</w:p></w:body></w:document>`,
    );
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-docx-sym-'));
    try {
      const file = path.join(dir, 'simboluri.docx');
      await fs.writeFile(file, await zip.generateAsync({ type: 'nodebuffer' }));
      const { html, warnings } = await importDocxToHtml(file);
      expect(html).toBe('<p><span style="color: #0000ff">facturată și expediată</span></p>');
      expect(warnings).toEqual([]);
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });
});
