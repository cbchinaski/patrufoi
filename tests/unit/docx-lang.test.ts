import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { DocxSavePayload } from '../../src/shared/types';
import { exportDocToDocx } from '../../src/main/docx-io';

describe('docx export language (F-016)', () => {
  let folder = '';
  let stylesXml = '';
  let documentXml = '';

  beforeAll(async () => {
    folder = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-docxlang-'));

    const payload: DocxSavePayload = {
      doc: {
        type: 'doc',
        content: [
          {
            type: 'heading',
            attrs: { level: 1 },
            content: [{ type: 'text', text: 'Peștii din Dunăre' }],
          },
          {
            type: 'paragraph',
            content: [{ type: 'text', text: 'Știuca și șalăul trăiesc în râuri.' }],
          },
        ],
      } as DocxSavePayload['doc'],
    };

    const filePath = path.join(folder, 'limba.docx');
    await exportDocToDocx(filePath, payload);

    const buffer = await fs.readFile(filePath);
    const zip = await JSZip.loadAsync(buffer);
    stylesXml = (await zip.file('word/styles.xml')!.async('string')) ?? '';
    documentXml = (await zip.file('word/document.xml')!.async('string')) ?? '';
  });

  afterAll(async () => {
    if (folder) {
      await fs.rm(folder, { recursive: true, force: true });
    }
  });

  it('D1 keeps the Romanian texts in the document XML', () => {
    expect(documentXml).toContain('Peștii din Dunăre');
    expect(documentXml).toContain('Știuca și șalăul trăiesc în râuri.');
  });

  it('D2 sets the default document language to ro-RO', () => {
    const docDefaults = stylesXml.match(/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/);
    expect(docDefaults).not.toBeNull();
    expect(docDefaults![0]).toContain('<w:lang w:val="ro-RO"/>');
  });

  it('D3 leaves no English language tags behind', () => {
    expect(stylesXml).not.toContain('w:val="en-US"');
    expect(documentXml).not.toContain('w:val="en-US"');
  });

  it('D4 keeps the built-in paragraph styles', () => {
    expect(stylesXml).toContain('w:styleId="Caption"');
    expect(stylesXml).toContain('w:styleId="Code"');
  });
});
