import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck } from '../../src/shared/types';
import { exportSlidesToPptx } from '../../src/main/pptx-io';

describe('pptx export language (F-016)', () => {
  let folder = '';
  let slideXml = '';

  beforeAll(async () => {
    folder = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-lang-'));
    const deck: SlideDeck = {
      title: 'Limba.pptx',
      themeId: 'classic-blue',
      slides: [
        {
          id: 'slide-1',
          layout: 'title-body',
          boxes: [
            {
              id: 't1',
              kind: 'text',
              role: 'title',
              x: 80,
              y: 40,
              w: 1000,
              h: 120,
              html: '<p>Peștii din Dunăre</p>',
            },
            {
              id: 't2',
              kind: 'text',
              role: 'body',
              x: 80,
              y: 200,
              w: 1000,
              h: 300,
              html: '<p>Știuca și <strong>șalăul</strong></p><p>Crapul</p>',
            },
            {
              id: 's1',
              kind: 'shape',
              shape: 'rect',
              x: 100,
              y: 520,
              w: 300,
              h: 120,
              strokeColor: '#0b57d0',
              fillColor: 'none',
              strokeWidth: 3,
              text: 'Țânțar',
            },
          ],
        },
      ],
    };

    const filePath = path.join(folder, 'limba.pptx');
    await exportSlidesToPptx(filePath, deck);
    const buffer = await fs.readFile(filePath);
    const zip = await JSZip.loadAsync(buffer);
    slideXml = (await zip.file('ppt/slides/slide1.xml')!.async('string')) ?? '';
  });

  afterAll(async () => {
    if (folder) {
      await fs.rm(folder, { recursive: true, force: true });
    }
  });

  it('L1 keeps the Romanian texts in the slide XML', () => {
    expect(slideXml).toContain('Peștii din Dunăre');
    expect(slideXml).toContain('Știuca și ');
    expect(slideXml).toContain('șalăul');
    expect(slideXml).toContain('Crapul');
    expect(slideXml).toContain('Țânțar');
  });

  it('L2 marks every run with lang="ro-RO"', () => {
    const rPrTags = slideXml.match(/<a:rPr\b[^>]*>/g) ?? [];
    expect(rPrTags.length).toBeGreaterThanOrEqual(5);
    for (const tag of rPrTags) {
      expect(tag).toContain('lang="ro-RO"');
    }
  });

  it('L3 leaves no English run properties behind', () => {
    expect(slideXml).not.toContain('<a:rPr lang="en-US"');
  });
});
