import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  exportDocToDocx,
  extractDocxImageWidthsFromXml,
  importDocxToHtml,
} from '../../src/main/docx-io';

const PNG_10PX =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAYAAACNMs+9AAAAFUlEQVR42mP8z8BQz0AEYBxVSF+FABJADveWkH6oAAAAAElFTkSuQmCC';

describe('docx-io: lists and image width survive export -> reopen (V093.9 / F-004)', () => {
  it('preserves bullet lists, numbered lists, and resized image width when reopening a PatruFoi .docx', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-docx-f004-'));
    try {
      const filePath = path.join(dir, 'liste-si-poza.docx');
      await exportDocToDocx(filePath, {
        doc: {
          type: 'doc',
          content: [
            {
              type: 'bulletList',
              content: [
                { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Punct unu' }] }] },
                { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Punct doi' }] }] },
              ],
            },
            {
              type: 'orderedList',
              content: [
                { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Pasul unu' }] }] },
                { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Pasul doi' }] }] },
              ],
            },
            {
              type: 'image',
              attrs: {
                src: PNG_10PX,
                width: '150px',
              },
            },
          ],
        },
      });

      const imported = await importDocxToHtml(filePath);
      expect(imported.html).toContain('<ul>');
      expect(imported.html).toContain('<li>Punct unu</li>');
      expect(imported.html).toContain('<li>Punct doi</li>');
      expect(imported.html).toContain('<ol>');
      expect(imported.html).toContain('<li>Pasul unu</li>');
      expect(imported.html).toContain('<li>Pasul doi</li>');

      const widthMatch = imported.html.match(/<img[^>]*\bwidth="(\d+)px"/i);
      expect(widthMatch, `Expected img with width="...px" in ${imported.html}`).not.toBeNull();
      const importedWidth = Number(widthMatch![1]);
      expect(Math.abs(importedWidth - 150)).toBeLessThanOrEqual(2);
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });

  it('ignores mc:Choice shapes before images so image widths stay aligned (W3-R1)', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-docx-w3r1-'));
    try {
      const filePath = path.join(dir, 'forma-si-doua-poze.docx');
      await exportDocToDocx(filePath, {
        doc: {
          type: 'doc',
          content: [
            { type: 'image', attrs: { src: PNG_10PX, width: '100px' } },
            { type: 'image', attrs: { src: PNG_10PX, width: '300px' } },
          ],
        },
      });

      // Inject a Word-style shape in mc:AlternateContent (with w:drawing in mc:Choice and plain v:rect in mc:Fallback)
      // before the two real images.
      const zip = await JSZip.loadAsync(await fs.readFile(filePath));
      const docXml = await zip.file('word/document.xml')!.async('string');
      const shapeBlock =
        '<w:p><w:r><mc:AlternateContent>' +
        '<mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1019175" cy="500000"/>' +
        '<a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>' +
        '<mc:Fallback><w:pict><v:rect style="width:80pt;height:40pt"/></w:pict></mc:Fallback>' +
        '</mc:AlternateContent></w:r></w:p>';
      const patchedXml = docXml.replace('<w:body>', `<w:body>${shapeBlock}`);
      zip.file('word/document.xml', patchedXml);
      await fs.writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }));

      const imported = await importDocxToHtml(filePath);
      const widths = [...imported.html.matchAll(/<img[^>]*\bwidth="(\d+)px"/gi)].map((m) => Number(m[1]));
      expect(widths).toHaveLength(2);
      expect(Math.abs(widths[0] - 100)).toBeLessThanOrEqual(2);
      expect(Math.abs(widths[1] - 300)).toBeLessThanOrEqual(2);
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });

  it('extractDocxImageWidthsFromXml skips mc:Choice and non-blip drawings, and reads v:imagedata widths in pt', () => {
    const xml =
      '<w:document><w:body>' +
      '<mc:AlternateContent>' +
      '<mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1019175" cy="500000"/>' +
      '<a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdChoice"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>' +
      '<mc:Fallback><w:pict><v:rect style="width:80pt;height:40pt"/></w:pict></mc:Fallback>' +
      '</mc:AlternateContent>' +
      '<w:drawing><wp:inline><wp:extent cx="2000000" cy="500000"/><a:graphic><a:graphicData><c:chart/></a:graphicData></a:graphic></wp:inline></w:drawing>' +
      '<w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic></wp:inline></w:drawing>' +
      '<w:pict><v:shape style="width:150pt;height:75pt"><v:imagedata r:id="rId2"/></v:shape></w:pict>' +
      '<w:drawing><wp:inline><wp:extent cx="2857500" cy="952500"/><pic:pic><pic:blipFill><a:blip r:link="rId3"/></pic:blipFill></pic:pic></wp:inline></w:drawing>' +
      '</w:body></w:document>';

    expect(extractDocxImageWidthsFromXml(xml)).toEqual([100, 200, 300]);
  });

  it('extractDocxImageWidthsFromXml handles w:object OLE previews and v:group with multiple v:shape images (W3-R1b)', () => {
    const twoPhotos =
      '<w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>' +
      '<w:drawing><wp:inline><wp:extent cx="2857500" cy="952500"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId2"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';

    // Case 1: w:object with 30pt v:imagedata before two photos -> [40, 100, 300]
    const oleXml =
      '<w:document><w:body>' +
      '<w:object><v:shape style="width:30pt;height:20pt"><v:imagedata r:id="rIdOle"/></v:shape></w:object>' +
      twoPhotos +
      '</w:body></w:document>';
    expect(extractDocxImageWidthsFromXml(oleXml)).toEqual([40, 100, 300]);

    // Case 2: w:pict with v:group (300pt) containing two v:shape (30pt, 60pt) before two photos -> [40, 80, 100, 300]
    const groupXml =
      '<w:document><w:body>' +
      '<w:pict><v:group style="width:300pt;height:150pt">' +
      '<v:shape style="width:30pt;height:20pt"><v:imagedata r:id="rIdG1"/></v:shape>' +
      '<v:shape style="width:60pt;height:40pt"><v:imagedata r:id="rIdG2"/></v:shape>' +
      '</v:group></w:pict>' +
      twoPhotos +
      '</w:body></w:document>';
    expect(extractDocxImageWidthsFromXml(groupXml)).toEqual([40, 80, 100, 300]);
  });
});
