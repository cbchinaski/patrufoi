import JSZip from 'jszip';

/** Fonts whose code points are pictograms, not Unicode text; mammoth maps those itself. */
const PICTOGRAM_FONT = /^(symbol|wingdings( [23])?|webdings|zapf ?dingbats|mt extra|marlett|bookshelf symbol.*)$/i;

function readAttr(tag: string, name: string): string | undefined {
  return tag.match(new RegExp(`\\b${name}\\s*=\\s*["']([^"']*)["']`, 'i'))?.[1];
}

/**
 * Word can store an ordinary letter as `<w:sym w:font="Times New Roman" w:char="0103"/>` (ă).
 * mammoth drops those letters, so they are turned into plain `<w:t>` text first.
 */
export function replaceTextSymbols(xml: string): string {
  return xml.replace(/<w:sym\b[^>]*?(?:\/>|>\s*<\/w:sym>)/gi, (tag) => {
    const font = readAttr(tag, 'w:font')?.trim() ?? '';
    const hex = readAttr(tag, 'w:char') ?? '';
    const box = CHECKBOXES[font.toLowerCase()]?.[parseInt(hex, 16) & 0xff];
    if (box) return `<w:t xml:space="preserve">${box}</w:t>`;
    if (!font || PICTOGRAM_FONT.test(font) || !/^[0-9a-f]{1,6}$/i.test(hex)) return tag;
    let code = parseInt(hex, 16);
    if (code >= 0xf000 && code <= 0xf0ff) code -= 0xf000;
    const isSurrogate = code >= 0xd800 && code <= 0xdfff;
    const isPrivate = code >= 0xe000 && code <= 0xf8ff;
    if (code < 0x20 || code > 0x10ffff || isSurrogate || isPrivate) return tag;
    return `<w:t xml:space="preserve">&#${code};</w:t>`;
  });
}

/** Semnele din Wingdings care sunt căsuțe: editorul le arată și le păstrează ca ☐ / ☒ / ☑. */
const CHECKBOXES: Record<string, Record<number, string>> = {
  wingdings: { 0x6f: '☐', 0x71: '☐', 0x72: '☐', 0xa8: '☐', 0xfd: '☒', 0xfe: '☑' },
  'wingdings 2': { 0xa3: '☐', 0x52: '☑', 0x53: '☒', 0x54: '☒', 0x55: '☒' },
  // Cod fără semn în Symbol: Word îl arată ca pătrățel gol, folosit în formulare drept căsuță.
  symbol: { 0x94: '☐' },
};

/** Returns the same buffer when the document has nothing to replace. */
export async function normalizeDocxSymbols(buffer: Buffer): Promise<Buffer> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    let changed = false;
    for (const name of Object.keys(zip.files)) {
      if (!/^word\/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$/i.test(name)) continue;
      const xml = await zip.files[name].async('string');
      const next = replaceTextSymbols(xml);
      if (next !== xml) {
        zip.file(name, next);
        changed = true;
      }
    }
    return changed ? await zip.generateAsync({ type: 'nodebuffer' }) : buffer;
  } catch {
    return buffer;
  }
}
