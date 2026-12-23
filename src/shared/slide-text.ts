const NAMED_ENTITIES: Record<string, string> = {
  nbsp: '\u00a0',
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  ensp: '\u2002',
  emsp: '\u2003',
  thinsp: '\u2009',
  zwnj: '\u200c',
  zwj: '\u200d',
};

function decodeHtmlEntities(text: string): string {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (full, entity: string) => {
    if (entity.startsWith('#x') || entity.startsWith('#X')) {
      const code = Number.parseInt(entity.slice(2), 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : full;
    }
    if (entity.startsWith('#')) {
      const code = Number.parseInt(entity.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : full;
    }
    return NAMED_ENTITIES[entity.toLowerCase()] ?? full;
  });
}

/**
 * HTML-ul afișat în afara editorului: browserul nu desenează rândul de după ultimul <br> al unui paragraf.
 */
export function slideHtmlForDisplay(html: string): string {
  return html.replace(/<br\s*\/?>(?=(?:<\/(?:strong|em|u|span)>)*<\/(?:p|h[1-6])>)/g, '<br>\u200b');
}

/**
 * Cea mai mică mărime de font a casetei, dacă tot textul are mărime proprie. Caseta o ia ca mărime de bază,
 * ca rândurile cu text mic să nu fie ținute la înălțimea fontului implicit.
 */
export function smallestExplicitFontPx(html: string): number | undefined {
  const sizes: (number | undefined)[] = [];
  let smallest: number | undefined;
  for (const [token] of html.matchAll(/<[^>]*>|[^<]+/g)) {
    if (/^<span\b/i.test(token)) {
      const px = Number(token.match(/font-size:\s*([\d.]+)px/i)?.[1]);
      sizes.push(px > 0 ? px : sizes[sizes.length - 1]);
    } else if (/^<\/span/i.test(token)) {
      sizes.pop();
    } else if (!token.startsWith('<') && token.trim()) {
      const px = sizes[sizes.length - 1];
      if (px === undefined) return undefined;
      smallest = Math.min(smallest ?? px, px);
    }
  }
  return smallest;
}

export function isSlideTextEmpty(html: string): boolean {
  if (!html) return true;
  if (/<img\b/i.test(html)) return false;
  const withoutTags = html.replace(/<[^>]*>/g, '');
  const decoded = decodeHtmlEntities(withoutTags);
  const cleaned = decoded.replace(/[\u00a0\u200b\ufeff]/g, ' ').trim();
  return cleaned === '';
}
