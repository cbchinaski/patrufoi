import type { ProseMirrorNode } from './types';

const ILLEGAL_FILENAME_CHARS = /[<>:"/\\|?*\x00-\x1f]+/g;

const KNOWN_DOC_EXTS = new Set([
  '.docx',
  '.doc',
  '.md',
  '.markdown',
  '.txt',
  '.rtf',
  '.odt',
  '.pdf',
  '.xlsx',
  '.xls',
  '.csv',
  '.pptx',
  '.ppt',
]);

const DEFAULT_TITLES = new Set([
  '',
  'document',
  'document fără titlu',
  'document fara titlu',
  'tabel',
  'tabel fără titlu',
  'tabel fara titlu',
  'tabel nou',
  'prezentare',
  'prezentare fără titlu',
  'prezentare fara titlu',
  'prezentare nouă',
  'prezentare noua',
]);

export function sanitizeFileName(raw: string, maxLen = 60): string {
  const cleaned = raw
    .replace(ILLEGAL_FILENAME_CHARS, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[.\s]+|[.\s]+$/g, '');
  if (!cleaned) return '';
  if (cleaned.length <= maxLen) return cleaned;
  return cleaned.slice(0, maxLen).trim().replace(/[.]+$/g, '').trim();
}

export function stripKnownExtension(name: string): string {
  const match = name.match(/(\.[^.\\/]+)$/);
  if (match && KNOWN_DOC_EXTS.has(match[1].toLowerCase())) {
    return name.slice(0, -match[1].length);
  }
  return name;
}

function collectNodeText(node: ProseMirrorNode): string {
  if (node.type === 'text') return node.text ?? '';
  if (!node.content) return '';
  return node.content.map(collectNodeText).join('');
}

export function extractFirstHeading1(doc?: ProseMirrorNode): string | null {
  if (!doc) return null;
  const walk = (node: ProseMirrorNode): string | null => {
    if (node.type === 'heading' && Number(node.attrs?.level) === 1) {
      const text = sanitizeFileName(collectNodeText(node));
      if (text) return text;
    }
    if (node.content) {
      for (const child of node.content) {
        const found = walk(child);
        if (found) return found;
      }
    }
    return null;
  };
  return walk(doc);
}

/**
 * Un titlu scris numai cu majuscule („REFERAT”) devine „Referat”: totul cu litere mici, apoi prima literă mare.
 * Se aplică doar dacă textul are cel puțin 4 litere și nicio literă mică; altfel textul rămâne neschimbat
 * (titluri normale, acronime scurte ca „CV”, numere).
 */
export function softenAllCapsTitle(text: string): string {
  const letters = text.match(/\p{L}/gu) ?? [];
  if (letters.length < 4) return text;
  if (text !== text.toLocaleUpperCase('ro-RO')) return text;
  const lower = text.toLocaleLowerCase('ro-RO');
  return lower.replace(/\p{L}/u, (c) => c.toLocaleUpperCase('ro-RO'));
}

export function suggestDocsFileName(
  doc?: ProseMirrorNode,
  ext: '.docx' | '.md' | '.pdf' = '.docx',
): string {
  const h1 = extractFirstHeading1(doc);
  return `${h1 ? softenAllCapsTitle(h1) : 'Document fără titlu'}${ext}`;
}

export function suggestSheetFileName(
  title?: string,
  ext: '.xlsx' | '.csv' = '.xlsx',
): string {
  const base = sanitizeFileName(stripKnownExtension(title ?? ''));
  if (!base || DEFAULT_TITLES.has(base.toLowerCase())) {
    return `Tabel fără titlu${ext}`;
  }
  return `${base}${ext}`;
}

export function suggestSlidesFileName(
  title?: string,
  ext: '.pptx' | '.pdf' = '.pptx',
): string {
  const base = sanitizeFileName(stripKnownExtension(title ?? ''));
  if (!base || DEFAULT_TITLES.has(base.toLowerCase())) {
    return `Prezentare fără titlu${ext}`;
  }
  return `${base}${ext}`;
}

export function ensureExtension(
  filePath: string,
  expectedExt: string,
  allowedExts?: string[],
): string {
  const normExpected = expectedExt.startsWith('.')
    ? expectedExt.toLowerCase()
    : `.${expectedExt.toLowerCase()}`;
  const allowed = new Set(
    (allowedExts ?? [normExpected]).map((e) =>
      e.startsWith('.') ? e.toLowerCase() : `.${e.toLowerCase()}`,
    ),
  );

  const match = filePath.match(/(\.[^.\\/]+)$/);
  if (!match) {
    return `${filePath}${normExpected}`;
  }
  const currentExt = match[1].toLowerCase();
  if (allowed.has(currentExt)) {
    return filePath;
  }
  if (KNOWN_DOC_EXTS.has(currentExt)) {
    return `${filePath.slice(0, -match[1].length)}${normExpected}`;
  }
  return `${filePath}${normExpected}`;
}
