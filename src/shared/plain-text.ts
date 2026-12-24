import type { ProseMirrorNode } from './types';

export function isPlainTextPath(filePath: string | null | undefined): boolean {
  return /\.txt$/i.test(filePath ?? '');
}

export function splitTextLines(text: string): string[] {
  return text.split(/\r\n|\n|\r/);
}

const HTML_ESCAPES: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '\u00a0': '&nbsp;' };

/** Un rând din fișier = un paragraf; rândul gol de la capăt păstrează sfârșitul de rând final. */
export function plainTextToHtml(text: string): string {
  return splitTextLines(text)
    .map((line) => `<p>${line.replace(/[&<>\u00a0]/g, (c) => HTML_ESCAPES[c])}</p>`)
    .join('');
}

function inlineText(node: ProseMirrorNode): string {
  if (node.type === 'text') return node.text ?? '';
  if (node.type === 'hardBreak') return '\n';
  return (node.content ?? []).map(inlineText).join('');
}

/** Textul documentului, cu `\n` între paragrafe. */
export function docToPlainText(doc: ProseMirrorNode | undefined): string {
  return (doc?.content ?? []).map(inlineText).join('\n');
}
