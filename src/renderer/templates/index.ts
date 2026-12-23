import type { ProseMirrorNode } from '@shared/types';
import referat from './referat.json';
import proiect from './proiect.json';
import fisaDeLucru from './fisa-de-lucru.json';
import scrisoare from './scrisoare.json';
import cvSimplu from './cv-simplu.json';

export interface TemplateField {
  key: string;
  label: string;
  placeholder: string;
  defaultValue: string;
  /** Ce rămâne în document când câmpul nu e completat (puncte de completat de mână). */
  blank?: string;
}

export interface DocumentTemplate {
  id: string;
  title: string;
  description: string;
  suggestedFileName: string;
  fields: TemplateField[];
  doc: ProseMirrorNode;
}

export const DOCUMENT_TEMPLATES: DocumentTemplate[] = [
  referat as DocumentTemplate,
  proiect as DocumentTemplate,
  fisaDeLucru as DocumentTemplate,
  scrisoare as DocumentTemplate,
  cvSimplu as DocumentTemplate,
];

function collectPlaceholderKeys(node: ProseMirrorNode, keys: Set<string>): void {
  if (typeof node.text === 'string') {
    for (const m of node.text.matchAll(/\{\{(\w+)\}\}/g)) {
      if (m[1]) keys.add(m[1]);
    }
  }
  if (Array.isArray(node.content)) {
    for (const child of node.content) {
      collectPlaceholderKeys(child, keys);
    }
  }
}

function replacePlaceholders(
  node: ProseMirrorNode,
  values: Record<string, string>,
): ProseMirrorNode | null {
  if (node.type === 'paragraph' || node.type === 'heading' || node.type === 'listItem') {
    const keys = new Set<string>();
    collectPlaceholderKeys(node, keys);
    if (keys.size > 0) {
      const anyFilled = Array.from(keys).some((k) => Boolean(values[k]));
      if (!anyFilled) {
        return null;
      }
    }
  }

  const nextText =
    typeof node.text === 'string'
      ? node.text.replace(/\{\{(\w+)\}\}/g, (_match, key: string) => values[key] ?? '')
      : undefined;

  if (nextText !== undefined && nextText === '' && node.type === 'text') {
    return null;
  }

  if (Array.isArray(node.content)) {
    const nextContent = node.content
      .map((child) => replacePlaceholders(child, values))
      .filter((child): child is ProseMirrorNode => child !== null);
    if ((node.type === 'bulletList' || node.type === 'orderedList') && nextContent.length === 0) {
      return null;
    }
    return {
      ...node,
      content: nextContent,
    };
  }

  return {
    ...node,
    ...(nextText !== undefined ? { text: nextText } : {}),
  };
}

export function buildTemplateDocument(
  template: DocumentTemplate,
  rawValues: Record<string, string>,
): { fileName: string; content: ProseMirrorNode } {
  const values: Record<string, string> = {};
  for (const field of template.fields) {
    values[field.key] = (rawValues[field.key] ?? '').trim() || (field.blank ?? '');
  }
  const built = replacePlaceholders(template.doc, values) ?? { type: 'doc', content: [{ type: 'paragraph' }] };
  return {
    fileName: template.suggestedFileName,
    content: built,
  };
}
