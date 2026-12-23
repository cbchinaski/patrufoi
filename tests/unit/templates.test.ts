import { describe, expect, it } from 'vitest';
import { DOCUMENT_TEMPLATES, buildTemplateDocument } from '../../src/renderer/templates';
import type { ProseMirrorNode } from '../../src/shared/types';

function flattenText(node: ProseMirrorNode): string {
  let out = node.text ?? '';
  if (Array.isArray(node.content)) {
    for (const c of node.content) out += '\n' + flattenText(c);
  }
  return out;
}

describe('document templates (V09.8)', () => {
  it('keeps the label and a dotted line for an empty field, never an invented name or date', () => {
    const referat = DOCUMENT_TEMPLATES.find((t) => t.id === 'referat')!;
    const built = buildTemplateDocument(referat, { titlu: 'Delta Dunării' });
    const text = flattenText(built.content);

    expect(text).toContain('Delta Dunării');
    expect(text).toContain('Disciplina: ……');
    expect(text).not.toContain('Nume Prenume');
    expect(text).not.toContain('Prof.');
    expect(text).not.toContain('a VII-a');
    expect(text).toMatch(/Elev: \n……/);
    expect(text).toMatch(/Clasa: \n……/);
    expect(text).not.toContain('Titlul temei:');
    expect(text).not.toContain('{{');
  });

  it('leaves a line to fill in for every empty field of the first five templates', () => {
    for (const tpl of DOCUMENT_TEMPLATES) {
      const text = flattenText(buildTemplateDocument(tpl, {}).content);
      for (const field of tpl.fields) expect(text, `${tpl.id}.${field.key}`).toContain(field.blank!);
    }
    const letter = DOCUMENT_TEMPLATES.find((t) => t.id === 'scrisoare')!;
    const empty = flattenText(buildTemplateDocument(letter, {}).content);
    for (const label of ['Expeditor:', 'Localitate, data:', 'Către:']) expect(empty).toContain(label);
    expect(empty).not.toMatch(/\d/);
  });

  it('produces zero literal default placeholders for all 5 templates when fields are left blank', () => {
    for (const tpl of DOCUMENT_TEMPLATES) {
      const built = buildTemplateDocument(tpl, {});
      const text = flattenText(built.content);
      expect(text).not.toContain('Nume Prenume');
      expect(text).not.toContain('a VII-a');
      expect(text).not.toContain('a VIII-a');
      expect(text).not.toContain('{{');
    }
  });
});
