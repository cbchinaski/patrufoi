import { describe, expect, it } from 'vitest';
import { schema } from '@tiptap/pm/schema-basic';
import { findMatchesInDoc } from '../../src/renderer/modules/docs/SearchReplaceExtension';

const doc = schema.node('doc', null, [
  schema.node('paragraph', null, [schema.text('Despre pești și râuri')]),
  schema.node('paragraph', null, [schema.text('PEȘTII mari')]),
  schema.node('paragraph', null, [schema.text('Pestii fără diacritice')]),
]);

describe('findMatchesInDoc diacritic folding', () => {
  it('R1 finds "pesti" case-insensitively in every paragraph', () => {
    expect(findMatchesInDoc(doc, 'pesti', false)).toEqual([
      { from: 8, to: 13 },
      { from: 24, to: 29 },
      { from: 37, to: 42 },
    ]);
  });

  it('R2 finds "pești" case-insensitively in every paragraph', () => {
    expect(findMatchesInDoc(doc, 'pești', false)).toEqual([
      { from: 8, to: 13 },
      { from: 24, to: 29 },
      { from: 37, to: 42 },
    ]);
  });

  it('R3 keeps exact matching when case sensitive', () => {
    expect(findMatchesInDoc(doc, 'pești', true)).toEqual([{ from: 8, to: 13 }]);
  });

  it('R4 finds nothing for "pesti" when case sensitive', () => {
    expect(findMatchesInDoc(doc, 'pesti', true)).toEqual([]);
  });

  it('R5 finds "RÂURI" case-insensitively', () => {
    expect(findMatchesInDoc(doc, 'RÂURI', false)).toEqual([{ from: 17, to: 22 }]);
  });

  it('R6 finds "raur" case-insensitively', () => {
    expect(findMatchesInDoc(doc, 'raur', false)).toEqual([{ from: 17, to: 21 }]);
  });

  it('R7 returns no matches for an empty query', () => {
    expect(findMatchesInDoc(doc, '', false)).toEqual([]);
  });

  it('R8 finds "ii" case-insensitively in the last two paragraphs', () => {
    expect(findMatchesInDoc(doc, 'ii', false)).toEqual([
      { from: 28, to: 30 },
      { from: 41, to: 43 },
    ]);
  });

  it('R1 matches cover the original document text', () => {
    const matches = findMatchesInDoc(doc, 'pesti', false);
    expect(matches.map((m) => doc.textBetween(m.from, m.to))).toEqual([
      'pești',
      'PEȘTI',
      'Pesti',
    ]);
  });
});
