import { describe, expect, it } from 'vitest';
import { softenAllCapsTitle, suggestDocsFileName } from '../../src/shared/file-names';
import type { ProseMirrorNode } from '../../src/shared/types';

const doc = (text: string): ProseMirrorNode => ({
  type: 'doc',
  content: [
    {
      type: 'heading',
      attrs: { level: 1 },
      content: [{ type: 'text', text }],
    },
  ],
});

describe('softenAllCapsTitle (T-040)', () => {
  it('N1 turns an all-caps title into sentence case', () => {
    expect(softenAllCapsTitle('REFERAT')).toBe('Referat');
  });

  it('N2 keeps diacritics correct while lowercasing', () => {
    expect(softenAllCapsTitle('PEȘTII DIN DUNĂRE')).toBe('Peștii din dunăre');
  });

  it('N3 uppercases the first Romanian letter after lowercasing', () => {
    expect(softenAllCapsTitle('ȘTIUCA')).toBe('Știuca');
  });

  it('N4 only uppercases the first letter of the whole string', () => {
    expect(softenAllCapsTitle('1. REFERAT')).toBe('1. Referat');
  });

  it('N5 leaves normally written titles untouched', () => {
    expect(softenAllCapsTitle('Referat despre NASA')).toBe('Referat despre NASA');
  });

  it('N6 leaves short acronyms untouched', () => {
    expect(softenAllCapsTitle('CV')).toBe('CV');
  });

  it('N7 leaves numbers untouched', () => {
    expect(softenAllCapsTitle('2026')).toBe('2026');
  });

  it('N8 leaves all-lowercase titles untouched', () => {
    expect(softenAllCapsTitle('referat')).toBe('referat');
  });

  it('N9 leaves all-caps strings with fewer than 4 letters untouched', () => {
    expect(softenAllCapsTitle('ABC 1')).toBe('ABC 1');
  });

  it('N10 suggests Referat.docx for an all-caps H1', () => {
    expect(suggestDocsFileName(doc('REFERAT'), '.docx')).toBe('Referat.docx');
  });

  it('N11 keeps a normal H1 title in the suggested filename', () => {
    expect(suggestDocsFileName(doc('Referat NASA'), '.pdf')).toBe('Referat NASA.pdf');
  });

  it('N12 falls back to the default title when there is no H1', () => {
    expect(suggestDocsFileName({ type: 'doc', content: [] }, '.docx')).toBe(
      'Document fără titlu.docx',
    );
  });

  it('N13 transforms an all-caps title with exactly 4 letters', () => {
    expect(softenAllCapsTitle('APEL')).toBe('Apel');
  });

  it('N14 leaves an all-caps acronym with 3 letters untouched', () => {
    expect(softenAllCapsTitle('ONU')).toBe('ONU');
  });
});
