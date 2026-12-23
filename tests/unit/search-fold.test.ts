import { describe, expect, it } from 'vitest';
import { foldForSearch } from '../../src/renderer/modules/docs/search-fold';

describe('foldForSearch', () => {
  it('F1 folds Romanian diacritics and lowercases', () => {
    expect(foldForSearch('Peștii', false)).toBe('pestii');
  });

  it('F2 folds the full Romanian set with comma accents', () => {
    expect(foldForSearch('ĂÂÎȘȚ ăâîșț', false)).toBe('aaist aaist');
  });

  it('F3 folds the old cedilla forms', () => {
    expect(foldForSearch('ŞşŢţ', false)).toBe('sstt');
  });

  it('F4 folds accented Latin letters', () => {
    expect(foldForSearch('Café Über', false)).toBe('cafe uber');
  });

  it('F5 returns the text unchanged when case sensitive', () => {
    expect(foldForSearch('Peștii', true)).toBe('Peștii');
  });

  it('F6 handles the empty string', () => {
    expect(foldForSearch('', false)).toBe('');
  });

  it('F7 keeps positions aligned with the original document', () => {
    expect(foldForSearch('Despre pești și râuri', false).indexOf(foldForSearch('PESTI', false))).toBe(7);
  });

  it('F8 leaves digits and punctuation untouched', () => {
    expect(foldForSearch('1+2=3, ok!', false)).toBe('1+2=3, ok!');
  });

  it('F9 keeps Korean syllables unchanged', () => {
    expect(foldForSearch('가', false)).toBe('가');
  });

  it('keeps the exact UTF-16 length of every input', () => {
    const inputs = [
      'İstanbul',
      '😀ăa',
      'ﬁșier',
      'ẞtraße',
      'Peștii și râurile',
      '가나다',
      'a\u0301e\u0300',
    ];
    for (const input of inputs) {
      expect(foldForSearch(input, false).length).toBe(input.length);
    }
  });
});
