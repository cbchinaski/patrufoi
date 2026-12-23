import { describe, expect, it } from 'vitest';
import { childElements } from '../../src/main/pptx-tree';
import { stable } from '../../src/main/docx-patch-model';

describe('viteza S2: variantele rapide dau același rezultat', () => {
  it('copiii unui fragment: „/” și „>” între ghilimele, comentarii, taguri închise în sine', () => {
    const inner = '<!-- <x> --><a:b v="1/2>3" w=\'/>\'><a:c/><a:b></a:b></a:b><d e="/" /><f path=/g>t</f>';
    const expected = [
      { name: 'a:b', xml: '<a:b v="1/2>3" w=\'/>\'><a:c/><a:b></a:b></a:b>' },
      { name: 'd', xml: '<d e="/" />' },
      { name: 'f', xml: '<f path=/g>t</f>' },
    ];
    expect(childElements(inner)).toEqual(expected);
    expect(childElements(inner)).toEqual(expected);
    expect(childElements('<a ' + 'x "'.repeat(5000))).toEqual([]);
  });

  it('semnătura unui nod nu depinde de ordinea cheilor și nici de golurile din el', () => {
    const slow = (value: unknown) =>
      JSON.stringify(value, (key, v: unknown) => {
        if (['docxFrom', 'naturalWidth', 'naturalHeight', 'lineFactor'].includes(key)) return undefined;
        if (!v || typeof v !== 'object' || Array.isArray(v)) return v;
        const o = v as Record<string, unknown>;
        return Object.fromEntries(Object.keys(o).sort().filter((k) => o[k] !== null && o[k] !== undefined).map((k) => [k, o[k]]));
      });
    const keys = ['type', 'attrs', 'b', 'a', 'docxFrom', 'content', '2', '10'];
    let seed = 7;
    const next = (n: number) => (seed = (seed * 48271) % 2147483647) % n;
    const make = (depth: number): unknown => {
      const kind = next(depth > 3 ? 4 : 6);
      if (kind === 0) return null;
      if (kind === 1) return undefined;
      if (kind === 2) return next(100);
      if (kind === 3) return `t${next(9)}`;
      if (kind === 4) return Array.from({ length: next(4) }, () => make(depth + 1));
      return Object.fromEntries(Array.from({ length: next(5) }, () => [keys[next(keys.length)], make(depth + 1)]));
    };
    for (let i = 0; i < 2000; i++) {
      const value = make(0);
      expect(stable(value)).toBe(slow(value));
    }
  });
});
