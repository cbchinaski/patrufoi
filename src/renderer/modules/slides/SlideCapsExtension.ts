import { Extension } from '@tiptap/core';
import { bulletCss, readBulletData } from '../../../shared/slide-bullets';

/** Majusculele din stilul unui .pptx (`cap="all"` / `"small"`): doar afișare, textul rămâne neschimbat. */
export const SlideCapsExtension = Extension.create({
  name: 'slideCaps',

  addGlobalAttributes() {
    return [
      {
        types: ['textStyle'],
        attributes: {
          cap: {
            default: null,
            parseHTML: (element) => element.getAttribute('data-cap'),
            renderHTML: (attributes) =>
              attributes.cap ? { 'data-cap': attributes.cap, style: 'text-transform: uppercase' } : {},
          },
          // Conturul literelor din fișier (WordArt).
          textStroke: {
            default: null,
            parseHTML: (element) => element.style.getPropertyValue('-webkit-text-stroke') || null,
            renderHTML: (attributes) => (attributes.textStroke ? { style: `-webkit-text-stroke: ${attributes.textStroke}` } : {}),
          },
          // `spc` din fișier: spațierea dintre litere.
          letterSpacing: {
            default: null,
            parseHTML: (element) => element.style.letterSpacing || null,
            renderHTML: (attributes) => (attributes.letterSpacing ? { style: `letter-spacing: ${attributes.letterSpacing}` } : {}),
          },
        },
      },
    ];
  },
});

/** Marginea din stânga a unui paragraf importat (`marL`): fără ea editorul ar șterge-o la prima tastă. */
export const SlideIndentExtension = Extension.create({
  name: 'slideIndent',
  addGlobalAttributes() {
    return [
      {
        types: ['paragraph', 'heading'],
        attributes: {
          // `spcBef` / `spcAft` din fișier.
          marginTop: {
            default: null,
            parseHTML: (el) => el.style.marginTop || null,
            renderHTML: (attrs) => (attrs.marginTop ? { style: `margin-top: ${attrs.marginTop}` } : {}),
          },
          marginBottom: {
            default: null,
            parseHTML: (el) => el.style.marginBottom || null,
            renderHTML: (attrs) => (attrs.marginBottom ? { style: `margin-bottom: ${attrs.marginBottom}` } : {}),
          },
          // Retragerea agățată din fișier; Tab-ul de pe primul rând ajunge la margine.
          textIndent: {
            default: null,
            parseHTML: (el) => el.style.textIndent || null,
            renderHTML: (attrs) =>
              attrs.textIndent
                ? { style: `text-indent: ${attrs.textIndent}; white-space: pre-wrap; tab-size: ${String(attrs.textIndent).replace('-', '')}` }
                : {},
          },
          marginLeft: {
            default: null,
            parseHTML: (el) => el.style.marginLeft || null,
            renderHTML: (attrs) => (attrs.marginLeft ? { style: `margin-left: ${attrs.marginLeft}` } : {}),
          },
        },
      },
    ];
  },
});

/** Bulina din fișier a unui element de listă (`data-bu`): se păstrează și după editare. */
export const SlideBulletExtension = Extension.create({
  name: 'slideBullet',
  addGlobalAttributes() {
    return [
      {
        types: ['listItem'],
        attributes: {
          bullet: {
            default: null,
            parseHTML: (el) => el.getAttribute('data-bu'),
            renderHTML: (attrs) => {
              const bullet = readBulletData(attrs.bullet as string | null);
              return bullet ? { 'data-bu': attrs.bullet as string, style: bulletCss(bullet) } : {};
            },
          },
        },
      },
    ];
  },
});
