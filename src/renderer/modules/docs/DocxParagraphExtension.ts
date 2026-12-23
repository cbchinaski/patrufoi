import { Extension } from '@tiptap/core';
import {
  declarationsToCss,
  firstFontName,
  lineFactor,
  paraCssDeclarations,
  flowText,
  readFlow,
  readParaFormat,
  type DocFlow,
  readRuleLook,
  type DocParaFormat,
} from '@shared/doc-style';

/** Spațierea și retragerile venite din .docx, pe paragraf și titlu. */
export const DocxParagraphExtension = Extension.create({
  name: 'docxParagraph',

  addGlobalAttributes() {
    return [
      {
        // Fiecare secvență cu font propriu își spune factorul de rând, ca în Word.
        types: ['textStyle'],
        attributes: {
          lineFactor: {
            default: null,
            parseHTML: () => null,
            renderHTML: (attributes) =>
              typeof attributes.fontFamily === 'string' && attributes.fontFamily
                ? { style: `--pf-f: ${lineFactor(firstFontName(attributes.fontFamily))}` }
                : {},
          },
        },
      },
      {
        types: ['horizontalRule'],
        attributes: {
          ruleLook: {
            default: null,
            parseHTML: (element) => readRuleLook(element.getAttribute('data-pf-hr')),
            renderHTML: (attributes) => {
              const look = readRuleLook(attributes.ruleLook);
              if (!look) return {};
              return {
                'data-pf-hr': JSON.stringify(look),
                style: `border-top: ${look.pt}pt solid ${look.color ?? '#cbd5e1'}`,
              };
            },
          },
        },
      },
      {
        types: ['paragraph', 'heading'],
        attributes: {
          docxFlow: {
            default: null as DocFlow | null,
            // Enter nu dă și paragrafului nou „pagină nouă înainte”.
            keepOnSplit: false,
            parseHTML: (element) => readFlow(element.getAttribute('data-pf-flow')),
            renderHTML: (attributes) =>
              attributes.docxFlow ? { 'data-pf-flow': flowText(attributes.docxFlow as DocFlow) } : {},
          },
          docxPara: {
            default: null as DocParaFormat | null,
            parseHTML: (element) => readParaFormat(element.getAttribute('data-pf-para')),
            renderHTML: (attributes) => {
              const para = attributes.docxPara as DocParaFormat | null;
              if (!para) return {};
              const level = Number(attributes.indent) || 0;
              return {
                'data-pf-para': JSON.stringify(para),
                style: declarationsToCss(paraCssDeclarations(para, level * 36)),
              };
            },
          },
        },
      },
    ];
  },
});
