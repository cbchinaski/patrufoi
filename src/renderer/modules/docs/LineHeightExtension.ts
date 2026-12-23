import { Extension } from '@tiptap/core';

export const LINE_HEIGHT_OPTIONS = [
  { label: '1,0', value: '1.0' },
  { label: '1,15', value: '1.15' },
  { label: '1,5', value: '1.5' },
  { label: '2,0', value: '2.0' },
] as const;

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    lineHeight: {
      setLineHeight: (lineHeight: string) => ReturnType;
      unsetLineHeight: () => ReturnType;
    };
  }
}

export const LineHeightExtension = Extension.create({
  name: 'lineHeight',

  addGlobalAttributes() {
    return [
      {
        types: ['paragraph', 'heading'],
        attributes: {
          lineHeight: {
            default: null,
            parseHTML: (element) =>
              element.getAttribute('data-line-height') ||
              // La paragrafele din .docx `line-height` vine din `data-pf-para`, nu din buton.
              (element.hasAttribute('data-pf-para') ? null : element.style.lineHeight || null),
            renderHTML: (attributes) => {
              if (!attributes.lineHeight) return {};
              // La documentele din Word „1,0” e înălțimea naturală a fontului; altfel factorul e 1.
              return {
                'data-line-height': attributes.lineHeight,
                style: `line-height: calc(${attributes.lineHeight} * var(--pf-line-factor, 1)); --pf-exact: initial; --pf-min: 0pt; --pf-lm: ${attributes.lineHeight}`,
              };
            },
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      setLineHeight:
        (lineHeight: string) =>
        ({ state, tr, dispatch }) => {
          const { from, to, $to } = state.selection;
          const effectiveTo = from < to && $to.parentOffset === 0 ? Math.max(from, to - 1) : to;
          let changed = false;
          state.doc.nodesBetween(from, effectiveTo, (node, pos) => {
            if (node.type.name === 'paragraph' || node.type.name === 'heading') {
              // Distanța din fișier cedează în fața celei alese acum.
              const { line: _line, lineRule: _rule, ...rest } = (node.attrs.docxPara ?? {}) as Record<string, unknown>;
              const docxPara = Object.keys(rest).length > 0 ? rest : null;
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, lineHeight, docxPara });
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },

      unsetLineHeight:
        () =>
        ({ state, tr, dispatch }) => {
          const { from, to, $to } = state.selection;
          const effectiveTo = from < to && $to.parentOffset === 0 ? Math.max(from, to - 1) : to;
          let changed = false;
          state.doc.nodesBetween(from, effectiveTo, (node, pos) => {
            if (
              (node.type.name === 'paragraph' || node.type.name === 'heading') &&
              node.attrs.lineHeight
            ) {
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, lineHeight: null });
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
    };
  },
});
