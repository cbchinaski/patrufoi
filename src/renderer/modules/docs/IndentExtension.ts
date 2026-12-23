import { Extension } from '@tiptap/core';
import type { Transaction } from '@tiptap/pm/state';
import type { DocParaFormat } from '@shared/doc-style';

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    indent: {
      indent: () => ReturnType;
      outdent: () => ReturnType;
    };
  }
}

const MAX_INDENT = 6;
/** Un nivel (36 px) în puncte, pentru retragerea venită din fișier. */
const LEVEL_PT = 27;

/**
 * La un element din fișier cu nivel peste imbricare (fără părinte) sau la primul dintr-o listă,
 * Tab și Shift+Tab schimbă nivelul din fișier, ca în Word.
 */
function shiftLevel(tr: Transaction, step: 1 | -1, dispatch: boolean): boolean {
  const { $from } = tr.selection;
  const para = $from.parent.attrs.docxPara as DocParaFormat | null;
  const offset = para?.levelOffset ?? 0;
  if (!para?.list || (step < 0 && offset <= 0)) return false;
  let depth = -1;
  for (let d = $from.depth; d > 0; d--) if ($from.node(d).type.name === 'listItem') depth += 1;
  if (step > 0 && depth + offset >= 5) return false;
  const next: DocParaFormat = { ...para, levelOffset: offset + step };
  if (!next.levelOffset) delete next.levelOffset;
  if (dispatch) tr.setNodeMarkup($from.before(), undefined, { ...$from.parent.attrs, docxPara: next });
  return true;
}

export const IndentExtension = Extension.create({
  name: 'indent',

  addGlobalAttributes() {
    return [
      {
        types: ['paragraph', 'heading'],
        attributes: {
          indent: {
            default: 0,
            parseHTML: (element) => {
              const attr = element.getAttribute('data-indent');
              if (attr) return Math.min(MAX_INDENT, Math.max(0, Number(attr) || 0));
              // La paragrafele din .docx retragerea din fișier e în `data-pf-para`, nu un nivel.
              if (element.hasAttribute('data-pf-para')) return 0;
              const raw = element.style.marginLeft || '';
              const ml = raw.endsWith('pt') ? 0 : parseInt(raw || '0', 10);
              if (ml > 0) return Math.min(MAX_INDENT, Math.round(ml / 36));
              return 0;
            },
            renderHTML: (attributes) => {
              const level = Number(attributes.indent) || 0;
              if (level <= 0) return {};
              return {
                'data-indent': String(level),
                style: `margin-left: ${level * 36}px`,
              };
            },
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      indent:
        () =>
        ({ editor, tr, state, dispatch, commands }) => {
          if (editor.isActive('listItem')) {
            // Primul element al listei nu se poate imbrica: urcă doar nivelul lui din fișier.
            return commands.sinkListItem('listItem') || shiftLevel(tr, 1, Boolean(dispatch));
          }
          const { from, to, $to } = state.selection;
          const effectiveTo = from < to && $to.parentOffset === 0 ? Math.max(from, to - 1) : to;
          let changed = false;
          state.doc.nodesBetween(from, effectiveTo, (node, pos) => {
            if (node.type.name === 'paragraph' || node.type.name === 'heading') {
              const cur = Number(node.attrs.indent) || 0;
              if (cur < MAX_INDENT) {
                tr.setNodeMarkup(pos, undefined, { ...node.attrs, indent: cur + 1 });
                changed = true;
              }
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
      outdent:
        () =>
        ({ editor, tr, state, dispatch, commands }) => {
          if (editor.isActive('listItem')) {
            return shiftLevel(tr, -1, Boolean(dispatch)) || commands.liftListItem('listItem');
          }
          const { from, to, $to } = state.selection;
          const effectiveTo = from < to && $to.parentOffset === 0 ? Math.max(from, to - 1) : to;
          let changed = false;
          state.doc.nodesBetween(from, effectiveTo, (node, pos) => {
            if (node.type.name === 'paragraph' || node.type.name === 'heading') {
              const cur = Number(node.attrs.indent) || 0;
              const para = node.attrs.docxPara as DocParaFormat | null;
              if (cur > 0) {
                tr.setNodeMarkup(pos, undefined, { ...node.attrs, indent: cur - 1 });
                changed = true;
              } else if (para?.left && para.left > 0) {
                // Sub nivelurile butonului rămâne retragerea din fișier.
                const next: DocParaFormat = { ...para, left: Math.max(0, para.left - LEVEL_PT) };
                if (!next.left) delete next.left;
                tr.setNodeMarkup(pos, undefined, {
                  ...node.attrs,
                  docxPara: Object.keys(next).length > 0 ? next : null,
                });
                changed = true;
              }
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
    };
  },

  addKeyboardShortcuts() {
    return {
      Tab: () => {
        if (this.editor.isActive('table')) return false;
        this.editor.commands.indent();
        return true;
      },
      'Shift-Tab': () => {
        if (this.editor.isActive('table')) return false;
        this.editor.commands.outdent();
        return true;
      },
    };
  },
});
