import { Mark, mergeAttributes } from '@tiptap/core';
import { Plugin } from '@tiptap/pm/state';
import { AddMarkStep, RemoveMarkStep } from '@tiptap/pm/transform';

/**
 * Textul comentat din fișier. Salvarea ignoră marcajul (`marksOf`), deci comentariul rămâne cel din
 * original; urmează textul la editare și la anulare.
 */
export const CommentMark = Mark.create({
  name: 'docxComment',
  inclusive: false,
  // Comentariile se pot suprapune.
  excludes: '',

  addAttributes() {
    return {
      id: {
        default: null,
        parseHTML: (element) => element.getAttribute('data-pf-comment'),
        renderHTML: (attributes) => ({ 'data-pf-comment': String(attributes.id) }),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'span[data-pf-comment]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return ['span', mergeAttributes(HTMLAttributes, { class: 'pf-comment' }), 0];
  },

  addProseMirrorPlugins() {
    return [
      new Plugin({
        // „Șterge formatarea” nu are voie să ia și comentariul.
        appendTransaction: (transactions, _before, state) => {
          const lost = transactions.flatMap((t) =>
            t.steps.filter((s): s is RemoveMarkStep => s instanceof RemoveMarkStep && s.mark.type.name === this.name),
          );
          if (lost.length === 0) return null;
          const tr = state.tr;
          for (const step of lost) tr.step(new AddMarkStep(step.from, step.to, step.mark));
          return tr;
        },
      }),
    ];
  },
});
