import { Extension, type Editor } from '@tiptap/core';
import { Fragment, Slice } from '@tiptap/pm/model';
import { splitBlock } from '@tiptap/pm/commands';
import { closeHistory } from '@tiptap/pm/history';
import { Plugin, type Transaction } from '@tiptap/pm/state';
import { ReplaceStep } from '@tiptap/pm/transform';
import type { EditorView } from '@tiptap/pm/view';
import { splitTextLines } from '@shared/plain-text';
import { fixCedillaDiacritics } from '@shared/diacritics';

interface PlainTextStorage {
  enabled: boolean;
}

/** Combinațiile care nu formatează; restul scurtăturilor cu Ctrl n-au ce căuta într-un .txt. */
const ALLOWED_WITH_CTRL = new Set(['a', 'c', 'x', 'v', 'z', 'y', 's', 'o', 'f', 'p']);

function onlyText(tr: Transaction): boolean {
  if (tr.storedMarksSet && tr.storedMarks?.length) return false;
  return tr.steps.every((step) => {
    if (!(step instanceof ReplaceStep)) return false;
    let plain = true;
    step.slice.content.descendants((node) => {
      if (node.marks.length > 0 || (!node.isText && node.type.name !== 'paragraph')) plain = false;
      return plain;
    });
    return plain;
  });
}

function insertPlainText(view: EditorView, text: string): void {
  const { schema, tr } = view.state;
  const lines = splitTextLines(fixCedillaDiacritics(text));
  const blocks = lines.map((line) => schema.nodes.paragraph.create(null, line ? schema.text(line) : null));
  // Lipirea e un pas separat: Anulează nu ia cu ea și ce s-a tastat chiar înainte.
  view.dispatch(closeHistory(tr.replaceSelection(new Slice(Fragment.from(blocks), 1, 1))).scrollIntoView());
}

/**
 * Tastarea într-un .txt. Se cheamă din `editorProps`, înaintea regulilor TipTap: altfel „- ” sau „# ” la început
 * de rând ar porni o listă ori un titlu, iar spațiul s-ar pierde.
 */
export function plainTextInput(view: EditorView, from: number, to: number, text: string): boolean {
  view.dispatch(view.state.tr.insertText(text, from, to).scrollIntoView());
  return true;
}

export function plainTextKeyDown(view: EditorView, event: KeyboardEvent): boolean {
  const mod = event.ctrlKey || event.metaKey;
  if (event.key === 'Enter') {
    if (!mod && !event.altKey) splitBlock(view.state, (tr) => view.dispatch(tr.scrollIntoView()));
    return true;
  }
  if (event.key === 'Tab' && !mod && !event.altKey) {
    if (!event.shiftKey) view.dispatch(view.state.tr.insertText('\t').scrollIntoView());
    return true;
  }
  // Ctrl+Alt e AltGr: scrie un caracter.
  if (!mod || event.key.length !== 1 || event.getModifierState('AltGraph')) return false;
  return event.altKey || !ALLOWED_WITH_CTRL.has(event.key.toLowerCase());
}

/** Cât e deschis un .txt, documentul ține doar rânduri de text: orice formatare s-ar pierde la salvare. */
export const PlainTextExtension = Extension.create<Record<string, never>, PlainTextStorage>({
  name: 'plainText',
  priority: 2000,

  addStorage() {
    return { enabled: false };
  },

  addProseMirrorPlugins() {
    const { storage } = this;
    return [
      new Plugin({
        filterTransaction: (tr) => !storage.enabled || onlyText(tr),
        props: {
          handlePaste(view, event) {
            if (!storage.enabled) return false;
            const text = event.clipboardData?.getData('text/plain');
            if (text) insertPlainText(view, text);
            return true;
          },
          handleDrop(_view, event, _slice, moved) {
            return storage.enabled && !moved && !event.dataTransfer?.getData('text/plain');
          },
          transformPasted(slice, view) {
            if (!storage.enabled) return slice;
            const lines = slice.content.textBetween(0, slice.content.size, '\n').split('\n');
            const { paragraph } = view.state.schema.nodes;
            return new Slice(
              Fragment.from(lines.map((line) => paragraph.create(null, line ? view.state.schema.text(line) : null))),
              1,
              1,
            );
          },
          clipboardTextSerializer(slice) {
            return storage.enabled ? slice.content.textBetween(0, slice.content.size, '\n') : '';
          },
        },
      }),
    ];
  },
});

export function setPlainTextMode(editor: Editor, enabled: boolean): void {
  (editor.storage.plainText as PlainTextStorage).enabled = enabled;
}

export function pastePlainText(editor: Editor, text: string): void {
  insertPlainText(editor.view, text);
  editor.commands.focus();
}
