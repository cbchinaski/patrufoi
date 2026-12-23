import { useEffect, useReducer } from 'react';
import type { Editor } from '@tiptap/react';
import type { Transaction } from '@tiptap/pm/state';
import { SMALL_DOC } from './useDocCounts';

const TYPING_PAUSE_MS = 120;

/**
 * Redesenează editorul și bara lui după fiecare tranzacție. Pe documente lungi, cât se scrie, abia la prima
 * pauză: redesenarea nu schimbă textul, dar ținea fiecare literă pe loc.
 */
export function useEditorRedraw(editor: Editor | null): void {
  const [, redraw] = useReducer((n: number) => n + 1, 0);

  useEffect(() => {
    if (!editor) return;
    let timer = 0;
    const onTransaction = ({ transaction }: { transaction: Transaction }) => {
      window.clearTimeout(timer);
      if (transaction.docChanged && transaction.doc.content.size > SMALL_DOC) {
        timer = window.setTimeout(redraw, TYPING_PAUSE_MS);
      } else {
        redraw();
      }
    };
    editor.on('transaction', onTransaction);
    // Ce s-a schimbat între creare și abonare.
    redraw();
    return () => {
      window.clearTimeout(timer);
      editor.off('transaction', onTransaction);
    };
  }, [editor]);
}
