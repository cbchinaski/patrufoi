import { useEffect, useState } from 'react';
import type { Editor } from '@tiptap/react';

/** Până aici numărarea e sub o milisecundă și se face pe loc. */
export const SMALL_DOC = 20_000;
const PAUSE_MS = 250;

function count(editor: Editor) {
  return {
    words: editor.storage.characterCount.words() as number,
    characters: editor.storage.characterCount.characters() as number,
  };
}

/**
 * Cuvintele și caracterele din bara de jos. Numărarea parcurge tot documentul, așa că pe documente lungi
 * se face la prima pauză, nu la fiecare tastă.
 */
export function useDocCounts(editor: Editor | null): { words: number; characters: number } {
  const [later, setLater] = useState({ words: 0, characters: 0 });
  const doc = editor?.state.doc;
  const big = (doc?.content.size ?? 0) > SMALL_DOC;

  useEffect(() => {
    if (!editor || !big) return;
    const timer = window.setTimeout(() => setLater(count(editor)), PAUSE_MS);
    return () => window.clearTimeout(timer);
  }, [editor, big, doc]);

  if (!editor) return { words: 0, characters: 0 };
  return big ? later : count(editor);
}
