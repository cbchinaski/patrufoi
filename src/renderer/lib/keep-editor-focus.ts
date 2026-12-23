import type { MouseEvent } from 'react';
import type { Editor } from '@tiptap/react';

/**
 * Clicul pe un buton din bara de unelte nu ia cursorul din text. Altfel focusul revine abia la cadrul
 * următor, iar pe un calculator lent primele litere tastate după clic se pierd.
 */
export const keepEditorFocus = (editor: Editor | null | undefined) => (e: MouseEvent) => {
  if (editor?.isFocused && (e.target as Element).closest('button')) e.preventDefault();
};
