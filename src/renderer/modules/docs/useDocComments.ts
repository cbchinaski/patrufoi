import { useCallback, useEffect, useMemo, useState } from 'react';
import type { Editor } from '@tiptap/react';
import type { DocComment } from '@shared/types';

const NONE: DocComment[] = [];

const selector = (id: string) => `.pf-comment[data-pf-comment="${CSS.escape(id)}"]`;

function presentIds(editor: Editor): string {
  const ids = new Set<string>();
  editor.state.doc.descendants((node) => {
    for (const mark of node.marks) if (mark.type.name === 'docxComment') ids.add(String(mark.attrs.id));
    return true;
  });
  return [...ids].sort().join(' ');
}

/** Comentariile documentului deschis din `originalId` și legătura lor cu textul. */
export function useDocComments(editor: Editor | null, originalId: string | undefined) {
  const [loaded, setLoaded] = useState<{ id: string; list: DocComment[] } | null>(null);
  const [open, setOpen] = useState(true);
  const [active, setActive] = useState<string | null>(null);
  const [present, setPresent] = useState('');
  const comments = originalId && loaded?.id === originalId ? loaded.list : NONE;

  useEffect(() => {
    setActive(null);
    setOpen(true);
    if (!originalId) return;
    let current = true;
    void window.patrufoi.docsReadComments(originalId).then((list) => {
      if (current) setLoaded({ id: originalId, list });
    });
    return () => {
      current = false;
    };
  }, [originalId]);

  useEffect(() => {
    if (!editor || comments.length === 0) return;
    let timer = 0;
    const update = () => setPresent(presentIds(editor));
    const later = () => {
      window.clearTimeout(timer);
      timer = window.setTimeout(update, 150);
    };
    const onClick = (event: MouseEvent) => {
      const id = (event.target as Element).closest?.('.pf-comment')?.getAttribute('data-pf-comment');
      setActive(id ?? null);
    };
    update();
    editor.on('update', later);
    const dom = editor.view.dom;
    dom.addEventListener('click', onClick);
    return () => {
      window.clearTimeout(timer);
      editor.off('update', later);
      dom.removeEventListener('click', onClick);
    };
  }, [editor, comments]);

  const select = useCallback(
    (id: string) => {
      setActive(id);
      editor?.view.dom.querySelector(selector(id))?.scrollIntoView({ block: 'center', behavior: 'smooth' });
    },
    [editor],
  );

  return {
    comments,
    present: useMemo(() => new Set(present.split(' ')), [present]),
    open: open && comments.length > 0,
    toggle: useCallback(() => setOpen((v) => !v), []),
    active,
    select,
    /** Evidențierea comentariului ales, fără să atingă documentul. */
    activeCss: active
      ? `.pf-doc-editor ${selector(active)}, .pf-doc-editor ${selector(active)} .pf-comment { background: var(--pf-comment-active); }`
      : '',
  };
}
