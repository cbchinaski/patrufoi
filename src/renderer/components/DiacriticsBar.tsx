import React, { useEffect, useState } from 'react';
import type { Editor } from '@tiptap/react';
import { TextSelection } from '@tiptap/pm/state';
import type { Mark } from '@tiptap/pm/model';
import { Wand2 } from 'lucide-react';
import { RO_DIACRITICS } from '@shared/diacritics';

interface DiacriticsBarProps {
  editor: Editor | null;
  disabled?: boolean;
  onFixDiacritics: () => void;
  btnClass: (active?: boolean) => string;
}

/**
 * Toggles the case of selected text in a TipTap/ProseMirror editor using Romanian locale rules.
 * Converts to uppercase if any lowercase letter is present, otherwise to lowercase.
 * Preserves marks and keeps the selection active.
 */
export function toggleSelectionCase(editor: Editor): boolean {
  const { state, view } = editor;
  const { from, to, empty } = state.selection;
  if (empty) return false;

  const segments: { start: number; end: number; text: string; marks: readonly Mark[] }[] = [];
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText || !node.text) return;
    const start = Math.max(pos, from);
    const end = Math.min(pos + node.nodeSize, to);
    if (end <= start) return;
    const slice = node.text.slice(start - pos, end - pos);
    if (slice.length > 0) {
      segments.push({ start, end, text: slice, marks: node.marks });
    }
  });

  if (segments.length === 0) return false;

  const combined = segments.map((s) => s.text).join('');
  const toUpper = combined !== combined.toLocaleUpperCase('ro-RO');

  const tr = state.tr;
  let lengthDelta = 0;
  for (let i = segments.length - 1; i >= 0; i--) {
    const seg = segments[i];
    const nextText = toUpper
      ? seg.text.toLocaleUpperCase('ro-RO')
      : seg.text.toLocaleLowerCase('ro-RO');
    if (nextText !== seg.text) {
      tr.replaceWith(seg.start, seg.end, state.schema.text(nextText, seg.marks));
      lengthDelta += nextText.length - seg.text.length;
    }
  }

  if (tr.docChanged) {
    const newTo = Math.max(from, to + lengthDelta);
    tr.setSelection(TextSelection.create(tr.doc, from, newTo));
    view.dispatch(tr);
  }
  editor.commands.focus();
  return true;
}

export const DiacriticsBar: React.FC<DiacriticsBarProps> = ({
  editor,
  disabled = false,
  onFixDiacritics,
  btnClass,
}) => {
  const [shiftHeld, setShiftHeld] = useState<boolean>(false);
  const [capsLockOn, setCapsLockOn] = useState<boolean>(false);
  const [capsSticky, setCapsSticky] = useState<boolean>(false);

  useEffect(() => {
    const syncModifiers = (e: KeyboardEvent) => {
      if (e.key === 'Shift') setShiftHeld(e.type === 'keydown');
      if (typeof e.getModifierState === 'function') {
        setCapsLockOn(e.getModifierState('CapsLock'));
      }
    };
    const onBlur = () => setShiftHeld(false);
    window.addEventListener('keydown', syncModifiers);
    window.addEventListener('keyup', syncModifiers);
    window.addEventListener('blur', onBlur);
    return () => {
      window.removeEventListener('keydown', syncModifiers);
      window.removeEventListener('keyup', syncModifiers);
      window.removeEventListener('blur', onBlur);
    };
  }, []);

  const uppercaseDiacritics = capsSticky !== (shiftHeld || capsLockOn);
  const isInsertionDisabled = disabled || !editor;

  return (
    <>
      <div data-testid="pf-diacritics-bar" className="inline-flex items-center gap-0.5">
        {RO_DIACRITICS.map((d) => {
          const ch = uppercaseDiacritics ? d.upper : d.lower;
          return (
            <button
              key={d.lower}
              type="button"
              disabled={isInsertionDisabled}
              onMouseDown={(e) => e.preventDefault()}
              onClick={(e) => {
                if (!editor) return;
                const useUpper = e.shiftKey || uppercaseDiacritics;
                const out = useUpper ? d.upper : d.lower;
                editor.chain().focus().insertContent(out).run();
              }}
              onContextMenu={(e) => {
                e.preventDefault();
                if (!editor) return;
                editor.chain().focus().insertContent(d.upper).run();
              }}
              className={`${btnClass()} w-6 h-7 px-0 text-xs font-medium disabled:opacity-35`}
              title={`Inserează ${d.lower} (${d.shortcut} · click dreapta sau Aa pentru ${d.upper})`}
            >
              {ch}
            </button>
          );
        })}
      </div>
      <button
        type="button"
        data-testid="pf-diacritics-caps"
        aria-pressed={uppercaseDiacritics}
        disabled={isInsertionDisabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (editor && !editor.state.selection.empty) {
            toggleSelectionCase(editor);
            return;
          }
          setCapsSticky((v) => !v);
        }}
        className={`${btnClass(capsSticky)} px-1.5 h-7 text-[11px] font-semibold disabled:opacity-35`}
        title={
          uppercaseDiacritics
            ? 'Diacritice cu majuscule (Ă Â Î Ș Ț) — click pentru minuscule sau transformă selecția'
            : 'Comută majuscule (Ă Â Î Ș Ț) sau transformă textul selectat'
        }
      >
        Aa
      </button>
      <button
        type="button"
        onMouseDown={(e) => e.preventDefault()}
        onClick={onFixDiacritics}
        className={btnClass()}
        aria-label="Repară diacriticele"
        title="Repară diacriticele (ş/ţ cu sedilă → ș/ț cu virgulă)"
      >
        <Wand2 className="w-3.5 h-3.5" />
      </button>
    </>
  );
};
