import React, { useEffect, useRef } from 'react';
import { X } from 'lucide-react';
import type { DocComment, DocCommentReply } from '@shared/types';

/** Data din fișier e ora locală a autorului; se arată cum e scrisă, în format românesc. */
export function commentDate(iso: string | undefined): string {
  const m = iso?.match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?/);
  if (!m) return '';
  const [, year, month, day, hour, minute] = m;
  return `${day}.${month}.${year}${hour ? ` ${hour}:${minute}` : ''}`;
}

const Entry: React.FC<{ entry: DocCommentReply; reply?: boolean }> = ({ entry, reply }) => (
  <div className={reply ? 'mt-2 pl-2.5 border-l-2 border-line' : ''}>
    <div className="flex flex-wrap items-baseline gap-x-2">
      <span className="font-semibold text-ink">{entry.author || 'Autor necunoscut'}</span>
      <span className="text-[10px] text-ink-2">{commentDate(entry.date)}</span>
    </div>
    <div className="whitespace-pre-wrap break-words text-ink">{entry.text}</div>
  </div>
);

interface Props {
  comments: DocComment[];
  /** Comentariile al căror text mai există în editor. */
  present: Set<string>;
  active: string | null;
  onSelect: (id: string) => void;
  onClose: () => void;
}

export const CommentsPanel: React.FC<Props> = ({ comments, present, active, onSelect, onClose }) => {
  const listRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!active) return;
    listRef.current?.querySelector(`[data-comment-item="${CSS.escape(active)}"]`)?.scrollIntoView({ block: 'nearest' });
  }, [active]);

  return (
    <aside
      data-testid="pf-comments-panel"
      aria-label="Comentarii"
      className="no-print w-72 shrink-0 flex flex-col min-h-0 border-l border-line bg-app text-xs"
    >
      <div className="flex items-center px-3 py-2 border-b border-line">
        <span className="font-semibold text-ink">Comentarii ({comments.length})</span>
        <button type="button" onClick={onClose} className="ml-auto p-0.5 rounded cursor-pointer text-ink-2 hover:text-ink" title="Ascunde comentariile">
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
      <div ref={listRef} className="flex-1 overflow-y-auto p-2 space-y-2">
        {comments.map((comment) => (
          <div
            key={comment.id}
            data-comment-item={comment.id}
            role="button"
            tabIndex={0}
            aria-current={active === comment.id}
            onClick={() => onSelect(comment.id)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                onSelect(comment.id);
              }
            }}
            className={`rounded border p-2 cursor-pointer ${
              active === comment.id ? 'border-amber-500 ring-1 ring-amber-500' : 'border-line'
            } ${comment.done ? 'opacity-70' : ''}`}
          >
            {comment.done && (
              <span className="inline-block mb-1 px-1.5 rounded bg-emerald-600 text-white text-[10px]">Rezolvat</span>
            )}
            <Entry entry={comment} />
            {comment.replies.map((reply, i) => (
              <Entry key={i} entry={reply} reply />
            ))}
            {comment.anchored && !present.has(comment.id) && (
              <div className="mt-1.5 italic text-ink-2">textul comentat a fost șters</div>
            )}
          </div>
        ))}
      </div>
    </aside>
  );
};
