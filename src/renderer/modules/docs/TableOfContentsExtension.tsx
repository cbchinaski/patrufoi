import React from 'react';
import { Node, mergeAttributes } from '@tiptap/core';
import { NodeViewWrapper, ReactNodeViewRenderer } from '@tiptap/react';
import type { Editor, NodeViewProps } from '@tiptap/react';
import { RefreshCw, Trash2 } from 'lucide-react';
import { paginationPluginKey } from './PaginationExtension';

export interface TocEntry {
  level: 1 | 2 | 3;
  text: string;
  page: number;
  pos: number;
}

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    tableOfContents: {
      insertTableOfContents: () => ReturnType;
    };
  }
}

export function collectTocEntries(editor: Editor): TocEntry[] {
  const headingPages = paginationPluginKey.getState(editor.state)?.headingPages ?? {};
  const entries: TocEntry[] = [];
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'heading') {
      const level = Number(node.attrs.level ?? 1);
      if (level >= 1 && level <= 3) {
        const text = node.textContent.trim();
        if (text.length > 0) {
          entries.push({
            level: level as 1 | 2 | 3,
            text,
            page: headingPages[pos] ?? 1,
            pos,
          });
        }
      }
      return false;
    }
    return true;
  });
  return entries;
}

const TableOfContentsView: React.FC<NodeViewProps> = ({
  editor,
  node,
  selected,
  updateAttributes,
  deleteNode,
}) => {
  const title = (node.attrs.title as string | undefined) || 'Cuprins';
  const entries = (Array.isArray(node.attrs.entries) ? node.attrs.entries : []) as TocEntry[];

  const handleRefresh = () => {
    updateAttributes({ entries: collectTocEntries(editor) });
  };

  const jumpToHeading = (targetPos: number) => {
    if (!Number.isFinite(targetPos)) return;
    const clamped = Math.max(0, Math.min(targetPos + 1, editor.state.doc.content.size));
    editor.chain().focus().setTextSelection(clamped).scrollIntoView().run();
  };

  return (
    <NodeViewWrapper
      as="div"
      data-testid="pf-toc-block"
      className={`my-3 rounded-md border px-4 py-3 select-none ${
        selected ? 'border-blue-500 ring-2 ring-blue-500/20' : 'border-slate-300'
      } bg-slate-50/70`}
    >
      <div className="flex items-center justify-between gap-2 pb-2 mb-2 border-b border-slate-200">
        <span className="text-sm font-semibold text-slate-900">{title}</span>
        <div className="no-print flex items-center gap-1">
          <button
            type="button"
            onClick={handleRefresh}
            data-testid="pf-toc-refresh"
            className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-xs font-medium text-slate-700 hover:bg-slate-200/80 cursor-pointer transition"
            title="Actualizează cuprinsul din titlurile H1–H3"
          >
            <RefreshCw className="w-3 h-3" />
            <span>Actualizează</span>
          </button>
          <button
            type="button"
            onClick={() => deleteNode()}
            className="p-1 rounded text-slate-500 hover:text-red-600 hover:bg-red-50 cursor-pointer transition"
            title="Șterge cuprinsul"
            aria-label="Șterge cuprinsul"
          >
            <Trash2 className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {entries.length === 0 ? (
        <p className="text-xs italic text-slate-500 m-0">
          Nu există titluri (Titlu 1–3) în document. Aplică un stil Titlu și apasă „Actualizează”.
        </p>
      ) : (
        <div className="space-y-1">
          {entries.map((entry, idx) => {
            const indentCls =
              entry.level === 1 ? 'pl-0 font-medium' : entry.level === 2 ? 'pl-4' : 'pl-8 text-slate-600';
            return (
              <div
                key={`${entry.pos}-${idx}`}
                onClick={() => jumpToHeading(entry.pos)}
                className={`flex items-baseline gap-2 text-xs text-slate-800 hover:text-blue-700 cursor-pointer ${indentCls}`}
              >
                <span className="shrink-0 max-w-[82%] truncate">{entry.text}</span>
                <span className="flex-1 border-b border-dotted border-slate-300" />
                <span className="shrink-0 tabular-nums text-slate-600">{entry.page}</span>
              </div>
            );
          })}
        </div>
      )}
    </NodeViewWrapper>
  );
};

export const TableOfContentsExtension = Node.create({
  name: 'tableOfContents',
  group: 'block',
  atom: true,
  selectable: true,
  draggable: false,

  addAttributes() {
    return {
      title: {
        default: 'Cuprins',
        parseHTML: (element) => element.getAttribute('data-pf-toc-title') || 'Cuprins',
      },
      entries: {
        default: [],
        parseHTML: (element) => {
          const raw = element.getAttribute('data-pf-toc-entries');
          if (!raw) return [];
          try {
            const parsed = JSON.parse(raw);
            return Array.isArray(parsed) ? parsed : [];
          } catch {
            return [];
          }
        },
      },
    };
  },

  parseHTML() {
    return [{ tag: 'div[data-pf-toc="true"]' }];
  },

  renderHTML({ node, HTMLAttributes }) {
    const title = String(node.attrs.title || 'Cuprins');
    const entries = (Array.isArray(node.attrs.entries) ? node.attrs.entries : []) as TocEntry[];
    const entryChildren = entries.map((e) => [
      'p',
      {},
      `${'  '.repeat(Math.max(0, (e.level ?? 1) - 1))}${e.text} ..... ${e.page}`,
    ]);
    return [
      'div',
      mergeAttributes(HTMLAttributes, {
        'data-pf-toc': 'true',
        'data-pf-toc-title': title,
        'data-pf-toc-entries': JSON.stringify(entries),
      }),
      ['h3', {}, title],
      ...(entryChildren.length > 0
        ? (entryChildren as [string, Record<string, never>, string][])
        : [['p', {}, 'Cuprins gol'] as [string, Record<string, never>, string]]),
    ];
  },

  addNodeView() {
    return ReactNodeViewRenderer(TableOfContentsView);
  },

  addCommands() {
    return {
      insertTableOfContents:
        () =>
        ({ commands, editor }) => {
          const entries = collectTocEntries(editor);
          return commands.insertContent({
            type: this.name,
            attrs: {
              title: 'Cuprins',
              entries,
            },
          });
        },
    };
  },
});
