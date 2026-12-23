import React, { useEffect, useRef, useState } from 'react';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import { ArrowDown, ArrowUp, BookOpen, FileOutput, LayoutGrid, Trash2, X } from 'lucide-react';
import { PDF_LIMITS } from './pdf-config';

export interface BookmarkEntry {
  title: string;
  dest: string | unknown[] | null;
  items: BookmarkEntry[];
}

interface PdfNavigationPaneProps {
  doc: PDFDocumentProxy | null;
  pageCount: number;
  activePage: number;
  selectedPages: number[];
  disabled: boolean;
  disabledTitle?: string;
  onSelectPage: (
    pageNumber: number,
    modifiers: { ctrlKey: boolean; metaKey: boolean; shiftKey: boolean },
  ) => void;
  onClearSelection: () => void;
  onExtractSelected: () => void;
  onMovePage: (pageNumber: number, offset: -1 | 1) => void;
  onRemovePage: (pageNumber: number) => void;
  onOpenDestination: (dest: string | unknown[] | null) => void;
}

interface ThumbnailTileProps {
  doc: PDFDocumentProxy;
  index: number;
  activePage: number;
  isSelected: boolean;
  disabled: boolean;
  disabledTitle?: string;
  canMoveUp: boolean;
  canMoveDown: boolean;
  canDelete: boolean;
  onSelect: (e: React.MouseEvent<HTMLButtonElement>) => void;
  onMove: (offset: -1 | 1) => void;
  onRemove: () => void;
}

const ThumbnailTile: React.FC<ThumbnailTileProps> = ({
  doc,
  index,
  activePage,
  isSelected,
  disabled,
  disabledTitle,
  canMoveUp,
  canMoveDown,
  canDelete,
  onSelect,
  onMove,
  onRemove,
}) => {
  const tileRef = useRef<HTMLDivElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [isNearViewport, setIsNearViewport] = useState(false);
  const [shouldRender, setShouldRender] = useState(false);

  // Lazy visibility tracking for thumbnail rendering
  useEffect(() => {
    const node = tileRef.current;
    if (!node) return;
    const observer = new IntersectionObserver(
      (entries) => {
        const visibleNow = entries.some((entry) => entry.isIntersecting);
        setIsNearViewport(visibleNow);
        if (visibleNow) setShouldRender(true);
      },
      { rootMargin: '240px' },
    );
    observer.observe(node);
    return () => observer.disconnect();
  }, []);

  // Free backing canvas memory when thumbnail is far from current reading position (W6)
  useEffect(() => {
    const farFromCurrent = Math.abs(index - activePage) > PDF_LIMITS.thumbnailRetentionRadius;
    if (!isNearViewport && farFromCurrent) {
      const el = canvasRef.current;
      if (el && (el.width > 0 || el.height > 0)) {
        el.width = 0;
        el.height = 0;
      }
      setShouldRender(false);
    }
  }, [isNearViewport, index, activePage]);

  // Paint scaled page preview onto canvas
  useEffect(() => {
    if (!shouldRender || !canvasRef.current) return;
    let aborted = false;
    let task: { promise: Promise<void>; cancel: () => void } | null = null;

    void (async () => {
      try {
        const page = await doc.getPage(index);
        if (aborted || !canvasRef.current) return;

        const natural = page.getViewport({ scale: 1 });
        const ratio = PDF_LIMITS.thumbnailWidthPx / natural.width;
        const scaled = page.getViewport({ scale: ratio });

        const canvas = canvasRef.current;
        canvas.width = Math.max(1, Math.floor(scaled.width));
        canvas.height = Math.max(1, Math.floor(scaled.height));
        const context = canvas.getContext('2d');
        if (!context) return;

        task = page.render({ canvasContext: context, viewport: scaled });
        await task.promise;
      } catch {
        // Expected when a render is canceled during fast scrolling or document swap
      }
    })();

    return () => {
      aborted = true;
      task?.cancel();
    };
  }, [doc, index, shouldRender]);

  return (
    <div
      ref={tileRef}
      data-testid={`pf-pdf-thumb-${index}`}
      data-selected={isSelected ? 'true' : 'false'}
      className={`group rounded-lg p-2 border transition ${
        isSelected ? 'border-accent bg-accent/12' : 'border-line hover:bg-surface-2'
      }`}
    >
      <button
        type="button"
        onClick={(e) => onSelect(e)}
        className="w-full flex flex-col items-center cursor-pointer"
        title={`Pagina ${index} (Ctrl/Shift pentru selecție multiplă)`}
      >
        <div className="bg-white shadow-xs border border-line overflow-hidden min-h-[96px] flex items-center justify-center">
          <canvas ref={canvasRef} className="block max-w-full h-auto" />
        </div>
      </button>

      <div className="flex items-center justify-between mt-1.5 px-0.5 text-[11px]">
        <span className={isSelected ? 'font-semibold text-accent' : 'text-ink-2'}>
          Pagina {index}
        </span>
        <div className="flex items-center gap-0.5 opacity-80 group-hover:opacity-100">
          <button
            type="button"
            onClick={() => onMove(-1)}
            disabled={disabled || !canMoveUp}
            title={disabledTitle ?? 'Mută pagina mai sus'}
            className="p-0.5 rounded hover:bg-surface-2 text-ink-2 hover:text-ink disabled:opacity-25 cursor-pointer"
          >
            <ArrowUp className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => onMove(1)}
            disabled={disabled || !canMoveDown}
            title={disabledTitle ?? 'Mută pagina mai jos'}
            className="p-0.5 rounded hover:bg-surface-2 text-ink-2 hover:text-ink disabled:opacity-25 cursor-pointer"
          >
            <ArrowDown className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={onRemove}
            disabled={disabled || !canDelete}
            title={disabledTitle ?? 'Șterge pagina'}
            className={`p-0.5 rounded text-red-600 dark:text-red-400 hover:bg-red-500/15 disabled:opacity-25 cursor-pointer transition-opacity ${
              isSelected
                ? 'opacity-100'
                : 'opacity-0 group-hover:opacity-100 focus:opacity-100'
            }`}
          >
            <Trash2 className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>
    </div>
  );
};

const BookmarkBranch: React.FC<{
  entries: BookmarkEntry[];
  level: number;
  onOpenDestination: (dest: string | unknown[] | null) => void;
}> = ({ entries, level, onOpenDestination }) => (
  <>
    {entries.map((entry, pos) => (
      <div key={`${level}-${pos}-${entry.title}`}>
        <button
          type="button"
          onClick={() => onOpenDestination(entry.dest)}
          style={{ paddingLeft: `${8 + level * 14}px` }}
          className="w-full text-left py-1.5 pr-2 rounded text-xs truncate cursor-pointer transition text-ink-2 hover:text-ink hover:bg-surface-2"
          title={entry.title}
        >
          {entry.title}
        </button>
        {entry.items?.length > 0 && (
          <BookmarkBranch
            entries={entry.items}
            level={level + 1}
            onOpenDestination={onOpenDestination}
          />
        )}
      </div>
    ))}
  </>
);

export const PdfNavigationPane: React.FC<PdfNavigationPaneProps> = ({
  doc,
  pageCount,
  activePage,
  selectedPages,
  disabled,
  disabledTitle,
  onSelectPage,
  onClearSelection,
  onExtractSelected,
  onMovePage,
  onRemovePage,
  onOpenDestination,
}) => {
  const [section, setSection] = useState<'pages' | 'toc'>('pages');
  const [bookmarks, setBookmarks] = useState<BookmarkEntry[]>([]);

  useEffect(() => {
    if (!doc) {
      setBookmarks([]);
      return;
    }
    let alive = true;
    void (async () => {
      try {
        const raw = await doc.getOutline();
        if (alive) setBookmarks((raw as BookmarkEntry[] | null) ?? []);
      } catch {
        if (alive) setBookmarks([]);
      }
    })();
    return () => {
      alive = false;
    };
  }, [doc]);

  return (
    <aside className="w-56 border-r flex flex-col shrink-0 select-none bg-surface border-line text-ink">
      <div className="flex border-b border-line p-1.5 gap-1">
        <button
          type="button"
          onClick={() => setSection('pages')}
          aria-pressed={section === 'pages'}
          className={`flex-1 py-1.5 rounded text-xs font-medium inline-flex items-center justify-center gap-1.5 cursor-pointer transition ${
            section === 'pages'
              ? 'bg-accent/12 text-accent'
              : 'text-ink-2 hover:text-ink hover:bg-surface-2'
          }`}
        >
          <LayoutGrid className="w-3.5 h-3.5" />
          Pagini
        </button>
        <button
          type="button"
          onClick={() => setSection('toc')}
          aria-pressed={section === 'toc'}
          className={`flex-1 py-1.5 rounded text-xs font-medium inline-flex items-center justify-center gap-1.5 cursor-pointer transition ${
            section === 'toc'
              ? 'bg-accent/12 text-accent'
              : 'text-ink-2 hover:text-ink hover:bg-surface-2'
          }`}
        >
          <BookOpen className="w-3.5 h-3.5" />
          Cuprins
        </button>
      </div>

      {section === 'pages' && selectedPages.length > 1 && (
        <div
          data-testid="pf-pdf-selection-bar"
          className="flex items-center justify-between gap-1 px-2.5 py-1.5 border-b border-line bg-accent/8 text-[11px]"
        >
          <span className="font-medium text-accent truncate">
            {selectedPages.length} pagini selectate
          </span>
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              disabled={disabled}
              onClick={onExtractSelected}
              title={disabledTitle ?? 'Salvează paginile selectate ca PDF nou…'}
              className="px-1.5 py-0.5 rounded bg-accent text-white hover:opacity-90 disabled:opacity-40 inline-flex items-center gap-1 cursor-pointer font-medium"
            >
              <FileOutput className="w-3 h-3" />
              Extrage
            </button>
            <button
              type="button"
              onClick={onClearSelection}
              title="Anulează selecția"
              className="p-0.5 rounded text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
            >
              <X className="w-3 h-3" />
            </button>
          </div>
        </div>
      )}

      <div className="flex-1 overflow-y-auto p-2.5 space-y-2.5">
        {section === 'pages' && doc && (
          <>
            {Array.from({ length: pageCount }, (_, i) => i + 1).map((pageNum) => {
              const isSelected =
                selectedPages.length > 0
                  ? selectedPages.includes(pageNum)
                  : pageNum === activePage;
              return (
                <ThumbnailTile
                  key={pageNum}
                  doc={doc}
                  index={pageNum}
                  activePage={activePage}
                  isSelected={isSelected}
                  disabled={disabled}
                  disabledTitle={disabledTitle}
                  canMoveUp={pageNum > 1}
                  canMoveDown={pageNum < pageCount}
                  canDelete={pageCount > 1}
                  onSelect={(e) =>
                    onSelectPage(pageNum, {
                      ctrlKey: e.ctrlKey,
                      metaKey: e.metaKey,
                      shiftKey: e.shiftKey,
                    })
                  }
                  onMove={(offset) => onMovePage(pageNum, offset)}
                  onRemove={() => onRemovePage(pageNum)}
                />
              );
            })}
          </>
        )}

        {section === 'toc' && (
          <div className="space-y-0.5">
            {bookmarks.length === 0 ? (
              <p className="text-xs text-ink-3 px-2 py-4 text-center">
                Acest PDF nu are un cuprins.
              </p>
            ) : (
              <BookmarkBranch
                entries={bookmarks}
                level={0}
                onOpenDestination={onOpenDestination}
              />
            )}
          </div>
        )}
      </div>
    </aside>
  );
};
