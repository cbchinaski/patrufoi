import React, { useEffect, useRef, useState } from 'react';
import { ArrowDown, ArrowUp, Files, Plus, X } from 'lucide-react';

interface MergeFileItem {
  id: string;
  path: string;
  name: string;
  isCurrent?: boolean;
}

export interface PdfMergeDialogProps {
  currentFilePath: string;
  currentFileName: string;
  working: boolean;
  onClose: () => void;
  onConfirmMerge: (filePaths: string[]) => Promise<boolean>;
}

function basenameOf(filePath: string): string {
  return filePath.split(/[\\/]/).pop() || filePath;
}

export const PdfMergeDialog: React.FC<PdfMergeDialogProps> = ({
  currentFilePath,
  currentFileName,
  working,
  onClose,
  onConfirmMerge,
}) => {
  const nextIdRef = useRef(1);
  const [items, setItems] = useState<MergeFileItem[]>(() => [
    {
      id: 'item-0',
      path: currentFilePath,
      name: currentFileName,
      isCurrent: true,
    },
  ]);

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape' && !working) {
        event.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [working, onClose]);

  const handleAddFiles = async () => {
    if (working) return;
    const picked = await window.patrufoi.pdfPickFiles();
    if (picked.canceled || picked.filePaths.length === 0) return;
    setItems((prev) => [
      ...prev,
      ...picked.filePaths.map((filePath) => ({
        id: `item-${nextIdRef.current++}`,
        path: filePath,
        name: basenameOf(filePath),
      })),
    ]);
  };

  const moveItem = (index: number, delta: -1 | 1) => {
    const target = index + delta;
    if (target < 0 || target >= items.length) return;
    setItems((prev) => {
      const next = [...prev];
      const [moved] = next.splice(index, 1);
      next.splice(target, 0, moved);
      return next;
    });
  };

  const removeItem = (id: string) => {
    setItems((prev) => prev.filter((item) => item.id !== id));
  };

  const handleMerge = async () => {
    if (working || items.length < 2) return;
    const ok = await onConfirmMerge(items.map((item) => item.path));
    if (ok) onClose();
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="pf-merge-dialog-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget && !working) onClose();
      }}
    >
      <div className="w-full max-w-lg rounded-xl border border-line bg-surface text-ink shadow-xl flex flex-col overflow-hidden">
        {/* Header */}
        <div className="flex items-center justify-between gap-2 px-4 py-3 border-b border-line">
          <div className="flex items-center gap-2">
            <Files className="w-4 h-4 text-accent" />
            <h2 id="pf-merge-dialog-title" className="text-sm font-semibold">
              Combină PDF-uri
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={working}
            className="p-1 rounded text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer disabled:opacity-40"
            title="Închide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-4 flex flex-col gap-3">
          <p className="text-xs text-ink-2">
            Alege fișierele și ordinea lor. Paginile din PDF-ul rezultat vor apărea exact în ordinea de mai jos.
          </p>

          <div
            data-testid="pdf-merge-list"
            className="max-h-64 overflow-y-auto rounded-lg border border-line bg-app divide-y divide-line"
          >
            {items.length === 0 ? (
              <div className="px-3 py-6 text-center text-xs text-ink-2">
                Lista e goală. Apasă „Adaugă PDF…” ca să alegi cel puțin două fișiere.
              </div>
            ) : (
              items.map((item, idx) => (
                <div
                  key={item.id}
                  data-testid="pdf-merge-item"
                  className="flex items-center gap-2 px-3 py-2 text-xs"
                >
                  <span className="w-5 text-right font-mono text-ink-2 shrink-0">
                    {idx + 1}.
                  </span>
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center gap-1.5">
                      <span className="font-medium truncate" title={item.path}>
                        {item.name}
                      </span>
                      {item.isCurrent && (
                        <span className="px-1.5 py-0.5 rounded text-[10px] font-medium bg-accent/12 text-accent shrink-0">
                          Deschis acum
                        </span>
                      )}
                    </div>
                  </div>
                  <div className="flex items-center gap-0.5 shrink-0">
                    <button
                      type="button"
                      onClick={() => moveItem(idx, -1)}
                      disabled={working || idx === 0}
                      className="p-1 rounded text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer disabled:opacity-30"
                      title="Mută mai sus"
                      aria-label={`Mută ${item.name} mai sus`}
                    >
                      <ArrowUp className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => moveItem(idx, 1)}
                      disabled={working || idx === items.length - 1}
                      className="p-1 rounded text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer disabled:opacity-30"
                      title="Mută mai jos"
                      aria-label={`Mută ${item.name} mai jos`}
                    >
                      <ArrowDown className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => removeItem(item.id)}
                      disabled={working}
                      className="p-1 rounded text-ink-2 hover:text-red-600 dark:hover:text-red-400 hover:bg-surface-2 cursor-pointer disabled:opacity-30"
                      title="Scoate din listă"
                      aria-label={`Scoate ${item.name} din listă`}
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              ))
            )}
          </div>

          <div className="flex items-center justify-between gap-2 pt-1">
            <button
              type="button"
              onClick={() => void handleAddFiles()}
              disabled={working}
              className="px-3 py-1.5 rounded-lg border border-line-strong bg-surface hover:bg-surface-2 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-40"
            >
              <Plus className="w-3.5 h-3.5" />
              Adaugă PDF…
            </button>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                disabled={working}
                className="px-3 py-1.5 rounded-lg text-xs text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer disabled:opacity-40"
              >
                Anulează
              </button>
              <button
                type="button"
                onClick={() => void handleMerge()}
                disabled={working || items.length < 2}
                className="px-3.5 py-1.5 rounded-lg bg-accent text-white text-xs font-medium hover:opacity-90 cursor-pointer disabled:opacity-40"
              >
                {working ? 'Se combină…' : 'Combină și salvează…'}
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
