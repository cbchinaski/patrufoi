import React, { useEffect, useState } from 'react';
import { ArrowDown, ArrowUp, Images, Plus, Trash2, X } from 'lucide-react';

interface ImagesToPdfModalProps {
  onClose: () => void;
  onCreatedPdf: (outputPath: string, pageCount: number) => void;
}

export const ImagesToPdfModal: React.FC<ImagesToPdfModalProps> = ({
  onClose,
  onCreatedPdf,
}) => {
  const [imagePaths, setImagePaths] = useState<string[]>([]);
  const [pageMode, setPageMode] = useState<'a4' | 'auto'>('a4');
  const [busy, setBusy] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !busy) onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose, busy]);

  const handlePick = async () => {
    setError(null);
    const res = await window.patrufoi.pdfPickImages();
    if (res.canceled || res.filePaths.length === 0) return;
    setImagePaths((prev) => [...prev, ...res.filePaths]);
  };

  const move = (idx: number, delta: -1 | 1) => {
    const target = idx + delta;
    if (target < 0 || target >= imagePaths.length) return;
    setImagePaths((prev) => {
      const copy = [...prev];
      const [item] = copy.splice(idx, 1);
      copy.splice(target, 0, item);
      return copy;
    });
  };

  const removeAt = (idx: number) => {
    setImagePaths((prev) => prev.filter((_, i) => i !== idx));
  };

  const handleCreate = async () => {
    if (imagePaths.length === 0 || busy) return;
    setBusy(true);
    setError(null);
    try {
      const res = await window.patrufoi.pdfFromImages(imagePaths, pageMode);
      if (res.canceled) {
        setBusy(false);
        return;
      }
      if (res.error || !res.output_path) {
        setError(res.error ?? 'Nu s-a putut crea PDF-ul din poze.');
        setBusy(false);
        return;
      }
      onCreatedPdf(res.output_path, res.page_count ?? imagePaths.length);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Eroare la crearea PDF-ului.');
      setBusy(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Creează PDF din poze"
      data-testid="pf-images-to-pdf-modal"
    >
      <div className="w-full max-w-lg rounded-xl border border-line bg-surface text-ink shadow-xl overflow-hidden flex flex-col max-h-[88vh]">
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-line">
          <div className="flex items-center gap-2">
            <Images className="w-4 h-4 text-accent" />
            <h2 className="text-base font-semibold">Creează PDF din poze</h2>
          </div>
          <button
            type="button"
            disabled={busy}
            onClick={onClose}
            className="p-1 rounded-md text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
            aria-label="Închide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-4">
          <div className="flex items-center justify-between gap-2">
            <button
              type="button"
              onClick={() => void handlePick()}
              disabled={busy}
              data-testid="pf-pick-images-btn"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md border border-line-strong bg-surface hover:bg-surface-2 text-xs font-medium cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>Adaugă poze (JPG / PNG)…</span>
            </button>
            <span className="text-xs text-ink-2">
              {imagePaths.length} {imagePaths.length === 1 ? 'poză' : 'poze'}
            </span>
          </div>

          {imagePaths.length === 0 ? (
            <div className="rounded-lg border border-dashed border-line-strong px-4 py-8 text-center text-xs text-ink-2">
              Alege fotografiile temei sau ale documentului. Pozele sunt rotite automat după orientarea din telefon (EXIF) și optimizate offline.
            </div>
          ) : (
            <div className="space-y-1.5 max-h-60 overflow-y-auto">
              {imagePaths.map((fp, idx) => {
                const name = fp.split(/[\\/]/).pop() ?? fp;
                return (
                  <div
                    key={`${fp}-${idx}`}
                    data-testid="pf-image-item"
                    className="flex items-center justify-between gap-2 px-3 py-2 rounded-lg border border-line bg-surface-2/40 text-xs"
                  >
                    <span className="truncate font-medium">
                      {idx + 1}. {name}
                    </span>
                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        type="button"
                        disabled={idx === 0 || busy}
                        onClick={() => move(idx, -1)}
                        className="p-1 rounded hover:bg-surface-2 disabled:opacity-30 cursor-pointer"
                        title="Mută mai sus"
                      >
                        <ArrowUp className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        disabled={idx === imagePaths.length - 1 || busy}
                        onClick={() => move(idx, 1)}
                        className="p-1 rounded hover:bg-surface-2 disabled:opacity-30 cursor-pointer"
                        title="Mută mai jos"
                      >
                        <ArrowDown className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        disabled={busy}
                        onClick={() => removeAt(idx)}
                        className="p-1 rounded text-red-500 hover:bg-red-500/10 cursor-pointer"
                        title="Elimină"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}

          <div className="flex items-center gap-4 text-xs pt-1">
            <span className="font-medium text-ink-2">Pagină:</span>
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input
                type="radio"
                name="pf-img-page-mode"
                checked={pageMode === 'a4'}
                onChange={() => setPageMode('a4')}
              />
              <span>A4 (potrivit automat)</span>
            </label>
            <label className="inline-flex items-center gap-1.5 cursor-pointer">
              <input
                type="radio"
                name="pf-img-page-mode"
                checked={pageMode === 'auto'}
                onChange={() => setPageMode('auto')}
              />
              <span>Dimensiunea pozei</span>
            </label>
          </div>

          {error && (
            <div className="text-xs text-red-600 bg-red-50 border border-red-200 rounded-md px-3 py-2">
              {error}
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-line">
          <button
            type="button"
            disabled={busy}
            onClick={onClose}
            className="px-3 py-1.5 rounded-md border border-line text-xs font-medium text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
          >
            Anulează
          </button>
          <button
            type="button"
            disabled={imagePaths.length === 0 || busy}
            onClick={() => void handleCreate()}
            data-testid="pf-create-images-pdf-btn"
            className="px-4 py-1.5 rounded-md bg-accent text-white text-xs font-medium hover:opacity-95 disabled:opacity-40 cursor-pointer"
          >
            {busy ? 'Se creează PDF…' : 'Creează PDF'}
          </button>
        </div>
      </div>
    </div>
  );
};
