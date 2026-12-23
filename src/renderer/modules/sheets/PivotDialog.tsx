import React, { useEffect, useState } from 'react';
import { X } from 'lucide-react';

interface PivotDialogProps {
  source: string;
  /** `destination === null` = foaie nouă. Întoarce mesajul de eroare, sau `null`. */
  onCreate: (source: string, destination: string | null) => string | null;
  onClose: () => void;
}

const inputCls = 'w-full px-2 py-1 rounded border border-line bg-surface text-ink outline-none focus:border-accent';

export const PivotDialog: React.FC<PivotDialogProps> = ({ source: initial, onCreate, onClose }) => {
  const [source, setSource] = useState(initial);
  const [where, setWhere] = useState<'new' | 'cell'>('new');
  const [cell, setCell] = useState('');
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // Cât e deschisă fereastra, tastele nu ajung la grilă.
      e.stopPropagation();
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [onClose]);

  return (
    <div
      data-testid="pf-pivot-dialog"
      className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4"
      onMouseDown={onClose}
    >
      <form
        role="dialog"
        aria-label="Tabel pivot nou"
        onMouseDown={(e) => e.stopPropagation()}
        onSubmit={(e) => {
          e.preventDefault();
          setError(onCreate(source, where === 'new' ? null : cell));
        }}
        className="w-full max-w-sm rounded-xl border border-line-strong bg-surface shadow-2xl overflow-hidden text-xs text-ink"
      >
        <div className="flex items-center justify-between px-4 py-3 border-b border-line">
          <span className="font-semibold text-sm">Tabel pivot nou</span>
          <button type="button" onClick={onClose} className="p-1 rounded hover:bg-surface-2 text-ink-2 cursor-pointer" title="Închide">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 flex flex-col gap-3">
          <label className="flex flex-col gap-1">
            <span className="text-ink-2">Datele sursă (cu rândul de antet)</span>
            <input data-testid="pf-pivot-source" autoFocus className={inputCls} value={source} onChange={(e) => setSource(e.target.value)} />
          </label>
          <fieldset className="flex flex-col gap-1">
            <legend className="text-ink-2 mb-1">Unde pun tabelul pivot</legend>
            <label className="flex items-center gap-2">
              <input type="radio" name="pivot-where" checked={where === 'new'} onChange={() => setWhere('new')} />
              Pe o foaie nouă
            </label>
            <label className="flex items-center gap-2">
              <input type="radio" name="pivot-where" data-testid="pf-pivot-where-cell" checked={where === 'cell'} onChange={() => setWhere('cell')} />
              Într-o celulă anume
            </label>
            {where === 'cell' && (
              <input data-testid="pf-pivot-destination" className={inputCls} placeholder="Foaie1!H2" value={cell} onChange={(e) => setCell(e.target.value)} />
            )}
          </fieldset>
          {error && (
            <p data-testid="pf-pivot-error" role="alert" className="text-red-700 dark:text-red-300">
              {error}
            </p>
          )}
        </div>
        <div className="flex justify-end gap-2 px-4 py-3 border-t border-line">
          <button type="button" onClick={onClose} className="px-3 py-1 rounded border border-line hover:bg-surface-2 cursor-pointer">
            Anulează
          </button>
          <button type="submit" data-testid="pf-pivot-create" className="px-3 py-1 rounded bg-accent text-white font-medium cursor-pointer">
            Creează
          </button>
        </div>
      </form>
    </div>
  );
};
