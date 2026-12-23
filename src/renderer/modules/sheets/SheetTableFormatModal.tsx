import React, { useEffect, useState } from 'react';
import { X } from 'lucide-react';
import {
  TABLE_STYLES,
  applyTableFormat,
  borderCss,
  displayColor,
  type TableOptions,
  type TableStyleId,
} from './sheet-table-format';

interface SheetTableFormatModalProps {
  onClose: () => void;
  onApply: (styleId: TableStyleId, options: TableOptions) => void;
}

const PREVIEW_ROWS = 4;
const PREVIEW_COLS = 3;

const OPTION_LABELS: { id: keyof TableOptions; label: string }[] = [
  { id: 'header', label: 'Primul rând e antet' },
  { id: 'banded', label: 'Rânduri alternate' },
  { id: 'firstColumn', label: 'Prima coloană îngroșată' },
  { id: 'totalRow', label: 'Ultimul rând e total' },
];

export const SheetTableFormatModal: React.FC<SheetTableFormatModalProps> = ({ onClose, onApply }) => {
  const [styleId, setStyleId] = useState<TableStyleId>('blue');
  const [options, setOptions] = useState<TableOptions>({
    header: true,
    banded: true,
    firstColumn: false,
    totalRow: false,
  });

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // Cât e deschisă fereastra, tastele nu ajung la grilă.
      e.stopPropagation();
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [onClose]);

  const area = { minRow: 0, maxRow: PREVIEW_ROWS - 1, minCol: 0, maxCol: PREVIEW_COLS - 1 };

  return (
    <div
      data-testid="pf-table-format-modal"
      className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4"
      onMouseDown={onClose}
    >
      <div
        onMouseDown={(e) => e.stopPropagation()}
        className="w-full max-w-md rounded-xl border border-line-strong bg-surface shadow-2xl overflow-hidden"
      >
        <div className="flex items-center justify-between px-4 py-3 border-b border-line">
          <span className="font-semibold text-sm text-ink">Formatează ca tabel</span>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded hover:bg-surface-2 text-ink-2 hover:text-ink cursor-pointer"
            title="Închide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-4 grid grid-cols-3 gap-3">
          {TABLE_STYLES.map((table) => {
            const preview = applyTableFormat({}, area, table.id, options);
            return (
              <button
                key={table.id}
                type="button"
                data-testid={`pf-table-style-${table.id}`}
                aria-pressed={styleId === table.id}
                onClick={() => setStyleId(table.id)}
                className={`flex flex-col items-center gap-1 p-2 rounded-lg border cursor-pointer ${
                  styleId === table.id ? 'border-accent ring-2 ring-accent/50' : 'border-line'
                }`}
              >
                <span className="grid grid-cols-3 w-full bg-white">
                  {Array.from({ length: PREVIEW_ROWS * PREVIEW_COLS }, (_, i) => {
                    const style = preview[`${Math.floor(i / PREVIEW_COLS)},${i % PREVIEW_COLS}`]?.style;
                    return (
                      <span
                        key={i}
                        className="h-3 flex items-center justify-center text-[8px] leading-none"
                        style={{
                          backgroundColor: style?.bg,
                          color: displayColor(style?.color, style?.bg, false) ?? '#1b1f24',
                          border: style?.borders
                            ? borderCss('thin', style.borders.top?.color ?? '#808080')
                            : undefined,
                          fontWeight: style?.bold ? 700 : 400,
                        }}
                      >
                        ab
                      </span>
                    );
                  })}
                </span>
                <span className="text-[11px] text-ink">{table.label}</span>
              </button>
            );
          })}
        </div>
        <div className="px-4 pb-3 grid grid-cols-2 gap-1.5 text-xs text-ink">
          {OPTION_LABELS.map((opt) => (
            <label key={opt.id} className="inline-flex items-center gap-1.5 cursor-pointer">
              <input
                type="checkbox"
                data-testid={`pf-table-opt-${opt.id}`}
                checked={options[opt.id]}
                onChange={(e) => setOptions((prev) => ({ ...prev, [opt.id]: e.target.checked }))}
              />
              {opt.label}
            </label>
          ))}
        </div>
        <div className="px-4 py-3 border-t border-line bg-surface-2/40 flex justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-1.5 rounded text-xs border border-line-strong bg-surface text-ink hover:bg-surface-2 cursor-pointer"
          >
            Anulează
          </button>
          <button
            type="button"
            data-testid="pf-table-apply-btn"
            onClick={() => onApply(styleId, options)}
            className="px-3.5 py-1.5 rounded text-xs font-medium bg-accent text-white hover:bg-accent/90 cursor-pointer"
          >
            Aplică
          </button>
        </div>
      </div>
    </div>
  );
};
