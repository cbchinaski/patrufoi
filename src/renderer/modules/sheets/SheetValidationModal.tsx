import React, { useEffect, useMemo, useState } from 'react';
import { ListChecks, Trash2, X } from 'lucide-react';
import type { SheetDataValidation, SheetWorkbook } from '../../../shared/types';
import {
  MAX_INLINE_LIST_CHARS,
  formatAreaLabel,
  inlineListCharLength,
  parseManualListInput,
  parseValidationRangeRef,
  resolveValidationOptions,
  type CellRangeBox,
} from './sheet-validation';
import type { WorkbookEvaluator } from './sheets-engine';

interface SheetValidationModalProps {
  area: CellRangeBox;
  existing?: SheetDataValidation;
  workbook: SheetWorkbook;
  activeSheetIdx: number;
  evaluator: WorkbookEvaluator;
  onApply: (rule: Omit<SheetDataValidation, 'ranges'>) => void;
  onRemove: () => void;
  onClose: () => void;
}

export const SheetValidationModal: React.FC<SheetValidationModalProps> = ({
  area,
  existing,
  workbook,
  activeSheetIdx,
  evaluator,
  onApply,
  onRemove,
  onClose,
}) => {
  const [kind, setKind] = useState<'list' | 'range'>(existing?.source.kind ?? 'list');
  const [listText, setListText] = useState<string>(
    existing?.source.kind === 'list' ? existing.source.items.join(', ') : '',
  );
  const [rangeText, setRangeText] = useState<string>(
    existing?.source.kind === 'range' ? existing.source.ref : '',
  );
  const [strict, setStrict] = useState<boolean>(existing?.strict !== false);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // Cât e deschisă fereastra, tastele nu ajung la grilă.
      e.stopPropagation();
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [onClose]);

  const parsedItems = useMemo(() => parseManualListInput(listText), [listText]);
  const inlineChars = useMemo(() => inlineListCharLength(parsedItems), [parsedItems]);
  const tooLongInline = kind === 'list' && inlineChars > MAX_INLINE_LIST_CHARS;

  const parsedRange = useMemo(
    () => (kind === 'range' ? parseValidationRangeRef(rangeText) : null),
    [kind, rangeText],
  );

  const rangeSheetMissing = useMemo(() => {
    if (!parsedRange?.sheetName) return false;
    return !workbook.sheets.some(
      (s) => s.name.toLowerCase() === parsedRange.sheetName!.toLowerCase(),
    );
  }, [parsedRange, workbook.sheets]);

  const previewOptions = useMemo(() => {
    if (kind === 'list') return parsedItems;
    if (!parsedRange || rangeSheetMissing) return [];
    return (
      resolveValidationOptions(
        { ranges: [], source: { kind: 'range', ref: parsedRange.canonicalRef } },
        workbook,
        activeSheetIdx,
        evaluator,
      ) ?? []
    );
  }, [kind, parsedItems, parsedRange, rangeSheetMissing, workbook, activeSheetIdx, evaluator]);

  const errorMessage = useMemo(() => {
    if (kind === 'list') {
      if (tooLongInline) {
        return `Lista depășește limita Excel de ${MAX_INLINE_LIST_CHARS} de caractere (${inlineChars}). Pune opțiunile într-un interval de celule.`;
      }
      return null;
    }
    if (!rangeText.trim()) return null;
    if (!parsedRange) {
      return 'Interval invalid. Exemplu: F2:F10 sau Foaia2!A1:A5.';
    }
    if (rangeSheetMissing) {
      return `Nu există o foaie numită „${parsedRange.sheetName}”.`;
    }
    return null;
  }, [kind, tooLongInline, inlineChars, rangeText, parsedRange, rangeSheetMissing]);

  const canApply =
    kind === 'list'
      ? parsedItems.length > 0 && !tooLongInline
      : parsedRange !== null && !rangeSheetMissing;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!canApply) return;
    const source =
      kind === 'list'
        ? { kind: 'list' as const, items: parsedItems }
        : { kind: 'range' as const, ref: parsedRange!.canonicalRef };
    onApply({
      source,
      ...(strict ? {} : { strict: false }),
    });
  };

  return (
    <div
      data-testid="pf-validation-modal"
      className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4"
      onMouseDown={onClose}
    >
      <form
        onSubmit={handleSubmit}
        onMouseDown={(e) => e.stopPropagation()}
        className="w-full max-w-md rounded-xl border border-line-strong bg-surface shadow-2xl overflow-hidden"
      >
        <div className="flex items-center justify-between px-4 py-3 border-b border-line">
          <div className="flex items-center gap-2">
            <ListChecks className="w-4 h-4 text-accent" />
            <span className="font-semibold text-sm text-ink">
              Listă derulantă ({formatAreaLabel(area)})
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Închide"
            className="p-1 rounded hover:bg-surface-2 text-ink-2 hover:text-ink cursor-pointer"
            title="Închide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-4">
          <div className="grid grid-cols-2 gap-1.5 p-1 rounded-lg bg-surface-2 border border-line">
            <button
              type="button"
              data-testid="pf-validation-kind-list"
              onClick={() => setKind('list')}
              className={`px-3 py-1.5 rounded-md text-xs font-medium cursor-pointer transition-colors ${
                kind === 'list'
                  ? 'bg-surface text-ink shadow-sm border border-line-strong'
                  : 'text-ink-2 hover:text-ink'
              }`}
            >
              Valori scrise
            </button>
            <button
              type="button"
              data-testid="pf-validation-kind-range"
              onClick={() => setKind('range')}
              className={`px-3 py-1.5 rounded-md text-xs font-medium cursor-pointer transition-colors ${
                kind === 'range'
                  ? 'bg-surface text-ink shadow-sm border border-line-strong'
                  : 'text-ink-2 hover:text-ink'
              }`}
            >
              Interval de celule
            </button>
          </div>

          {kind === 'list' ? (
            <div className="space-y-1.5">
              <label htmlFor="pf-validation-list-input" className="block text-xs font-medium text-ink">
                Opțiuni (separate prin virgulă sau punct și virgulă)
              </label>
              <textarea
                id="pf-validation-list-input"
                data-testid="pf-validation-list-input"
                rows={3}
                autoFocus
                value={listText}
                onChange={(e) => setListText(e.target.value)}
                placeholder="Ex: Da, Nu, În curs"
                className="w-full rounded-lg border border-line-strong bg-surface px-3 py-2 text-xs text-ink placeholder:text-ink-3 focus:outline-none focus:border-accent resize-none"
              />
              <div className="flex items-center justify-between text-[11px] text-ink-3">
                <span>{parsedItems.length} opțiuni</span>
                <span className={tooLongInline ? 'text-red-600 dark:text-red-400 font-medium' : ''}>
                  {inlineChars} / {MAX_INLINE_LIST_CHARS} caractere
                </span>
              </div>
            </div>
          ) : (
            <div className="space-y-1.5">
              <label htmlFor="pf-validation-range-input" className="block text-xs font-medium text-ink">
                Interval sursă (de pe această foaie sau alta)
              </label>
              <input
                id="pf-validation-range-input"
                data-testid="pf-validation-range-input"
                type="text"
                autoFocus
                value={rangeText}
                onChange={(e) => setRangeText(e.target.value)}
                placeholder="Ex: F2:F10 sau Liste!A1:A5"
                className="w-full rounded-lg border border-line-strong bg-surface px-3 py-2 text-xs font-mono text-ink placeholder:text-ink-3 focus:outline-none focus:border-accent"
              />
              <p className="text-[11px] text-ink-3">
                Când modifici valorile din acel interval, lista se actualizează automat.
              </p>
            </div>
          )}

          {errorMessage && (
            <p
              data-testid="pf-validation-modal-error"
              className="text-xs text-red-600 dark:text-red-400 bg-red-500/10 border border-red-500/30 rounded-lg px-3 py-2"
            >
              {errorMessage}
            </p>
          )}

          {previewOptions.length > 0 && !errorMessage && (
            <div className="space-y-1">
              <span className="block text-[11px] font-medium text-ink-2">
                Previzualizare ({previewOptions.length}):
              </span>
              <div className="flex flex-wrap gap-1 max-h-20 overflow-y-auto p-2 rounded-lg bg-surface-2/70 border border-line">
                {previewOptions.slice(0, 20).map((opt, idx) => (
                  <span
                    key={`${opt}-${idx}`}
                    className="px-2 py-0.5 rounded bg-surface border border-line text-[11px] text-ink"
                  >
                    {opt}
                  </span>
                ))}
                {previewOptions.length > 20 && (
                  <span className="px-1.5 py-0.5 text-[11px] text-ink-3">
                    +{previewOptions.length - 20} altele
                  </span>
                )}
              </div>
            </div>
          )}

          <label className="flex items-start gap-2 text-xs text-ink cursor-pointer select-none">
            <input
              type="checkbox"
              data-testid="pf-validation-strict-checkbox"
              checked={strict}
              onChange={(e) => setStrict(e.target.checked)}
              className="mt-0.5 accent-[var(--pf-accent)]"
            />
            <span>
              <span className="font-medium">Blochează alte valori</span>
              <span className="block text-[11px] text-ink-3">
                Dacă debifezi, poți alege din listă sau scrie orice altă valoare.
              </span>
            </span>
          </label>
        </div>

        <div className="flex items-center justify-between gap-2 px-4 py-3 border-t border-line bg-surface-2/50">
          {existing ? (
            <button
              type="button"
              data-testid="pf-validation-remove-btn"
              onClick={onRemove}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium text-red-600 dark:text-red-400 hover:bg-red-500/10 cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Elimină lista</span>
            </button>
          ) : (
            <span />
          )}
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1.5 rounded-lg text-xs text-ink-2 hover:bg-surface-2 cursor-pointer"
            >
              Anulează
            </button>
            <button
              type="submit"
              data-testid="pf-validation-apply-btn"
              disabled={!canApply}
              className="px-3.5 py-1.5 rounded-lg text-xs font-medium bg-accent text-white hover:opacity-90 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
            >
              Aplică lista
            </button>
          </div>
        </div>
      </form>
    </div>
  );
};
