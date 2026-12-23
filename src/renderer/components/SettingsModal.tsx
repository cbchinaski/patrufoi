import React, { useEffect } from 'react';
import { Moon, Settings, Sun, X } from 'lucide-react';
import type { AppSettings, AppTheme, UiScale } from '@shared/types';

interface SettingsModalProps {
  settings: AppSettings;
  onClose: () => void;
  onChangeTheme: (theme: AppTheme) => void;
  onChangeUiScale: (scale: UiScale) => void;
  onChangeAutoSave: (enabled: boolean) => void;
  onChangeSpellLanguages: (languages: string[]) => void;
}

const UI_SCALE_OPTIONS: Array<{ value: UiScale; label: string; hint: string }> = [
  { value: 100, label: '100%', hint: 'Normal' },
  { value: 115, label: '115%', hint: 'Mare' },
  { value: 130, label: '130%', hint: 'Foarte mare' },
];

const SPELL_LANG_OPTIONS = [
  { code: 'ro', label: 'Română' },
  { code: 'en-GB', label: 'English (UK)' },
  { code: 'en-US', label: 'English (US)' },
  { code: 'fr', label: 'Français' },
] as const;

export const SettingsModal: React.FC<SettingsModalProps> = ({
  settings,
  onClose,
  onChangeTheme,
  onChangeUiScale,
  onChangeAutoSave,
  onChangeSpellLanguages,
}) => {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Setări"
        data-testid="pf-settings-modal"
        className="w-full max-w-lg rounded-xl border border-line bg-surface text-ink shadow-xl overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-line">
          <div className="flex items-center gap-2">
            <Settings className="w-4 h-4 text-ink-2" />
            <h2 className="text-sm font-semibold">Setări</h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
            title="Închide (Esc)"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-5 text-xs">
          {/* Theme */}
          <section className="space-y-2">
            <div className="font-medium text-ink text-sm">Temă</div>
            <div className="grid grid-cols-2 gap-2">
              <button
                type="button"
                onClick={() => onChangeTheme('light')}
                aria-pressed={settings.theme === 'light'}
                className={`flex items-center justify-center gap-2 px-3 py-2 rounded-lg border cursor-pointer transition ${
                  settings.theme === 'light'
                    ? 'border-accent bg-accent/12 text-accent font-medium'
                    : 'border-line hover:bg-surface-2 text-ink-2'
                }`}
              >
                <Sun className="w-4 h-4" />
                <span>Deschis</span>
              </button>
              <button
                type="button"
                onClick={() => onChangeTheme('dark')}
                aria-pressed={settings.theme === 'dark'}
                className={`flex items-center justify-center gap-2 px-3 py-2 rounded-lg border cursor-pointer transition ${
                  settings.theme === 'dark'
                    ? 'border-accent bg-accent/12 text-accent font-medium'
                    : 'border-line hover:bg-surface-2 text-ink-2'
                }`}
              >
                <Moon className="w-4 h-4" />
                <span>Întunecat</span>
              </button>
            </div>
          </section>

          {/* UI Scale */}
          <section className="space-y-2">
            <div>
              <div className="font-medium text-ink text-sm">Mărimea interfeței</div>
              <p className="text-ink-2 mt-0.5">
                Mărește butoanele și textul aplicației pe ecrane mici sau pentru citire mai ușoară.
              </p>
            </div>
            <div className="grid grid-cols-3 gap-2">
              {UI_SCALE_OPTIONS.map((opt) => {
                const active = settings.uiScale === opt.value;
                return (
                  <button
                    key={opt.value}
                    type="button"
                    onClick={() => onChangeUiScale(opt.value)}
                    aria-pressed={active}
                    className={`flex flex-col items-center px-3 py-2 rounded-lg border cursor-pointer transition ${
                      active
                        ? 'border-accent bg-accent/12 text-accent font-medium'
                        : 'border-line hover:bg-surface-2 text-ink-2'
                    }`}
                  >
                    <span className="text-sm font-semibold">{opt.label}</span>
                    <span className="text-[11px] opacity-80">{opt.hint}</span>
                  </button>
                );
              })}
            </div>
          </section>

          {/* Auto-save */}
          <section className="flex items-start justify-between gap-4 pt-1 border-t border-line">
            <div className="pt-3">
              <div className="font-medium text-ink text-sm">Salvare automată locală</div>
              <p className="text-ink-2 mt-0.5">
                Păstrează o copie de siguranță în calculator pentru recuperarea documentelor dacă se
                oprește curentul.
              </p>
            </div>
            <label className="pt-3 inline-flex items-center gap-2 cursor-pointer shrink-0">
              <input
                type="checkbox"
                checked={settings.autoSaveEnabled}
                onChange={(e) => onChangeAutoSave(e.target.checked)}
                aria-label="Salvare automată locală"
                className="w-4 h-4 accent-blue-600 cursor-pointer"
              />
            </label>
          </section>

          {/* Spellcheck languages */}
          <section className="space-y-2 pt-3 border-t border-line">
            <div>
              <div className="font-medium text-ink text-sm">Corectare ortografică</div>
              <p className="text-ink-2 mt-0.5">
                Alege limbile verificate în PatruFoi Scriitor. Toate cele 4 dicționare (RO, EN-UK,
                EN-US, FR) sunt incluse local și funcționează complet offline.
              </p>
            </div>
            <div className="grid grid-cols-2 gap-1.5">
              {SPELL_LANG_OPTIONS.map((opt) => {
                const checked = settings.spellLanguages.includes(opt.code);
                return (
                  <label
                    key={opt.code}
                    className="flex items-center gap-2 px-2.5 py-1.5 rounded-lg border border-line hover:bg-surface-2 cursor-pointer"
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => {
                        const next = checked
                          ? settings.spellLanguages.filter((l) => l !== opt.code)
                          : [...settings.spellLanguages, opt.code];
                        onChangeSpellLanguages(next);
                      }}
                      className="accent-blue-600 cursor-pointer"
                    />
                    <span className="text-ink">{opt.label}</span>
                  </label>
                );
              })}
            </div>
          </section>
        </div>

        {/* Footer */}
        <div className="flex justify-end px-5 py-3 border-t border-line bg-surface-2/40">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 rounded-lg bg-accent text-white text-xs font-medium hover:opacity-90 cursor-pointer transition"
          >
            Închide
          </button>
        </div>
      </div>
    </div>
  );
};
