import React, { useEffect, useRef, useState } from 'react';
import { Lock, X } from 'lucide-react';

export interface PdfPasswordModalProps {
  fileName: string;
  incorrectPassword: boolean;
  onSubmit: (password: string) => void;
  onCancel: () => void;
}

export const PdfPasswordModal: React.FC<PdfPasswordModalProps> = ({
  fileName,
  incorrectPassword,
  onSubmit,
  onCancel,
}) => {
  const [password, setPassword] = useState('');
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    inputRef.current?.focus();
  }, [incorrectPassword]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onCancel();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onCancel]);

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!password) return;
    onSubmit(password);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="pdf-password-title"
      data-testid="pdf-password-modal"
    >
      <div className="w-full max-w-md rounded-xl border border-line bg-surface shadow-xl overflow-hidden">
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-line">
          <div className="flex items-center gap-2 text-ink">
            <Lock size={17} className="text-accent shrink-0" />
            <h2 id="pdf-password-title" className="text-sm font-semibold">
              PDF protejat cu parolă
            </h2>
          </div>
          <button
            type="button"
            onClick={onCancel}
            className="p-1 rounded-md text-ink-2 hover:bg-surface-2 cursor-pointer"
            aria-label="Închide"
          >
            <X size={16} />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-5 flex flex-col gap-3.5">
          <p className="text-xs text-ink-2 leading-relaxed">
            Fișierul <span className="font-medium text-ink">„{fileName}”</span> necesită o parolă
            pentru a fi deschis.
          </p>

          <div className="flex flex-col gap-1.5">
            <label htmlFor="pdf-password-input" className="text-xs font-medium text-ink">
              Parolă
            </label>
            <input
              id="pdf-password-input"
              ref={inputRef}
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              placeholder="Introdu parola documentului..."
              autoComplete="off"
              data-testid="pdf-password-input"
              className="w-full px-3 py-2 text-sm rounded-lg border border-line bg-bg text-ink focus:outline-none focus:ring-2 focus:ring-accent"
            />
          </div>

          {incorrectPassword && (
            <p
              role="alert"
              data-testid="pdf-password-error"
              className="text-xs text-red-600 dark:text-red-400 font-medium"
            >
              Parolă incorectă. Încearcă din nou.
            </p>
          )}

          <div className="flex items-center justify-end gap-2 pt-1">
            <button
              type="button"
              onClick={onCancel}
              data-testid="pdf-password-cancel"
              className="px-3.5 py-1.5 text-xs font-medium rounded-lg border border-line text-ink hover:bg-surface-2 cursor-pointer"
            >
              Anulează
            </button>
            <button
              type="submit"
              disabled={!password}
              data-testid="pdf-password-submit"
              className="px-4 py-1.5 text-xs font-medium rounded-lg bg-accent text-white hover:opacity-90 disabled:opacity-45 cursor-pointer"
            >
              Deschide
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
