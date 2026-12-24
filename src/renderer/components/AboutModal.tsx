import React, { useEffect, useState } from 'react';
import { Check, Copy, Info, ShieldCheck, X } from 'lucide-react';
import type { AppTheme } from '@shared/types';
import { APP_NAME, MODULE_NAMES } from '@shared/app-info';
import { isModuleComingSoon } from '../modules/registry';
import logoLight from '../assets/logo.svg';
import logoDark from '../assets/logo-dark.svg';
import iconDocsLight from '../assets/modules/modul-scriitor.svg';
import iconDocsDark from '../assets/modules/modul-scriitor-dark.svg';
import iconPdfLight from '../assets/modules/modul-pdf.svg';
import iconPdfDark from '../assets/modules/modul-pdf-dark.svg';
import iconSlidesLight from '../assets/modules/modul-prezentari.svg';
import iconSlidesDark from '../assets/modules/modul-prezentari-dark.svg';
import iconSheetsLight from '../assets/modules/modul-tabel.svg';
import iconSheetsDark from '../assets/modules/modul-tabel-dark.svg';

interface AboutModalProps {
  version: string;
  theme: AppTheme;
  onClose: () => void;
  onCopyUrl: (url: string) => void;
}

const GITHUB_URL = 'https://github.com/cbchinaski/patrufoi';

const THIRD_PARTY_LICENSES: Array<{ name: string; license: string }> = [
  { name: 'Electron', license: 'MIT' },
  { name: 'React & ReactDOM', license: 'MIT' },
  { name: 'TipTap & ProseMirror', license: 'MIT' },
  { name: 'PDF.js (pdfjs-dist)', license: 'Apache-2.0' },
  { name: 'docx', license: 'MIT' },
  { name: 'mammoth', license: 'BSD-2-Clause' },
  { name: 'JSZip', license: 'MIT / GPL-3.0' },
  { name: 'Lucide Icons', license: 'ISC' },
  { name: 'Tailwind CSS', license: 'MIT' },
  { name: 'lopdf', license: 'MIT' },
  { name: 'serde & serde_json', license: 'MIT / Apache-2.0' },
  { name: 'Dicționar românesc (rospell)', license: 'MPL-1.1 / LGPL-2.1 / GPL-2.0' },
  { name: 'Dicționare engleză US/UK (SCOWL)', license: 'MIT-like / BSD' },
  { name: 'Dicționar francez (Dicollecte)', license: 'MPL-2.0' },
];

export const AboutModal: React.FC<AboutModalProps> = ({
  version,
  theme,
  onClose,
  onCopyUrl,
}) => {
  const [copied, setCopied] = useState(false);
  const isDark = theme === 'dark';

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  const modules = [
    {
      name: MODULE_NAMES.docs.full,
      desc: 'Documente .docx, .md și .txt, export PDF, tipărire',
      icon: isDark ? iconDocsDark : iconDocsLight,
      ready: !isModuleComingSoon('docs'),
    },
    {
      name: MODULE_NAMES.pdf.full,
      desc: 'Citire, adnotări, formulare, tipărire, pagini',
      icon: isDark ? iconPdfDark : iconPdfLight,
      ready: !isModuleComingSoon('pdf'),
    },
    {
      name: MODULE_NAMES.slides.full,
      desc: 'Slide-uri, tranziții, export .pptx și PDF',
      icon: isDark ? iconSlidesDark : iconSlidesLight,
      ready: !isModuleComingSoon('slides'),
    },
    {
      name: MODULE_NAMES.sheets.full,
      desc: 'Formule, grafice, foi legate, .xlsx și .csv',
      icon: isDark ? iconSheetsDark : iconSheetsLight,
      ready: !isModuleComingSoon('sheets'),
    },
  ];

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label={`Despre ${APP_NAME}`}
        data-testid="pf-about-modal"
        className="w-full max-w-lg max-h-[85vh] flex flex-col rounded-xl border border-line bg-surface text-ink shadow-xl overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-line shrink-0">
          <div className="flex items-center gap-2">
            <Info className="w-4 h-4 text-ink-2" />
            <h2 className="text-sm font-semibold">Despre {APP_NAME}</h2>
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
        <div className="flex-1 overflow-y-auto p-5 space-y-5 text-xs">
          {/* App identity */}
          <div className="flex items-center gap-3.5">
            <img
              src={isDark ? logoDark : logoLight}
              alt={APP_NAME}
              className="w-11 h-11 shrink-0"
              draggable={false}
            />
            <div className="min-w-0">
              <div className="flex items-center gap-2 flex-wrap">
                <span className="text-base font-semibold text-ink">{APP_NAME}</span>
                <span
                  data-testid="pf-about-version"
                  className="px-2 py-0.5 rounded-full bg-surface-2 border border-line text-[11px] font-medium text-ink-2"
                >
                  v{version}
                </span>
              </div>
              <p className="text-ink-2 mt-0.5">
                Suită de tip Office, gratuită și 100% offline, dedicată atât elevilor, cât și
                adulților — fără internet, fără cont, fără AI.
              </p>
            </div>
          </div>

          <div className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950 dark:text-emerald-300 dark:border-emerald-800 text-[11px] font-medium">
            <ShieldCheck className="w-3.5 h-3.5" />
            100% local • Licență MIT • Autor: Claudiu Banu
          </div>

          {/* The 4 modules */}
          <section className="space-y-2">
            <div className="text-[11px] font-semibold uppercase tracking-wider text-ink-2">
              Cele 4 module
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              {modules.map((m) => (
                <div
                  key={m.name}
                  className={`flex items-center gap-2.5 p-2.5 rounded-lg border border-line bg-surface-2/35 ${
                    m.ready ? '' : 'opacity-65'
                  }`}
                >
                  <img src={m.icon} alt={m.name} className="w-6 h-6 shrink-0" draggable={false} />
                  <div className="min-w-0">
                    <div className="font-medium text-ink truncate">{m.name}</div>
                    <div className="text-[11px] text-ink-2 truncate">{m.desc}</div>
                  </div>
                </div>
              ))}
            </div>
          </section>

          {/* Version check without network (F22) */}
          <section className="p-3.5 rounded-lg border border-line bg-surface-2/40 space-y-2">
            <div className="font-medium text-ink">Versiune nouă?</div>
            <p className="text-ink-2 leading-relaxed">
              Ai versiunea <strong className="text-ink">{version}</strong>. Versiunile noi sunt
              publicate pe <span className="font-medium text-ink">github.com/cbchinaski/patrufoi</span>.
              Aplicația nu se conectează singură la internet.
            </p>
            <button
              type="button"
              onClick={() => {
                onCopyUrl(GITHUB_URL);
                setCopied(true);
                window.setTimeout(() => setCopied(false), 2500);
              }}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-line-strong bg-surface hover:bg-surface-2 text-ink font-medium cursor-pointer transition"
            >
              {copied ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-600" />
                  <span>Link copiat!</span>
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" />
                  <span>Copiază linkul GitHub</span>
                </>
              )}
            </button>
          </section>

          {/* Third-party licenses (F21) */}
          <details className="rounded-lg border border-line bg-surface-2/25 px-3.5 py-2.5">
            <summary className="font-medium text-ink cursor-pointer select-none">
              Licențe componente terțe ({THIRD_PARTY_LICENSES.length})
            </summary>
            <ul className="mt-2.5 divide-y divide-line border-t border-line">
              {THIRD_PARTY_LICENSES.map((item) => (
                <li key={item.name} className="flex items-center justify-between py-1.5 gap-3">
                  <span className="text-ink">{item.name}</span>
                  <span className="text-ink-2 font-mono text-[11px] shrink-0">{item.license}</span>
                </li>
              ))}
            </ul>
          </details>
        </div>

        {/* Footer */}
        <div className="flex justify-end px-5 py-3 border-t border-line bg-surface-2/40 shrink-0">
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
