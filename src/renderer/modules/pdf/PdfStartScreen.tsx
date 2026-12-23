import React from 'react';
import { ArrowLeft, FolderOpen, Images } from 'lucide-react';
import type { AppTheme } from '@shared/types';
import { MODULE_NAMES } from '@shared/app-info';
import { InstantTooltipHost } from '../../components/InstantTooltipHost';
import iconPdfLight from '../../assets/modules/modul-pdf.svg';
import iconPdfDark from '../../assets/modules/modul-pdf-dark.svg';

export interface PdfStartScreenProps {
  theme: AppTheme;
  onBack: () => void;
  onOpenPdf: () => void;
  onImagesToPdf: () => void;
}

export const PdfStartScreen: React.FC<PdfStartScreenProps> = ({
  theme,
  onBack,
  onOpenPdf,
  onImagesToPdf,
}) => {
  const isDark = theme === 'dark';

  return (
    <div className="h-full flex flex-col bg-app text-ink">
      <InstantTooltipHost>
        <header className="flex items-center gap-2 px-3 py-1.5 border-b select-none bg-surface border-line">
          <button
            type="button"
            onClick={onBack}
            title="Înapoi la Home"
            className="p-1.5 rounded-md border border-transparent hover:bg-surface-2 text-ink-2 hover:text-ink transition cursor-pointer"
          >
            <ArrowLeft className="w-4 h-4" />
          </button>
          <span className="text-sm font-medium text-ink">{MODULE_NAMES.pdf.full}</span>
        </header>
      </InstantTooltipHost>

      <main className="flex-1 flex items-center justify-center px-8 py-10 overflow-y-auto">
        <div className="w-full max-w-2xl space-y-8">
          <div className="flex flex-col items-center text-center gap-3">
            <img
              src={isDark ? iconPdfDark : iconPdfLight}
              alt={MODULE_NAMES.pdf.full}
              className="w-14 h-14 shrink-0"
              draggable={false}
            />
            <h1 className="text-2xl font-semibold text-ink">{MODULE_NAMES.pdf.full}</h1>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <button
              type="button"
              onClick={onOpenPdf}
              data-testid="pf-pdf-start-open"
              className="group text-left p-5 rounded-xl border bg-surface border-line hover:border-accent hover:shadow-sm transition shadow-xs cursor-pointer"
            >
              <div className="w-10 h-10 rounded-lg bg-accent/12 text-accent flex items-center justify-center mb-3.5">
                <FolderOpen className="w-5 h-5" />
              </div>
              <div className="font-semibold text-base text-ink">Deschide un PDF</div>
              <div className="text-xs mt-1 text-ink-2">
                Citește, rotește, ordonează sau combină pagini
              </div>
            </button>

            <button
              type="button"
              onClick={onImagesToPdf}
              data-testid="pf-pdf-start-images"
              className="group text-left p-5 rounded-xl border bg-surface border-line hover:border-accent hover:shadow-sm transition shadow-xs cursor-pointer"
            >
              <div className="w-10 h-10 rounded-lg bg-accent/12 text-accent flex items-center justify-center mb-3.5">
                <Images className="w-5 h-5" />
              </div>
              <div className="font-semibold text-base text-ink">Creează PDF din poze</div>
              <div className="text-xs mt-1 text-ink-2">JPG sau PNG → PDF A4</div>
            </button>
          </div>
        </div>
      </main>
    </div>
  );
};
