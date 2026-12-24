import React from 'react';
import {
  CircleHelp,
  FileText,
  FolderOpen,
  Images,
  Clock,
  Info,
  RotateCcw,
  Trash2,
  Moon,
  Settings,
  Sun,
  ShieldCheck,
} from 'lucide-react';
import type { AppTheme, AutosaveEntry, DocumentKind, RecentFile } from '@shared/types';
import { APP_NAME, APP_TAGLINE, MODULE_NAMES } from '@shared/app-info';
import { cleanDisplayPath } from '@shared/display-path';
import { isModuleComingSoon } from '../modules/registry';
import { InstantTooltipHost } from './InstantTooltipHost';
import logoLight from '../assets/logo.svg';
import logoDark from '../assets/logo-dark.svg';
import iconDocsLight from '../assets/modules/modul-scriitor.svg';
import iconDocsDark from '../assets/modules/modul-scriitor-dark.svg';
import iconPdfLight from '../assets/modules/modul-pdf.svg';
import iconPdfDark from '../assets/modules/modul-pdf-dark.svg';
import iconSheetsLight from '../assets/modules/modul-tabel.svg';
import iconSheetsDark from '../assets/modules/modul-tabel-dark.svg';
import iconSlidesLight from '../assets/modules/modul-prezentari.svg';
import iconSlidesDark from '../assets/modules/modul-prezentari-dark.svg';

interface HomeLauncherProps {
  theme: AppTheme;
  recentFiles: RecentFile[];
  autosaves: AutosaveEntry[];
  onToggleTheme: () => void;
  onOpenSettings: () => void;
  onOpenHelp: () => void;
  onOpenAbout: () => void;
  onNewDocument: (kind: DocumentKind) => void;
  onOpenTemplates: () => void;
  onOpenImagesToPdf: () => void;
  onOpenDialog: (kind?: DocumentKind) => void;
  onOpenRecent: (file: RecentFile) => void;
  onRemoveRecent: (path: string) => void;
  onClearRecent: () => void;
  onRestoreAutosave: (docId: string) => void;
  onDiscardAutosave: (docId: string) => void;
  statusMessage?: string | null;
}

function moduleIconFor(kind: DocumentKind, isDark: boolean): { src: string; label: string } {
  switch (kind) {
    case 'pdf':
      return { src: isDark ? iconPdfDark : iconPdfLight, label: MODULE_NAMES.pdf.full };
    case 'sheets':
      return { src: isDark ? iconSheetsDark : iconSheetsLight, label: MODULE_NAMES.sheets.full };
    case 'slides':
      return { src: isDark ? iconSlidesDark : iconSlidesLight, label: MODULE_NAMES.slides.full };
    default:
      return { src: isDark ? iconDocsDark : iconDocsLight, label: MODULE_NAMES.docs.full };
  }
}

export function truncateMiddlePath(fullPath: string, maxLen = 58): string {
  if (fullPath.length <= maxLen) return fullPath;
  const sep = fullPath.includes('\\') ? '\\' : '/';
  const parts = fullPath.split(/[\\/]/).filter((p) => p.length > 0);
  if (parts.length >= 4) {
    const prefix = `${parts[0]}${sep}${parts[1]}`;
    const suffix = `${parts[parts.length - 2]}${sep}${parts[parts.length - 1]}`;
    const candidate = `${prefix}${sep}…${sep}${suffix}`;
    if (candidate.length <= maxLen) return candidate;
  }
  const head = Math.max(8, Math.floor((maxLen - 1) * 0.42));
  const tail = Math.max(12, maxLen - 1 - head);
  return `${fullPath.slice(0, head)}…${fullPath.slice(fullPath.length - tail)}`;
}

export const HomeLauncher: React.FC<HomeLauncherProps> = ({
  theme,
  recentFiles,
  autosaves,
  onToggleTheme,
  onOpenSettings,
  onOpenHelp,
  onOpenAbout,
  onNewDocument,
  onOpenTemplates,
  onOpenImagesToPdf,
  onOpenDialog,
  onOpenRecent,
  onRemoveRecent,
  onClearRecent,
  onRestoreAutosave,
  onDiscardAutosave,
  statusMessage,
}) => {
  const isDark = theme === 'dark';

  const moduleCards: Array<{
    kind: DocumentKind;
    title: string;
    subtitle: string;
    icon: string;
    comingSoon?: boolean;
  }> = [
    {
      kind: 'docs',
      title: MODULE_NAMES.docs.short,
      subtitle: 'Document .docx',
      icon: isDark ? iconDocsDark : iconDocsLight,
      comingSoon: isModuleComingSoon('docs'),
    },
    {
      kind: 'pdf',
      title: MODULE_NAMES.pdf.short,
      subtitle: 'Document .pdf',
      icon: isDark ? iconPdfDark : iconPdfLight,
      comingSoon: isModuleComingSoon('pdf'),
    },
    {
      kind: 'slides',
      title: MODULE_NAMES.slides.short,
      subtitle: 'Prezentare .pptx',
      icon: isDark ? iconSlidesDark : iconSlidesLight,
      comingSoon: isModuleComingSoon('slides'),
    },
    {
      kind: 'sheets',
      title: MODULE_NAMES.sheets.short,
      subtitle: 'Foaie .xlsx',
      icon: isDark ? iconSheetsDark : iconSheetsLight,
      comingSoon: isModuleComingSoon('sheets'),
    },
  ];

  return (
    <div className="h-full flex flex-col bg-app text-ink">
      {/* Top header */}
      <header className="flex items-center justify-between px-8 py-4 border-b bg-surface border-line">
        <div className="flex items-center gap-3">
          <img
            src={isDark ? logoDark : logoLight}
            alt={APP_NAME}
            className="w-8 h-8 shrink-0"
            draggable={false}
          />
          <div>
            <h1 className="text-lg font-semibold leading-tight">{APP_NAME}</h1>
            <p className="text-xs text-ink-2">{APP_TAGLINE}</p>
          </div>
        </div>

        <InstantTooltipHost className="flex items-center gap-3">
          <span
            className="inline-flex items-center gap-1.5 text-xs px-2.5 py-1 rounded-full font-medium bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950 dark:text-emerald-300 dark:border-emerald-800"
            title="Aplicația funcționează complet offline, fără internet"
          >
            <ShieldCheck className="w-3.5 h-3.5" />
            Offline
          </span>
          <button
            type="button"
            onClick={onOpenAbout}
            title="Despre PatruFoi"
            aria-label="Despre"
            className="p-2 rounded-lg border border-line bg-surface hover:bg-surface-2 text-ink-2 hover:text-ink transition cursor-pointer"
          >
            <Info className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={onOpenHelp}
            title="Ajutor (F1)"
            aria-label="Ajutor"
            className="p-2 rounded-lg border border-line bg-surface hover:bg-surface-2 text-ink-2 hover:text-ink transition cursor-pointer"
          >
            <CircleHelp className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={onOpenSettings}
            title="Setări"
            aria-label="Setări"
            className="p-2 rounded-lg border border-line bg-surface hover:bg-surface-2 text-ink-2 hover:text-ink transition cursor-pointer"
          >
            <Settings className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={onToggleTheme}
            title="Schimbă tema"
            className="p-2 rounded-lg border border-line bg-surface hover:bg-surface-2 text-ink-2 hover:text-ink transition cursor-pointer"
          >
            {isDark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
          </button>
        </InstantTooltipHost>
      </header>

      {/* Main content */}
      <main className="flex-1 overflow-y-auto px-8 py-8 max-w-5xl min-[1600px]:max-w-[1100px] w-full mx-auto space-y-8">
        {statusMessage && (
          <div className="px-4 py-3 rounded-lg bg-amber-50 border border-amber-200 text-amber-900 dark:bg-amber-950/40 dark:border-amber-800 dark:text-amber-200 text-sm">
            {statusMessage}
          </div>
        )}

        {/* All 4 PatruFoi modules: Scriitor · PDF · Prezentări · Tabel */}
        <section>
          <h2 className="text-xs font-semibold uppercase tracking-wider mb-3 text-ink-2">
            Module
          </h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            {moduleCards.map((card) => (
              <button
                key={card.kind}
                type="button"
                onClick={() => onNewDocument(card.kind)}
                className={`group text-left p-5 rounded-xl border bg-surface border-line transition shadow-xs cursor-pointer ${
                  card.comingSoon
                    ? 'opacity-60 hover:opacity-75'
                    : 'hover:border-accent hover:shadow-sm'
                }`}
              >
                <div className="flex items-start justify-between gap-2 mb-3.5">
                  <img
                    src={card.icon}
                    alt={card.title}
                    className="w-10 h-10 shrink-0"
                    draggable={false}
                  />
                  {card.comingSoon && (
                    <span className="text-[11px] font-medium px-2 py-0.5 rounded-full bg-surface-2 text-ink-2 border border-line">
                      În curând
                    </span>
                  )}
                </div>
                <div className="font-semibold text-base text-ink">{card.title}</div>
                <div className="text-xs mt-1 text-ink-2">{card.subtitle}</div>
              </button>
            ))}
          </div>
        </section>

        {/* Open or transform */}
        <section>
          <h2 className="text-xs font-semibold uppercase tracking-wider mb-3 text-ink-2">
            Deschide sau transformă
          </h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <button
              type="button"
              onClick={() => onOpenDialog()}
              className="flex items-center gap-3 px-4 py-3.5 rounded-xl border bg-surface border-line hover:border-accent hover:shadow-xs transition text-left cursor-pointer"
            >
              <div className="w-9 h-9 rounded-lg bg-accent/12 text-accent flex items-center justify-center shrink-0">
                <FolderOpen className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="font-medium text-sm text-ink">Deschide fișier</div>
                <div className="text-xs text-ink-2 truncate">Document Word, PDF sau text (.txt) din calculator</div>
              </div>
            </button>

            <button
              type="button"
              onClick={onOpenTemplates}
              data-testid="pf-open-templates-btn"
              className="flex items-center gap-3 px-4 py-3.5 rounded-xl border bg-surface border-line hover:border-accent hover:shadow-xs transition text-left cursor-pointer"
            >
              <div className="w-9 h-9 rounded-lg bg-accent/12 text-accent flex items-center justify-center shrink-0">
                <FileText className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="font-medium text-sm text-ink">Din șablon</div>
                <div className="text-xs text-ink-2 truncate">Documente, tabele și prezentări</div>
              </div>
            </button>

            <button
              type="button"
              onClick={() => onOpenDialog('pdf')}
              className="flex items-center gap-3 px-4 py-3.5 rounded-xl border bg-surface border-line hover:border-accent hover:shadow-xs transition text-left cursor-pointer"
            >
              <img
                src={isDark ? iconPdfDark : iconPdfLight}
                alt={MODULE_NAMES.pdf.full}
                className="w-9 h-9 shrink-0"
                draggable={false}
              />
              <div className="min-w-0">
                <div className="font-medium text-sm text-ink">Deschide PDF</div>
                <div className="text-xs text-ink-2 truncate">Citește, rotește, ordonează sau combină pagini</div>
              </div>
            </button>

            <button
              type="button"
              onClick={onOpenImagesToPdf}
              data-testid="pf-open-images-to-pdf-btn"
              className="flex items-center gap-3 px-4 py-3.5 rounded-xl border bg-surface border-line hover:border-accent hover:shadow-xs transition text-left cursor-pointer"
            >
              <div className="w-9 h-9 rounded-lg bg-accent/12 text-accent flex items-center justify-center shrink-0">
                <Images className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="font-medium text-sm text-ink">Creează PDF din poze</div>
                <div className="text-xs text-ink-2 truncate">JPG sau PNG → PDF A4</div>
              </div>
            </button>
          </div>
        </section>

        {/* Recovered documents (P1-8) */}
        {autosaves.length > 0 && (
          <section data-testid="pf-recovered-docs">
            <h2 className="text-xs font-semibold uppercase tracking-wider flex items-center gap-2 mb-3 text-amber-700 dark:text-amber-400">
              <RotateCcw className="w-4 h-4" />
              Documente recuperate
            </h2>
            <div className="rounded-xl border divide-y overflow-hidden bg-amber-50/70 border-amber-200 divide-amber-200/70 dark:bg-amber-950/30 dark:border-amber-800/70 dark:divide-amber-900/60">
              {autosaves.map((item) => (
                <div
                  key={item.docId}
                  className="flex items-center justify-between gap-4 px-4 py-3"
                >
                  <div className="min-w-0">
                    <div className="font-medium text-sm truncate">{item.fileName}</div>
                    <div className="text-xs text-ink-2 truncate" title={item.filePath ?? undefined}>
                      Salvat automat:{' '}
                      {new Date(item.savedAt).toLocaleString('ro-RO', {
                        dateStyle: 'short',
                        timeStyle: 'short',
                      })}
                      {item.filePath ? ` • ${truncateMiddlePath(cleanDisplayPath(item.filePath))}` : ''}
                    </div>
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={() => onRestoreAutosave(item.docId)}
                      className="px-3 py-1.5 rounded-lg bg-accent hover:opacity-90 text-white text-xs font-medium transition cursor-pointer"
                    >
                      Restaurează
                    </button>
                    <button
                      type="button"
                      onClick={() => onDiscardAutosave(item.docId)}
                      className="px-3 py-1.5 rounded-lg border border-line-strong bg-surface text-ink-2 hover:text-ink hover:bg-surface-2 text-xs font-medium transition cursor-pointer"
                    >
                      Renunță
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </section>
        )}

        {/* Recent files */}
        <section>
          <div className="flex items-center justify-between mb-3">
            <h2 className="text-xs font-semibold uppercase tracking-wider flex items-center gap-2 text-ink-2">
              <Clock className="w-4 h-4" />
              Fișiere recente
            </h2>
            {recentFiles.length > 0 && (
              <button
                type="button"
                onClick={onClearRecent}
                className="text-xs text-ink-2 hover:text-red-600 dark:hover:text-red-400 transition cursor-pointer"
              >
                Golește lista
              </button>
            )}
          </div>

          {recentFiles.length === 0 ? (
            <div className="p-8 rounded-xl border border-dashed text-center text-sm border-line-strong text-ink-2 bg-surface">
              Nu ai fișiere recente încă. Creează un document sau deschide un fișier <code>.docx</code> sau <code>.pdf</code>.
            </div>
          ) : (
            <div className="rounded-xl border divide-y overflow-hidden bg-surface border-line divide-line">
              {recentFiles.map((file) => {
                const { src, label } = moduleIconFor(file.kind, isDark);
                return (
                  <div
                    key={file.path}
                    className="flex items-center justify-between px-4 py-3 hover:bg-surface-2/70 transition"
                  >
                    <button
                      type="button"
                      onClick={() => onOpenRecent(file)}
                      className="flex items-center gap-3 flex-1 min-w-0 text-left cursor-pointer"
                    >
                      <img
                        src={src}
                        alt={label}
                        title={label}
                        className="w-5 h-5 shrink-0"
                        draggable={false}
                      />
                      <div className="min-w-0">
                        <div className="font-medium text-sm truncate text-ink">{file.name}</div>
                        <div className="text-xs truncate text-ink-2" title={file.path}>
                          {truncateMiddlePath(cleanDisplayPath(file.path))}
                        </div>
                      </div>
                    </button>
                    <div className="flex items-center gap-3 ml-4 shrink-0">
                      <span className="text-xs text-ink-2">
                        {new Date(file.lastOpened).toLocaleDateString('ro-RO')}
                      </span>
                      <button
                        type="button"
                        onClick={() => onRemoveRecent(file.path)}
                        title="Elimină din recente"
                        className="p-1.5 rounded hover:bg-red-100 hover:text-red-600 dark:hover:bg-red-950/60 dark:hover:text-red-400 text-ink-2 transition cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </section>
      </main>
    </div>
  );
};
