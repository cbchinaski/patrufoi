import React, { useCallback, useEffect, useRef, useState } from 'react';
import { X } from 'lucide-react';
import type {
  AppSettings,
  AppTheme,
  AutosaveEntry,
  AutosaveSettings,
  DocumentKind,
  DocxOpenResult,
  PdfInfo,
  ProseMirrorNode,
  RecentFile,
  SheetWorkbook,
  SlideDeck,
  UiScale,
} from '@shared/types';
import { APP_NAME, MODULE_NAMES } from '@shared/app-info';
import { HomeLauncher } from './components/HomeLauncher';
import { SettingsModal } from './components/SettingsModal';
import { HelpModal } from './components/HelpModal';
import { AboutModal } from './components/AboutModal';
import type { TemplateModule, TemplateResult } from './templates/gallery';
import { ImagesToPdfModal } from './components/ImagesToPdfModal';
import { OnboardingModal } from './components/OnboardingModal';
import { PdfStartScreen } from './modules/pdf/PdfStartScreen';
import {
  LazyPdfWorkspace,
  LazySheetsWorkspace,
  LazySlidesWorkspace,
  LazyWordEditor,
  isModuleComingSoon,
} from './modules/registry';

/** Galeria de șabloane se încarcă abia când e cerută. */
const LazyTemplateModal = React.lazy(() =>
  import('./components/TemplateModal').then((m) => ({ default: m.TemplateModal })),
);

type ActiveView =
  | { kind: 'home' }
  | { kind: 'pdf-start' }
  | {
      kind: 'docs';
      filePath?: string;
      fileName?: string;
      html?: string;
      content?: ProseMirrorNode;
      warnings?: string[];
      originalId?: string;
      targetHash?: string;
      docId?: string;
      isRecovered?: boolean;
      /** Document nou din șablon: cheia care repornește editorul. */
      templateKey?: number;
      pageSettings?: AutosaveSettings;
      markdownFrontmatter?: string;
    }
  | { kind: 'pdf'; filePath: string; fileName: string; pdfData: Uint8Array; pdfInfo?: PdfInfo }
  | {
      kind: 'slides';
      filePath?: string;
      fileName?: string;
      deck?: SlideDeck;
      warnings?: string[];
      docId?: string;
      isRecovered?: boolean;
      templateKey?: number;
    }
  | {
      kind: 'sheets';
      filePath?: string;
      fileName?: string;
      workbook?: SheetWorkbook;
      originalId?: string;
      targetHash?: string;
      warnings?: string[];
      docId?: string;
      isRecovered?: boolean;
      templateKey?: number;
    };

class ModuleErrorBoundary extends React.Component<
  { onReset: () => void; children: React.ReactNode },
  { error: Error | null }
> {
  state: { error: Error | null } = { error: null };

  static getDerivedStateFromError(error: Error) {
    return { error };
  }

  render() {
    if (this.state.error) {
      return (
        <div className="h-full flex flex-col items-center justify-center p-8 bg-slate-50 text-slate-900 gap-4">
          <h2 className="text-lg font-semibold text-red-700">A apărut o eroare în modul</h2>
          <pre className="max-w-xl w-full p-4 rounded-lg bg-red-50 border border-red-200 text-xs text-red-900 overflow-auto">
            {this.state.error.message}
          </pre>
          <button
            onClick={() => {
              this.setState({ error: null });
              this.props.onReset();
            }}
            className="px-4 py-2 rounded-lg bg-blue-600 text-white text-sm font-medium cursor-pointer"
          >
            Înapoi la Home
          </button>
        </div>
      );
    }
    return this.props.children;
  }
}

export const App: React.FC = () => {
  const [settings, setSettings] = useState<AppSettings>({
    theme: 'light',
    autoSaveEnabled: true,
    spellLanguages: ['ro'],
    uiScale: 100,
  });
  const [settingsOpen, setSettingsOpen] = useState<boolean>(false);
  const [helpOpen, setHelpOpen] = useState<boolean>(false);
  const [aboutOpen, setAboutOpen] = useState<boolean>(false);
  const [templates, setTemplates] = useState<{ module?: TemplateModule } | null>(null);
  const templateCountRef = useRef(0);
  const [imagesToPdfOpen, setImagesToPdfOpen] = useState<boolean>(false);
  const [onboardingOpen, setOnboardingOpen] = useState<boolean>(false);
  const [appVersion, setAppVersion] = useState<string>('0.6.0');
  const [recentFiles, setRecentFiles] = useState<RecentFile[]>([]);
  const [autosaves, setAutosaves] = useState<AutosaveEntry[]>([]);
  const [view, setView] = useState<ActiveView>({ kind: 'home' });
  const [statusMessage, setStatusMessage] = useState<string | null>(null);
  const [toast, setToast] = useState<{
    message: string;
    actionLabel?: string;
    onAction?: () => void;
    isError?: boolean;
  } | null>(null);
  const toastTimerRef = useRef<number | null>(null);
  const leaveGuardRef = useRef<(() => Promise<boolean>) | null>(null);

  const registerLeaveGuard = useCallback((fn: (() => Promise<boolean>) | null) => {
    leaveGuardRef.current = fn;
  }, []);

  const canLeave = useCallback(async (): Promise<boolean> => {
    return leaveGuardRef.current ? leaveGuardRef.current() : true;
  }, []);

  const showToast = useCallback(
    (message: string, action?: { label: string; onClick: () => void }) => {
      setToast({
        message,
        actionLabel: action?.label,
        onAction: action?.onClick,
      });
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
      }
      toastTimerRef.current = window.setTimeout(() => {
        setToast(null);
        toastTimerRef.current = null;
      }, 6000);
    },
    [],
  );

  const notifyFileSaved = useCallback(
    (message: string, savedPath: string) => {
      showToast(message, {
        label: 'Arată în folder',
        onClick: () => void window.patrufoi.showItemInFolder(savedPath),
      });
    },
    [showToast],
  );

  /** Eroarea rămâne pe ecran până o închide utilizatorul, până la următorul mesaj sau până pleacă din document. */
  const notifyError = useCallback((message: string) => {
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
      toastTimerRef.current = null;
    }
    setToast({ message, isError: true });
  }, []);

  useEffect(() => {
    setToast((current) => (current?.isError ? null : current));
  }, [view]);

  const refreshRecent = useCallback(async () => {
    const [list, saved] = await Promise.all([
      window.patrufoi.getRecentFiles(),
      window.patrufoi.listAutosaves(),
    ]);
    setRecentFiles(list);
    setAutosaves(saved);
  }, []);

  const applyOpenResult = useCallback(
    async (res: DocxOpenResult) => {
      if (res.canceled) return;
      if (res.error) {
        setStatusMessage(res.error);
        showToast(res.error);
        return;
      }
      setStatusMessage(null);
      if (res.kind === 'pdf' && res.pdfData && res.filePath && res.fileName) {
        setView({
          kind: 'pdf',
          filePath: res.filePath,
          fileName: res.fileName,
          pdfData: new Uint8Array(res.pdfData),
          pdfInfo: res.pdfInfo,
        });
      } else if (res.kind === 'slides' && res.deck) {
        setView({
          kind: 'slides',
          filePath: res.filePath,
          fileName: res.fileName,
          deck: res.deck,
          warnings: res.warnings,
        });
      } else if (res.kind === 'sheets' && res.workbook) {
        setView({
          kind: 'sheets',
          filePath: res.filePath,
          fileName: res.fileName,
          workbook: res.workbook,
          originalId: res.originalId,
          targetHash: res.targetHash,
          warnings: res.warnings,
        });
      } else {
        setView({
          kind: 'docs',
          filePath: res.filePath,
          fileName: res.fileName,
          html: res.html ?? '<p></p>',
          originalId: res.originalId,
          targetHash: res.targetHash,
          pageSettings: res.pageSettings,
          markdownFrontmatter: res.markdownFrontmatter,
          warnings: res.warnings,
        });
      }
      await refreshRecent();
    },
    [refreshRecent, showToast],
  );

  const openPath = useCallback(
    async (filePath: string) => {
      // Legacy 97-2003 formats are never opened, so report the error without prompting to discard current doc
      if (!/\.(doc|xls|ppt)$/i.test(filePath)) {
        if (!(await canLeave())) return;
      }
      const res = await window.patrufoi.openFilePath(filePath);
      await applyOpenResult(res);
    },
    [canLeave, applyOpenResult],
  );

  useEffect(() => {
    void (async () => {
      const [s, r, a, ver] = await Promise.all([
        window.patrufoi.getSettings(),
        window.patrufoi.getRecentFiles(),
        window.patrufoi.listAutosaves(),
        window.patrufoi.getAppVersion(),
      ]);
      setSettings(s);
      if (s.tutorialSeen === false) {
        setOnboardingOpen(true);
      }
      setRecentFiles(r);
      setAutosaves(a);
      setAppVersion(ver);
    })();

    const unsubFile = window.patrufoi.onOpenFileFromOS((filePath) => {
      void openPath(filePath);
    });
    void window.patrufoi.takePendingFile().then((pending) => {
      if (pending) void openPath(pending);
    });
    const unsubSpell = window.patrufoi.onSpellLanguagesChanged((langs) => {
      setSettings((prev) => ({ ...prev, spellLanguages: langs }));
    });
    const unsubExternal = window.patrufoi.onExternalLinkBlocked(() => {
      showToast('Link extern copiat în clipboard (aplicația funcționează offline)');
    });
    return () => {
      unsubFile();
      unsubSpell();
      unsubExternal();
    };
  }, [openPath, showToast]);

  useEffect(() => {
    document.documentElement.dataset.theme = settings.theme;
  }, [settings.theme]);

  useEffect(() => {
    if (view.kind === 'home') {
      void window.patrufoi.setWindowTitle(APP_NAME);
    }
  }, [view.kind]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'F1') {
        e.preventDefault();
        setHelpOpen((prev) => !prev);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  useEffect(() => {
    return () => {
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
      }
    };
  }, []);

  const handleToggleTheme = async () => {
    const next = settings.theme === 'light' ? 'dark' : 'light';
    const updated = await window.patrufoi.setTheme(next);
    setSettings(updated);
  };

  const handleSetTheme = async (theme: AppTheme) => {
    setSettings((prev) => ({ ...prev, theme }));
    const updated = await window.patrufoi.setTheme(theme);
    setSettings(updated);
  };

  const handleSetUiScale = async (scale: UiScale) => {
    setSettings((prev) => ({ ...prev, uiScale: scale }));
    const updated = await window.patrufoi.setUiScale(scale);
    setSettings(updated);
  };

  const handleSetAutoSave = async (enabled: boolean) => {
    setSettings((prev) => ({ ...prev, autoSaveEnabled: enabled }));
    const updated = await window.patrufoi.setAutoSave(enabled);
    setSettings(updated);
  };

  const handleSetSpellLanguages = async (langs: string[]) => {
    setSettings((prev) => ({ ...prev, spellLanguages: langs }));
    const updated = await window.patrufoi.setSpellLanguages(langs);
    setSettings(updated);
  };

  const handleOpenDialog = async (kind?: DocumentKind) => {
    if (!(await canLeave())) return;
    const res = await window.patrufoi.openFileDialog(kind);
    await applyOpenResult(res);
  };

  const handleRestoreAutosave = async (docId: string) => {
    const doc = await window.patrufoi.readAutosave(docId);
    if (!doc) {
      await refreshRecent();
      showToast('Fișierul recuperat nu mai este disponibil.');
      return;
    }
    setStatusMessage(null);
    if (doc.kind === 'slides' && doc.data) {
      try {
        const deck = JSON.parse(doc.data) as SlideDeck;
        setView({
          kind: 'slides',
          filePath: doc.filePath ?? undefined,
          fileName: doc.fileName,
          deck,
          docId: doc.docId,
          isRecovered: true,
        });
      } catch {
        showToast('Prezentarea recuperată este coruptă.');
      }
      return;
    }
    if (doc.kind === 'sheets' && doc.data) {
      try {
        const workbook = JSON.parse(doc.data) as SheetWorkbook;
        setView({
          kind: 'sheets',
          filePath: doc.filePath ?? undefined,
          fileName: doc.fileName,
          workbook,
          originalId: doc.originalId,
          targetHash: doc.targetHash,
          docId: doc.docId,
          isRecovered: true,
        });
      } catch {
        showToast('Tabelul recuperat este corupt.');
      }
      return;
    }
    setView({
      kind: 'docs',
      filePath: doc.filePath ?? undefined,
      fileName: doc.fileName,
      html: doc.html,
      originalId: doc.originalId,
      targetHash: doc.targetHash,
      docId: doc.docId,
      isRecovered: true,
      pageSettings: {
        headerText: doc.headerText,
        footerText: doc.footerText,
        showPageNumbers: doc.showPageNumbers,
        pageNumberPosition: doc.pageNumberPosition,
        pageNumberFormat: doc.pageNumberFormat,
        pageNumberAlign: doc.pageNumberAlign,
        hideFirstPageNumber: doc.hideFirstPageNumber,
        pageSize: doc.pageSize,
        orientation: doc.orientation,
        margins: doc.margins,
        page: doc.page,
        docStyle: doc.docStyle,
        headerStyle: doc.headerStyle,
        footerStyle: doc.footerStyle,
      },
    });
  };

  const handleDiscardAutosave = async (docId: string) => {
    await window.patrufoi.clearAutosave(docId);
    await refreshRecent();
  };

  const handleNewDocument = (kind: DocumentKind) => {
    setStatusMessage(null);
    if (isModuleComingSoon(kind)) {
      showToast(`${MODULE_NAMES[kind].full} vine într-o versiune următoare.`);
      return;
    }
    if (kind === 'docs') {
      setView({ kind: 'docs', html: '<p></p>' });
      return;
    }
    if (kind === 'pdf') {
      setView({ kind: 'pdf-start' });
      return;
    }
    if (kind === 'slides') {
      setView({ kind: 'slides' });
      return;
    }
    if (kind === 'sheets') {
      setView({ kind: 'sheets' });
    }
  };

  /** Șablonul devine un document nou, nesalvat; ce e deschis se închide ca la „Nou”. */
  const handleCreateFromTemplate = async (result: TemplateResult) => {
    setTemplates(null);
    if (!(await canLeave())) return;
    setStatusMessage(null);
    const common = {
      fileName: result.fileName,
      isRecovered: true,
      templateKey: (templateCountRef.current += 1),
    };
    if (result.kind === 'docs') setView({ kind: 'docs', content: result.content, ...common });
    else if (result.kind === 'sheets') setView({ kind: 'sheets', workbook: result.workbook, ...common });
    else setView({ kind: 'slides', deck: result.deck, ...common });
  };

  const openSheetTemplates = () => setTemplates({ module: 'sheets' });
  const openSlideTemplates = () => setTemplates({ module: 'slides' });
  const openDocTemplates = () => setTemplates({ module: 'docs' });

  const toastOverlay = toast ? (
    <div
      role={toast.isError ? 'alert' : 'status'}
      aria-live={toast.isError ? 'assertive' : 'polite'}
      data-testid="pf-toast"
      className={`no-print fixed bottom-4 right-4 z-50 flex items-center gap-2.5 max-w-md px-3.5 py-2.5 rounded-lg text-xs shadow-lg border ${
        toast.isError
          ? 'bg-red-800 text-white border-red-600'
          : 'bg-slate-900 text-slate-50 border-slate-700'
      }`}
    >
      <span className="leading-snug">{toast.message}</span>
      {toast.actionLabel && toast.onAction && (
        <button
          type="button"
          onClick={() => {
            toast.onAction?.();
            setToast(null);
          }}
          className="px-2 py-1 rounded bg-white/15 hover:bg-white/25 text-white font-medium cursor-pointer shrink-0 transition"
        >
          {toast.actionLabel}
        </button>
      )}
      <button
        type="button"
        onClick={() => setToast(null)}
        className="p-0.5 rounded hover:bg-slate-800 text-slate-300 cursor-pointer shrink-0"
        title="Închide"
      >
        <X className="w-3.5 h-3.5" />
      </button>
    </div>
  ) : null;

  const globalOverlays = (
    <>
      {helpOpen && <HelpModal onClose={() => setHelpOpen(false)} />}
      {imagesToPdfOpen && (
        <ImagesToPdfModal
          onClose={() => setImagesToPdfOpen(false)}
          onCreatedPdf={(outputPath, pageCount) => {
            setImagesToPdfOpen(false);
            void openPath(outputPath).then(() => {
              notifyFileSaved(
                `PDF creat din ${pageCount} ${pageCount === 1 ? 'poză' : 'poze'}.`,
                outputPath,
              );
            });
          }}
        />
      )}
      {templates && (
        <React.Suspense fallback={null}>
          <LazyTemplateModal
            module={templates.module}
            onClose={() => setTemplates(null)}
            onCreate={(result) => void handleCreateFromTemplate(result)}
          />
        </React.Suspense>
      )}
      {toastOverlay}
    </>
  );

  const moduleLoadingFallback = (
    <div
      data-testid="pf-module-loading"
      className="h-full flex items-center justify-center bg-app text-ink-2 text-sm"
    >
      Se deschide…
    </div>
  );

  if (view.kind === 'pdf-start') {
    return (
      <>
        <PdfStartScreen
          theme={settings.theme}
          onBack={() => {
            setView({ kind: 'home' });
            void refreshRecent();
          }}
          onOpenPdf={() => void handleOpenDialog('pdf')}
          onImagesToPdf={() => setImagesToPdfOpen(true)}
        />
        {globalOverlays}
      </>
    );
  }

  if (view.kind === 'pdf') {
    return (
      <>
        <ModuleErrorBoundary onReset={() => setView({ kind: 'home' })}>
          <React.Suspense fallback={moduleLoadingFallback}>
            <LazyPdfWorkspace
              key={view.filePath}
              filePath={view.filePath}
              fileName={view.fileName}
              initialData={view.pdfData}
              initialInfo={view.pdfInfo}
              theme={settings.theme}
              onBackHome={() => {
                setView({ kind: 'home' });
                void refreshRecent();
              }}
              onToggleTheme={() => void handleToggleTheme()}
              onOpenHelp={() => setHelpOpen(true)}
              onFileChanged={() => void refreshRecent()}
              onOpenTextInDocs={({ fileName, html }) => {
                setView({
                  kind: 'docs',
                  fileName,
                  html,
                  isRecovered: true,
                });
              }}
              registerLeaveGuard={registerLeaveGuard}
            />
          </React.Suspense>
        </ModuleErrorBoundary>
        {globalOverlays}
      </>
    );
  }

  if (view.kind === 'sheets') {
    return (
      <>
        <ModuleErrorBoundary onReset={() => setView({ kind: 'home' })}>
          <React.Suspense fallback={moduleLoadingFallback}>
            <LazySheetsWorkspace
              key={view.templateKey}
              onOpenTemplates={openSheetTemplates}
              initialFilePath={view.filePath}
              initialFileName={view.fileName}
              initialWorkbook={view.workbook}
              initialOriginalId={view.originalId}
              initialTargetHash={view.targetHash}
              initialWarnings={view.warnings}
              initialDocId={view.docId}
              initialDirty={view.isRecovered}
              autoSaveEnabled={settings.autoSaveEnabled}
              theme={settings.theme}
              onBackHome={() => {
                setView({ kind: 'home' });
                void refreshRecent();
              }}
              onToggleTheme={() => void handleToggleTheme()}
              onOpenHelp={() => setHelpOpen(true)}
              onFileChanged={() => void refreshRecent()}
              onNotifySaved={notifyFileSaved}
              onNotifyError={notifyError}
              registerLeaveGuard={registerLeaveGuard}
            />
          </React.Suspense>
        </ModuleErrorBoundary>
        {globalOverlays}
      </>
    );
  }

  if (view.kind === 'slides') {
    return (
      <>
        <ModuleErrorBoundary onReset={() => setView({ kind: 'home' })}>
          <React.Suspense fallback={moduleLoadingFallback}>
            <LazySlidesWorkspace
              key={view.templateKey}
              onOpenTemplates={openSlideTemplates}
              initialFilePath={view.filePath}
              initialFileName={view.fileName}
              initialDeck={view.deck}
              initialWarnings={view.warnings}
              initialDocId={view.docId}
              initialDirty={view.isRecovered}
              autoSaveEnabled={settings.autoSaveEnabled}
              theme={settings.theme}
              onBackHome={() => {
                setView({ kind: 'home' });
                void refreshRecent();
              }}
              onToggleTheme={() => void handleToggleTheme()}
              onOpenHelp={() => setHelpOpen(true)}
              onFileChanged={() => void refreshRecent()}
              onNotifySaved={notifyFileSaved}
              onNotifyError={notifyError}
              registerLeaveGuard={registerLeaveGuard}
            />
          </React.Suspense>
        </ModuleErrorBoundary>
        {globalOverlays}
      </>
    );
  }

  if (view.kind === 'docs') {
    return (
      <>
        <ModuleErrorBoundary onReset={() => setView({ kind: 'home' })}>
          <React.Suspense fallback={moduleLoadingFallback}>
            <LazyWordEditor
              key={view.templateKey}
              onOpenTemplates={openDocTemplates}
              initialFilePath={view.filePath}
              initialFileName={view.fileName}
              initialHtml={view.html}
              initialOriginalId={view.originalId}
              initialTargetHash={view.targetHash}
              initialContent={view.content}
              initialWarnings={view.warnings}
              initialDocId={view.docId}
              initialDirty={view.isRecovered}
              initialPageSettings={view.pageSettings}
              initialMarkdownFrontmatter={view.markdownFrontmatter}
              theme={settings.theme}
              autoSaveEnabled={settings.autoSaveEnabled}
              spellLanguages={settings.spellLanguages}
              onChangeSpellLanguages={async (langs) => {
                const updated = await window.patrufoi.setSpellLanguages(langs);
                setSettings(updated);
              }}
              onBackHome={() => {
                setView({ kind: 'home' });
                void refreshRecent();
              }}
              onToggleTheme={() => void handleToggleTheme()}
              onOpenHelp={() => setHelpOpen(true)}
              onFileChanged={() => void refreshRecent()}
              onNotifySaved={notifyFileSaved}
              onNotifyError={notifyError}
              registerLeaveGuard={registerLeaveGuard}
            />
          </React.Suspense>
        </ModuleErrorBoundary>
        {globalOverlays}
      </>
    );
  }

  return (
    <>
      <HomeLauncher
        theme={settings.theme}
        recentFiles={recentFiles}
        autosaves={autosaves}
        onToggleTheme={() => void handleToggleTheme()}
        onOpenSettings={() => setSettingsOpen(true)}
        onOpenHelp={() => setHelpOpen(true)}
        onOpenAbout={() => setAboutOpen(true)}
        onNewDocument={handleNewDocument}
        onOpenTemplates={() => setTemplates({})}
        onOpenImagesToPdf={() => setImagesToPdfOpen(true)}
        onOpenDialog={(kind) => void handleOpenDialog(kind)}
        onOpenRecent={(f) => void openPath(f.path)}
        onRemoveRecent={async (p) => {
          const updated = await window.patrufoi.removeRecentFile(p);
          setRecentFiles(updated);
        }}
        onClearRecent={async () => {
          await window.patrufoi.clearRecentFiles();
          setRecentFiles([]);
        }}
        onRestoreAutosave={(docId) => void handleRestoreAutosave(docId)}
        onDiscardAutosave={(docId) => void handleDiscardAutosave(docId)}
        statusMessage={statusMessage}
      />
      {settingsOpen && (
        <SettingsModal
          settings={settings}
          onClose={() => setSettingsOpen(false)}
          onChangeTheme={(t) => void handleSetTheme(t)}
          onChangeUiScale={(s) => void handleSetUiScale(s)}
          onChangeAutoSave={(v) => void handleSetAutoSave(v)}
          onChangeSpellLanguages={(l) => void handleSetSpellLanguages(l)}
        />
      )}
      {aboutOpen && (
        <AboutModal
          version={appVersion}
          theme={settings.theme}
          onClose={() => setAboutOpen(false)}
          onCopyUrl={(url) => {
            void window.patrufoi.copyText(url);
            showToast('Linkul GitHub a fost copiat în clipboard.');
          }}
        />
      )}
      {onboardingOpen && (
        <OnboardingModal
          onFinish={() => {
            setOnboardingOpen(false);
            setSettings((prev) => ({ ...prev, tutorialSeen: true }));
            void window.patrufoi.setTutorialSeen(true);
          }}
        />
      )}
      {globalOverlays}
    </>
  );
};
