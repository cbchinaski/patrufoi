import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  CircleHelp,
  Columns2,
  Download,
  Eye,
  FileCode2,
  FileOutput,
  FilePlus2,
  FileSignature,
  FileText,
  Files,
  FolderOpen,
  Highlighter,
  Layers,
  Maximize2,
  Moon,
  MousePointer2,
  PanelLeft,
  PenTool,
  Printer,
  Redo2,
  RotateCcw,
  RotateCw,
  Save,
  Search,
  Sun,
  Type,
  Undo2,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { AppTheme, PdfInfo } from '@shared/types';
import { MODULE_NAMES } from '@shared/app-info';
import {
  PDF_LIMITS,
  PDF_NOTE_FONT_SIZES,
  PDF_ZOOM_PRESETS,
  defaultColorForTool,
  swatchesForTool,
  type PdfAnnotationTool,
} from './pdf-config';
import { usePdfEngine } from './usePdfEngine';
import { PDF_ENCRYPTED_PAGE_OPS_MSG, usePdfSession } from './usePdfSession';
import { PdfNavigationPane } from './PdfNavigationPane';
import { PdfMergeDialog } from './PdfMergeDialog';
import { PdfPasswordModal } from './PdfPasswordModal';
import { PdfSignatureModal } from './PdfSignatureModal';
import { buildDocsHtmlFromLayoutPages, extractLayoutPages } from './pdf-text-layout';
import { InstantTooltipHost } from '../../components/InstantTooltipHost';
import './pdf-workspace.css';

export interface PdfWorkspaceProps {
  filePath: string;
  fileName: string;
  initialData: Uint8Array;
  initialInfo?: PdfInfo;
  theme: AppTheme;
  onBackHome: () => void;
  onToggleTheme: () => void;
  onOpenHelp?: () => void;
  onFileChanged: (filePath: string, fileName: string) => void;
  onOpenTextInDocs?: (payload: { fileName: string; html: string }) => void;
  registerLeaveGuard?: (guard: (() => Promise<boolean>) | null) => void;
}

function isEditableFocus(): boolean {
  const el = document.activeElement as HTMLElement | null;
  if (!el) return false;
  return el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable;
}

function formatFileSize(bytes: number): string {
  if (bytes >= 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(1).replace('.', ',')} MB`;
  }
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildDocsHtmlFromPdfPages(
  suggestedTitle: string,
  pages: { page: number; text: string }[],
): string {
  const titleStem = suggestedTitle.replace(/\.docx$/i, '');
  const parts: string[] = [`<h1>${escapeHtml(titleStem)}</h1>`];
  for (const p of pages) {
    if (pages.length > 1) {
      parts.push(`<h2>Pagina ${p.page}</h2>`);
    }
    const paragraphs = p.text
      .split(/\r?\n\s*\r?\n|\r?\n/)
      .map((line) => line.trim())
      .filter((line) => line.length > 0);
    if (paragraphs.length === 0) {
      parts.push('<p><em>(Fără text selectabil pe această pagină)</em></p>');
    } else {
      for (const para of paragraphs) {
        parts.push(`<p>${escapeHtml(para)}</p>`);
      }
    }
  }
  return parts.join('');
}

export const PdfWorkspace: React.FC<PdfWorkspaceProps> = ({
  filePath: initialPath,
  fileName: initialName,
  initialData,
  initialInfo,
  theme,
  onBackHome,
  onToggleTheme,
  onOpenHelp,
  onFileChanged,
  onOpenTextInDocs,
  registerLeaveGuard,
}) => {
  const [documentBytes, setDocumentBytes] = useState<Uint8Array>(initialData);
  const [activeTool, setActiveTool] = useState<PdfAnnotationTool>('cursor');
  const [activeColor, setActiveColor] = useState<string>(() => defaultColorForTool('marker'));
  const [dualPageLayout, setDualPageLayout] = useState<boolean>(false);
  const [paneOpen, setPaneOpen] = useState<boolean>(true);
  const [invertReadingPages, setInvertReadingPages] = useState<boolean>(false);
  const [pageDraft, setPageDraft] = useState<string>('1');

  const [findBarVisible, setFindBarVisible] = useState<boolean>(false);
  const [findText, setFindText] = useState<string>('');
  const [mergeDialogOpen, setMergeDialogOpen] = useState<boolean>(false);
  const [signatureModalOpen, setSignatureModalOpen] = useState<boolean>(false);
  const [openMenu, setOpenMenu] = useState<'pages' | 'export' | null>(null);
  const [selectedPages, setSelectedPages] = useState<number[]>([]);
  const [noteFontSize, setNoteFontSize] = useState<number>(14);
  const selectionAnchorRef = useRef<number>(1);
  const menuHostRef = useRef<HTMLDivElement | null>(null);

  const [engineError, setEngineError] = useState<string | null>(null);

  useEffect(() => {
    if (!openMenu) return;
    const onOutside = (e: MouseEvent) => {
      if (menuHostRef.current && !menuHostRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenMenu(null);
    };
    window.addEventListener('mousedown', onOutside);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onOutside);
      window.removeEventListener('keydown', onKey);
    };
  }, [openMenu]);

  const engine = usePdfEngine({
    bytes: documentBytes,
    initialPageCount: initialInfo?.page_count ?? 1,
    activeTool,
    activeColor,
    noteFontSize,
    dualPageLayout,
    onEngineError: setEngineError,
  });

  const session = usePdfSession({
    initialFilePath: initialPath,
    initialFileName: initialName,
    initialSizeBytes: initialInfo?.file_size_bytes ?? initialData.byteLength,
    initialEncrypted: initialInfo?.encrypted,
    openedWithPassword: engine.openedWithPassword,
    hasAnnotationEdits: engine.hasAnnotationEdits,
    serializeAnnotations: engine.serializeAnnotations,
    markAnnotationsClean: engine.markAnnotationsClean,
    onBytesReplaced: setDocumentBytes,
    onFileChanged,
    registerLeaveGuard,
  });

  const pageOpsDisabled = session.working || !session.sessionId || session.isPasswordProtected;
  const pageOpsDisabledTitle = session.isPasswordProtected ? PDF_ENCRYPTED_PAGE_OPS_MSG : undefined;

  useEffect(() => {
    if (engineError) {
      session.setStatusMessage(engineError);
      setEngineError(null);
    }
  }, [engineError, session]);

  useEffect(() => {
    setPageDraft(String(engine.activePage));
  }, [engine.activePage]);

  useEffect(() => {
    const onWheel = (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.deltaY === 0) return;
      e.preventDefault();
      engine.stepZoom(e.deltaY < 0 ? PDF_LIMITS.zoomStep : -PDF_LIMITS.zoomStep);
    };
    window.addEventListener('wheel', onWheel, { passive: false });
    return () => window.removeEventListener('wheel', onWheel);
  }, [engine.stepZoom]);

  useEffect(() => {
    setSelectedPages((prev) => prev.filter((p) => p >= 1 && p <= engine.pageCount));
  }, [engine.pageCount, session.filePath]);

  const handleSelectThumbnail = useCallback(
    (
      pageNum: number,
      modifiers: { ctrlKey: boolean; metaKey: boolean; shiftKey: boolean },
    ) => {
      if (modifiers.shiftKey) {
        const anchor = selectionAnchorRef.current || engine.activePage;
        const start = Math.min(anchor, pageNum);
        const end = Math.max(anchor, pageNum);
        const range = Array.from({ length: end - start + 1 }, (_, i) => start + i);
        setSelectedPages(range);
        engine.jumpToPage(pageNum);
        return;
      }
      if (modifiers.ctrlKey || modifiers.metaKey) {
        selectionAnchorRef.current = pageNum;
        setSelectedPages((prev) => {
          const base = prev.length > 0 ? prev : [engine.activePage];
          if (base.includes(pageNum)) {
            const next = base.filter((p) => p !== pageNum);
            return next.length > 0 ? next : [pageNum];
          }
          return [...base, pageNum].sort((a, b) => a - b);
        });
        return;
      }
      selectionAnchorRef.current = pageNum;
      setSelectedPages([]);
      engine.jumpToPage(pageNum);
    },
    [engine],
  );

  const handleExtractSelected = useCallback(async () => {
    const targetPages = selectedPages.length > 0 ? selectedPages : [engine.activePage];
    await session.extractPages(targetPages);
  }, [selectedPages, engine.activePage, session]);

  const handleCopyTextToDocs = useCallback(async () => {
    if (!session.sessionId || !onOpenTextInDocs) return;
    if (!(await session.confirmLeaveIfDirty())) return;
    session.setStatusMessage('Se extrage textul în Scriitor…');
    const fileNameFromSession = session.fileName.replace(/\.pdf$/i, '.docx');
    // Preferred path: rebuild paragraphs + tables from positioned text (pdf.js, local).
    if (engine.documentProxy) {
      try {
        const layoutPages = await extractLayoutPages(engine.documentProxy);
        const html = buildDocsHtmlFromLayoutPages(fileNameFromSession, layoutPages);
        onOpenTextInDocs({ fileName: fileNameFromSession, html });
        return;
      } catch {
        // Fall back to plain text extraction below.
      }
    }
    const res = await window.patrufoi.pdfExtractText(session.sessionId);
    if (res.error || !res.pages) {
      session.setStatusMessage(`Eroare: ${res.error ?? 'Nu s-a putut extrage textul.'}`);
      return;
    }
    const fileName = res.suggestedTitle ?? fileNameFromSession;
    const html = buildDocsHtmlFromPdfPages(fileName, res.pages);
    onOpenTextInDocs({ fileName, html });
  }, [session, onOpenTextInDocs, engine.documentProxy]);

  useEffect(() => {
    void window.patrufoi.setWindowTitle(
      `${session.isDirty ? '• ' : ''}${session.fileName} — ${MODULE_NAMES.pdf.full}`,
    );
  }, [session.fileName, session.isDirty]);

  const selectTool = useCallback((nextTool: PdfAnnotationTool) => {
    setActiveTool(nextTool);
    if (nextTool !== 'cursor') {
      setActiveColor(defaultColorForTool(nextTool));
    }
  }, []);

  const handleOpenMergeDialog = useCallback(async () => {
    const canProceed = await session.prepareForMerge();
    if (canProceed) {
      setMergeDialogOpen(true);
    }
  }, [session]);

  const handleReturnHome = useCallback(async () => {
    if (!(await session.confirmLeaveIfDirty())) return;
    onBackHome();
  }, [session, onBackHome]);

  const closeFindBar = useCallback(() => {
    setFindBarVisible(false);
    engine.dispatchFind('', { highlightAll: false });
  }, [engine]);

  const canUndoAny = session.canUndo || engine.canUndoAnnotation;
  const canRedoAny = session.canRedo || engine.canRedoAnnotation;

  const handleUndo = useCallback(() => {
    if (engine.canUndoAnnotation) {
      engine.undoAnnotation();
      return;
    }
    if (session.canUndo) {
      void session.undoRevision();
    }
  }, [engine, session]);

  const handleRedo = useCallback(() => {
    if (engine.canRedoAnnotation) {
      engine.redoAnnotation();
      return;
    }
    if (session.canRedo) {
      void session.redoRevision();
    }
  }, [engine, session]);

  // Global keyboard shortcuts for PDF workspace
  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      const mod = event.ctrlKey || event.metaKey;
      const lower = event.key.toLowerCase();

      if (mod && lower === 'f') {
        event.preventDefault();
        setFindBarVisible(true);
        return;
      }
      if (mod && lower === 's') {
        event.preventDefault();
        void session.commitToDisk(event.shiftKey);
        return;
      }
      if (mod && lower === 'p') {
        event.preventDefault();
        void session.printCurrentPdf();
        return;
      }
      if (isEditableFocus()) return;

      if (mod && !event.shiftKey && !event.altKey && lower === 'z') {
        if (session.canUndo && !engine.hasAnnotationEdits) {
          event.preventDefault();
          void session.undoRevision();
        }
        return;
      }
      if ((mod && !event.altKey && lower === 'y') || (mod && event.shiftKey && !event.altKey && lower === 'z')) {
        if (session.canRedo && !engine.hasAnnotationEdits) {
          event.preventDefault();
          void session.redoRevision();
        }
        return;
      }
      if (mod || event.altKey || !engine.annotationsReady) return;

      if (lower === 'v') selectTool('cursor');
      else if (lower === 'h') selectTool('marker');
      else if (lower === 'd') selectTool('pen');
      else if (lower === 't') selectTool('note');
    };

    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [session, engine.hasAnnotationEdits, engine.annotationsReady, selectTool]);

  const toolButtonClass = (pressed = false) =>
    `p-1.5 rounded text-xs inline-flex items-center gap-1 transition cursor-pointer disabled:opacity-40 ${
      pressed
        ? 'bg-accent/12 text-accent font-medium'
        : 'text-ink-2 hover:text-ink hover:bg-surface-2'
    }`;

  const currentSwatches = swatchesForTool(activeTool);
  const darkUi = theme === 'dark';

  return (
    <div data-module="pdf" className="h-full flex flex-col bg-app text-ink">
      {/* Main toolbar */}
      <InstantTooltipHost>
        <header className="flex flex-wrap items-center justify-between gap-2 px-3 py-1.5 border-b select-none bg-surface border-line">
        {/* File & session controls */}
        <div className="flex items-center gap-1 min-w-0">
          <button
            type="button"
            onClick={() => void handleReturnHome()}
            className={toolButtonClass()}
            title="Înapoi la Home"
          >
            <ArrowLeft className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => setPaneOpen((open) => !open)}
            className={toolButtonClass(paneOpen)}
            title="Pagini și Cuprins"
          >
            <PanelLeft className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-0.5" />

          <button
            type="button"
            onClick={() => void session.openAnotherPdf()}
            className={toolButtonClass()}
            title="Deschide alt PDF"
          >
            <FolderOpen className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => void session.commitToDisk(false)}
            disabled={session.working || !session.sessionId}
            className={toolButtonClass(session.isDirty)}
            title="Salvează (Ctrl+S · Ctrl+Shift+S pentru Salvează ca)"
          >
            <Save className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => void session.printCurrentPdf()}
            disabled={session.working || !session.sessionId}
            className={toolButtonClass()}
            title="Tipărește (Ctrl+P)"
          >
            <Printer className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-0.5" />

          <button
            type="button"
            data-testid="pf-pdf-undo-btn"
            onClick={handleUndo}
            disabled={session.working || !canUndoAny}
            className={toolButtonClass()}
            title="Anulează ultima modificare (Ctrl+Z)"
          >
            <Undo2 className="w-4 h-4" />
          </button>
          <button
            type="button"
            data-testid="pf-pdf-redo-btn"
            onClick={handleRedo}
            disabled={session.working || !canRedoAny}
            className={toolButtonClass()}
            title="Refă ultima modificare anulată (Ctrl+Y)"
          >
            <Redo2 className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-1" />

          <span className="text-sm font-medium truncate max-w-[180px]" title={session.filePath}>
            {session.fileName}
          </span>
          {session.isDirty && (
            <span
              className="text-[11px] font-medium text-amber-600 dark:text-amber-400 shrink-0"
              title="Există modificări nesalvate"
            >
              ● Nesalvat
            </span>
          )}
        </div>

        {/* Annotation tools, pagination, zoom */}
        <div className="flex items-center gap-1">
          <button
            type="button"
            onClick={() => selectTool('cursor')}
            disabled={!engine.annotationsReady}
            className={toolButtonClass(activeTool === 'cursor')}
            title="Selectare text (V)"
          >
            <MousePointer2 className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => selectTool('marker')}
            disabled={!engine.annotationsReady}
            className={toolButtonClass(activeTool === 'marker')}
            title="Evidențiere (H)"
          >
            <Highlighter className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => selectTool('pen')}
            disabled={!engine.annotationsReady}
            className={toolButtonClass(activeTool === 'pen')}
            title="Desen liber (D)"
          >
            <PenTool className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => selectTool('note')}
            disabled={!engine.annotationsReady}
            className={toolButtonClass(activeTool === 'note')}
            title="Casetă text (T)"
          >
            <Type className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => setSignatureModalOpen(true)}
            disabled={!engine.annotationsReady}
            className={toolButtonClass(activeTool === 'stamp' || signatureModalOpen)}
            title="Semnătură"
            aria-label="Semnătură"
          >
            <FileSignature className="w-4 h-4" />
          </button>

          <div
            data-testid="pf-pdf-swatch-slot"
            className={`flex items-center gap-1 pl-1 w-[156px] shrink-0 ${
              currentSwatches ? '' : 'invisible pointer-events-none'
            }`}
          >
            {(currentSwatches ?? []).map((swatch) => (
              <button
                key={swatch.hex}
                type="button"
                onClick={() => setActiveColor(swatch.hex)}
                style={{ backgroundColor: swatch.hex }}
                className={`w-4 h-4 rounded-full cursor-pointer border shrink-0 ${
                  activeColor === swatch.hex
                    ? 'ring-2 ring-accent ring-offset-1 border-white'
                    : 'border-line-strong'
                }`}
                title={swatch.label}
              />
            ))}
            {activeTool === 'note' && (
              <select
                data-testid="pf-pdf-note-size"
                aria-label="Mărime text notă"
                title="Mărime text notă (pt)"
                value={noteFontSize}
                onChange={(e) => setNoteFontSize(Number(e.target.value))}
                className="ml-1 px-1 py-0.5 rounded border border-line-strong bg-surface text-[11px] text-ink"
              >
                {PDF_NOTE_FONT_SIZES.map((sz) => (
                  <option key={sz} value={sz}>
                    {sz} pt
                  </option>
                ))}
              </select>
            )}
          </div>

          <div className="h-4 w-px bg-line mx-1.5" />

          <button
            type="button"
            onClick={() => engine.jumpToPage(engine.activePage - 1)}
            disabled={engine.activePage <= 1}
            className={toolButtonClass()}
            title="Pagina anterioară"
          >
            <ChevronLeft className="w-4 h-4" />
          </button>
          <input
            type="text"
            value={pageDraft}
            onChange={(e) => setPageDraft(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                const parsed = Number(pageDraft);
                if (Number.isFinite(parsed)) engine.jumpToPage(parsed);
              }
            }}
            onBlur={() => setPageDraft(String(engine.activePage))}
            className="w-10 text-center text-xs py-0.5 rounded border bg-surface border-line-strong text-ink"
          />
          <span className="text-xs text-ink-2">/ {engine.pageCount}</span>
          <button
            type="button"
            onClick={() => engine.jumpToPage(engine.activePage + 1)}
            disabled={engine.activePage >= engine.pageCount}
            className={toolButtonClass()}
            title="Pagina următoare"
          >
            <ChevronRight className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-1.5" />

          <button
            type="button"
            onClick={() => engine.stepZoom(-PDF_LIMITS.zoomStep)}
            className={toolButtonClass()}
            title="Micșorează"
          >
            <ZoomOut className="w-4 h-4" />
          </button>
          <select
            data-testid="pf-pdf-zoom-select"
            aria-label="Nivel zoom"
            title="Nivel zoom (%)"
            value={String(engine.zoomPercent)}
            onChange={(e) => {
              const pct = Number(e.target.value);
              if (Number.isFinite(pct) && pct > 0) engine.setZoomScale(pct / 100);
            }}
            className="text-xs px-1 py-0.5 rounded border border-line-strong bg-surface text-ink w-16 text-center"
          >
            {!PDF_ZOOM_PRESETS.includes(engine.zoomPercent as (typeof PDF_ZOOM_PRESETS)[number]) && (
              <option value={String(engine.zoomPercent)}>{engine.zoomPercent}%</option>
            )}
            {PDF_ZOOM_PRESETS.map((pct) => (
              <option key={pct} value={String(pct)}>
                {pct}%
              </option>
            ))}
          </select>
          <button
            type="button"
            onClick={() => engine.stepZoom(PDF_LIMITS.zoomStep)}
            className={toolButtonClass()}
            title="Mărește"
          >
            <ZoomIn className="w-4 h-4" />
          </button>
          <button
            type="button"
            data-testid="pf-pdf-fit-btn"
            onClick={engine.toggleFitMode}
            className={toolButtonClass()}
            title={engine.fitMode === 'width' ? 'Potrivește pagina' : 'Potrivește lățimea'}
          >
            <Maximize2 className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setDualPageLayout((v) => !v)}
            className={toolButtonClass(dualPageLayout)}
            title="Afișare 2 pagini alăturate"
          >
            <Columns2 className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-1.5" />

          <button
            type="button"
            onClick={() => {
              const target = selectedPages.length > 0 ? selectedPages : engine.activePage;
              void session.rotatePages(target, -90);
            }}
            disabled={pageOpsDisabled}
            className={toolButtonClass()}
            title={pageOpsDisabledTitle ?? 'Rotește pagina la stânga (−90°)'}
            aria-label="Rotește pagina la stânga"
          >
            <RotateCcw className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => {
              const target = selectedPages.length > 0 ? selectedPages : engine.activePage;
              void session.rotatePages(target, 90);
            }}
            disabled={pageOpsDisabled}
            className={toolButtonClass()}
            title={pageOpsDisabledTitle ?? 'Rotește pagina la dreapta (+90°)'}
            aria-label="Rotește pagina la dreapta"
          >
            <RotateCw className="w-4 h-4" />
          </button>
        </div>

        {/* Page operations menu, Export menu & view toggles (D4) */}
        <div ref={menuHostRef} className="flex items-center gap-1">
          <div className="relative">
            <button
              type="button"
              data-testid="pf-pdf-pages-menu-btn"
              onClick={() => setOpenMenu((prev) => (prev === 'pages' ? null : 'pages'))}
              disabled={pageOpsDisabled}
              className={toolButtonClass(openMenu === 'pages')}
              title={pageOpsDisabledTitle ?? 'Operații pe pagini'}
            >
              <Layers className="w-4 h-4" />
              <span>Pagini</span>
              <ChevronDown className="w-3 h-3" />
            </button>
            {openMenu === 'pages' && (
              <div
                data-testid="pf-pdf-pages-menu"
                className="absolute right-0 top-full mt-1 z-30 py-1 w-52 rounded-lg border border-line bg-surface shadow-lg text-xs"
              >
                <button
                  type="button"
                  onClick={() => {
                    setOpenMenu(null);
                    const target = selectedPages.length > 0 ? selectedPages : engine.activePage;
                    void session.rotatePages(target, 90);
                  }}
                  title="Rotește pagina curentă la dreapta"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <RotateCw className="w-3.5 h-3.5 shrink-0" />
                  <span>Rotește la dreapta</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setOpenMenu(null);
                    const target = selectedPages.length > 0 ? selectedPages : engine.activePage;
                    void session.rotatePages(target, -90);
                  }}
                  title="Rotește pagina curentă la stânga"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <RotateCcw className="w-3.5 h-3.5 shrink-0" />
                  <span>Rotește la stânga</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setOpenMenu(null);
                    void session.rotatePages('all', 90);
                  }}
                  title="Rotește toate paginile la dreapta"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <RotateCw className="w-3.5 h-3.5 shrink-0" />
                  <span>Rotește toate</span>
                </button>
                <div className="my-1 border-t border-line" />
                <button
                  type="button"
                  data-testid="pf-pdf-add-blank-after"
                  onClick={() => {
                    setOpenMenu(null);
                    void session.insertBlankPage(engine.activePage);
                  }}
                  title="Adaugă o pagină goală după pagina curentă"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <FilePlus2 className="w-3.5 h-3.5 shrink-0" />
                  <span>Adaugă pagină goală după pagina curentă</span>
                </button>
                <button
                  type="button"
                  data-testid="pf-pdf-add-blank-end"
                  onClick={() => {
                    setOpenMenu(null);
                    void session.insertBlankPage('end');
                  }}
                  title="Adaugă o pagină goală la sfârșitul documentului"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <FilePlus2 className="w-3.5 h-3.5 shrink-0" />
                  <span>Adaugă pagină goală la sfârșit</span>
                </button>
                <div className="my-1 border-t border-line" />
                <button
                  type="button"
                  onClick={() => {
                    setOpenMenu(null);
                    void handleExtractSelected();
                  }}
                  title="Salvează paginile selectate ca PDF nou…"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <FileOutput className="w-3.5 h-3.5 shrink-0" />
                  <span>
                    Extrage paginile selectate
                    {selectedPages.length > 1 ? ` (${selectedPages.length})` : ''}…
                  </span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setOpenMenu(null);
                    void handleOpenMergeDialog();
                  }}
                  title="Combină PDF-uri"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <Files className="w-3.5 h-3.5 shrink-0" />
                  <span>Combină PDF-uri…</span>
                </button>
              </div>
            )}
          </div>

          <div className="relative">
            <button
              type="button"
              data-testid="pf-pdf-export-menu-btn"
              onClick={() => setOpenMenu((prev) => (prev === 'export' ? null : 'export'))}
              disabled={session.working || !session.sessionId}
              className={toolButtonClass(openMenu === 'export')}
              title="Exportă documentul"
            >
              <Download className="w-4 h-4" />
              <span>Exportă</span>
              <ChevronDown className="w-3 h-3" />
            </button>
            {openMenu === 'export' && (
              <div
                data-testid="pf-pdf-export-menu"
                className="absolute right-0 top-full mt-1 z-30 py-1 w-48 rounded-lg border border-line bg-surface shadow-lg text-xs"
              >
                <button
                  type="button"
                  onClick={() => {
                    setOpenMenu(null);
                    void handleCopyTextToDocs();
                  }}
                  title="Deschide textul extras într-un document nou în PatruFoi Scriitor"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <FileText className="w-3.5 h-3.5 shrink-0" />
                  <span>Text în Scriitor</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setOpenMenu(null);
                    void session.exportToMarkdown();
                  }}
                  title="Exportă textul (.md)"
                  className="w-full text-left px-3 py-1.5 inline-flex items-center gap-2 text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer transition"
                >
                  <FileCode2 className="w-3.5 h-3.5 shrink-0" />
                  <span>Exportă text (.md)</span>
                </button>
              </div>
            )}
          </div>

          <div className="h-4 w-px bg-line mx-0.5" />

          <button
            type="button"
            onClick={() => setFindBarVisible((open) => !open)}
            className={toolButtonClass(findBarVisible)}
            title="Caută în PDF (Ctrl+F)"
          >
            <Search className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => setInvertReadingPages((v) => !v)}
            className={toolButtonClass(invertReadingPages)}
            title="Mod citire noapte"
          >
            <Eye className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={onToggleTheme}
            className={toolButtonClass()}
            title="Schimbă tema"
          >
            {darkUi ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
          </button>
          {onOpenHelp && (
            <button
              type="button"
              onClick={onOpenHelp}
              className={toolButtonClass()}
              title="Ajutor (F1)"
              aria-label="Ajutor"
            >
              <CircleHelp className="w-4 h-4" />
            </button>
          )}
        </div>
        </header>
      </InstantTooltipHost>

      {/* Search strip */}
      {findBarVisible && (
        <div className="flex items-center gap-2 px-4 py-1.5 border-b text-xs bg-surface-2 border-line text-ink">
          <input
            type="text"
            value={findText}
            onChange={(e) => setFindText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                engine.dispatchFind(findText, { previous: e.shiftKey, repeat: true });
              }
              if (e.key === 'Escape') closeFindBar();
            }}
            placeholder="Caută în document…"
            autoFocus
            className="px-2.5 py-1 rounded border w-64 bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          />
          <button
            type="button"
            onClick={() => engine.dispatchFind(findText, { previous: false, repeat: false })}
            className="px-2.5 py-1 rounded bg-accent hover:opacity-90 text-white font-medium cursor-pointer"
          >
            Caută
          </button>
          <button
            type="button"
            onClick={() => engine.dispatchFind(findText, { previous: true, repeat: true })}
            className={toolButtonClass()}
            title="Rezultatul anterior"
          >
            <ChevronLeft className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => engine.dispatchFind(findText, { previous: false, repeat: true })}
            className={toolButtonClass()}
            title="Rezultatul următor"
          >
            <ChevronRight className="w-4 h-4" />
          </button>
          {engine.findProgress.total > 0 && (
            <span className="text-ink-2">
              {engine.findProgress.current} / {engine.findProgress.total} rezultate
            </span>
          )}
          <button
            type="button"
            onClick={closeFindBar}
            className="ml-auto p-1 rounded text-ink-2 hover:text-ink hover:bg-surface cursor-pointer"
            title="Închide căutarea"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {/* Workspace body */}
      <div className="flex-1 flex min-h-0">
        {paneOpen && (
          <PdfNavigationPane
            doc={engine.documentProxy}
            pageCount={engine.pageCount}
            activePage={engine.activePage}
            selectedPages={selectedPages}
            disabled={pageOpsDisabled}
            disabledTitle={pageOpsDisabledTitle}
            onSelectPage={handleSelectThumbnail}
            onClearSelection={() => setSelectedPages([])}
            onExtractSelected={() => void handleExtractSelected()}
            onMovePage={(page, offset) => void session.movePage(page, offset, engine.pageCount)}
            onRemovePage={(page) => void session.removePage(page, engine.pageCount)}
            onOpenDestination={engine.navigateOutlineDest}
          />
        )}

        <div className="flex-1 relative min-w-0">
          <div
            ref={engine.viewportHostRef}
            className="pf-pdf-viewport"
            data-reading-filter={invertReadingPages ? 'invert' : 'normal'}
          >
            <div ref={engine.pagesHostRef} className="pdfViewer" />
          </div>
        </div>
      </div>

      {/* Status bar */}
      <footer className="flex items-center justify-between px-4 py-1.5 border-t text-xs bg-surface border-line text-ink-2">
        <div className="flex items-center gap-2">
          <span className="font-medium text-ink">
            Pagina {engine.activePage} din {engine.pageCount}
          </span>
          <span aria-hidden="true">·</span>
          <span>{formatFileSize(session.fileSizeBytes)}</span>
        </div>
        <div className="flex items-center gap-2">
          {session.statusMessage ? (
            <span>{session.statusMessage}</span>
          ) : session.isPasswordProtected ? (
            <span data-testid="pf-pdf-encrypted-notice">{PDF_ENCRYPTED_PAGE_OPS_MSG}</span>
          ) : null}
          {session.canUndo && (
            <button
              type="button"
              onClick={() => void session.undoRevision()}
              disabled={session.working}
              className="underline font-medium text-accent hover:opacity-80 disabled:opacity-40 cursor-pointer"
            >
              Anulează
            </button>
          )}
        </div>
      </footer>
      {engine.passwordPrompt && (
        <PdfPasswordModal
          fileName={session.fileName}
          incorrectPassword={engine.passwordPrompt.reason === 2}
          onSubmit={engine.submitPassword}
          onCancel={engine.cancelPassword}
        />
      )}
      {mergeDialogOpen && (
        <PdfMergeDialog
          currentFilePath={session.filePath}
          currentFileName={session.fileName}
          working={session.working}
          onClose={() => setMergeDialogOpen(false)}
          onConfirmMerge={session.mergePdfList}
        />
      )}
      {signatureModalOpen && (
        <PdfSignatureModal
          onClose={() => setSignatureModalOpen(false)}
          onPlaceSignature={(dataUrl) => {
            setActiveTool('stamp');
            void engine.insertStampFromDataUrl(dataUrl).then((ok) => {
              if (ok) {
                session.setStatusMessage(
                  'Semnătură plasată — trage pentru a o muta sau redimensiona',
                );
              }
            });
          }}
        />
      )}
    </div>
  );
};
