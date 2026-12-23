import { useCallback, useEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import { AnnotationEditorParamsType, AnnotationEditorType } from 'pdfjs-dist';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import workerAssetUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  EventBus,
  LinkTarget,
  PDFFindController,
  PDFLinkService,
  PDFViewer,
  SpreadMode,
} from 'pdfjs-dist/web/pdf_viewer.mjs';
import {
  PDF_COLOR_PARAM,
  PDF_EDITOR_MODE,
  PDF_LIMITS,
  type PdfAnnotationTool,
} from './pdf-config';

pdfjsLib.GlobalWorkerOptions.workerSrc = workerAssetUrl;

export interface FindProgress {
  current: number;
  total: number;
}

interface PdfEngineOptions {
  bytes: Uint8Array;
  initialPageCount: number;
  activeTool: PdfAnnotationTool;
  activeColor: string;
  noteFontSize?: number;
  dualPageLayout: boolean;
  onEngineError: (message: string) => void;
}

export function usePdfEngine({
  bytes,
  initialPageCount,
  activeTool,
  activeColor,
  noteFontSize = 14,
  dualPageLayout,
  onEngineError,
}: PdfEngineOptions) {
  const viewportHostRef = useRef<HTMLDivElement | null>(null);
  const pagesHostRef = useRef<HTMLDivElement | null>(null);
  const activeToolRef = useRef<PdfAnnotationTool>(activeTool);
  activeToolRef.current = activeTool;

  const engineRef = useRef<{
    bus: EventBus;
    links: PDFLinkService;
    finder: PDFFindController;
    viewer: PDFViewer;
  } | null>(null);
  const uiManagerRef = useRef<{
    getLayer?: (pageIndex: number) => {
      pasteEditor?: (mode: number, params: { bitmapFile: File }) => void;
    } | null;
    undo?: () => void;
    redo?: () => void;
    getEditors?: (pageIndex: number) => unknown[];
  } | null>(null);

  const annotationsFlushedRef = useRef<boolean>(false);
  const onEngineErrorRef = useRef(onEngineError);
  onEngineErrorRef.current = onEngineError;
  const passwordCallbackRef = useRef<((password: string) => void) | null>(null);
  const loadingTaskRef = useRef<ReturnType<typeof pdfjsLib.getDocument> | null>(null);

  const [documentProxy, setDocumentProxy] = useState<PDFDocumentProxy | null>(null);
  const [passwordPrompt, setPasswordPrompt] = useState<{ reason: number } | null>(null);
  const [openedWithPassword, setOpenedWithPassword] = useState<boolean>(false);
  const [pageCount, setPageCount] = useState<number>(initialPageCount);
  const [activePage, setActivePage] = useState<number>(1);
  const [zoomPercent, setZoomPercent] = useState<number>(100);
  const [fitMode, setFitMode] = useState<'width' | 'page'>('width');
  const [annotationsReady, setAnnotationsReady] = useState<boolean>(false);
  const [hasAnnotationEdits, setHasAnnotationEdits] = useState<boolean>(false);
  const [canUndoAnnotation, setCanUndoAnnotation] = useState<boolean>(false);
  const [canRedoAnnotation, setCanRedoAnnotation] = useState<boolean>(false);
  const [findProgress, setFindProgress] = useState<FindProgress>({ current: 0, total: 0 });

  // Mount pdf.js viewer stack once per workspace instance
  useEffect(() => {
    const scrollHost = viewportHostRef.current;
    const pagesLayer = pagesHostRef.current;
    if (!scrollHost || !pagesLayer) return;

    const bus = new EventBus();
    const links = new PDFLinkService({
      eventBus: bus,
      externalLinkTarget: LinkTarget.BLANK,
    });
    const finder = new PDFFindController({ eventBus: bus, linkService: links });
    const viewer = new PDFViewer({
      container: scrollHost,
      viewer: pagesLayer,
      eventBus: bus,
      linkService: links,
      findController: finder,
      textLayerMode: 2,
      annotationMode: 2,
      annotationEditorMode: AnnotationEditorType.NONE,
      maxCanvasPixels: PDF_LIMITS.maxCanvasPixels,
      removePageBorders: false,
    });
    links.setViewer(viewer);

    bus.on('annotationeditoruimanager', (ev: { uiManager?: typeof uiManagerRef.current }) => {
      uiManagerRef.current = ev?.uiManager ?? null;
      setAnnotationsReady(true);
    });
    bus.on(
      'annotationeditorstateschanged',
      (ev: { details?: { hasSomethingToUndo?: boolean; hasSomethingToRedo?: boolean } }) => {
        if (ev?.details) {
          if (typeof ev.details.hasSomethingToUndo === 'boolean') {
            setCanUndoAnnotation(ev.details.hasSomethingToUndo);
          }
          if (typeof ev.details.hasSomethingToRedo === 'boolean') {
            setCanRedoAnnotation(ev.details.hasSomethingToRedo);
          }
        }
      },
    );
    const applyCappedInitialWidth = () => {
      viewer.currentScaleValue = 'page-width';
      if (viewer.currentScale > PDF_LIMITS.initialMaxZoom) {
        viewer.currentScale = PDF_LIMITS.initialMaxZoom;
      }
      setFitMode('width');
    };
    bus.on('pagesinit', () => {
      applyCappedInitialWidth();
      // Re-fit after scrollbar/layout settles so no horizontal scrollbar remains
      requestAnimationFrame(() => {
        if (engineRef.current?.viewer === viewer) {
          applyCappedInitialWidth();
        }
      });
    });

    const onWheel = (ev: WheelEvent) => {
      if (!ev.ctrlKey && !ev.metaKey) return;
      ev.preventDefault();
      const delta = ev.deltaY < 0 ? PDF_LIMITS.zoomStep : -PDF_LIMITS.zoomStep;
      const next = Math.min(
        PDF_LIMITS.maxZoom,
        Math.max(PDF_LIMITS.minZoom, Math.round((viewer.currentScale + delta) * 100) / 100),
      );
      viewer.currentScale = next;
    };
    scrollHost.addEventListener('wheel', onWheel, { passive: false });

    const onPointerDownCapture = (ev: PointerEvent) => {
      if (activeToolRef.current !== 'cursor') return;
      const target = ev.target as HTMLElement | null;
      if (!target) return;
      if (target.closest('.editToolbar')) return;
      const editorEl = target.closest(
        '.freeTextEditor, .stampEditor, .inkEditor, .highlightEditor',
      ) as HTMLElement | null;
      if (editorEl) {
        let mode: number = AnnotationEditorType.NONE;
        if (editorEl.classList.contains('freeTextEditor')) mode = AnnotationEditorType.FREETEXT;
        else if (editorEl.classList.contains('stampEditor')) mode = AnnotationEditorType.STAMP;
        else if (editorEl.classList.contains('inkEditor')) mode = AnnotationEditorType.INK;
        else if (editorEl.classList.contains('highlightEditor')) mode = AnnotationEditorType.HIGHLIGHT;
        if (mode !== AnnotationEditorType.NONE) {
          try {
            viewer.annotationEditorMode = { mode };
          } catch {
            // Ignore if layer not ready
          }
        }
      } else if (target.closest('.page')) {
        const curMode =
          typeof viewer.annotationEditorMode === 'number'
            ? viewer.annotationEditorMode
            : viewer.annotationEditorMode?.mode;
        if (curMode !== AnnotationEditorType.NONE) {
          try {
            viewer.annotationEditorMode = { mode: AnnotationEditorType.NONE };
          } catch {
            // Ignore
          }
        }
      }
    };
    pagesLayer.addEventListener('pointerdown', onPointerDownCapture, true);
    bus.on('pagechanging', (ev: { pageNumber: number }) => {
      setActivePage(ev.pageNumber);
    });
    bus.on('scalechanging', (ev: { scale: number }) => {
      setZoomPercent(Math.round(ev.scale * 100));
    });
    bus.on('updatefindmatchescount', (ev: { matchesCount: FindProgress }) => {
      setFindProgress(ev.matchesCount);
    });
    bus.on('updatefindcontrolstate', (ev: { matchesCount?: FindProgress }) => {
      if (ev.matchesCount) setFindProgress(ev.matchesCount);
    });

    engineRef.current = { bus, links, finder, viewer };

    return () => {
      scrollHost.removeEventListener('wheel', onWheel);
      pagesLayer.removeEventListener('pointerdown', onPointerDownCapture, true);
      viewer.cleanup();
      engineRef.current = null;
    };
  }, []);

  // Reload document whenever the backing byte buffer changes
  useEffect(() => {
    setAnnotationsReady(false);
    setPasswordPrompt(null);
    setOpenedWithPassword(false);
    passwordCallbackRef.current = null;
    let disposed = false;

    const assetRoot = `${import.meta.env.BASE_URL}pdfjs/`;
    const loadingTask = pdfjsLib.getDocument({
      data: bytes.slice(),
      enableXfa: false,
      cMapUrl: `${assetRoot}cmaps/`,
      cMapPacked: true,
      standardFontDataUrl: `${assetRoot}standard_fonts/`,
    });
    loadingTaskRef.current = loadingTask;
    loadingTask.onPassword = (updatePassword: (password: string) => void, reason: number) => {
      if (disposed) return;
      setOpenedWithPassword(true);
      passwordCallbackRef.current = updatePassword;
      setPasswordPrompt({ reason });
    };

    void (async () => {
      try {
        const doc = await loadingTask.promise;
        if (disposed) {
          void loadingTask.destroy().catch(() => {});
          return;
        }
        passwordCallbackRef.current = null;
        setPasswordPrompt(null);
        annotationsFlushedRef.current = false;
        setHasAnnotationEdits(false);
        setCanUndoAnnotation(false);
        setCanRedoAnnotation(false);

        doc.annotationStorage.onSetModified = () => {
          if (disposed) return;
          annotationsFlushedRef.current = false;
          setHasAnnotationEdits(true);
          setCanUndoAnnotation(true);
        };
        doc.annotationStorage.onResetModified = () => {
          if (disposed) return;
          setHasAnnotationEdits(false);
        };

        setDocumentProxy(doc);
        setPageCount(doc.numPages);

        const stack = engineRef.current;
        if (stack) {
          stack.links.setDocument(doc, null);
          stack.viewer.setDocument(doc);
        }
      } catch (err) {
        if (!disposed && loadingTaskRef.current === loadingTask) {
          passwordCallbackRef.current = null;
          setPasswordPrompt(null);
          onEngineErrorRef.current(describePdfLoadError(err));
        }
      }
    })();

    return () => {
      disposed = true;
      passwordCallbackRef.current = null;
      if (loadingTaskRef.current === loadingTask) {
        loadingTaskRef.current = null;
      }
      void loadingTask.destroy().catch(() => {});
    };
  }, [bytes]);

  const submitPassword = useCallback((password: string) => {
    const cb = passwordCallbackRef.current;
    if (!cb) return;
    passwordCallbackRef.current = null;
    cb(password);
  }, []);

  const cancelPassword = useCallback(() => {
    passwordCallbackRef.current = null;
    setPasswordPrompt(null);
    const task = loadingTaskRef.current;
    loadingTaskRef.current = null;
    if (task) {
      void task.destroy().catch(() => {});
    }
    onEngineErrorRef.current('Deschiderea PDF-ului protejat cu parolă a fost anulată.');
  }, []);

  // Synchronize annotation tool & swatch color only after UIManager is initialized (P0-1)
  useEffect(() => {
    const stack = engineRef.current;
    if (!stack || !annotationsReady) return;

    try {
      stack.viewer.annotationEditorMode = { mode: PDF_EDITOR_MODE[activeTool] };
    } catch (err) {
      onEngineErrorRef.current(
        err instanceof Error ? `Unealta nu e disponibilă: ${err.message}` : 'Unealta nu e disponibilă',
      );
      return;
    }

    const colorParam = PDF_COLOR_PARAM[activeTool];
    if (colorParam !== undefined) {
      stack.bus.dispatch('switchannotationeditorparams', {
        source: window,
        type: colorParam,
        value: activeColor,
      });
    }
    if (activeTool === 'note') {
      stack.bus.dispatch('switchannotationeditorparams', {
        source: window,
        type: AnnotationEditorParamsType.FREETEXT_SIZE,
        value: noteFontSize,
      });
    }
  }, [activeTool, activeColor, noteFontSize, annotationsReady]);

  // Synchronize single vs dual-page layout
  useEffect(() => {
    const stack = engineRef.current;
    if (!stack) return;
    stack.viewer.spreadMode = dualPageLayout ? SpreadMode.ODD : SpreadMode.NONE;
  }, [dualPageLayout]);

  const jumpToPage = useCallback(
    (requested: number) => {
      const target = Math.max(1, Math.min(requested, pageCount));
      const stack = engineRef.current;
      if (stack) {
        stack.viewer.currentPageNumber = target;
      }
      setActivePage(target);
    },
    [pageCount],
  );

  const stepZoom = useCallback((delta: number) => {
    const stack = engineRef.current;
    if (!stack) return;
    const next = Math.min(
      PDF_LIMITS.maxZoom,
      Math.max(PDF_LIMITS.minZoom, Math.round((stack.viewer.currentScale + delta) * 100) / 100),
    );
    stack.viewer.currentScale = next;
  }, []);

  const setZoomScale = useCallback((scale: number) => {
    const stack = engineRef.current;
    if (!stack || !Number.isFinite(scale)) return;
    const next = Math.min(PDF_LIMITS.maxZoom, Math.max(PDF_LIMITS.minZoom, scale));
    stack.viewer.currentScale = next;
  }, []);

  const fitToWidth = useCallback(() => {
    const stack = engineRef.current;
    if (!stack) return;
    stack.viewer.currentScaleValue = 'page-width';
    setFitMode('width');
  }, []);

  const toggleFitMode = useCallback(() => {
    const stack = engineRef.current;
    if (!stack) return;
    const next = fitMode === 'width' ? 'page' : 'width';
    stack.viewer.currentScaleValue = next === 'page' ? 'page-fit' : 'page-width';
    setFitMode(next);
  }, [fitMode]);

  const undoAnnotation = useCallback(() => {
    uiManagerRef.current?.undo?.();
  }, []);

  const redoAnnotation = useCallback(() => {
    uiManagerRef.current?.redo?.();
  }, []);

  const navigateOutlineDest = useCallback((dest: string | unknown[] | null) => {
    const stack = engineRef.current;
    if (dest && stack) {
      void stack.links.goToDestination(dest);
    }
  }, []);

  const dispatchFind = useCallback(
    (query: string, opts?: { previous?: boolean; repeat?: boolean; highlightAll?: boolean }) => {
      engineRef.current?.bus.dispatch('find', {
        type: opts?.repeat ? 'again' : '',
        query,
        caseSensitive: false,
        entireWord: false,
        highlightAll: opts?.highlightAll ?? true,
        findPrevious: opts?.previous ?? false,
      });
    },
    [],
  );

  const hasUnflushedAnnotations = useCallback((): boolean => {
    if (!documentProxy) return false;
    return (
      hasAnnotationEdits ||
      (documentProxy.annotationStorage.size > 0 && !annotationsFlushedRef.current)
    );
  }, [documentProxy, hasAnnotationEdits]);

  const serializeAnnotations = useCallback(async (): Promise<Uint8Array | null> => {
    if (!documentProxy || !hasUnflushedAnnotations()) return null;
    const raw = await documentProxy.saveDocument();
    return new Uint8Array(raw);
  }, [documentProxy, hasUnflushedAnnotations]);

  const markAnnotationsClean = useCallback(() => {
    annotationsFlushedRef.current = true;
    documentProxy?.annotationStorage.resetModified();
    setHasAnnotationEdits(false);
  }, [documentProxy]);

  const insertStampFromDataUrl = useCallback(
    async (dataUrl: string): Promise<boolean> => {
      const stack = engineRef.current;
      const uiManager = uiManagerRef.current;
      if (!stack || !uiManager?.getLayer) return false;
      try {
        stack.viewer.annotationEditorMode = { mode: AnnotationEditorType.STAMP };
        // Scale signature image so its default placed width is ~25% of a standard page (~150px)
        let blob: Blob;
        try {
          const img = await new Promise<HTMLImageElement>((resolve, reject) => {
            const el = new Image();
            el.onload = () => resolve(el);
            el.onerror = reject;
            el.src = dataUrl;
          });
          const targetW = 150;
          const aspect = img.naturalWidth > 0 ? img.naturalHeight / img.naturalWidth : 0.4;
          const targetH = Math.max(24, Math.round(targetW * aspect));
          const canvas = document.createElement('canvas');
          canvas.width = targetW;
          canvas.height = targetH;
          const ctx = canvas.getContext('2d');
          if (ctx) {
            ctx.drawImage(img, 0, 0, targetW, targetH);
            blob = await new Promise<Blob>((resolve, reject) =>
              canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('toBlob failed'))), 'image/png'),
            );
          } else {
            blob = await (await fetch(dataUrl)).blob();
          }
        } catch {
          blob = await (await fetch(dataUrl)).blob();
        }
        const file = new File([blob], 'semnatura.png', { type: blob.type || 'image/png' });
        const pageIndex = Math.max(0, (stack.viewer.currentPageNumber || activePage) - 1);
        const layer = uiManager.getLayer(pageIndex);
        if (!layer?.pasteEditor) return false;
        layer.pasteEditor(AnnotationEditorType.STAMP, { bitmapFile: file });
        return true;
      } catch (err) {
        onEngineErrorRef.current(
          err instanceof Error ? `Eroare semnătură: ${err.message}` : 'Nu s-a putut plasa semnătura.',
        );
        return false;
      }
    },
    [activePage],
  );

  return {
    viewportHostRef,
    pagesHostRef,
    documentProxy,
    pageCount,
    activePage,
    zoomPercent,
    fitMode,
    annotationsReady,
    hasAnnotationEdits,
    canUndoAnnotation,
    canRedoAnnotation,
    findProgress,
    jumpToPage,
    stepZoom,
    setZoomScale,
    fitToWidth,
    toggleFitMode,
    undoAnnotation,
    redoAnnotation,
    navigateOutlineDest,
    dispatchFind,
    hasUnflushedAnnotations,
    serializeAnnotations,
    markAnnotationsClean,
    insertStampFromDataUrl,
    passwordPrompt,
    openedWithPassword,
    submitPassword,
    cancelPassword,
  };
}

/** Mesaj în română pentru erorile pdf.js la deschidere (fără text tehnic în engleză). */
function describePdfLoadError(err: unknown): string {
  const name = err instanceof Error ? err.name : '';
  if (name === 'PasswordException') {
    return 'PDF-ul este protejat cu parolă. Introdu parola corectă pentru a-l deschide.';
  }
  if (name === 'InvalidPDFException') {
    return 'Fișierul nu este un PDF valid sau este deteriorat (poate s-a descărcat doar pe jumătate).';
  }
  if (name === 'MissingPDFException') {
    return 'Fișierul PDF nu a fost găsit.';
  }
  return 'Nu s-a putut încărca PDF-ul. Fișierul poate fi deteriorat.';
}
