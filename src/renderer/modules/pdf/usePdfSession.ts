import { useCallback, useEffect, useRef, useState } from 'react';

interface UsePdfSessionOptions {
  initialFilePath: string;
  initialFileName: string;
  initialSizeBytes: number;
  initialEncrypted?: boolean;
  openedWithPassword?: boolean;
  hasAnnotationEdits: boolean;
  serializeAnnotations: () => Promise<Uint8Array | null>;
  markAnnotationsClean: () => void;
  onBytesReplaced: (nextBytes: Uint8Array) => void;
  onFileChanged: (filePath: string, fileName: string) => void;
  registerLeaveGuard?: (guard: (() => Promise<boolean>) | null) => void;
}

export const PDF_ENCRYPTED_PAGE_OPS_MSG =
  'PDF cu parolă: operațiile pe pagini nu sunt disponibile';

export function usePdfSession({
  initialFilePath,
  initialFileName,
  initialSizeBytes,
  initialEncrypted = false,
  openedWithPassword = false,
  hasAnnotationEdits,
  serializeAnnotations,
  markAnnotationsClean,
  onBytesReplaced,
  onFileChanged,
  registerLeaveGuard,
}: UsePdfSessionOptions) {
  const [filePath, setFilePath] = useState(initialFilePath);
  const [fileName, setFileName] = useState(initialFileName);
  const [fileSizeBytes, setFileSizeBytes] = useState(initialSizeBytes);
  const [fileEncrypted, setFileEncrypted] = useState<boolean>(initialEncrypted);
  const [sessionId, setSessionId] = useState<string | null>(null);
  const [revision, setRevision] = useState<number>(1);
  const [redoCount, setRedoCount] = useState<number>(0);
  const [savedRevision, setSavedRevision] = useState<number>(1);
  const [working, setWorking] = useState<boolean>(false);
  const [statusMessage, setStatusMessage] = useState<string>('');

  const activeSessionRef = useRef<string | null>(null);

  const isPasswordProtected = Boolean(openedWithPassword || fileEncrypted);
  const isDirty = revision !== savedRevision || hasAnnotationEdits;
  const canUndo = revision > 1;
  const canRedo = redoCount > 0;

  const replaceSession = useCallback(async (targetPath: string): Promise<string | null> => {
    const oldId = activeSessionRef.current;
    if (oldId) {
      activeSessionRef.current = null;
      setSessionId(null);
      void window.patrufoi.pdfCloseSession(oldId);
    }

    const opened = await window.patrufoi.pdfOpenSession(targetPath);
    if (opened.error || !opened.sessionId) {
      setStatusMessage(`Eroare sesiune PDF: ${opened.error ?? 'necunoscută'}`);
      return null;
    }

    activeSessionRef.current = opened.sessionId;
    setSessionId(opened.sessionId);
    const rev = opened.versionCount ?? 1;
    setRevision(rev);
    setRedoCount(0);
    setSavedRevision(rev);
    return opened.sessionId;
  }, []);

  // Open isolated working-copy session on mount and release temp dir on unmount
  useEffect(() => {
    let mounted = true;
    void window.patrufoi.pdfOpenSession(initialFilePath).then((opened) => {
      if (!mounted) {
        if (opened.sessionId) {
          void window.patrufoi.pdfCloseSession(opened.sessionId);
        }
        return;
      }
      if (opened.error || !opened.sessionId) {
        setStatusMessage(`Eroare sesiune PDF: ${opened.error ?? 'necunoscută'}`);
        return;
      }
      activeSessionRef.current = opened.sessionId;
      setSessionId(opened.sessionId);
      const rev = opened.versionCount ?? 1;
      setRevision(rev);
      setRedoCount(0);
      setSavedRevision(rev);
    });

    return () => {
      mounted = false;
      const sid = activeSessionRef.current;
      activeSessionRef.current = null;
      if (sid) {
        void window.patrufoi.pdfCloseSession(sid);
      }
    };
  }, [initialFilePath]);

  const syncPendingAnnotations = useCallback(
    async (sid: string): Promise<boolean> => {
      try {
        const snapshot = await serializeAnnotations();
        if (!snapshot) return true;

        const committed = await window.patrufoi.pdfCommitWorking(sid, snapshot);
        if (committed.error) {
          setStatusMessage(`Eroare: ${committed.error}`);
          return false;
        }
        if (typeof committed.versionCount === 'number') {
          setRevision(committed.versionCount);
          setRedoCount(0);
        }
        if (typeof committed.fileSizeBytes === 'number') setFileSizeBytes(committed.fileSizeBytes);
        markAnnotationsClean();
        return true;
      } catch (err) {
        setStatusMessage(
          err instanceof Error
            ? `Eroare adnotări: ${err.message}`
            : 'Eroare la păstrarea adnotărilor.',
        );
        return false;
      }
    },
    [serializeAnnotations, markAnnotationsClean],
  );

  const commitToDisk = useCallback(
    async (saveAs = false): Promise<boolean> => {
      const sid = activeSessionRef.current;
      if (!sid) return false;
      setWorking(true);
      setStatusMessage('Se salvează PDF-ul…');
      try {
        const annotationSnapshot = await serializeAnnotations();
        if (!saveAs && !annotationSnapshot && revision === savedRevision) {
          setStatusMessage(
            isPasswordProtected
              ? 'PDF cu parolă: nu există modificări de salvat.'
              : 'Nu există modificări de salvat.',
          );
          return false;
        }
        const res = await window.patrufoi.pdfCommit(sid, annotationSnapshot, saveAs);
        if (res.canceled) {
          setStatusMessage('Salvare anulată');
          return false;
        }
        if (res.error) {
          setStatusMessage(`Eroare: ${res.error}`);
          return false;
        }
        if (res.filePath && res.fileName) {
          setFilePath(res.filePath);
          setFileName(res.fileName);
          onFileChanged(res.filePath, res.fileName);
        }
        if (typeof res.versionCount === 'number') {
          setRevision(res.versionCount);
          setSavedRevision(res.versionCount);
        } else {
          setSavedRevision(revision);
        }
        if (typeof res.fileSizeBytes === 'number') {
          setFileSizeBytes(res.fileSizeBytes);
        }
        if (annotationSnapshot) {
          markAnnotationsClean();
        }
        setStatusMessage(
          saveAs && res.fileName
            ? `Salvat ca ${res.fileName}`
            : `Salvat la ${new Date().toLocaleTimeString('ro-RO')}`,
        );
        return true;
      } catch (err) {
        setStatusMessage(err instanceof Error ? `Eroare: ${err.message}` : 'Eroare la salvare.');
        return false;
      } finally {
        setWorking(false);
      }
    },
    [serializeAnnotations, markAnnotationsClean, onFileChanged, revision, savedRevision, isPasswordProtected],
  );

  const undoRevision = useCallback(async () => {
    const sid = activeSessionRef.current;
    if (!sid || revision <= 1 || working) return;

    setWorking(true);
    setStatusMessage('Se anulează ultima modificare…');
    const res = await window.patrufoi.pdfUndo(sid);
    setWorking(false);

    if (res.canceled) {
      setStatusMessage('Nu există modificări de anulat');
      return;
    }
    if (res.error || !res.pdfData) {
      setStatusMessage(`Eroare: ${res.error ?? 'necunoscută'}`);
      return;
    }
    if (typeof res.versionCount === 'number') setRevision(res.versionCount);
    setRedoCount(typeof res.redoCount === 'number' ? res.redoCount : 0);
    if (typeof res.fileSizeBytes === 'number') setFileSizeBytes(res.fileSizeBytes);
    onBytesReplaced(new Uint8Array(res.pdfData));
    setStatusMessage('Ultima modificare a fost anulată');
  }, [revision, working, onBytesReplaced]);

  const redoRevision = useCallback(async () => {
    const sid = activeSessionRef.current;
    if (!sid || redoCount <= 0 || working) return;

    setWorking(true);
    setStatusMessage('Se reface modificarea…');
    const res = await window.patrufoi.pdfRedo(sid);
    setWorking(false);

    if (res.canceled) {
      setStatusMessage('Nu există modificări de refăcut');
      return;
    }
    if (res.error || !res.pdfData) {
      setStatusMessage(`Eroare: ${res.error ?? 'necunoscută'}`);
      return;
    }
    if (typeof res.versionCount === 'number') setRevision(res.versionCount);
    setRedoCount(typeof res.redoCount === 'number' ? res.redoCount : 0);
    if (typeof res.fileSizeBytes === 'number') setFileSizeBytes(res.fileSizeBytes);
    onBytesReplaced(new Uint8Array(res.pdfData));
    setStatusMessage('Modificarea a fost refăcută');
  }, [redoCount, working, onBytesReplaced]);

  const confirmLeaveIfDirty = useCallback(async (): Promise<boolean> => {
    if (!isDirty) return true;
    const choice = await window.patrufoi.confirmUnsaved(fileName);
    if (choice === 'cancel') return false;
    if (choice === 'save') return commitToDisk(false);
    return true;
  }, [isDirty, fileName, commitToDisk]);

  // Register navigation guard and keep Electron window-close dirty flag synchronized
  useEffect(() => {
    registerLeaveGuard?.(confirmLeaveIfDirty);
    return () => registerLeaveGuard?.(null);
  }, [registerLeaveGuard, confirmLeaveIfDirty]);

  useEffect(() => {
    void window.patrufoi.setDirtyState(isDirty, fileName);
  }, [isDirty, fileName]);

  useEffect(() => {
    return () => {
      void window.patrufoi.setDirtyState(false);
    };
  }, []);

  useEffect(() => {
    return window.patrufoi.onSaveBeforeClose(() => {
      void commitToDisk(false).then((ok) => {
        window.patrufoi.notifySaveBeforeCloseDone(ok);
      });
    });
  }, [commitToDisk]);

  const openAnotherPdf = useCallback(async () => {
    if (!(await confirmLeaveIfDirty())) return;
    const picked = await window.patrufoi.openFileDialog('pdf');
    if (picked.canceled || picked.error || !picked.pdfData || !picked.filePath || !picked.fileName) {
      if (picked.error) setStatusMessage(`Eroare: ${picked.error}`);
      return;
    }
    const sid = await replaceSession(picked.filePath);
    if (!sid) return;
    setFilePath(picked.filePath);
    setFileName(picked.fileName);
    setFileSizeBytes(picked.pdfInfo?.file_size_bytes ?? picked.pdfData.byteLength);
    setFileEncrypted(Boolean(picked.pdfInfo?.encrypted));
    onBytesReplaced(new Uint8Array(picked.pdfData));
    onFileChanged(picked.filePath, picked.fileName);
    setStatusMessage(`Deschis: ${picked.fileName}`);
  }, [confirmLeaveIfDirty, replaceSession, onBytesReplaced, onFileChanged]);

  const rotatePages = useCallback(
    async (target: number | number[] | 'all', degrees: 90 | -90 = 90) => {
      if (isPasswordProtected) {
        setStatusMessage(PDF_ENCRYPTED_PAGE_OPS_MSG);
        return;
      }
      const sid = activeSessionRef.current;
      if (!sid) return;
      setWorking(true);
      setStatusMessage(target === 'all' ? 'Se rotesc toate paginile…' : 'Se rotește pagina…');
      if (!(await syncPendingAnnotations(sid))) {
        setWorking(false);
        return;
      }
      const res = await window.patrufoi.pdfRotatePage(sid, target, degrees);
      setWorking(false);
      if (res.error || !res.pdfData) {
        setStatusMessage(`Eroare: ${res.error ?? 'necunoscută'}`);
        return;
      }
      if (typeof res.versionCount === 'number') {
        setRevision(res.versionCount);
        setRedoCount(0);
      }
      if (typeof res.fileSizeBytes === 'number') setFileSizeBytes(res.fileSizeBytes);
      onBytesReplaced(new Uint8Array(res.pdfData));
      const degLabel = degrees === 90 ? '90°' : '−90°';
      if (target === 'all') {
        setStatusMessage(`Toate paginile rotite cu ${degLabel} (nesalvat)`);
      } else if (Array.isArray(target) && target.length > 1) {
        setStatusMessage(`${target.length} pagini rotite cu ${degLabel} (nesalvat)`);
      } else {
        const single = Array.isArray(target) ? target[0] : target;
        setStatusMessage(`Pagina ${single} rotită cu ${degLabel} (nesalvat)`);
      }
    },
    [isPasswordProtected, syncPendingAnnotations, onBytesReplaced],
  );

  const reorderPages = useCallback(
    async (newOrder: number[], progressLabel: string, doneLabel: string) => {
      if (isPasswordProtected) {
        setStatusMessage(PDF_ENCRYPTED_PAGE_OPS_MSG);
        return;
      }
      const sid = activeSessionRef.current;
      if (!sid) return;
      setWorking(true);
      setStatusMessage(progressLabel);
      if (!(await syncPendingAnnotations(sid))) {
        setWorking(false);
        return;
      }
      const res = await window.patrufoi.pdfReorderPages(sid, newOrder);
      setWorking(false);
      if (res.error || !res.pdfData) {
        setStatusMessage(`Eroare: ${res.error ?? 'necunoscută'}`);
        return;
      }
      if (typeof res.versionCount === 'number') {
        setRevision(res.versionCount);
        setRedoCount(0);
      }
      if (typeof res.fileSizeBytes === 'number') setFileSizeBytes(res.fileSizeBytes);
      onBytesReplaced(new Uint8Array(res.pdfData));
      setStatusMessage(doneLabel);
    },
    [isPasswordProtected, syncPendingAnnotations, onBytesReplaced],
  );

  const movePage = useCallback(
    async (pageNumber: number, direction: -1 | 1, totalPages: number) => {
      const destination = pageNumber + direction;
      if (destination < 1 || destination > totalPages) return;
      const sequence = Array.from({ length: totalPages }, (_, idx) => idx + 1);
      sequence[pageNumber - 1] = destination;
      sequence[destination - 1] = pageNumber;
      await reorderPages(
        sequence,
        'Se reordonează paginile…',
        `Pagina ${pageNumber} mutată pe poziția ${destination} (nesalvat)`,
      );
    },
    [reorderPages],
  );

  const removePage = useCallback(
    async (pageNumber: number, totalPages: number) => {
      if (totalPages <= 1) return;
      const remaining = Array.from({ length: totalPages }, (_, idx) => idx + 1).filter(
        (n) => n !== pageNumber,
      );
      await reorderPages(remaining, 'Se șterge pagina…', `Pagina ${pageNumber} ștearsă`);
    },
    [reorderPages],
  );

  const insertBlankPage = useCallback(
    async (afterPage: number | 'end') => {
      if (isPasswordProtected) {
        setStatusMessage(PDF_ENCRYPTED_PAGE_OPS_MSG);
        return;
      }
      const sid = activeSessionRef.current;
      if (!sid) return;
      setWorking(true);
      setStatusMessage('Se adaugă pagina goală…');
      if (!(await syncPendingAnnotations(sid))) {
        setWorking(false);
        return;
      }
      const res = await window.patrufoi.pdfInsertBlankPage(sid, afterPage);
      setWorking(false);
      if (res.error || !res.pdfData) {
        setStatusMessage(`Eroare: ${res.error ?? 'necunoscută'}`);
        return;
      }
      if (typeof res.versionCount === 'number') {
        setRevision(res.versionCount);
        setRedoCount(0);
      }
      if (typeof res.fileSizeBytes === 'number') setFileSizeBytes(res.fileSizeBytes);
      onBytesReplaced(new Uint8Array(res.pdfData));
      setStatusMessage(
        afterPage === 'end'
          ? 'Pagină goală adăugată la sfârșit (nesalvat)'
          : `Pagină goală adăugată după pagina ${afterPage} (nesalvat)`,
      );
    },
    [isPasswordProtected, syncPendingAnnotations, onBytesReplaced],
  );

  const prepareForMerge = useCallback(async (): Promise<boolean> => {
    if (isPasswordProtected) {
      setStatusMessage(PDF_ENCRYPTED_PAGE_OPS_MSG);
      return false;
    }
    if (!isDirty) return true;
    const choice = await window.patrufoi.confirmUnsaved(fileName, 'merge');
    if (choice === 'cancel') return false;
    if (choice === 'save') return commitToDisk(false);
    return true;
  }, [isPasswordProtected, isDirty, fileName, commitToDisk]);

  const mergePdfList = useCallback(
    async (filePaths: string[]): Promise<boolean> => {
      if (isPasswordProtected) {
        setStatusMessage(PDF_ENCRYPTED_PAGE_OPS_MSG);
        return false;
      }
      if (filePaths.length < 2) return false;
      setWorking(true);
      setStatusMessage('Se combină PDF-urile…');
      const res = await window.patrufoi.pdfMergeFiles(filePaths, filePath);
      setWorking(false);
      if (res.canceled) {
        setStatusMessage('Combinare anulată');
        return false;
      }
      if (res.error || !res.pdfData || !res.output_path) {
        setStatusMessage(`Eroare: ${res.error ?? 'necunoscută'}`);
        return false;
      }
      const mergedName = res.output_path.split(/[\\/]/).pop() ?? fileName;
      await replaceSession(res.output_path);
      markAnnotationsClean();
      setFilePath(res.output_path);
      setFileName(mergedName);
      setFileEncrypted(false);
      if (typeof res.fileSizeBytes === 'number') setFileSizeBytes(res.fileSizeBytes);
      onBytesReplaced(new Uint8Array(res.pdfData));
      onFileChanged(res.output_path, mergedName);
      setStatusMessage(`PDF combinat salvat: ${mergedName} (${res.page_count} pagini)`);
      return true;
    },
    [isPasswordProtected, filePath, fileName, replaceSession, markAnnotationsClean, onBytesReplaced, onFileChanged],
  );

  const exportToMarkdown = useCallback(async () => {
    const sid = activeSessionRef.current;
    if (!sid) return;
    setWorking(true);
    setStatusMessage('Se exportă textul…');
    if (!(await syncPendingAnnotations(sid))) {
      setWorking(false);
      return;
    }
    const res = await window.patrufoi.pdfExportMarkdown(sid);
    setWorking(false);
    if (res.canceled) {
      setStatusMessage('Export anulat');
      return;
    }
    if (res.error) {
      setStatusMessage(`Eroare: ${res.error}`);
      return;
    }
    setStatusMessage(`Text exportat (${res.pageCount} pagini)`);
  }, [syncPendingAnnotations]);

  const extractPages = useCallback(
    async (pageNumbers: number[]): Promise<{ filePath: string; fileName: string } | null> => {
      if (isPasswordProtected) {
        setStatusMessage(PDF_ENCRYPTED_PAGE_OPS_MSG);
        return null;
      }
      const sid = activeSessionRef.current;
      if (!sid || working || pageNumbers.length === 0) return null;
      setWorking(true);
      setStatusMessage('Se extrag paginile selectate…');
      if (!(await syncPendingAnnotations(sid))) {
        setWorking(false);
        return null;
      }
      const res = await window.patrufoi.pdfExtractPages(sid, pageNumbers);
      setWorking(false);
      if (res.canceled) {
        setStatusMessage('Extragere anulată');
        return null;
      }
      if (res.error || !res.filePath || !res.fileName) {
        setStatusMessage(`Eroare: ${res.error ?? 'necunoscută'}`);
        return null;
      }
      const count = res.pageCount ?? pageNumbers.length;
      setStatusMessage(
        `Extrase ${count} ${count === 1 ? 'pagină' : 'pagini'} în ${res.fileName}`,
      );
      return { filePath: res.filePath, fileName: res.fileName };
    },
    [isPasswordProtected, working, syncPendingAnnotations],
  );

  const printCurrentPdf = useCallback(async (): Promise<boolean> => {
    const sid = activeSessionRef.current;
    if (!sid || working) return false;
    setWorking(true);
    setStatusMessage('Se pregătește tipărirea…');
    try {
      const annotationSnapshot = await serializeAnnotations();
      const res = await window.patrufoi.pdfPrint(sid, annotationSnapshot);
      if (!res.ok) {
        setStatusMessage(res.error || 'Tipărire anulată');
        return false;
      }
      setStatusMessage('Trimis la imprimantă');
      return true;
    } catch (err) {
      setStatusMessage(err instanceof Error ? `Eroare: ${err.message}` : 'Eroare la tipărire.');
      return false;
    } finally {
      setWorking(false);
    }
  }, [working, serializeAnnotations]);

  return {
    filePath,
    fileName,
    fileSizeBytes,
    sessionId,
    isPasswordProtected,
    isDirty,
    canUndo,
    canRedo,
    working,
    statusMessage,
    setStatusMessage,
    commitToDisk,
    undoRevision,
    redoRevision,
    confirmLeaveIfDirty,
    openAnotherPdf,
    rotatePages,
    movePage,
    removePage,
    insertBlankPage,
    prepareForMerge,
    mergePdfList,
    exportToMarkdown,
    extractPages,
    printCurrentPdf,
  };
}
