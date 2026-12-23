import { useCallback, useEffect, useRef, useState } from 'react';
import { MODULE_NAMES } from '../../shared/app-info';
import type { AutosavePayload, DocumentKind } from '../../shared/types';

/**
 * Generates a deterministic autosave document ID for a saved file path,
 * or a random UUID-based ID for unsaved documents.
 */
export async function computeStableDocId(filePath?: string): Promise<string> {
  if (!filePath) {
    const uuid =
      typeof crypto.randomUUID === 'function'
        ? crypto.randomUUID()
        : `${Date.now()}_${Math.random().toString(36).slice(2)}`;
    return `u_${uuid}`;
  }
  const encoded = new TextEncoder().encode(filePath.toLowerCase());
  const digest = await crypto.subtle.digest('SHA-1', encoded);
  const hex = Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
  return `f_${hex}`;
}

/** Copia de recuperare se scrie la 2 s după ultima modificare, dar nu mai târziu de 10 s de la prima. */
const AUTOSAVE_IDLE_MS = 2000;
const AUTOSAVE_MAX_WAIT_MS = 10_000;

export type AutosaveExtra = Omit<AutosavePayload, 'docId' | 'kind' | 'fileName' | 'filePath'>;

export interface UseDocumentLifecycleOptions {
  kind: Exclude<DocumentKind, 'pdf'>;
  fileName: string;
  filePath?: string;
  initialDocId?: string;
  isDirty: boolean;
  autoSaveEnabled: boolean;
  canAutosave?: boolean;
  autosaveDeps?: unknown[];
  serializeAutosave: () => AutosaveExtra | null | Promise<AutosaveExtra | null>;
  onSave: () => Promise<boolean>;
  onAutoSaved?: (at: Date) => void;
  registerLeaveGuard?: (guard: (() => Promise<boolean>) | null) => void;
}

/**
 * Shared lifecycle hook for Docs, Slides, and Sheets:
 * manages docId, window title, dirty state, leave-guard, onSaveBeforeClose, and debounced auto-save.
 */
export function useDocumentLifecycle({
  kind,
  fileName,
  filePath,
  initialDocId,
  isDirty,
  autoSaveEnabled,
  canAutosave = true,
  autosaveDeps = [],
  serializeAutosave,
  onSave,
  onAutoSaved,
  registerLeaveGuard,
}: UseDocumentLifecycleOptions) {
  const fallbackIdRef = useRef<string>(
    initialDocId ?? `u_init_${Math.random().toString(36).slice(2)}`,
  );
  const docIdRef = useRef<string>(fallbackIdRef.current);
  const [activeDocId, setActiveDocId] = useState<string>(fallbackIdRef.current);

  const syncDocIdForPath = useCallback(
    async (nextPath?: string, clearPrevious = false): Promise<string> => {
      const prevId = docIdRef.current;
      const nextId = await computeStableDocId(nextPath);
      docIdRef.current = nextId;
      setActiveDocId(nextId);
      if (clearPrevious && prevId !== nextId) {
        void window.patrufoi.clearAutosave(prevId);
      }
      return nextId;
    },
    [],
  );

  // Sync docId on mount or when initialDocId / initial filePath changes from outside
  const initSyncedRef = useRef<boolean>(false);
  useEffect(() => {
    if (initialDocId) {
      docIdRef.current = initialDocId;
      setActiveDocId(initialDocId);
      initSyncedRef.current = true;
      return;
    }
    if (!initSyncedRef.current) {
      initSyncedRef.current = true;
      if (filePath) {
        void syncDocIdForPath(filePath);
      } else {
        void computeStableDocId().then((id) => {
          docIdRef.current = id;
          setActiveDocId(id);
        });
      }
    }
  }, [initialDocId, filePath, syncDocIdForPath]);

  // Sync dirty state, active autosave docId, and window title to Electron main process
  useEffect(() => {
    void window.patrufoi.setDirtyState(isDirty, fileName, activeDocId);
    void window.patrufoi.setWindowTitle(
      `${isDirty ? '• ' : ''}${fileName} — ${MODULE_NAMES[kind].full}`,
    );
  }, [isDirty, fileName, activeDocId, kind]);

  // Clear dirty state when unmounting module
  useEffect(() => {
    return () => {
      void window.patrufoi.setDirtyState(false);
    };
  }, []);

  const confirmBeforeDiscard = useCallback(async (): Promise<boolean> => {
    if (!isDirty) return true;
    const action = await window.patrufoi.confirmUnsaved(fileName, 'close');
    if (action === 'cancel') return false;
    if (action === 'save') {
      return onSave();
    }
    await window.patrufoi.clearAutosave(docIdRef.current);
    return true;
  }, [isDirty, fileName, onSave]);

  useEffect(() => {
    registerLeaveGuard?.(confirmBeforeDiscard);
    return () => {
      registerLeaveGuard?.(null);
    };
  }, [registerLeaveGuard, confirmBeforeDiscard]);

  useEffect(() => {
    return window.patrufoi.onSaveBeforeClose(() => {
      void onSave().then((saved) => {
        window.patrufoi.notifySaveBeforeCloseDone(saved);
      });
    });
  }, [onSave]);

  const serializeRef = useRef(serializeAutosave);
  serializeRef.current = serializeAutosave;
  const onAutoSavedRef = useRef(onAutoSaved);
  onAutoSavedRef.current = onAutoSaved;

  const autosaveActive = autoSaveEnabled && isDirty && canAutosave;
  const autosaveMetaRef = useRef({ active: autosaveActive, kind, fileName, filePath });
  autosaveMetaRef.current = { active: autosaveActive, kind, fileName, filePath };
  const autosaveTimerRef = useRef<number | null>(null);
  const autosavePendingSinceRef = useRef<number | null>(null);
  /** Crește la fiecare anulare, ca o copie aflată în pregătire să nu mai fie scrisă după salvare sau închidere. */
  const autosaveRunRef = useRef(0);

  const cancelAutosave = useCallback(() => {
    if (autosaveTimerRef.current !== null) window.clearTimeout(autosaveTimerRef.current);
    autosaveTimerRef.current = null;
    autosavePendingSinceRef.current = null;
    autosaveRunRef.current += 1;
  }, []);

  const runAutosave = useCallback(async () => {
    autosaveTimerRef.current = null;
    autosavePendingSinceRef.current = null;
    autosaveRunRef.current += 1;
    const run = autosaveRunRef.current;
    try {
      const extra = await serializeRef.current();
      const meta = autosaveMetaRef.current;
      if (!extra || run !== autosaveRunRef.current || !meta.active) return;
      await window.patrufoi.writeAutosave({
        docId: docIdRef.current,
        kind: meta.kind,
        fileName: meta.fileName,
        filePath: meta.filePath ?? null,
        ...extra,
      });
      if (run === autosaveRunRef.current) onAutoSavedRef.current?.(new Date());
    } catch {
      // Copia de recuperare nu s-a putut scrie: nu anunțăm „Auto-salvat”; se reîncearcă la următoarea modificare.
    }
  }, []);

  /** De chemat la orice modificare: copia se scrie după o pauză, dar și în timpul scrisului neîntrerupt. */
  const scheduleAutosave = useCallback(() => {
    if (!autosaveMetaRef.current.active) return;
    const now = Date.now();
    autosavePendingSinceRef.current ??= now;
    const left = autosavePendingSinceRef.current + AUTOSAVE_MAX_WAIT_MS - now;
    if (autosaveTimerRef.current !== null) window.clearTimeout(autosaveTimerRef.current);
    autosaveTimerRef.current = window.setTimeout(
      () => void runAutosave(),
      Math.max(0, Math.min(AUTOSAVE_IDLE_MS, left)),
    );
  }, [runAutosave]);

  useEffect(() => {
    if (!autosaveActive) cancelAutosave();
  }, [autosaveActive, cancelAutosave]);
  useEffect(() => cancelAutosave, [cancelAutosave]);

  useEffect(() => {
    scheduleAutosave();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [autosaveActive, kind, fileName, filePath, ...autosaveDeps]);

  return {
    activeDocId,
    docIdRef,
    syncDocIdForPath,
    confirmBeforeDiscard,
    scheduleAutosave,
  };
}
