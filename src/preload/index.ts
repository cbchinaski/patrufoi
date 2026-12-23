import { contextBridge, ipcRenderer } from 'electron';
import type {
  AppTheme,
  AutosavePayload,
  DocumentKind,
  DocxSavePayload,
  PatruFoiApi,
  PrintPageOptions,
  UiScale,
  UnsavedContext,
} from '../shared/types';

const api: PatruFoiApi = {
  getAppVersion: () => ipcRenderer.invoke('app:get-version'),
  copyText: (text: string) => ipcRenderer.invoke('app:copy-text', text),
  readClipboardText: () => ipcRenderer.invoke('app:read-clipboard-text'),
  getSettings: () => ipcRenderer.invoke('app:get-settings'),
  setTheme: (theme: AppTheme) => ipcRenderer.invoke('app:set-theme', theme),
  setAutoSave: (enabled: boolean) => ipcRenderer.invoke('app:set-auto-save', enabled),
  setSpellLanguages: (languages: string[]) =>
    ipcRenderer.invoke('app:set-spell-languages', languages),
  setUiScale: (scale: UiScale) => ipcRenderer.invoke('app:set-ui-scale', scale),
  setTutorialSeen: (seen: boolean) => ipcRenderer.invoke('app:set-tutorial-seen', seen),
  setDirtyState: (dirty: boolean, fileName?: string, docId?: string) =>
    ipcRenderer.invoke('app:set-dirty-state', dirty, fileName, docId),
  setWindowTitle: (title: string) => ipcRenderer.invoke('app:set-title', title),
  setFullScreen: (enabled: boolean) => ipcRenderer.invoke('app:set-fullscreen', enabled),
  confirmUnsaved: (fileName: string, context?: UnsavedContext) =>
    ipcRenderer.invoke('app:confirm-unsaved', fileName, context),
  confirmOverwriteImported: (fileName: string, filePath?: string, alwaysAsk = true, alsoLost?: string[]) =>
    ipcRenderer.invoke('docs:confirm-overwrite-imported', fileName, filePath, alwaysAsk, alsoLost),
  notifySaveBeforeCloseDone: (saved: boolean) =>
    ipcRenderer.send('app:save-before-close-done', saved),
  getRecentFiles: () => ipcRenderer.invoke('app:get-recent'),
  removeRecentFile: (filePath: string) => ipcRenderer.invoke('app:remove-recent', filePath),
  clearRecentFiles: () => ipcRenderer.invoke('app:clear-recent'),

  openFileDialog: (kind?: DocumentKind) => ipcRenderer.invoke('file:open-dialog', kind),
  openFilePath: (filePath: string) => ipcRenderer.invoke('file:open-path', filePath),
  showItemInFolder: (filePath: string) => ipcRenderer.invoke('file:show-in-folder', filePath),
  saveDocx: (payload: DocxSavePayload) => ipcRenderer.invoke('docs:save', payload),
  saveDocxAs: (payload: DocxSavePayload) => ipcRenderer.invoke('docs:save-as', payload),
  docsPreviewMarkdown: (html: string, frontmatter?: string) =>
    ipcRenderer.invoke('docs:preview-markdown', html, frontmatter),
  docsParseMarkdown: (markdown: string, filePath?: string) =>
    ipcRenderer.invoke('docs:parse-markdown', markdown, filePath),
  exportPdf: (options?: PrintPageOptions) => ipcRenderer.invoke('docs:export-pdf', options),
  slidesExportPdf: (suggestedName?: string) =>
    ipcRenderer.invoke('slides:export-pdf', suggestedName),
  slidesSave: (payload: { filePath?: string; deck: unknown }) =>
    ipcRenderer.invoke('slides:save', payload),
  slidesSaveAs: (payload: { filePath?: string; deck: unknown }) =>
    ipcRenderer.invoke('slides:save-as', payload),
  sheetsReadOriginal: (originalId: string) => ipcRenderer.invoke('sheets:read-original', originalId),
  sheetsReadExtras: (originalId: string) => ipcRenderer.invoke('sheets:read-extras', originalId),
  sheetsReadPivots: (originalId: string) => ipcRenderer.invoke('sheets:read-pivots', originalId),
  docsReadOriginal: (originalId: string) => ipcRenderer.invoke('docs:read-original', originalId),
  docsReadComments: (originalId: string) => ipcRenderer.invoke('docs:read-comments', originalId),
  sheetsSave: (payload: {
    filePath?: string;
    workbook: unknown;
    activeSheetIdx?: number;
    originalId?: string;
    targetHash?: string;
    pivots?: unknown;
  }) => ipcRenderer.invoke('sheets:save', payload),
  sheetsSaveAs: (payload: {
    filePath?: string;
    workbook: unknown;
    activeSheetIdx?: number;
    csvOnly?: boolean;
    originalId?: string;
    targetHash?: string;
    pivots?: unknown;
    rebuild?: boolean;
  }) =>
    ipcRenderer.invoke('sheets:save-as', payload),
  printDocument: (options?: PrintPageOptions) => ipcRenderer.invoke('docs:print', options),
  pickImageAsDataUrl: () => ipcRenderer.invoke('docs:pick-image'),
  writeAutosave: (payload: AutosavePayload) => ipcRenderer.invoke('docs:autosave-write', payload),
  clearAutosave: (docId: string) => ipcRenderer.invoke('docs:autosave-clear', docId),
  listAutosaves: () => ipcRenderer.invoke('docs:list-autosaves'),
  readAutosave: (docId: string) => ipcRenderer.invoke('docs:read-autosave', docId),

  pdfOpenSession: (filePath: string) => ipcRenderer.invoke('pdf:open-session', filePath),
  pdfCloseSession: (sessionId: string) => ipcRenderer.invoke('pdf:close-session', sessionId),
  pdfCommitWorking: (sessionId: string, data: Uint8Array) =>
    ipcRenderer.invoke('pdf:commit-working', sessionId, data),
  pdfUndo: (sessionId: string) => ipcRenderer.invoke('pdf:undo', sessionId),
  pdfRedo: (sessionId: string) => ipcRenderer.invoke('pdf:redo', sessionId),
  pdfCommit: (sessionId: string, data: Uint8Array | null, saveAs = false) =>
    ipcRenderer.invoke('pdf:commit', sessionId, data, saveAs),
  pdfRotatePage: (sessionId: string, pages: number | number[] | 'all', degrees: number) =>
    ipcRenderer.invoke('pdf:rotate', sessionId, pages, degrees),
  pdfReorderPages: (sessionId: string, pageOrder: number[]) =>
    ipcRenderer.invoke('pdf:reorder', sessionId, pageOrder),
  pdfInsertBlankPage: (sessionId: string, afterPage: number | 'end') =>
    ipcRenderer.invoke('pdf:insert-blank', sessionId, afterPage),
  pdfExtractPages: (sessionId: string, pageNumbers: number[]) =>
    ipcRenderer.invoke('pdf:extract-pages', sessionId, pageNumbers),
  pdfPickFiles: () => ipcRenderer.invoke('pdf:pick-files'),
  pdfMergeFiles: (filePaths: string[], defaultOutputPath?: string) =>
    ipcRenderer.invoke('pdf:merge', filePaths, defaultOutputPath),
  pdfPickImages: () => ipcRenderer.invoke('pdf:pick-images'),
  pdfFromImages: (imagePaths: string[], pageMode: 'a4' | 'auto' = 'a4') =>
    ipcRenderer.invoke('pdf:from-images', imagePaths, pageMode),
  pdfExportMarkdown: (sessionId: string) => ipcRenderer.invoke('pdf:export-markdown', sessionId),
  pdfExtractText: (sessionId: string) => ipcRenderer.invoke('pdf:extract-text', sessionId),
  pdfPrint: (sessionId: string, data: Uint8Array | null) =>
    ipcRenderer.invoke('pdf:print', sessionId, data),
  pdfListSignatures: () => ipcRenderer.invoke('pdf:list-signatures'),
  pdfSaveSignature: (name: string, dataUrl: string) =>
    ipcRenderer.invoke('pdf:save-signature', name, dataUrl),
  pdfDeleteSignature: (id: string) => ipcRenderer.invoke('pdf:delete-signature', id),

  onOpenFileFromOS: (callback: (filePath: string) => void) => {
    const listener = (_event: Electron.IpcRendererEvent, filePath: string) => callback(filePath);
    ipcRenderer.on('os:open-file', listener);
    return () => ipcRenderer.removeListener('os:open-file', listener);
  },
  takePendingFile: () => ipcRenderer.invoke('app:take-pending-file'),
  onSpellLanguagesChanged: (callback: (languages: string[]) => void) => {
    const listener = (_event: Electron.IpcRendererEvent, languages: string[]) =>
      callback(languages);
    ipcRenderer.on('app:spell-languages-changed', listener);
    return () => ipcRenderer.removeListener('app:spell-languages-changed', listener);
  },
  onSaveBeforeClose: (callback: () => void) => {
    const listener = () => callback();
    ipcRenderer.on('app:save-before-close', listener);
    return () => ipcRenderer.removeListener('app:save-before-close', listener);
  },
  onExternalLinkBlocked: (callback: (url: string) => void) => {
    const listener = (_event: Electron.IpcRendererEvent, url: string) => callback(url);
    ipcRenderer.on('app:external-link-blocked', listener);
    return () => ipcRenderer.removeListener('app:external-link-blocked', listener);
  },
};

contextBridge.exposeInMainWorld('patrufoi', api);
