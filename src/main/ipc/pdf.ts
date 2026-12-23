import { BrowserWindow, dialog, ipcMain, session as electronSession } from 'electron';
import fs from 'node:fs/promises';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import type {
  PdfCommitResult,
  PdfCommitWorkingResult,
  PdfOpResult,
  PdfSessionOpenResult,
} from '../../shared/types';
import { fixCedillaDiacritics } from '../../shared/diacritics';
import { grantPath, isPathGranted } from '../granted-paths';
import { buildDialogDefaultPath, formatSaveError } from './shared';
import { rememberFolderFromFile } from '../store';
import {
  closePdfSession,
  commitPdfSession,
  commitWorkingPdf,
  currentPdfPath,
  getPdfSession,
  nextPdfPath,
  openPdfSession,
  pushPdfVersion,
  redoPdfVersion,
  undoPdfVersion,
} from '../pdf-session';
import {
  rustPdfExportMarkdown,
  rustPdfExtractText,
  rustPdfFromImages,
  rustPdfInsertBlank,
  rustPdfMerge,
  rustPdfReorder,
  rustPdfRotate,
} from '../rust-core';
import {
  deleteSignature,
  listSavedSignatures,
  recordRecentFile,
  saveSignature,
} from '../store';

export function registerPdfIpc(): void {
  ipcMain.handle(
    'pdf:open-session',
    async (_e, filePath: string): Promise<PdfSessionOpenResult> => {
      try {
        if (!isPathGranted(filePath)) {
          return { error: 'Calea fișierului nu este aprobată.' };
        }
        const res = await openPdfSession(filePath);
        return { sessionId: res.sessionId, versionCount: res.versionCount };
      } catch (err) {
        return { error: err instanceof Error ? err.message : 'Nu s-a putut deschide sesiunea PDF.' };
      }
    },
  );

  ipcMain.handle('pdf:close-session', async (_e, sessionId: string): Promise<void> => {
    await closePdfSession(sessionId);
  });

  ipcMain.handle(
    'pdf:commit-working',
    async (_e, sessionId: string, data: Uint8Array): Promise<PdfCommitWorkingResult> => {
      try {
        const res = await commitWorkingPdf(sessionId, data);
        return { versionCount: res.versionCount, fileSizeBytes: res.fileSizeBytes };
      } catch (err) {
        return {
          error: err instanceof Error ? err.message : 'Nu s-au putut salva adnotările în sesiune.',
        };
      }
    },
  );

  ipcMain.handle('pdf:undo', async (_e, sessionId: string): Promise<PdfOpResult> => {
    try {
      const res = await undoPdfVersion(sessionId);
      if (!res) {
        return { canceled: true };
      }
      return {
        ok: true,
        output_path: res.workPath,
        pdfData: res.pdfData,
        versionCount: res.versionCount,
        redoCount: res.redoCount,
        fileSizeBytes: res.fileSizeBytes,
      };
    } catch (err) {
      return { error: err instanceof Error ? err.message : 'Eroare la anularea ultimei operații.' };
    }
  });

  ipcMain.handle('pdf:redo', async (_e, sessionId: string): Promise<PdfOpResult> => {
    try {
      const res = await redoPdfVersion(sessionId);
      if (!res) {
        return { canceled: true };
      }
      return {
        ok: true,
        output_path: res.workPath,
        pdfData: res.pdfData,
        versionCount: res.versionCount,
        redoCount: res.redoCount,
        fileSizeBytes: res.fileSizeBytes,
      };
    } catch (err) {
      return { error: err instanceof Error ? err.message : 'Eroare la refacerea operației.' };
    }
  });

  ipcMain.handle(
    'pdf:commit',
    async (
      event,
      sessionId: string,
      data: Uint8Array | null,
      saveAs = false,
    ): Promise<PdfCommitResult> => {
      try {
        const session = getPdfSession(sessionId);
        let targetPath = session.originalPath;
        if (saveAs || !targetPath) {
          const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
          const res = await dialog.showSaveDialog(win, {
            title: 'Salvează PDF-ul ca',
            defaultPath: await buildDialogDefaultPath(
              targetPath ? path.basename(targetPath) : 'Document.pdf',
            ),
            filters: [{ name: 'PDF Document', extensions: ['pdf'] }],
          });
          if (res.canceled || !res.filePath) return { canceled: true };
          targetPath = grantPath(res.filePath);
          await rememberFolderFromFile(targetPath);
        } else if (targetPath && !isPathGranted(targetPath)) {
          return { error: 'Calea fișierului nu este aprobată.' };
        }
        const committed = await commitPdfSession(sessionId, data, targetPath);
        await recordRecentFile(committed.filePath, 'pdf');
        return committed;
      } catch (err) {
        return { error: formatSaveError(err, 'Eroare la salvarea PDF-ului.') };
      }
    },
  );

  ipcMain.handle(
    'pdf:rotate',
    async (
      _e,
      sessionId: string,
      pages: number | number[] | 'all',
      degrees: number,
    ): Promise<PdfOpResult> => {
      let outPath: string | null = null;
      try {
        const inPath = currentPdfPath(sessionId);
        outPath = nextPdfPath(sessionId);
        const res = await rustPdfRotate(inPath, outPath, pages, degrees);
        const versionCount = pushPdfVersion(sessionId, outPath);
        const buf = await fs.readFile(outPath);
        return {
          ...res,
          output_path: outPath,
          pdfData: new Uint8Array(buf),
          versionCount,
          fileSizeBytes: buf.byteLength,
        };
      } catch (err) {
        if (outPath) {
          await fs.rm(outPath, { force: true }).catch(() => {});
        }
        return { error: err instanceof Error ? err.message : 'Eroare la rotirea paginii.' };
      }
    },
  );

  ipcMain.handle(
    'pdf:reorder',
    async (_e, sessionId: string, pageOrder: number[]): Promise<PdfOpResult> => {
      let outPath: string | null = null;
      try {
        const inPath = currentPdfPath(sessionId);
        outPath = nextPdfPath(sessionId);
        const res = await rustPdfReorder(inPath, outPath, pageOrder);
        const versionCount = pushPdfVersion(sessionId, outPath);
        const buf = await fs.readFile(outPath);
        return {
          ...res,
          output_path: outPath,
          pdfData: new Uint8Array(buf),
          versionCount,
          fileSizeBytes: buf.byteLength,
        };
      } catch (err) {
        if (outPath) {
          await fs.rm(outPath, { force: true }).catch(() => {});
        }
        return { error: err instanceof Error ? err.message : 'Eroare la reordonarea paginilor.' };
      }
    },
  );

  ipcMain.handle(
    'pdf:insert-blank',
    async (_e, sessionId: string, afterPage: number | 'end'): Promise<PdfOpResult> => {
      let outPath: string | null = null;
      try {
        const inPath = currentPdfPath(sessionId);
        outPath = nextPdfPath(sessionId);
        const res = await rustPdfInsertBlank(inPath, outPath, afterPage);
        const versionCount = pushPdfVersion(sessionId, outPath);
        const buf = await fs.readFile(outPath);
        return {
          ...res,
          output_path: outPath,
          pdfData: new Uint8Array(buf),
          versionCount,
          fileSizeBytes: buf.byteLength,
        };
      } catch (err) {
        if (outPath) {
          await fs.rm(outPath, { force: true }).catch(() => {});
        }
        return { error: err instanceof Error ? err.message : 'Eroare la adăugarea paginii goale.' };
      }
    },
  );

  ipcMain.handle(
    'pdf:extract-pages',
    async (
      event,
      sessionId: string,
      pageNumbers: number[],
    ): Promise<{
      canceled?: boolean;
      filePath?: string;
      fileName?: string;
      pageCount?: number;
      error?: string;
    }> => {
      try {
        const session = getPdfSession(sessionId);
        const uniqueSorted = [...new Set(pageNumbers)]
          .filter((n) => Number.isInteger(n) && n >= 1)
          .sort((a, b) => a - b);
        if (uniqueSorted.length === 0) {
          return { error: 'Selectează cel puțin o pagină pentru extragere.' };
        }
        const sourcePath = currentPdfPath(sessionId);
        const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
        const rangeLabel =
          uniqueSorted.length === 1
            ? `pag-${uniqueSorted[0]}`
            : `pag-${uniqueSorted[0]}-${uniqueSorted[uniqueSorted.length - 1]}`;
        const save = await dialog.showSaveDialog(win, {
          title: 'Salvează paginile selectate ca PDF nou',
          defaultPath: await buildDialogDefaultPath(
            path.basename(session.originalPath).replace(/\.pdf$/i, `-${rangeLabel}.pdf`),
          ),
          filters: [{ name: 'Document PDF', extensions: ['pdf'] }],
        });
        if (save.canceled || !save.filePath) return { canceled: true };
        grantPath(save.filePath);
        await rememberFolderFromFile(save.filePath);

        const res = await rustPdfReorder(sourcePath, save.filePath, uniqueSorted);
        await recordRecentFile(save.filePath, 'pdf');
        return {
          filePath: save.filePath,
          fileName: path.basename(save.filePath),
          pageCount: res.page_count ?? uniqueSorted.length,
        };
      } catch (err) {
        return {
          error: formatSaveError(err, 'Eroare la extragerea paginilor.'),
        };
      }
    },
  );

  ipcMain.handle('pdf:pick-files', async (event) => {
    const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
    const pick = await dialog.showOpenDialog(win, {
      title: 'Adaugă fișiere PDF pentru combinare',
      defaultPath: await buildDialogDefaultPath(),
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'Documente PDF', extensions: ['pdf'] }],
    });
    if (pick.canceled || pick.filePaths.length === 0) {
      return { canceled: true, filePaths: [] };
    }
    pick.filePaths.forEach(grantPath);
    await rememberFolderFromFile(pick.filePaths[0]);
    return { filePaths: pick.filePaths };
  });

  ipcMain.handle(
    'pdf:merge',
    async (event, filePaths: string[], defaultOutputPath?: string): Promise<PdfOpResult> => {
      try {
        if (!Array.isArray(filePaths) || filePaths.length < 2) {
          return { error: 'Alege cel puțin două fișiere PDF pentru combinare.' };
        }
        if (!filePaths.every(isPathGranted)) {
          return { error: 'Calea fișierului nu este aprobată.' };
        }
        const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
        const basePath = defaultOutputPath || filePaths[0];
        const save = await dialog.showSaveDialog(win, {
          title: 'Salvează PDF-ul combinat',
          defaultPath: await buildDialogDefaultPath(
            path.basename(basePath).replace(/\.pdf$/i, '-combinat.pdf'),
          ),
          filters: [{ name: 'Document PDF', extensions: ['pdf'] }],
        });
        if (save.canceled || !save.filePath) return { canceled: true };
        grantPath(save.filePath);
        await rememberFolderFromFile(save.filePath);

        const res = await rustPdfMerge(save.filePath, filePaths);
        await recordRecentFile(save.filePath, 'pdf');
        const buf = await fs.readFile(save.filePath);
        return {
          ...res,
          output_path: save.filePath,
          pdfData: new Uint8Array(buf),
          fileSizeBytes: buf.byteLength,
        };
      } catch (err) {
        return { error: formatSaveError(err, 'Eroare la combinarea PDF-urilor.') };
      }
    },
  );

  ipcMain.handle('pdf:pick-images', async (event) => {
    const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
    const res = await dialog.showOpenDialog(win, {
      title: 'Alege poze (JPG sau PNG)',
      defaultPath: await buildDialogDefaultPath(undefined, 'images'),
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'Imagini (JPG, PNG)', extensions: ['jpg', 'jpeg', 'png'] }],
    });
    if (res.canceled || res.filePaths.length === 0) {
      return { canceled: true, filePaths: [] };
    }
    res.filePaths.forEach(grantPath);
    await rememberFolderFromFile(res.filePaths[0], 'images');
    return { filePaths: res.filePaths };
  });

  ipcMain.handle(
    'pdf:from-images',
    async (
      event,
      imagePaths: string[],
      pageMode: 'a4' | 'auto' = 'a4',
    ): Promise<PdfOpResult> => {
      try {
        if (!Array.isArray(imagePaths) || imagePaths.length === 0) {
          return { error: 'Selectează cel puțin o imagine.' };
        }
        if (!imagePaths.every(isPathGranted)) {
          return { error: 'Calea fișierului nu este aprobată.' };
        }
        const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
        const save = await dialog.showSaveDialog(win, {
          title: 'Salvează PDF din poze',
          defaultPath: await buildDialogDefaultPath('Tema-scanata.pdf'),
          filters: [{ name: 'Documente PDF', extensions: ['pdf'] }],
        });
        if (save.canceled || !save.filePath) {
          return { canceled: true };
        }
        grantPath(save.filePath);
        await rememberFolderFromFile(save.filePath);
        return await rustPdfFromImages(save.filePath, pageMode, imagePaths);
      } catch (err) {
        return {
          error: formatSaveError(err, 'Eroare la crearea PDF-ului din poze.'),
        };
      }
    },
  );

  ipcMain.handle('pdf:export-markdown', async (event, sessionId: string) => {
    try {
      const session = getPdfSession(sessionId);
      const sourcePath = currentPdfPath(sessionId);
      const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
      const save = await dialog.showSaveDialog(win, {
        title: 'Exportă textul din PDF',
        defaultPath: await buildDialogDefaultPath(
          path.basename(session.originalPath).replace(/\.pdf$/i, '.md'),
        ),
        filters: [{ name: 'Text formatat (.md)', extensions: ['md'] }],
      });
      if (save.canceled || !save.filePath) return { canceled: true };
      grantPath(save.filePath);
      await rememberFolderFromFile(save.filePath);
      const res = await rustPdfExportMarkdown(sourcePath, save.filePath);
      return { outputPath: res.output_path, pageCount: res.page_count };
    } catch (err) {
      return { error: err instanceof Error ? err.message : 'Eroare la exportul textului.' };
    }
  });

  ipcMain.handle('pdf:extract-text', async (_event, sessionId: string) => {
    try {
      const session = getPdfSession(sessionId);
      const sourcePath = currentPdfPath(sessionId);
      const res = await rustPdfExtractText(sourcePath);
      const pages = res.pages.map((p) => ({
        page: p.page,
        text: fixCedillaDiacritics(p.text),
      }));
      const suggestedTitle = path.basename(session.originalPath).replace(/\.pdf$/i, '.docx');
      return { pageCount: res.page_count, pages, suggestedTitle };
    } catch (err) {
      return { error: err instanceof Error ? err.message : 'Eroare la extragerea textului din PDF.' };
    }
  });

  ipcMain.handle(
    'pdf:print',
    async (
      _event,
      sessionId: string,
      annotationBytes: Uint8Array | null,
    ): Promise<{ ok: boolean; error?: string }> => {
      let tempPrintPath: string | null = null;
      let printWin: BrowserWindow | null = null;
      try {
        const pdfSession = getPdfSession(sessionId);
        let sourcePath = currentPdfPath(sessionId);
        if (annotationBytes && annotationBytes.byteLength > 0) {
          tempPrintPath = path.join(pdfSession.dir, `print-${Date.now()}.pdf`);
          await fs.writeFile(tempPrintPath, Buffer.from(annotationBytes));
          sourcePath = tempPrintPath;
        }

        const printPartition = electronSession.fromPartition('pf-pdf-print');
        printPartition.webRequest.onBeforeRequest((details, callback) => {
          const u = details.url;
          const allowed =
            u.startsWith('file://') ||
            u.startsWith('data:') ||
            u.startsWith('blob:') ||
            u.startsWith('chrome-extension://mhjfbmdgcfjbbpaeojofohoefgiehjai/');
          callback({ cancel: !allowed });
        });

        printWin = new BrowserWindow({
          show: false,
          webPreferences: {
            partition: 'pf-pdf-print',
            plugins: true,
            contextIsolation: true,
            nodeIntegration: false,
          },
        });

        await printWin.loadURL(pathToFileURL(sourcePath).href);
        await new Promise((resolve) => setTimeout(resolve, 250));

        const result = await new Promise<{ ok: boolean; error?: string }>((resolve) => {
          if (!printWin || printWin.isDestroyed()) {
            resolve({ ok: false, error: 'Fereastra de tipărire a fost închisă.' });
            return;
          }
          printWin.webContents.print(
            {
              silent: false,
              printBackground: true,
            },
            (success, failureReason) => {
              resolve(
                success
                  ? { ok: true }
                  : { ok: false, error: failureReason || 'Tipărire anulată.' },
              );
            },
          );
        });

        return result;
      } catch (err) {
        return {
          ok: false,
          error: err instanceof Error ? err.message : 'Eroare la tipărirea PDF-ului.',
        };
      } finally {
        if (printWin && !printWin.isDestroyed()) {
          printWin.destroy();
        }
        if (tempPrintPath) {
          await fs.rm(tempPrintPath, { force: true }).catch(() => {});
        }
      }
    },
  );

  ipcMain.handle('pdf:list-signatures', () => listSavedSignatures());
  ipcMain.handle('pdf:save-signature', (_e, name: string, dataUrl: string) =>
    saveSignature(name, dataUrl),
  );
  ipcMain.handle('pdf:delete-signature', (_e, id: string) => deleteSignature(id));
}
