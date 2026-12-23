import { BrowserWindow, dialog, ipcMain } from 'electron';
import path from 'node:path';
import type { SlideDeck, SaveResult } from '../../shared/types';
import {
  ensureExtension,
  sanitizeFileName,
  stripKnownExtension,
  suggestSlidesFileName,
} from '../../shared/file-names';
import { grantPath, isPathGranted } from '../granted-paths';
import { renameWithRetry, writeFileAtomic } from '../fs-safe';
import { exportSlidesToPptx } from '../pptx-io';
import { rustPdfSetMeta } from '../rust-core';
import { recordRecentFile, rememberFolderFromFile } from '../store';
import { buildDialogDefaultPath, formatSaveError } from './shared';

export function registerSlidesIpc(): void {
  ipcMain.handle(
    'slides:export-pdf',
    async (event, suggestedName?: string): Promise<SaveResult> => {
      try {
        const win = BrowserWindow.fromWebContents(event.sender);
        if (!win) return { error: 'Fereastra activă nu a fost găsită.' };
        const baseName = suggestedName ? sanitizeFileName(stripKnownExtension(suggestedName)) : '';
        const res = await dialog.showSaveDialog(win, {
          title: 'Exportă prezentarea ca PDF',
          defaultPath: await buildDialogDefaultPath(`${baseName || 'Prezentare fără titlu'}.pdf`),
          filters: [{ name: 'Documente PDF', extensions: ['pdf'] }],
        });
        if (res.canceled || !res.filePath) return { canceled: true };
        const finalPath = ensureExtension(res.filePath, '.pdf');
        grantPath(finalPath);
        await rememberFolderFromFile(finalPath);
        const pdfBuffer = await win.webContents.printToPDF({
          printBackground: true,
          preferCSSPageSize: true,
        });
        const pdfTitle =
          baseName ||
          sanitizeFileName(stripKnownExtension(path.basename(finalPath))) ||
          'Prezentare fără titlu';
        const tmpPdf = `${finalPath}.patrufoi-export.tmp`;
        await writeFileAtomic(tmpPdf, pdfBuffer);
        try {
          await rustPdfSetMeta(tmpPdf, pdfTitle, 'PatruFoi');
        } catch {
          // keep exported PDF even if metadata rewrite fails
        }
        await renameWithRetry(tmpPdf, finalPath);
        await recordRecentFile(finalPath, 'pdf');
        return { filePath: finalPath, fileName: path.basename(finalPath) };
      } catch (err) {
        return { error: formatSaveError(err, 'Eroare la exportul PDF.') };
      }
    },
  );

  ipcMain.handle(
    'slides:save',
    async (event, payload: { filePath?: string; deck: SlideDeck }): Promise<SaveResult> => {
      try {
        let targetPath = payload.filePath;
        if (targetPath && !isPathGranted(targetPath)) {
          return { error: 'Calea fișierului nu este aprobată.' };
        }
        if (!targetPath) {
          const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
          const res = await dialog.showSaveDialog(win, {
            title: 'Salvează prezentarea',
            defaultPath: await buildDialogDefaultPath(suggestSlidesFileName(payload.deck.title, '.pptx')),
            filters: [{ name: 'Prezentări PowerPoint', extensions: ['pptx'] }],
          });
          if (res.canceled || !res.filePath) return { canceled: true };
          targetPath = grantPath(ensureExtension(res.filePath, '.pptx'));
          await rememberFolderFromFile(targetPath);
        }
        await exportSlidesToPptx(targetPath, payload.deck);
        await recordRecentFile(targetPath, 'slides');
        return { filePath: targetPath, fileName: path.basename(targetPath) };
      } catch (err) {
        return { error: formatSaveError(err) };
      }
    },
  );

  ipcMain.handle(
    'slides:save-as',
    async (event, payload: { filePath?: string; deck: SlideDeck }): Promise<SaveResult> => {
      try {
        const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
        const res = await dialog.showSaveDialog(win, {
          title: 'Salvează prezentarea ca',
          defaultPath: await buildDialogDefaultPath(
            payload.filePath
              ? path.basename(payload.filePath)
              : suggestSlidesFileName(payload.deck.title, '.pptx'),
          ),
          filters: [{ name: 'Prezentări PowerPoint', extensions: ['pptx'] }],
        });
        if (res.canceled || !res.filePath) return { canceled: true };
        const finalPath = ensureExtension(res.filePath, '.pptx');
        grantPath(finalPath);
        await rememberFolderFromFile(finalPath);
        await exportSlidesToPptx(finalPath, payload.deck);
        await recordRecentFile(finalPath, 'slides');
        return { filePath: finalPath, fileName: path.basename(finalPath) };
      } catch (err) {
        return { error: formatSaveError(err) };
      }
    },
  );
}
