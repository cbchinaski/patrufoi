import { BrowserWindow, dialog, ipcMain } from 'electron';
import fs from 'node:fs/promises';
import path from 'node:path';
import type { AutosavePayload, DocxSavePayload, PrintPageOptions, SaveResult } from '../../shared/types';
import {
  ensureExtension,
  sanitizeFileName,
  stripKnownExtension,
  suggestDocsFileName,
} from '../../shared/file-names';
import { grantPath, isPathGranted } from '../granted-paths';
import { findOriginal } from '../sheet-originals';
import { saveDocxFile } from './docs-save';
import { importDocxToHtml, readDocxComments } from '../docx-io';
import { rustRenderMetafile } from '../rust-core';
import { renameWithRetry, writeFileAtomic } from '../fs-safe';
import { rustPdfSetMeta } from '../rust-core';
import {
  convertHtmlToMarkdownText,
  convertMarkdownTextToHtml,
  exportHtmlToMarkdown,
  isMarkdownPath,
} from '../md-io';
import { exportDocToText } from '../txt-io';
import { isPlainTextPath } from '../../shared/plain-text';
import {
  clearAutosave,
  listAutosaves,
  readAutosave,
  noteRecentFile,
  rememberFolderFromFile,
  writeAutosave,
} from '../store';
import { buildDialogDefaultPath, formatSaveError } from './shared';

/** Foaia „Din document” se cere în inch (PDF) sau microni (tipărire); restul, pe nume. */
function electronPageSize(options: PrintPageOptions | undefined, perTwip: number) {
  const { pageSize, page } = options ?? {};
  if (pageSize === 'document' && page) {
    return { width: Math.round(page.shortTw * perTwip * 1000) / 1000, height: Math.round(page.longTw * perTwip * 1000) / 1000 };
  }
  return pageSize === 'Letter' ? 'Letter' : 'A4';
}
export function registerDocsIpc(): void {
  ipcMain.handle(
    'docs:preview-markdown',
    (_e, html: string, frontmatter?: string): string =>
      convertHtmlToMarkdownText(html, frontmatter),
  );

  ipcMain.handle(
    'docs:parse-markdown',
    (_e, markdown: string, filePath?: string) => {
      if (typeof markdown !== 'string') {
        throw new Error('Conținutul Markdown trebuie să fie un șir de caractere.');
      }
      const safeFilePath =
        typeof filePath === 'string' && filePath.length > 0 && isPathGranted(filePath)
          ? filePath
          : undefined;
      return convertMarkdownTextToHtml(markdown, safeFilePath);
    },
  );

  ipcMain.handle('docs:save', async (event, payload: DocxSavePayload): Promise<SaveResult> => {
    try {
      let targetPath = payload.filePath;
      if (targetPath && !isPathGranted(targetPath)) {
        return { error: 'Calea fișierului nu este aprobată.' };
      }
      if (!targetPath) {
        const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
        const res = await dialog.showSaveDialog(win, {
          title: 'Salvează documentul',
          defaultPath: await buildDialogDefaultPath(suggestDocsFileName(payload.doc, '.docx')),
          filters: [
            { name: 'Word Document', extensions: ['docx'] },
            { name: 'Markdown', extensions: ['md', 'markdown'] },
          ],
        });
        if (res.canceled || !res.filePath) {
          return { canceled: true };
        }
        targetPath = grantPath(ensureExtension(res.filePath, '.docx', ['.docx', '.md', '.markdown']));
        await rememberFolderFromFile(targetPath);
      }
      let result: SaveResult | null = { filePath: targetPath, fileName: path.basename(targetPath) };
      if (isPlainTextPath(targetPath)) {
        await exportDocToText(targetPath, payload.doc, targetPath);
      } else if (isMarkdownPath(targetPath)) {
        await exportHtmlToMarkdown(targetPath, payload);
      } else {
        const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
        result = await saveDocxFile(win, targetPath, payload);
      }
      if (!result) return { canceled: true };
      noteRecentFile(result.filePath!, 'docs');
      return result;
    } catch (err) {
      return { error: formatSaveError(err) };
    }
  });

  ipcMain.handle('docs:save-as', async (event, payload: DocxSavePayload): Promise<SaveResult> => {
    try {
      const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
      const currentIsMd = payload.filePath ? isMarkdownPath(payload.filePath) : false;
      const currentIsTxt = isPlainTextPath(payload.filePath);
      const filters = currentIsTxt
        ? [
            { name: 'Text simplu', extensions: ['txt'] },
            { name: 'Word Document', extensions: ['docx'] },
          ]
        : currentIsMd
        ? [
            { name: 'Markdown', extensions: ['md', 'markdown'] },
            { name: 'Word Document', extensions: ['docx'] },
          ]
        : [
            { name: 'Word Document', extensions: ['docx'] },
            { name: 'Markdown', extensions: ['md', 'markdown'] },
          ];
      const res = await dialog.showSaveDialog(win, {
        title: 'Salvează documentul ca',
        defaultPath: await buildDialogDefaultPath(
          payload.filePath
            ? path.basename(payload.filePath)
            : suggestDocsFileName(payload.doc, currentIsMd ? '.md' : '.docx'),
        ),
        filters,
      });
      if (res.canceled || !res.filePath) {
        return { canceled: true };
      }
      const finalPath = ensureExtension(
        res.filePath,
        currentIsTxt ? '.txt' : currentIsMd ? '.md' : '.docx',
        currentIsTxt ? ['.txt', '.docx'] : ['.docx', '.md', '.markdown'],
      );
      grantPath(finalPath);
      await rememberFolderFromFile(finalPath);
      let result: SaveResult | null = { filePath: finalPath, fileName: path.basename(finalPath) };
      if (isPlainTextPath(finalPath)) {
        await exportDocToText(finalPath, payload.doc, payload.filePath);
      } else if (isMarkdownPath(finalPath)) {
        await exportHtmlToMarkdown(finalPath, payload);
      } else {
        result = await saveDocxFile(win, finalPath, payload);
      }
      if (!result) return { canceled: true };
      noteRecentFile(result.filePath!, 'docs');
      return result;
    } catch (err) {
      return { error: formatSaveError(err) };
    }
  });

  ipcMain.handle(
    'docs:export-pdf',
    async (event, options?: PrintPageOptions): Promise<SaveResult> => {
      try {
        const win = BrowserWindow.fromWebContents(event.sender);
        if (!win) return { error: 'Fereastra activă nu a fost găsită.' };
        const suggestedName = options?.suggestedName;
        const baseName = suggestedName ? sanitizeFileName(stripKnownExtension(suggestedName)) : '';
        const pdfDefault = `${baseName || 'Document fără titlu'}.pdf`;
        const res = await dialog.showSaveDialog(win, {
          title: 'Exportă ca PDF',
          defaultPath: await buildDialogDefaultPath(pdfDefault),
          filters: [{ name: 'PDF Document', extensions: ['pdf'] }],
        });
        if (res.canceled || !res.filePath) return { canceled: true };
        const finalPath = ensureExtension(res.filePath, '.pdf');
        grantPath(finalPath);
        await rememberFolderFromFile(finalPath);
        const pdfBuffer = await win.webContents.printToPDF({
          printBackground: true,
          preferCSSPageSize: true,
          pageSize: electronPageSize(options, 1 / 1440),
          landscape: Boolean(options?.landscape),
        });
        const pdfTitle =
          baseName ||
          sanitizeFileName(stripKnownExtension(path.basename(finalPath))) ||
          'Document fără titlu';
        const tmpPdf = `${finalPath}.patrufoi-export.tmp`;
        await writeFileAtomic(tmpPdf, pdfBuffer);
        try {
          await rustPdfSetMeta(tmpPdf, pdfTitle, 'PatruFoi');
        } catch {
          // keep exported PDF even if metadata rewrite fails
        }
        await renameWithRetry(tmpPdf, finalPath);
        noteRecentFile(finalPath, 'pdf');
        return { filePath: finalPath, fileName: path.basename(finalPath) };
      } catch (err) {
        return { error: formatSaveError(err, 'Eroare la exportul PDF.') };
      }
    },
  );

  ipcMain.handle(
    'docs:print',
    async (event, options?: PrintPageOptions): Promise<{ ok: boolean; error?: string }> => {
      const win = BrowserWindow.fromWebContents(event.sender);
      if (!win) return { ok: false, error: 'Fereastra activă nu a fost găsită.' };
      return new Promise((resolve) => {
        win.webContents.print(
          {
            silent: false,
            printBackground: true,
            pageSize: electronPageSize(options, 25400 / 1440),
            landscape: Boolean(options?.landscape),
            margins: { marginType: 'default' },
          },
          (success, failureReason) => {
            resolve(
              success ? { ok: true } : { ok: false, error: failureReason || 'Tipărire anulată.' },
            );
          },
        );
      });
    },
  );

  /** Textul de la deschidere, din copie: baza de comparație după recuperare. */
  ipcMain.handle('docs:read-original', async (_e, originalId: string) => {
    const original = await findOriginal(originalId, '.docx');
    if (!original) return null;
    return importDocxToHtml(original, originalId.slice(0, 8), rustRenderMetafile)
      .then(({ html }) => ({ html }))
      .catch(() => null);
  });

  /** Comentariile, din aceeași copie. */
  ipcMain.handle('docs:read-comments', async (_e, originalId: string) => {
    const original = await findOriginal(originalId, '.docx');
    if (!original) return [];
    return readDocxComments(original).catch(() => []);
  });

  ipcMain.handle('docs:pick-image', async (event) => {
    try {
      const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
      const res = await dialog.showOpenDialog(win, {
        title: 'Inserează imagine',
        defaultPath: await buildDialogDefaultPath(undefined, 'images'),
        properties: ['openFile'],
        filters: [{ name: 'Imagini', extensions: ['png', 'jpg', 'jpeg', 'gif', 'webp'] }],
      });
      if (res.canceled || res.filePaths.length === 0) return { canceled: true };
      const filePath = res.filePaths[0];
      await rememberFolderFromFile(filePath, 'images');
      const buf = await fs.readFile(filePath);
      const ext = path.extname(filePath).slice(1).toLowerCase();
      const mime = ext === 'jpg' ? 'image/jpeg' : `image/${ext}`;
      return { dataUrl: `data:${mime};base64,${buf.toString('base64')}` };
    } catch (err) {
      return { error: err instanceof Error ? err.message : 'Nu s-a putut încărca imaginea.' };
    }
  });

  ipcMain.handle('docs:autosave-write', (_e, payload: AutosavePayload) => writeAutosave(payload));
  ipcMain.handle('docs:autosave-clear', (_e, docId: string) => clearAutosave(docId));
  ipcMain.handle('docs:list-autosaves', () => listAutosaves());
  ipcMain.handle('docs:read-autosave', (_e, docId: string) => readAutosave(docId));
}
