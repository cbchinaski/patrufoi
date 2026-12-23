import { app, BrowserWindow, clipboard, dialog, ipcMain, shell } from 'electron';
import path from 'node:path';
import type {
  AppTheme,
  DocumentKind,
  DocxOpenResult,
  OverwriteImportedAction,
  UiScale,
  UnsavedAction,
} from '../../shared/types';
import { APP_NAME } from '../../shared/app-info';
import { buildOpenDialogFilters } from '../../shared/modules-registry';
import { grantPath, isPathGranted } from '../granted-paths';
import { clearRecentFiles, getRecentFiles, rememberFolderFromFile, removeRecentFile, updateSettings, getSettings } from '../store';
import { listFileLosses } from '../ooxml-losses';
import { buildDialogDefaultPath, openFileAtPath } from './shared';

export function registerAppIpc(): void {
  ipcMain.handle('app:get-version', () => app.getVersion());
  ipcMain.handle('app:set-fullscreen', (event, enabled: boolean) => {
    const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
    if (win) {
      // Testele din fundal nu trec pe tot ecranul: sistemul ar aduce fereastra peste ce lucrează omul.
      if (process.env.PATRUFOI_TEST_WINDOW === 'background') return;
      win.setFullScreen(Boolean(enabled));
    }
  });
  ipcMain.handle('app:copy-text', (_e, text: string) => {
    if (typeof text === 'string') {
      clipboard.writeText(text);
    }
  });
  ipcMain.handle('app:read-clipboard-text', () => clipboard.readText());
  ipcMain.handle('app:get-settings', () => getSettings());
  ipcMain.handle('app:set-theme', (_e, theme: AppTheme) => updateSettings({ theme }));
  ipcMain.handle('app:set-auto-save', (_e, autoSaveEnabled: boolean) =>
    updateSettings({ autoSaveEnabled }),
  );
  ipcMain.handle('app:set-tutorial-seen', (_e, tutorialSeen: boolean) =>
    updateSettings({ tutorialSeen }),
  );
  ipcMain.handle('app:set-ui-scale', async (event, scale: UiScale) => {
    const valid: UiScale = scale === 115 || scale === 130 ? scale : 100;
    const updated = await updateSettings({ uiScale: valid });
    const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
    if (win && !win.isDestroyed()) {
      win.webContents.setZoomFactor(valid / 100);
    }
    return updated;
  });
  ipcMain.handle('app:set-spell-languages', async (event, languages: string[]) => {
    const valid = languages.filter(Boolean);
    const updated = await updateSettings({ spellLanguages: valid });
    const win = BrowserWindow.fromWebContents(event.sender);
    if (win) {
      win.webContents.session.setSpellCheckerLanguages(valid);
      win.webContents.send('app:spell-languages-changed', valid);
    }
    return updated;
  });
  ipcMain.handle(
    'app:confirm-unsaved',
    async (event, fileName: string, context: 'close' | 'merge' = 'close'): Promise<UnsavedAction> => {
      const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
      const name = fileName || 'Document';
      const isMerge = context === 'merge';
      const res = await dialog.showMessageBox(win, {
        type: 'warning',
        title: 'Modificări nesalvate',
        message: isMerge
          ? `Salvezi modificările din „${name}” înainte de combinare?`
          : `Dorești să salvezi modificările din „${name}”?`,
        detail: isMerge
          ? 'Dacă alegi „Nu salva”, combinarea folosește versiunea anterioară de pe disc, iar modificările nesalvate se pierd.'
          : 'Dacă închizi documentul fără să salvezi, modificările recente se vor pierde.',
        buttons: ['Salvează', 'Nu salva', 'Anulează'],
        defaultId: 0,
        cancelId: 2,
        noLink: true,
      });
      if (res.response === 0) return 'save';
      if (res.response === 1) return 'discard';
      return 'cancel';
    },
  );

  ipcMain.handle(
    'docs:confirm-overwrite-imported',
    async (
      event,
      fileName: string,
      filePath?: string,
      alwaysAsk = true,
      alsoLost: string[] = [],
    ): Promise<OverwriteImportedAction> => {
      const losses = [
        ...(filePath && isPathGranted(filePath) ? await listFileLosses(filePath) : []),
        ...alsoLost,
      ];
      if (!alwaysAsk && losses.length === 0) return 'overwrite';
      const isWord = !/\.(xlsx|xlsm|pptx)$/i.test(filePath ?? fileName);
      const detail = [
        isWord
          ? `${APP_NAME} rescrie documentul: numele stilurilor Word și aranjarea din antet și subsol nu se păstrează identic.`
          : losses.length === 0
            ? `${APP_NAME} a simplificat fișierul la deschidere, deci nu îl poate salva identic.`
            : '',
        losses.length > 0
          ? `Din fișierul original se pierd:\n${losses.map((l) => `• ${l}`).join('\n')}`
          : '',
        'Ce vrei să faci?',
      ]
        .filter(Boolean)
        .join('\n\n');
      const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
      const res = await dialog.showMessageBox(win, {
        type: 'warning',
        title: 'Salvare fișier importat',
        message: `Salvezi peste fișierul original „${fileName || 'Document.docx'}”?`,
        detail,
        buttons: ['Salvează o copie…', 'Suprascrie', 'Anulează'],
        defaultId: 0,
        cancelId: 2,
        noLink: true,
      });
      if (res.response === 0) return 'copy';
      if (res.response === 1) return 'overwrite';
      return 'cancel';
    },
  );

  ipcMain.handle('app:get-recent', () => getRecentFiles());
  ipcMain.handle('app:remove-recent', (_e, filePath: string) => removeRecentFile(filePath));
  ipcMain.handle('app:clear-recent', () => clearRecentFiles());

  ipcMain.handle('file:open-dialog', async (event, kind?: DocumentKind): Promise<DocxOpenResult> => {
    const win = BrowserWindow.fromWebContents(event.sender) ?? undefined;
    const filters = buildOpenDialogFilters(kind);

    const res = await dialog.showOpenDialog(win ?? BrowserWindow.getAllWindows()[0], {
      title: 'Deschide fișier',
      defaultPath: await buildDialogDefaultPath(),
      properties: ['openFile'],
      filters,
    });
    if (res.canceled || res.filePaths.length === 0) {
      return { canceled: true };
    }
    grantPath(res.filePaths[0]);
    await rememberFolderFromFile(res.filePaths[0]);
    return openFileAtPath(res.filePaths[0]);
  });

  ipcMain.handle('file:open-path', (_e, filePath: string) => {
    if (!isPathGranted(filePath)) {
      return { error: 'Calea fișierului nu este aprobată.' };
    }
    return openFileAtPath(filePath);
  });

  ipcMain.handle('file:show-in-folder', (_event, filePath: string): void => {
    if (typeof filePath === 'string' && filePath.trim().length > 0 && isPathGranted(filePath)) {
      shell.showItemInFolder(path.normalize(filePath));
    }
  });
}
