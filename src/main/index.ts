import { app, BrowserWindow, clipboard, dialog, ipcMain, Menu, net, protocol, screen, session } from 'electron';
import type { MenuItemConstructorOptions } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { cleanupStaleTempFiles } from './fs-safe';
import { registerIpcHandlers } from './ipc';
import { cleanupOldPdfSessions, closeAllPdfSessionsSync } from './pdf-session';
import { grantPath } from './granted-paths';
import { cleanupOriginals } from './sheet-originals';
import { installBundledDictionaries } from './spellcheck';
import {
  clearAutosave,
  getSettings,
  getWindowState,
  pendingStoreWrites,
  saveWindowState,
  updateSettings,
} from './store';
import { settleWithin } from './settle-within';
import { APP_NAME } from '../shared/app-info';

protocol.registerSchemesAsPrivileged([
  {
    scheme: 'app',
    privileges: {
      standard: true,
      secure: true,
      supportFetchAPI: true,
      corsEnabled: true,
    },
  },
]);

const SPELL_LANGUAGE_CHOICES = [
  { code: 'ro', label: 'Română (RO)' },
  { code: 'en-GB', label: 'English (UK)' },
  { code: 'en-US', label: 'English (US)' },
  { code: 'fr', label: 'Français (FR)' },
];

const isDev = Boolean(process.env.VITE_DEV_SERVER_URL);

// Pus doar de testele automate: fereastra stă în afara monitoarelor și nu ia focusul celui care lucrează.
const isBackgroundTest = process.env.PATRUFOI_TEST_WINDOW === 'background';
if (isBackgroundTest) {
  // Altfel Chromium oprește desenarea și cronometrele ferestrelor pe care nu le vede nimeni.
  app.commandLine.appendSwitch('disable-features', 'CalculateNativeWinOcclusion');
  app.commandLine.appendSwitch('disable-renderer-backgrounding');
  app.commandLine.appendSwitch('disable-backgrounding-occluded-windows');
}

// Hard zero-network enforcement at Chromium's Network Service layer:
// blocks internal Chromium fetches (e.g. Hunspell dictionary downloads from gvt1.com,
// component updates, domain reliability) that bypass session.webRequest.
app.commandLine.appendSwitch('disable-background-networking');
app.commandLine.appendSwitch('disable-component-update');
app.commandLine.appendSwitch('disable-domain-reliability');
app.commandLine.appendSwitch(
  'host-resolver-rules',
  isDev ? 'MAP * ~NOTFOUND, EXCLUDE 127.0.0.1, EXCLUDE localhost' : 'MAP * ~NOTFOUND',
);

let mainWindow: BrowserWindow | null = null;
let pendingFilePath: string | null = null;
let rendererReady = false;
let isDocumentDirty = false;
let activeDocumentName = 'Document fără titlu.docx';
let activeAutosaveDocId: string | null = null;
let forceCloseWindow = false;
let closePromptOpen = false;

function extractFileArg(argv: string[]): string | null {
  for (const arg of argv.slice(1)) {
    if (/\.(docx|doc|md|markdown|txt|pdf|xlsx|xls|csv|pptx|ppt)$/i.test(arg) && !arg.startsWith('-')) {
      return arg;
    }
  }
  return null;
}

function enforceStrictOfflineMode(): void {
  // Serve dist/ cleanly via app://patrufoi/ (real secure origin for pdf.js workers & WASM, 100% offline)
  const distRoot = path.resolve(__dirname, '../dist');
  const prodCsp =
    "default-src 'self'; script-src 'self' 'wasm-unsafe-eval' blob:; worker-src 'self' blob:; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data: blob:; connect-src 'self' blob: data:;";

  protocol.handle('app', async (request) => {
    const u = new URL(request.url);
    const rel = decodeURIComponent(u.pathname).replace(/^\/+/, '') || 'index.html';
    const target = path.resolve(distRoot, rel);
    if (target !== distRoot && !target.startsWith(distRoot + path.sep)) {
      return new Response('Forbidden', { status: 403 });
    }
    if (!fs.existsSync(target) || fs.statSync(target).isDirectory()) {
      return new Response('Not Found', { status: 404 });
    }
    const resp = await net.fetch(pathToFileURL(target).toString());
    const headers = new Headers(resp.headers);
    headers.set('Content-Security-Policy', prodCsp);
    return new Response(resp.body, { status: resp.status, statusText: resp.statusText, headers });
  });

  session.defaultSession.setPermissionRequestHandler((_wc, _permission, callback) => {
    callback(false);
  });

  // Never download Hunspell .bdic dictionaries from Google's CDN (gvt1.com);
  // keep all dictionary lookups strictly local on app://patrufoi/dictionaries/.
  session.defaultSession.setSpellCheckerDictionaryDownloadURL('app://patrufoi/dictionaries/');

  // Block every outbound network request (except local app://, file://, data:, blob:, and Vite dev server)
  session.defaultSession.webRequest.onBeforeRequest((details, callback) => {
    const url = details.url;
    if (
      url.startsWith('app://') ||
      url.startsWith('file://') ||
      url.startsWith('data:') ||
      url.startsWith('blob:') ||
      url.startsWith('devtools://') ||
      (isDev && (url.startsWith('http://127.0.0.1:5173') || url.startsWith('ws://127.0.0.1:5173')))
    ) {
      callback({ cancel: false });
      return;
    }
    callback({ cancel: true });
  });

  // Strict Content Security Policy: zero external connections, zero telemetry
  session.defaultSession.webRequest.onHeadersReceived((details, callback) => {
    const csp = isDev
      ? "default-src 'self' http://127.0.0.1:5173 ws://127.0.0.1:5173 'unsafe-inline' 'unsafe-eval' 'wasm-unsafe-eval' data: blob:; worker-src 'self' blob: data:; connect-src 'self' blob: data: http://127.0.0.1:5173 ws://127.0.0.1:5173; img-src 'self' data: blob:;"
      : "default-src 'self'; script-src 'self' 'wasm-unsafe-eval' blob:; worker-src 'self' blob:; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data: blob:; connect-src 'self' blob: data:;";
    callback({
      responseHeaders: {
        ...details.responseHeaders,
        'Content-Security-Policy': [csp],
      },
    });
  });
}

async function createMainWindow(): Promise<void> {
  const settings = await getSettings();
  const savedWindow = await getWindowState();

  mainWindow = new BrowserWindow({
    width: savedWindow?.width ?? 1320,
    height: savedWindow?.height ?? 860,
    minWidth: 960,
    minHeight: 620,
    title: APP_NAME,
    icon: !app.isPackaged ? path.join(__dirname, '../build/icon.ico') : undefined,
    backgroundColor: '#ffffff',
    autoHideMenuBar: true,
    ...(isBackgroundTest ? { show: false, skipTaskbar: true } : {}),
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: true,
      ...(isBackgroundTest ? { backgroundThrottling: false } : {}),
    },
  });

  // Maximize on first launch (no saved state) or if previously closed maximized
  if (isBackgroundTest) {
    // Mărimea ferestrei maximizate, dincolo de colțul din dreapta jos al ultimului monitor. Atinge ecranul
    // cu un pixel din marginea ei transparentă: complet în afară, Windows îi scoate marginile la redimensionare.
    const { width, height } = screen.getPrimaryDisplay().workArea;
    const last = screen.getAllDisplays().reduce((a, d) => (d.bounds.x + d.bounds.width > a.bounds.x + a.bounds.width ? d : a));
    mainWindow.setBounds({ x: last.bounds.x + last.bounds.width - 1, y: last.bounds.y + last.bounds.height - 1, width, height });
    mainWindow.showInactive();
  } else if (!savedWindow || savedWindow.isMaximized) {
    mainWindow.maximize();
  }

  let windowStateTimer: NodeJS.Timeout | null = null;
  const persistCurrentWindowState = () => {
    if (!mainWindow || mainWindow.isDestroyed()) return;
    const isMaximized = mainWindow.isMaximized();
    const bounds = isMaximized ? mainWindow.getNormalBounds() : mainWindow.getBounds();
    void saveWindowState({
      width: bounds.width,
      height: bounds.height,
      isMaximized,
    });
  };
  const schedulePersistWindowState = () => {
    if (windowStateTimer) clearTimeout(windowStateTimer);
    windowStateTimer = setTimeout(persistCurrentWindowState, 250);
  };
  mainWindow.on('resize', schedulePersistWindowState);
  mainWindow.on('maximize', schedulePersistWindowState);
  mainWindow.on('unmaximize', schedulePersistWindowState);
  mainWindow.on('close', persistCurrentWindowState);

  const isAllowedAppUrl = (url: string): boolean =>
    url.startsWith('app://patrufoi/') ||
    Boolean(isDev && process.env.VITE_DEV_SERVER_URL && url.startsWith(process.env.VITE_DEV_SERVER_URL));

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (url && !isAllowedAppUrl(url)) {
      clipboard.writeText(url);
      mainWindow?.webContents.send('app:external-link-blocked', url);
    }
    return { action: 'deny' };
  });

  mainWindow.webContents.on('will-navigate', (event, url) => {
    if (!isAllowedAppUrl(url)) {
      event.preventDefault();
      clipboard.writeText(url);
      mainWindow?.webContents.send('app:external-link-blocked', url);
    }
  });

  // In packaged builds, block reload and DevTools shortcuts (I6) so Ctrl+R never discards unsaved work
  mainWindow.webContents.on('before-input-event', (event, input) => {
    if (!app.isPackaged || input.type !== 'keyDown') return;
    const key = input.key.toLowerCase();
    const mod = input.control || input.meta;
    if (
      key === 'f5' ||
      key === 'f12' ||
      (mod && key === 'r') ||
      (mod && input.shift && key === 'i')
    ) {
      event.preventDefault();
    }
  });

  try {
    await installBundledDictionaries(mainWindow.webContents.session);
  } catch {
    // Stick protejat la scriere: aplicația pornește fără blocaj
  }
  const initialLangs =
    settings.spellLanguages && settings.spellLanguages.length > 0
      ? settings.spellLanguages
      : ['ro'];
  mainWindow.webContents.session.setSpellCheckerLanguages(initialLangs);

  // Native right-click context menu with spelling suggestions, dictionary & language selector
  mainWindow.webContents.on('context-menu', (_event, params) => {
    if (!mainWindow) return;
    const wc = mainWindow.webContents;
    const activeLangs = wc.session.getSpellCheckerLanguages();
    const template: MenuItemConstructorOptions[] = [];

    if (params.misspelledWord) {
      if (params.dictionarySuggestions.length > 0) {
        for (const suggestion of params.dictionarySuggestions.slice(0, 6)) {
          template.push({
            label: suggestion,
            click: () => wc.replaceMisspelling(suggestion),
          });
        }
      } else {
        template.push({ label: 'Nicio sugestie', enabled: false });
      }
      template.push({ type: 'separator' });
      template.push({
        label: `Adaugă „${params.misspelledWord}” în dicționar`,
        click: () => wc.session.addWordToSpellCheckerDictionary(params.misspelledWord),
      });
      template.push({ type: 'separator' });
    }

    if (params.isEditable) {
      template.push(
        { label: 'Decupează', role: 'cut', enabled: params.editFlags.canCut },
        { label: 'Copiază', role: 'copy', enabled: params.editFlags.canCopy },
        { label: 'Lipește', role: 'paste', enabled: params.editFlags.canPaste },
        { label: 'Selectează tot', role: 'selectAll', enabled: params.editFlags.canSelectAll },
        { type: 'separator' },
      );
    } else if (params.selectionText) {
      template.push({ label: 'Copiază', role: 'copy' }, { type: 'separator' });
    }

    template.push({
      label: 'Limbi corectare ortografică',
      submenu: SPELL_LANGUAGE_CHOICES.map((lang) => ({
        label: lang.label,
        type: 'checkbox',
        checked: activeLangs.includes(lang.code),
        click: async (menuItem) => {
          const current = new Set(wc.session.getSpellCheckerLanguages());
          if (menuItem.checked) current.add(lang.code);
          else current.delete(lang.code);
          const next = Array.from(current);
          wc.session.setSpellCheckerLanguages(next);
          await updateSettings({ spellLanguages: next });
          wc.send('app:spell-languages-changed', next);
        },
      })),
    });

    Menu.buildFromTemplate(template).popup({ window: mainWindow });
  });

  mainWindow.webContents.on('did-finish-load', () => {
    if (!mainWindow || mainWindow.isDestroyed()) return;
    const scale = settings.uiScale === 115 || settings.uiScale === 130 ? settings.uiScale : 100;
    mainWindow.webContents.setZoomFactor(scale / 100);
  });

  mainWindow.webContents.on('render-process-gone', (_event, details) => {
    if (!mainWindow || mainWindow.isDestroyed() || details.reason === 'clean-exit') return;
    const choice = dialog.showMessageBoxSync(mainWindow, {
      type: 'error',
      title: APP_NAME,
      message: 'Fereastra aplicației s-a oprit neașteptat.',
      detail: 'Poți reîncărca aplicația pentru a continua (ciornele salvate automat se păstrează).',
      buttons: ['Reîncarcă', 'Închide'],
      defaultId: 0,
      cancelId: 1,
      noLink: true,
    });
    if (choice === 0) {
      mainWindow.reload();
    } else {
      forceCloseWindow = true;
      mainWindow.close();
    }
  });

  if (isDev && process.env.VITE_DEV_SERVER_URL) {
    mainWindow.loadURL(process.env.VITE_DEV_SERVER_URL);
  } else {
    mainWindow.loadURL('app://patrufoi/index.html');
  }

  mainWindow.on('close', (event) => {
    if (forceCloseWindow || !isDocumentDirty || !mainWindow) {
      return;
    }
    event.preventDefault();
    if (closePromptOpen) return;
    closePromptOpen = true;

    void dialog
      .showMessageBox(mainWindow, {
        type: 'warning',
        title: 'Modificări nesalvate',
        message: `Dorești să salvezi modificările din „${activeDocumentName}”?`,
        detail: 'Dacă închizi aplicația fără să salvezi, modificările recente se vor pierde.',
        buttons: ['Salvează', 'Nu salva', 'Anulează'],
        defaultId: 0,
        cancelId: 2,
        noLink: true,
      })
      .then(async (res) => {
        closePromptOpen = false;
        if (!mainWindow) return;
        if (res.response === 1) {
          if (activeAutosaveDocId) {
            await clearAutosave(activeAutosaveDocId);
            activeAutosaveDocId = null;
          }
          forceCloseWindow = true;
          mainWindow.close();
        } else if (res.response === 0) {
          mainWindow.webContents.send('app:save-before-close');
        }
      });
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
    rendererReady = false;
    isDocumentDirty = false;
    forceCloseWindow = false;
    closePromptOpen = false;
  });
}

// Portable mode (ZIP on USB stick): if portable.txt sits next to PatruFoi.exe,
// keep all user data (settings, recent files, autosave, dictionaries) in ./date/
if (app.isPackaged) {
  const exeDir = path.dirname(process.execPath);
  if (fs.existsSync(path.join(exeDir, 'portable.txt'))) {
    app.setPath('userData', path.join(exeDir, 'date'));
  }
}

const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  pendingFilePath = extractFileArg(process.argv);
  if (pendingFilePath) grantPath(pendingFilePath);

  app.on('second-instance', (_event, argv) => {
    const fileArg = extractFileArg(argv);
    if (fileArg) grantPath(fileArg);
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      if (!isBackgroundTest) mainWindow.focus();
      if (fileArg) {
        if (rendererReady) {
          mainWindow.webContents.send('os:open-file', fileArg);
        } else {
          pendingFilePath = fileArg;
        }
      }
    } else if (fileArg) {
      pendingFilePath = fileArg;
    }
  });

  app.whenReady().then(() => {
    if (app.isPackaged) {
      Menu.setApplicationMenu(null);
    }
    void cleanupOldPdfSessions(7);
    // Fișierele .patrufoi.tmp rămase de la o închidere forțată în timpul unei scrieri (profil + autosalvări).
    void cleanupStaleTempFiles(app.getPath('userData'));
    void cleanupStaleTempFiles(path.join(app.getPath('userData'), 'autosave'));
    // Copiile .xlsx de la deschidere la care nu mai trimite nicio copie de recuperare.
    void cleanupOriginals();
    enforceStrictOfflineMode();
    registerIpcHandlers();
    ipcMain.handle('app:set-title', (event, title: string) => {
      const win = BrowserWindow.fromWebContents(event.sender) ?? mainWindow;
      if (win && typeof title === 'string' && title.trim()) {
        win.setTitle(title);
      }
    });
    ipcMain.handle('app:take-pending-file', () => {
      rendererReady = true;
      const p = pendingFilePath;
      pendingFilePath = null;
      return p;
    });
    ipcMain.handle(
      'app:set-dirty-state',
      (_e, dirty: boolean, fileName?: string, docId?: string) => {
        isDocumentDirty = Boolean(dirty);
        if (fileName) activeDocumentName = fileName;
        activeAutosaveDocId = dirty && docId ? docId : null;
      },
    );
    ipcMain.on('app:save-before-close-done', (_e, saved: boolean) => {
      if (saved && mainWindow) {
        forceCloseWindow = true;
        mainWindow.close();
      }
    });
    void createMainWindow();
  });

  app.on('before-quit', () => {
    closeAllPdfSessionsSync();
  });

  // The window state is written on 'close' without waiting. Let queued store writes finish (max 2 s)
  // before the process exits, otherwise a *.patrufoi.tmp is left behind and the write is lost.
  let storeWritesSettled = false;
  app.on('will-quit', (event) => {
    if (storeWritesSettled) return;
    event.preventDefault();
    void settleWithin(pendingStoreWrites(), 2000).then(() => {
      storeWritesSettled = true;
      app.quit();
    });
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
  });

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createMainWindow();
  });
}
