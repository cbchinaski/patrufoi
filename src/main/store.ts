import { app } from 'electron';
import fs from 'node:fs/promises';
import path from 'node:path';
import { writeFileAtomic } from './fs-safe';
import { grantPath } from './granted-paths';
import type {
  AppSettings,
  AutosaveDocument,
  AutosaveEntry,
  AutosavePayload,
  DocumentKind,
  RecentFile,
  SavedSignature,
} from '../shared/types';

import {
  extractFolderFromFilePath,
  type DialogFolderCategory,
} from '../shared/dialog-paths';

export interface WindowState {
  width: number;
  height: number;
  isMaximized: boolean;
}

interface StoreData {
  settings: AppSettings;
  recentFiles: RecentFile[];
  lastFolder?: string;
  lastFolders?: Partial<Record<DialogFolderCategory, string>>;
  windowState?: WindowState;
}

const LEGACY_DEFAULT_SPELL_LANGS = ['en-GB', 'en-US', 'fr', 'ro'] as const;

const DEFAULT_STORE: StoreData = {
  settings: {
    theme: 'light',
    autoSaveEnabled: true,
    spellLanguages: ['ro'],
    uiScale: 100,
    tutorialSeen: false,
  },
  recentFiles: [],
};

function isLegacyDefaultSpellLangs(langs: unknown): boolean {
  if (!Array.isArray(langs) || langs.length !== LEGACY_DEFAULT_SPELL_LANGS.length) return false;
  const sorted = langs.map(String).sort();
  return LEGACY_DEFAULT_SPELL_LANGS.every((code, idx) => sorted[idx] === code);
}

const MAX_RECENT = 20;

let cache: StoreData | null = null;
let chain: Promise<unknown> = Promise.resolve();

function enqueue<T>(fn: () => Promise<T>): Promise<T> {
  const next = chain.then(fn, fn);
  chain = next.then(
    () => undefined,
    () => undefined,
  );
  return next;
}

/** Se termină când toate scrierile din coadă (setări, Recente, poziția ferestrei, semnături) s-au încheiat. */
export function pendingStoreWrites(): Promise<unknown> {
  return chain;
}

function getStorePath(): string {
  return path.join(app.getPath('userData'), 'patrufoi-store.json');
}

function getAutosaveDir(): string {
  return path.join(app.getPath('userData'), 'autosave');
}

async function backupCorruptStore(storePath: string): Promise<void> {
  const corruptPath = path.join(
    path.dirname(storePath),
    `patrufoi-store.corrupt-${Date.now()}.json`,
  );
  try {
    await fs.rename(storePath, corruptPath);
  } catch {
    // Ignore if file disappeared or cannot be renamed
  }
}

async function ensureStoreLoaded(): Promise<StoreData> {
  if (cache !== null) return cache;

  const storePath = getStorePath();
  let raw: string;
  try {
    raw = await fs.readFile(storePath, 'utf-8');
  } catch {
    // Do not wipe/backup settings on transient read errors (e.g. EBUSY from antivirus)
    cache = structuredClone(DEFAULT_STORE);
    return cache;
  }

  try {
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      throw new SyntaxError('Invalid store root object');
    }
    const obj = parsed as Partial<StoreData>;
    const rawSettings: Partial<AppSettings> =
      obj.settings && typeof obj.settings === 'object' ? obj.settings : {};
    const migratedSpellLangs = isLegacyDefaultSpellLangs(rawSettings.spellLanguages);
    const uiScale =
      rawSettings.uiScale === 115 || rawSettings.uiScale === 130 ? rawSettings.uiScale : 100;
    cache = {
      settings: {
        ...DEFAULT_STORE.settings,
        ...rawSettings,
        uiScale,
        ...(migratedSpellLangs ? { spellLanguages: ['ro'] } : {}),
      },
      recentFiles: Array.isArray(obj.recentFiles) ? obj.recentFiles.slice(0, MAX_RECENT) : [],
      lastFolder: typeof obj.lastFolder === 'string' && obj.lastFolder.trim() ? obj.lastFolder : undefined,
      lastFolders:
        obj.lastFolders && typeof obj.lastFolders === 'object'
          ? {
              ...(typeof obj.lastFolders.documents === 'string' && obj.lastFolders.documents.trim()
                ? { documents: obj.lastFolders.documents }
                : {}),
              ...(typeof obj.lastFolders.images === 'string' && obj.lastFolders.images.trim()
                ? { images: obj.lastFolders.images }
                : {}),
            }
          : undefined,
      windowState:
        obj.windowState &&
        typeof obj.windowState === 'object' &&
        typeof obj.windowState.width === 'number' &&
        typeof obj.windowState.height === 'number' &&
        typeof obj.windowState.isMaximized === 'boolean'
          ? obj.windowState
          : undefined,
    };
    if (migratedSpellLangs) {
      await persistStore(cache);
    }
    return cache;
  } catch (err) {
    if (err instanceof SyntaxError) {
      await backupCorruptStore(storePath);
    }
    cache = structuredClone(DEFAULT_STORE);
    return cache;
  }
}

async function persistStore(data: StoreData): Promise<void> {
  const storePath = getStorePath();
  await fs.mkdir(path.dirname(storePath), { recursive: true });
  await writeFileAtomic(storePath, JSON.stringify(data, null, 2), 'utf-8');
}

export function getSettings(): Promise<AppSettings> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    const skipTutorial = process.env.PATRUFOI_SKIP_TUTORIAL === '1';
    return {
      ...data.settings,
      spellLanguages: [...data.settings.spellLanguages],
      ...(skipTutorial ? { tutorialSeen: true } : {}),
    };
  });
}

export function updateSettings(patch: Partial<AppSettings>): Promise<AppSettings> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    data.settings = { ...data.settings, ...patch };
    await persistStore(data);
    return { ...data.settings, spellLanguages: [...data.settings.spellLanguages] };
  });
}

function getFallbackFolder(category: DialogFolderCategory): string {
  if (category === 'images') {
    try {
      return app.getPath('pictures');
    } catch {
      // Fall through to documents
    }
  }
  return app.getPath('documents');
}

export function getLastFolder(category: DialogFolderCategory = 'documents'): Promise<string> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    const candidate =
      data.lastFolders?.[category] ?? (category === 'documents' ? data.lastFolder : undefined);
    if (candidate) {
      try {
        const st = await fs.stat(candidate);
        if (st.isDirectory()) return candidate;
      } catch {
        // Folder no longer exists, fall back to system default
      }
    }
    return getFallbackFolder(category);
  });
}

export function rememberFolderFromFile(
  filePath: string,
  category: DialogFolderCategory = 'documents',
): Promise<void> {
  return enqueue(async () => {
    const folder = extractFolderFromFilePath(filePath);
    if (!folder) return;
    const data = await ensureStoreLoaded();
    const current =
      data.lastFolders?.[category] ?? (category === 'documents' ? data.lastFolder : undefined);
    if (current === folder) return;
    data.lastFolders = {
      ...data.lastFolders,
      [category]: folder,
    };
    if (category === 'documents') {
      data.lastFolder = folder;
    }
    // Folderul e doar o comoditate: dacă nu se poate reține, salvarea documentului merge mai departe.
    await persistStore(data).catch(() => {});
  });
}

export function getWindowState(): Promise<WindowState | null> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    return data.windowState ? { ...data.windowState } : null;
  });
}

export function saveWindowState(state: WindowState): Promise<void> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    data.windowState = {
      width: Math.max(960, Math.round(state.width)),
      height: Math.max(620, Math.round(state.height)),
      isMaximized: Boolean(state.isMaximized),
    };
    await persistStore(data);
  });
}

export function getRecentFiles(): Promise<RecentFile[]> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    return data.recentFiles.map((f) => {
      grantPath(f.path);
      return { ...f };
    });
  });
}

export function recordRecentFile(filePath: string, kind: DocumentKind): Promise<RecentFile[]> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    const normalized = grantPath(filePath);
    const entry: RecentFile = {
      path: normalized,
      name: path.basename(normalized),
      kind,
      lastOpened: new Date().toISOString(),
    };
    data.recentFiles = [
      entry,
      ...data.recentFiles.filter((f) => f.path.toLowerCase() !== normalized.toLowerCase()),
    ].slice(0, MAX_RECENT);
    await persistStore(data);
    return data.recentFiles.map((f) => ({ ...f }));
  });
}

/**
 * Trece fișierul în Recente fără ca deschiderea sau salvarea să aștepte: dacă lista nu se poate scrie
 * (antivirus, disc lent), documentul rămâne totuși deschis sau salvat.
 */
export function noteRecentFile(filePath: string, kind: DocumentKind): void {
  grantPath(filePath);
  recordRecentFile(filePath, kind).catch(() => {});
}

export function removeRecentFile(filePath: string): Promise<RecentFile[]> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    const target = filePath.toLowerCase();
    data.recentFiles = data.recentFiles.filter((f) => f.path.toLowerCase() !== target);
    await persistStore(data);
    return data.recentFiles.map((f) => ({ ...f }));
  });
}

export function clearRecentFiles(): Promise<void> {
  return enqueue(async () => {
    const data = await ensureStoreLoaded();
    data.recentFiles = [];
    await persistStore(data);
  });
}

function defaultAutosaveFileName(kind?: AutosavePayload['kind']): string {
  if (kind === 'slides') return 'Prezentare fără titlu.pptx';
  if (kind === 'sheets') return 'Tabel fără titlu.xlsx';
  return 'Document fără titlu.docx';
}

export function writeAutosave(payload: AutosavePayload): Promise<void> {
  return enqueue(async () => {
    const safeId = payload.docId.replace(/[^a-zA-Z0-9_-]/g, '_');
    const dir = getAutosaveDir();
    await fs.mkdir(dir, { recursive: true });
    const kind = payload.kind ?? 'docs';
    const record: AutosaveDocument = {
      docId: safeId,
      kind,
      fileName: payload.fileName || defaultAutosaveFileName(kind),
      filePath: payload.filePath ?? null,
      savedAt: new Date().toISOString(),
      html: payload.html,
      data: payload.data,
      originalId: payload.originalId,
      targetHash: payload.targetHash,
      headerText: payload.headerText,
      footerText: payload.footerText,
      showPageNumbers: payload.showPageNumbers,
      pageNumberPosition: payload.pageNumberPosition,
      pageNumberFormat: payload.pageNumberFormat,
      pageNumberAlign: payload.pageNumberAlign,
      hideFirstPageNumber: payload.hideFirstPageNumber,
      pageSize: payload.pageSize,
      orientation: payload.orientation,
      margins: payload.margins,
      page: payload.page,
      docStyle: payload.docStyle,
      headerStyle: payload.headerStyle,
      footerStyle: payload.footerStyle,
    };
    const target = path.join(dir, `${safeId}.json`);
    await writeFileAtomic(target, JSON.stringify(record), 'utf-8');
  });
}

export async function listAutosaves(): Promise<AutosaveEntry[]> {
  const dir = getAutosaveDir();
  let names: string[];
  try {
    names = await fs.readdir(dir);
  } catch {
    return [];
  }

  const entries: AutosaveEntry[] = [];
  for (const name of names) {
    if (!name.endsWith('.json')) continue;
    try {
      const raw = await fs.readFile(path.join(dir, name), 'utf-8');
      const parsed = JSON.parse(raw) as Partial<AutosaveDocument>;
      const kind = parsed.kind ?? 'docs';
      const hasPayload =
        kind === 'docs' ? typeof parsed.html === 'string' : typeof parsed.data === 'string';
      if (typeof parsed.docId !== 'string' || !hasPayload) continue;
      entries.push({
        docId: parsed.docId,
        kind,
        fileName:
          typeof parsed.fileName === 'string' && parsed.fileName
            ? parsed.fileName
            : parsed.filePath
              ? path.basename(parsed.filePath)
              : defaultAutosaveFileName(kind),
        filePath: typeof parsed.filePath === 'string' ? parsed.filePath : null,
        savedAt: typeof parsed.savedAt === 'string' ? parsed.savedAt : new Date(0).toISOString(),
      });
    } catch {
      // Skip corrupt or partial autosave files
    }
  }

  entries.sort((a, b) => b.savedAt.localeCompare(a.savedAt));
  return entries;
}

export async function readAutosave(docId: string): Promise<AutosaveDocument | null> {
  const safeId = docId.replace(/[^a-zA-Z0-9_-]/g, '_');
  const target = path.join(getAutosaveDir(), `${safeId}.json`);
  try {
    const raw = await fs.readFile(target, 'utf-8');
    const parsed = JSON.parse(raw) as Partial<AutosaveDocument>;
    const kind = parsed.kind ?? 'docs';
    const hasPayload =
      kind === 'docs' ? typeof parsed.html === 'string' : typeof parsed.data === 'string';
    if (!hasPayload) return null;
    return {
      docId: typeof parsed.docId === 'string' ? parsed.docId : safeId,
      kind,
      fileName:
        typeof parsed.fileName === 'string' && parsed.fileName
          ? parsed.fileName
          : parsed.filePath
            ? path.basename(parsed.filePath)
            : defaultAutosaveFileName(kind),
      filePath: typeof parsed.filePath === 'string' ? parsed.filePath : null,
      savedAt: typeof parsed.savedAt === 'string' ? parsed.savedAt : new Date().toISOString(),
      html: typeof parsed.html === 'string' ? parsed.html : undefined,
      data: typeof parsed.data === 'string' ? parsed.data : undefined,
      originalId: typeof parsed.originalId === 'string' ? parsed.originalId : undefined,
      targetHash: typeof parsed.targetHash === 'string' ? parsed.targetHash : undefined,
      headerText: parsed.headerText,
      footerText: parsed.footerText,
      showPageNumbers: parsed.showPageNumbers,
      pageNumberPosition: parsed.pageNumberPosition,
      pageNumberFormat: parsed.pageNumberFormat,
      pageNumberAlign: parsed.pageNumberAlign,
      hideFirstPageNumber: parsed.hideFirstPageNumber,
      pageSize: parsed.pageSize,
      orientation: parsed.orientation,
      margins: parsed.margins,
      page: parsed.page,
      docStyle: parsed.docStyle,
      headerStyle: parsed.headerStyle,
      footerStyle: parsed.footerStyle,
    };
  } catch {
    return null;
  }
}

export async function clearAutosave(docId: string): Promise<void> {
  const safeId = docId.replace(/[^a-zA-Z0-9_-]/g, '_');
  const target = path.join(getAutosaveDir(), `${safeId}.json`);
  try {
    await fs.unlink(target);
  } catch {
    // Ignore if already removed
  }
}

function getSignaturesPath(): string {
  return path.join(app.getPath('userData'), 'patrufoi-signatures.json');
}

async function readSignaturesUnsafe(): Promise<SavedSignature[]> {
  try {
    const raw = await fs.readFile(getSignaturesPath(), 'utf-8');
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (item): item is SavedSignature =>
        Boolean(item) &&
        typeof item === 'object' &&
        typeof (item as SavedSignature).id === 'string' &&
        typeof (item as SavedSignature).name === 'string' &&
        typeof (item as SavedSignature).dataUrl === 'string',
    );
  } catch {
    return [];
  }
}

async function writeSignaturesUnsafe(list: SavedSignature[]): Promise<void> {
  const target = getSignaturesPath();
  await fs.mkdir(path.dirname(target), { recursive: true });
  await writeFileAtomic(target, JSON.stringify(list, null, 2), 'utf-8');
}

export function listSavedSignatures(): Promise<SavedSignature[]> {
  return enqueue(() => readSignaturesUnsafe());
}

export function saveSignature(name: string, dataUrl: string): Promise<SavedSignature[]> {
  return enqueue(async () => {
    const list = await readSignaturesUnsafe();
    const entry: SavedSignature = {
      id: `sig_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
      name: name.trim() || `Semnătură ${list.length + 1}`,
      dataUrl,
      createdAt: new Date().toISOString(),
    };
    const next = [entry, ...list].slice(0, 20);
    await writeSignaturesUnsafe(next);
    return next;
  });
}

export function deleteSignature(id: string): Promise<SavedSignature[]> {
  return enqueue(async () => {
    const list = await readSignaturesUnsafe();
    const next = list.filter((s) => s.id !== id);
    await writeSignaturesUnsafe(next);
    return next;
  });
}
