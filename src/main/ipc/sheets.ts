import { BrowserWindow, dialog, ipcMain } from 'electron';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { PivotFileJob } from '../../shared/sheet-pivot-file';
import type { BrokenFormulaRef, SaveResult, SheetWorkbook } from '../../shared/types';
import { ensureExtension, stripKnownExtension, suggestSheetFileName } from '../../shared/file-names';
import { unreadableLosses, withSavedRaw } from '../../shared/sheet-transport';
import { grantPath, isPathGranted } from '../granted-paths';
import { serializeWorkbookToCsv } from '../csv-io';
import { writeFileAtomic } from '../fs-safe';
import { listFileLosses } from '../ooxml-losses';
import { rustRenderMetafile, rustXlsxPatch, rustXlsxPivot, rustXlsxRead, rustXlsxWrite } from '../rust-core';
import { readSheetExtras } from '../sheet-extras';
import { findOriginal, hashIfExists } from '../sheet-originals';
import { readSheetPivotsFile } from '../sheet-pivot-read';
import { recordRecentFile, rememberFolderFromFile } from '../store';
import { buildDialogDefaultPath, formatSaveError } from './shared';

interface SheetSavePayload {
  filePath?: string;
  workbook: SheetWorkbook;
  activeSheetIdx?: number;
  csvOnly?: boolean;
  /** Copia fișierului de la deschidere, din care se peticește. */
  originalId?: string;
  /** Hash-ul fișierului curent, cum l-am văzut ultima oară. */
  targetHash?: string;
  /** „Salvează ca fișier refăcut…”. */
  rebuild?: boolean;
  /** Tabelele pivot de scris și de scos (celulele lor sunt deja în `workbook`). */
  pivots?: PivotFileJob;
}

const REWRITE_REASONS: Record<string, string> = {
  structure: 'au fost inserate sau șterse rânduri ori coloane',
  'sheet-added': 'a fost adăugată o foaie',
  'sheet-removed': 'a fost ștearsă o foaie',
  'sheet-renamed': 'a fost redenumită o foaie',
  'sheet-order': 's-a schimbat ordinea foilor',
  charts: 'graficele au fost modificate',
  signed: 'fișierul are semnătură digitală, care nu mai e valabilă după modificare',
  unsupported: 'fișierul conține ceva ce PatruFoi nu poate modifica fără să-l refacă',
  'verify-failed': 'verificarea fișierului salvat nu a ieșit cum trebuie',
  'original-lost': 'copia fișierului de la deschidere nu mai este disponibilă',
};

type Broken = { brokenFormulas?: BrokenFormulaRef[]; brokenFormulaCount?: number };

/** Doar ce ajunge în `SaveResult`, și doar când există formule greșite. */
function brokenOf({ brokenFormulas, brokenFormulaCount }: Broken): Broken {
  return brokenFormulaCount ? { brokenFormulas, brokenFormulaCount } : {};
}

/** Pentru `.xlsx` modelul pleacă întreg: motorul are nevoie și de formula tastată, și de `saveRaw`. */
async function writeSheetFile(
  targetPath: string,
  workbook: SheetWorkbook,
  activeSheetIdx = 0,
): Promise<Broken> {
  if (path.extname(targetPath).toLowerCase() === '.csv') {
    const csv = serializeWorkbookToCsv(withSavedRaw(workbook), activeSheetIdx);
    await writeFileAtomic(targetPath, csv, 'utf8');
    return {};
  }
  return brokenOf((await rustXlsxWrite(workbook, targetPath)) ?? {});
}

/** Adaugă tabelele pivot în fișierul deja scris; dacă nu reușește, fișierul rămâne cu valorile. */
async function addPivots(target: string, add: PivotFileJob['add']): Promise<{ pivotError?: string }> {
  if (add.length === 0) return {};
  try {
    await rustXlsxPivot(target, { add, remove: [] }, target);
    return {};
  } catch (err) {
    console.error('pivot:', err);
    return { pivotError: 'Tabelele pivot s-au salvat doar ca valori.' };
  }
}

/** Petic peste original, cu tabelele pivot înlocuite sau șterse scoase întâi dintr-o copie a lui. */
async function patchWithPivots(original: string, payload: SheetSavePayload, target: string) {
  const remove = payload.pivots?.remove ?? [];
  if (remove.length === 0) return rustXlsxPatch(original, payload.workbook, target);
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'patrufoi-pivot-'));
  try {
    const base = path.join(tmpDir, `original${path.extname(original) || '.xlsx'}`);
    await rustXlsxPivot(original, { add: [], remove }, base);
    return await rustXlsxPatch(base, payload.workbook, target);
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
}

/** Ce pierde o rescriere, fără tabelele pivot pe care tocmai le rescriem sau le-a șters omul. */
async function rewriteLosses(source: string, job: PivotFileJob | undefined): Promise<string[]> {
  const losses = await listFileLosses(source);
  if (!job) return losses;
  const handled = new Set([...job.remove, ...job.keepParts]);
  const pivots = await readSheetPivotsFile(source).catch(() => []);
  const allHandled = pivots.length > 0 && pivots.every((p) => p.pivot.fromFile && handled.has(p.pivot.fromFile.part));
  return allHandled ? losses.filter((l) => !/tabel(e)? pivot$/.test(l)) : losses;
}

function samePath(a: string, b: string): boolean {
  const norm = (p: string) =>
    process.platform === 'win32' ? path.resolve(p).toLowerCase() : path.resolve(p);
  return norm(a) === norm(b);
}

const bullets = (items: string[]) => items.map((item) => `• ${item}`).join('\n');

function rewriteDetail(reasons: string[], losses: string[]): string {
  // Pe lângă o schimbare de structură, „unsupported” înseamnă un element care nu poate fi mutat.
  const text = (r: string) =>
    r === 'unsupported' && reasons.includes('structure')
      ? 'fișierul are pe această foaie un element pe care PatruFoi nu îl poate muta sigur'
      : (REWRITE_REASONS[r] ?? REWRITE_REASONS.unsupported);
  const why = [...new Set(reasons.map(text))];
  return [
    why.length > 0 ? `De ce:\n${bullets(why)}` : '',
    losses.length > 0
      ? `Salvarea reface fișierul. Din original se pierd:\n${bullets(losses)}`
      : 'Salvarea reface fișierul doar cu ce cunoaște PatruFoi.',
  ]
    .filter(Boolean)
    .join('\n\n');
}

async function askCopyOrOverwrite(
  win: BrowserWindow,
  message: string,
  detail: string,
): Promise<'copy' | 'overwrite' | 'cancel'> {
  const res = await dialog.showMessageBox(win, {
    type: 'warning',
    title: 'Salvare tabel',
    message,
    detail,
    buttons: ['Salvează o copie…', 'Suprascrie', 'Anulează'],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  });
  return res.response === 0 ? 'copy' : res.response === 1 ? 'overwrite' : 'cancel';
}

async function askContinue(
  win: BrowserWindow,
  message: string,
  detail: string,
  button: string,
): Promise<boolean> {
  const res = await dialog.showMessageBox(win, {
    type: 'warning',
    title: 'Salvare tabel',
    message,
    detail,
    buttons: [button, 'Anulează'],
    defaultId: 0,
    cancelId: 1,
    noLink: true,
  });
  return res.response === 0;
}

/** Dialogul de salvare pentru .xlsx; `null` = anulat. */
async function pickXlsxPath(win: BrowserWindow, title: string, name: string): Promise<string | null> {
  const res = await dialog.showSaveDialog(win, {
    title,
    defaultPath: await buildDialogDefaultPath(path.basename(name)),
    filters: [{ name: 'Registru Excel (.xlsx)', extensions: ['xlsx'] }],
  });
  if (res.canceled || !res.filePath) return null;
  const picked = grantPath(ensureExtension(res.filePath, '.xlsx'));
  await rememberFolderFromFile(picked);
  return picked;
}

/**
 * Scrie tabelul la `requestedPath`. Cu original: petic (tot ce nu s-a schimbat rămâne). Rescrierea de la
 * zero se face doar la cerere sau după ce omul o acceptă. `null` = anulat.
 */
async function saveSheet(
  win: BrowserWindow,
  requestedPath: string,
  payload: SheetSavePayload,
): Promise<SaveResult | null> {
  let target = requestedPath;
  const done = async (originalId?: string, broken: Broken = {}): Promise<SaveResult> => {
    // Hash-ul se ține doar pentru documentele venite dintr-un fișier; cele noi și CSV rămân ca înainte.
    const tracked =
      (payload.originalId || payload.targetHash) && path.extname(target).toLowerCase() === '.xlsx';
    const targetHash = tracked ? await hashIfExists(target).catch(() => null) : null;
    await recordRecentFile(target, 'sheets');
    return {
      filePath: target,
      fileName: path.basename(target),
      ...(originalId ? { originalId } : {}),
      ...(targetHash ? { targetHash } : {}),
      ...broken,
    };
  };
  const rewrite = async (): Promise<SaveResult> => {
    const broken = await writeSheetFile(target, payload.workbook, payload.activeSheetIdx ?? 0);
    const job = payload.pivots;
    const pivot =
      job && path.extname(target).toLowerCase() === '.xlsx' ? await addPivots(target, [...job.add, ...job.keep]) : {};
    return { ...(await done(undefined, broken)), ...pivot };
  };
  if (path.extname(target).toLowerCase() !== '.xlsx') return rewrite();

  let isCurrent = Boolean(payload.filePath && samePath(target, payload.filePath));
  if (isCurrent && payload.targetHash) {
    const onDisk = await hashIfExists(target);
    if (onDisk && onDisk !== payload.targetHash) {
      const choice = await askCopyOrOverwrite(
        win,
        'Fișierul a fost schimbat de alt program după ce l-ai deschis.',
        `Dacă suprascrii „${path.basename(target)}”, modificările făcute de celălalt program se pierd.`,
      );
      if (choice === 'cancel') return null;
      if (choice === 'copy') {
        const copy = await pickXlsxPath(
          win,
          'Salvează o copie',
          `${stripKnownExtension(target)} - copie.xlsx`,
        );
        if (!copy) return null;
        isCurrent = samePath(copy, target);
        target = copy;
      }
    }
  }

  if (payload.rebuild || !payload.originalId) return rewrite();

  const original = await findOriginal(payload.originalId);
  let reasons = ['original-lost'];
  if (original) {
    const result = await patchWithPivots(original, payload, target).catch((err) => {
      if (!payload.pivots?.remove.length) throw err;
      console.error('pivot:', err);
      return { status: 'needs-rewrite' as const, reasons: ['unsupported'] };
    });
    if (result.status === 'patched') {
      const pivot = await addPivots(target, payload.pivots?.add ?? []);
      return { ...(await done(payload.originalId, brokenOf(result))), ...pivot };
    }
    reasons = result.reasons;
  }
  const lossSource = original ?? payload.filePath;
  const detail = rewriteDetail(reasons, [
    ...(lossSource ? await rewriteLosses(lossSource, payload.pivots) : []),
    ...unreadableLosses(payload.workbook.sheets),
  ]);
  const name = path.basename(target);

  // La o cale nouă (Salvează ca, copie) destinația e deja aleasă: rămâne doar de confirmat.
  if (!isCurrent) {
    const ok = await askContinue(
      win,
      `„${name}” nu poate fi salvat păstrând tot din original.`,
      detail,
      'Salvează refăcut',
    );
    return ok ? rewrite() : null;
  }
  const choice = await askCopyOrOverwrite(
    win,
    `„${name}” nu poate fi salvat păstrând tot din original.`,
    detail,
  );
  if (choice === 'cancel') return null;
  if (choice === 'copy') {
    const copy = await pickXlsxPath(
      win,
      'Salvează o copie',
      `${stripKnownExtension(target)} - copie.xlsx`,
    );
    if (!copy) return null;
    target = copy;
  }
  return rewrite();
}

export function registerSheetsIpc(): void {
  ipcMain.handle('sheets:read-original', async (_event, originalId: string) => {
    const original = await findOriginal(originalId);
    if (!original) return null;
    return rustXlsxRead(original).catch(() => null);
  });

  ipcMain.handle('sheets:read-pivots', async (_event, originalId: string) => {
    const original = await findOriginal(originalId);
    if (!original) return [];
    return readSheetPivotsFile(original).catch(() => []);
  });

  // Doar pentru afișare (imagini, formatare condiționată, stiluri de tabel), citit din copia originalului.
  ipcMain.handle('sheets:read-extras', async (_event, originalId: string) => {
    const original = await findOriginal(originalId);
    if (!original) return null;
    return readSheetExtras(original, (data) => rustRenderMetafile(Buffer.from(data))).catch(() => null);
  });

  ipcMain.handle('sheets:save', async (event, payload: SheetSavePayload): Promise<SaveResult> => {
    try {
      const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
      let targetPath = payload.filePath;
      if (targetPath && !isPathGranted(targetPath)) {
        return { error: 'Calea fișierului nu este aprobată.' };
      }
      if (!targetPath) {
        const picked = await pickXlsxPath(
          win,
          'Salvează tabelul',
          suggestSheetFileName(payload.workbook.title, '.xlsx'),
        );
        if (!picked) return { canceled: true };
        targetPath = picked;
      }
      return (await saveSheet(win, targetPath, payload)) ?? { canceled: true };
    } catch (err) {
      return { error: formatSaveError(err) };
    }
  });

  ipcMain.handle('sheets:save-as', async (event, payload: SheetSavePayload): Promise<SaveResult> => {
    try {
      const win = BrowserWindow.fromWebContents(event.sender) ?? BrowserWindow.getAllWindows()[0];
      if (payload.rebuild && payload.originalId) {
        const lossSource = (await findOriginal(payload.originalId)) ?? payload.filePath;
        const losses = [
          ...(lossSource ? await rewriteLosses(lossSource, payload.pivots) : []),
          ...unreadableLosses(payload.workbook.sheets),
        ];
        if (
          losses.length > 0 &&
          !(await askContinue(
            win,
            'Fișierul refăcut conține doar ce cunoaște PatruFoi.',
            `Din original se pierd:\n${bullets(losses)}`,
            'Continuă…',
          ))
        ) {
          return { canceled: true };
        }
      }
      const extension = payload.csvOnly ? '.csv' : '.xlsx';
      const defaultName = payload.filePath
        ? `${stripKnownExtension(payload.filePath)}${extension}`
        : suggestSheetFileName(payload.workbook.title, extension);
      const res = await dialog.showSaveDialog(win, {
        title: payload.csvOnly ? 'Exportă ca CSV' : 'Salvează tabelul ca',
        defaultPath: await buildDialogDefaultPath(path.basename(defaultName)),
        filters: payload.csvOnly
          ? [{ name: 'Valori separate prin virgulă (.csv)', extensions: ['csv'] }]
          : [{ name: 'Registru Excel (.xlsx)', extensions: ['xlsx'] }],
      });
      if (res.canceled || !res.filePath) return { canceled: true };
      const finalPath = ensureExtension(res.filePath, extension);
      grantPath(finalPath);
      await rememberFolderFromFile(finalPath);
      return (await saveSheet(win, finalPath, payload)) ?? { canceled: true };
    } catch (err) {
      return { error: formatSaveError(err) };
    }
  });
}
