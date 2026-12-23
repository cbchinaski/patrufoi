/** Scrierea unui .docx: cu original se peticește; rescrierea se face doar după ce omul o acceptă. */
import { BrowserWindow, dialog } from 'electron';
import fs from 'node:fs/promises';
import path from 'node:path';
import type { DocxSavePayload, SaveResult } from '../../shared/types';
import { ensureExtension, stripKnownExtension } from '../../shared/file-names';
import { exportDocToDocx, buildDocxBuffer, readDocxPageSettings } from '../docx-io';
import { patchDocx } from '../docx-patch';
import { writeFileAtomic } from '../fs-safe';
import { grantPath } from '../granted-paths';
import { listFileLosses } from '../ooxml-losses';
import { findOriginal, hashIfExists, sha256Of } from '../sheet-originals';
import { rememberFolderFromFile } from '../store';
import { buildDialogDefaultPath } from './shared';

const samePath = (a: string, b: string) => {
  const norm = (p: string) => (process.platform === 'win32' ? path.resolve(p).toLowerCase() : path.resolve(p));
  return norm(a) === norm(b);
};

async function ask(win: BrowserWindow, message: string, detail: string): Promise<'copy' | 'overwrite' | 'cancel'> {
  const res = await dialog.showMessageBox(win, {
    type: 'warning',
    title: 'Salvare document',
    message,
    detail,
    buttons: ['Salvează o copie…', 'Suprascrie', 'Anulează'],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  });
  return res.response === 0 ? 'copy' : res.response === 1 ? 'overwrite' : 'cancel';
}

async function pickCopy(win: BrowserWindow, target: string): Promise<string | null> {
  const res = await dialog.showSaveDialog(win, {
    title: 'Salvează o copie',
    defaultPath: await buildDialogDefaultPath(path.basename(`${stripKnownExtension(target)} - copie.docx`)),
    filters: [{ name: 'Word Document', extensions: ['docx'] }],
  });
  if (res.canceled || !res.filePath) return null;
  const picked = grantPath(ensureExtension(res.filePath, '.docx'));
  await rememberFolderFromFile(picked);
  return picked;
}

/** Ca în Word: un document semnat se poate modifica doar renunțând la semnătură, cu acordul omului. */
async function askSigned(win: BrowserWindow, name: string): Promise<'copy' | 'overwrite' | 'cancel'> {
  const res = await dialog.showMessageBox(win, {
    type: 'warning',
    title: 'Document semnat digital',
    message: `„${name}” este semnat digital.`,
    detail:
      'Semnătura e valabilă doar pentru documentul nemodificat, deci nu poate rămâne după editare. ' +
      'Poți păstra fișierul semnat și salva modificările într-o copie fără semnătură. Restul documentului rămâne ca în original.',
    buttons: ['Salvează o copie nesemnată…', 'Scoate semnătura și salvează', 'Anulează'],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  });
  return res.response === 0 ? 'copy' : res.response === 1 ? 'overwrite' : 'cancel';
}

async function patch(original: string, payload: DocxSavePayload, unsign = false) {
  if (!payload.baseDoc || !payload.originalId || !payload.doc) return undefined;
  const pageSettings = await readDocxPageSettings(original);
  return patchDocx({
    original: await fs.readFile(original),
    base: payload.baseDoc,
    current: payload.doc,
    tag: payload.originalId.slice(0, 8),
    baseSettings: pageSettings,
    settings: payload,
    unsign,
    generate: (content, settings) =>
      buildDocxBuffer({ ...payload, ...settings, doc: { type: 'doc', content } }),
  });
}

/** `null` = anulat. Fără `originalId` în rezultat, fișierul a fost scris de la zero. */
export async function saveDocxFile(
  win: BrowserWindow,
  requestedPath: string,
  payload: DocxSavePayload,
): Promise<SaveResult | null> {
  let target = requestedPath;
  const done = async (originalId?: string): Promise<SaveResult> => {
    const targetHash = originalId ? await hashIfExists(target).catch(() => null) : null;
    return {
      filePath: target,
      fileName: path.basename(target),
      ...(originalId ? { originalId } : {}),
      ...(targetHash ? { targetHash } : {}),
    };
  };
  if (!payload.originalId) {
    await exportDocToDocx(target, payload);
    return done();
  }

  let isCurrent = Boolean(payload.filePath && samePath(target, payload.filePath));
  if (isCurrent && payload.targetHash) {
    const onDisk = await hashIfExists(target);
    if (onDisk && onDisk !== payload.targetHash) {
      const choice = await ask(
        win,
        'Fișierul a fost schimbat de alt program după ce l-ai deschis.',
        `Dacă suprascrii „${path.basename(target)}”, modificările făcute de celălalt program se pierd.`,
      );
      if (choice === 'cancel') return null;
      if (choice === 'copy') {
        const copy = await pickCopy(win, target);
        if (!copy) return null;
        isCurrent = samePath(copy, target);
        target = copy;
      }
    }
  }

  const original = await findOriginal(payload.originalId, '.docx');
  let reason = 'copia fișierului de la deschidere nu mai este disponibilă';
  if (original) {
    let result = await patch(original, payload);
    if (result?.status === 'impossible' && result.signed) {
      if (!isCurrent) {
        // La o cale nouă fișierul semnat rămâne neatins; omul află că noul fișier nu e semnat.
        const res = await dialog.showMessageBox(win, {
          type: 'info',
          title: 'Document semnat digital',
          message: 'Noul fișier va fi salvat fără semnătura digitală.',
          detail: 'Semnătura e valabilă doar pentru documentul nemodificat. Fișierul semnat rămâne neatins.',
          buttons: ['Salvează', 'Anulează'],
          defaultId: 0,
          cancelId: 1,
          noLink: true,
        });
        if (res.response !== 0) return null;
      } else {
        const choice = await askSigned(win, path.basename(target));
        if (choice === 'cancel') return null;
        if (choice === 'copy') {
          const copy = await pickCopy(win, target);
          if (!copy) return null;
          isCurrent = samePath(copy, target);
          target = copy;
        }
      }
      result = await patch(original, payload, true);
    }
    if (result?.status === 'patched') {
      // Fișierul de pe disc e deja cel dorit: nu se rescrie degeaba.
      if ((await hashIfExists(target)) !== sha256Of(result.data)) await writeFileAtomic(target, result.data);
      return done(payload.originalId);
    }
    if (result) reason = result.reason;
  }

  const lossSource = original ?? payload.filePath;
  const losses = lossSource ? await listFileLosses(lossSource) : [];
  const choice = await ask(
    win,
    `„${path.basename(target)}” nu poate fi salvat păstrând tot din original.`,
    [
      `De ce: ${reason}.`,
      losses.length > 0
        ? `Salvarea reface fișierul. Din original se pierd:\n${losses.map((l) => `• ${l}`).join('\n')}`
        : 'Salvarea reface fișierul doar cu ce cunoaște PatruFoi.',
    ].join('\n\n'),
  );
  if (choice === 'cancel') return null;
  // La o cale nouă destinația e deja aleasă: „copie” nu mai are ce schimba.
  if (choice === 'copy' && isCurrent) {
    const copy = await pickCopy(win, target);
    if (!copy) return null;
    target = copy;
  }
  await exportDocToDocx(target, payload);
  return done();
}
