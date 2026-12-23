import { app, type Session } from 'electron';
import fs from 'node:fs/promises';
import path from 'node:path';

export const BUNDLED_DICTIONARIES = [
  'ro-RO-3-0.bdic',
  'en-US-10-2.bdic',
  'en-GB-10-2.bdic',
  'fr-FR-3-0.bdic',
] as const;

export async function installBundledDictionaries(ses: Session): Promise<void> {
  const srcDir = app.isPackaged
    ? path.join(process.resourcesPath, 'dictionaries')
    : path.join(__dirname, '..', 'resources', 'dictionaries');
  const destDir = path.join(app.getPath('userData'), 'Dictionaries');

  await fs.mkdir(destDir, { recursive: true });
  for (const fileName of BUNDLED_DICTIONARIES) {
    const destPath = path.join(destDir, fileName);
    try {
      await fs.access(destPath);
    } catch {
      await fs.copyFile(path.join(srcDir, fileName), destPath).catch(() => {});
    }
  }

  // Never contact external servers (gvt1.com) for dictionary downloads
  ses.setSpellCheckerDictionaryDownloadURL('app://patrufoi/dictionaries/');
}
