import fs from 'node:fs/promises';
import path from 'node:path';

function buildTempSiblingPath(filePath: string): string {
  return `${filePath}.${process.pid}.${Date.now()}.patrufoi.tmp`;
}

const LOCK_CODES = new Set(['EBUSY', 'EPERM', 'EACCES']);
/** Pauzele dintre încercări; în total cam 2 secunde. */
const RENAME_RETRY_DELAYS_MS = [20, 50, 100, 200, 350, 500, 800];

/**
 * Redenumește peste fișierul țintă. Pe Windows, antivirusul, indexarea sau sincronizarea în cloud pot ține
 * fișierul deschis câteva clipe; la un astfel de blocaj reîncearcă, iar dacă ține prea mult aruncă eroarea.
 */
export async function renameWithRetry(
  fromPath: string,
  toPath: string,
  delaysMs: readonly number[] = RENAME_RETRY_DELAYS_MS,
): Promise<void> {
  for (let attempt = 0; ; attempt += 1) {
    try {
      await fs.rename(fromPath, toPath);
      return;
    } catch (err) {
      const code = (err as NodeJS.ErrnoException | null)?.code ?? '';
      if (!LOCK_CODES.has(code) || attempt >= delaysMs.length) throw err;
      await new Promise((resolve) => setTimeout(resolve, delaysMs[attempt]));
    }
  }
}

/**
 * Writes a file atomically via a temporary sibling file and rename,
 * removing the temporary file if an error occurs.
 */
export async function writeFileAtomic(
  filePath: string,
  data: string | Uint8Array,
  encoding?: BufferEncoding,
): Promise<void> {
  const tmpPath = buildTempSiblingPath(filePath);
  try {
    if (typeof data === 'string') {
      await fs.writeFile(tmpPath, data, encoding ?? 'utf-8');
    } else {
      await fs.writeFile(tmpPath, data);
    }
    await renameWithRetry(tmpPath, filePath);
  } catch (err) {
    await fs.rm(tmpPath, { force: true }).catch(() => {});
    throw err;
  }
}

/**
 * Copies a file atomically via a temporary sibling file and rename.
 */
export async function copyFileAtomic(srcPath: string, destPath: string): Promise<void> {
  const tmpPath = buildTempSiblingPath(destPath);
  try {
    await fs.copyFile(srcPath, tmpPath);
    await renameWithRetry(tmpPath, destPath);
  } catch (err) {
    await fs.rm(tmpPath, { force: true }).catch(() => {});
    throw err;
  }
}

/**
 * Șterge din `dir` (doar primul nivel, fără subfoldere) fișierele temporare rămase de la o scriere întreruptă:
 * numele se termină cu `.patrufoi.tmp`, iar ultima modificare e mai veche de `maxAgeMs` față de `now`.
 * Întoarce câte fișiere a șters.
 */
export async function cleanupStaleTempFiles(
  dir: string,
  maxAgeMs = 60 * 60 * 1000,
  now = Date.now(),
): Promise<number> {
  const entries = await fs.readdir(dir, { withFileTypes: true }).catch(() => null);
  if (entries === null) {
    return 0;
  }

  let removed = 0;
  for (const entry of entries) {
    if (!entry.isFile()) {
      continue;
    }
    if (!entry.name.endsWith('.patrufoi.tmp')) {
      continue;
    }
    const filePath = path.join(dir, entry.name);
    try {
      const stat = await fs.stat(filePath);
      if (now - stat.mtimeMs <= maxAgeMs) {
        continue;
      }
      await fs.rm(filePath, { force: true });
      removed += 1;
    } catch {
      // Stat sau ștergere pot eșua (fișier dispărut între timp, blocat de antivirus etc.):
      // sar peste el și continui cu celelalte, ca pornirea să nu fie blocată de gunoiul din profil.
    }
  }

  return removed;
}
