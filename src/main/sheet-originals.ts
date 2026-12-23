import { app } from 'electron';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';

/**
 * Copiile „așa cum erau la deschidere” ale fișierelor .xlsx și .docx: salvarea pornește din ele, ca tot ce
 * PatruFoi nu modifică să rămână în fișier. Renderer-ul primește doar id-ul copiei, niciodată calea.
 */
export interface OriginalRecord {
  sha256: string;
  sourcePath: string;
}

const ID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const registry = new Map<string, OriginalRecord>();

function originalsDir(): string {
  return path.join(app.getPath('userData'), 'originals');
}

export type OriginalExt = '.xlsx' | '.docx';

/** Calea copiei pentru un id valid; `null` dacă id-ul nu are forma unui uuid. */
export function originalPathFor(id: unknown, ext: OriginalExt = '.xlsx'): string | null {
  return typeof id === 'string' && ID_RE.test(id) ? path.join(originalsDir(), `${id}${ext}`) : null;
}

export function originalRecord(id: string): OriginalRecord | undefined {
  return registry.get(id);
}

export function sha256Of(data: Uint8Array): string {
  return crypto.createHash('sha256').update(data).digest('hex');
}

/** Hash-ul fișierului de pe disc; `null` dacă nu există. */
export async function hashIfExists(filePath: string): Promise<string | null> {
  try {
    return sha256Of(await fs.readFile(filePath));
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return null;
    throw err;
  }
}

export async function createOriginal(
  sourcePath: string,
): Promise<{ originalId: string; path: string; sha256: string }> {
  const originalId = crypto.randomUUID();
  const target = originalPathFor(originalId, sourcePath.toLowerCase().endsWith('.docx') ? '.docx' : '.xlsx')!;
  // Citit și scris, nu copiat: un fișier „doar în citire” nu trebuie să-și lase atributul pe copie.
  const data = await fs.readFile(sourcePath);
  const sha256 = sha256Of(data);
  // Înregistrat înainte de scriere, ca o curățare în curs să nu-l ia drept rest.
  registry.set(originalId, { sha256, sourcePath });
  try {
    await fs.mkdir(originalsDir(), { recursive: true });
    await fs.writeFile(target, data);
  } catch (err) {
    registry.delete(originalId);
    await fs.rm(target, { force: true }).catch(() => {});
    throw err;
  }
  return { originalId, path: target, sha256 };
}

/** Copia există încă? Întoarce calea ei sau `null`. */
export async function findOriginal(id: unknown, ext: OriginalExt = '.xlsx'): Promise<string | null> {
  const target = originalPathFor(id, ext);
  if (!target) return null;
  try {
    return (await fs.stat(target)).isFile() ? target : null;
  } catch {
    return null;
  }
}

/** Id-urile la care trimite o copie de recuperare; `null` dacă nu le putem afla sigur. */
async function idsInAutosaves(): Promise<Set<string> | null> {
  const dir = path.join(app.getPath('userData'), 'autosave');
  const ids = new Set<string>();
  let names: string[];
  try {
    names = await fs.readdir(dir);
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'ENOENT' ? ids : null;
  }
  for (const name of names) {
    if (!name.endsWith('.json')) continue;
    let raw: string;
    try {
      raw = await fs.readFile(path.join(dir, name), 'utf-8');
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'ENOENT') continue;
      return null;
    }
    try {
      const id = (JSON.parse(raw) as { originalId?: unknown } | null)?.originalId;
      if (typeof id === 'string') ids.add(id);
    } catch {
      // Copie de recuperare stricată: nu se mai poate restaura, deci nu ține nimic.
    }
  }
  return ids;
}

/** La pornire: șterge copiile la care nu trimite nicio copie de recuperare. Întoarce câte a șters. */
export async function cleanupOriginals(): Promise<number> {
  const names = await fs.readdir(originalsDir()).catch(() => [] as string[]);
  if (names.length === 0) return 0;
  const kept = await idsInAutosaves();
  if (!kept) return 0;
  let removed = 0;
  for (const name of names) {
    const id = name.replace(/\.(xlsx|docx)$/, '');
    if (id === name || !ID_RE.test(id) || kept.has(id) || registry.has(id)) continue;
    try {
      await fs.rm(path.join(originalsDir(), name), { force: true });
      removed += 1;
    } catch {
      // Blocat de alt program: se încearcă la pornirea următoare.
    }
  }
  return removed;
}
