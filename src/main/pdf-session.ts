import { app } from 'electron';
import { randomUUID } from 'node:crypto';
import fsSync from 'node:fs';
import fs from 'node:fs/promises';
import path from 'node:path';
import { copyFileAtomic, writeFileAtomic } from './fs-safe';

export interface PdfSession {
  id: string;
  originalPath: string;
  dir: string;
  versions: string[];
  redoVersions: string[];
}

const sessions = new Map<string, PdfSession>();

function pdfTempRoot(): string {
  if (app.isPackaged) {
    const exeDir = path.dirname(app.getPath('exe'));
    if (fsSync.existsSync(path.join(exeDir, 'portable.txt'))) {
      return path.join(app.getPath('userData'), 'pdf-sessions');
    }
  }
  return path.join(app.getPath('temp'), 'patrufoi', 'pdf');
}

export function getPdfSession(id: string): PdfSession {
  const session = sessions.get(id);
  if (!session) {
    throw new Error('Sesiunea PDF nu mai este activă. Redeschide documentul.');
  }
  return session;
}

export async function openPdfSession(originalPath: string): Promise<{
  sessionId: string;
  workPath: string;
  originalPath: string;
  versionCount: number;
}> {
  const resolved = path.resolve(originalPath);
  const id = randomUUID();
  const dir = path.join(pdfTempRoot(), id);
  await fs.mkdir(dir, { recursive: true });
  const v0 = path.join(dir, 'v0.pdf');
  await fs.copyFile(resolved, v0);
  sessions.set(id, {
    id,
    originalPath: resolved,
    dir,
    versions: [v0],
    redoVersions: [],
  });
  return {
    sessionId: id,
    workPath: v0,
    originalPath: resolved,
    versionCount: 1,
  };
}

export function currentPdfPath(id: string): string {
  const s = getPdfSession(id);
  return s.versions[s.versions.length - 1];
}

export function nextPdfPath(id: string): string {
  const s = getPdfSession(id);
  const stamp = `${s.versions.length}_${Date.now()}`;
  return path.join(s.dir, `v${stamp}.pdf`);
}

export function pushPdfVersion(id: string, versionPath: string): number {
  const s = getPdfSession(id);
  if (s.redoVersions.length > 0) {
    for (const stale of s.redoVersions) {
      void fs.rm(stale, { force: true }).catch(() => {});
    }
    s.redoVersions = [];
  }
  s.versions.push(versionPath);
  return s.versions.length;
}

export async function commitWorkingPdf(
  id: string,
  bytes: Uint8Array,
): Promise<{ workPath: string; versionCount: number; fileSizeBytes: number }> {
  const outPath = nextPdfPath(id);
  await fs.writeFile(outPath, Buffer.from(bytes));
  const versionCount = pushPdfVersion(id, outPath);
  return {
    workPath: outPath,
    versionCount,
    fileSizeBytes: bytes.byteLength,
  };
}

export async function undoPdfVersion(id: string): Promise<{
  workPath: string;
  versionCount: number;
  redoCount: number;
  pdfData: Uint8Array;
  fileSizeBytes: number;
} | null> {
  const s = getPdfSession(id);
  if (s.versions.length <= 1) return null;
  const popped = s.versions.pop();
  if (popped) {
    s.redoVersions.push(popped);
  }
  const curr = currentPdfPath(id);
  const buf = await fs.readFile(curr);
  return {
    workPath: curr,
    versionCount: s.versions.length,
    redoCount: s.redoVersions.length,
    pdfData: new Uint8Array(buf),
    fileSizeBytes: buf.byteLength,
  };
}

export async function redoPdfVersion(id: string): Promise<{
  workPath: string;
  versionCount: number;
  redoCount: number;
  pdfData: Uint8Array;
  fileSizeBytes: number;
} | null> {
  const s = getPdfSession(id);
  if (s.redoVersions.length === 0) return null;
  const restored = s.redoVersions.pop();
  if (!restored) return null;
  s.versions.push(restored);
  const buf = await fs.readFile(restored);
  return {
    workPath: restored,
    versionCount: s.versions.length,
    redoCount: s.redoVersions.length,
    pdfData: new Uint8Array(buf),
    fileSizeBytes: buf.byteLength,
  };
}

export async function commitPdfSession(
  id: string,
  bytes: Uint8Array | null,
  targetPath?: string,
): Promise<{
  filePath: string;
  fileName: string;
  versionCount: number;
  fileSizeBytes: number;
}> {
  const s = getPdfSession(id);
  const dest = path.resolve(targetPath ?? s.originalPath);
  if (bytes !== null) {
    await writeFileAtomic(dest, Buffer.from(bytes));
  } else {
    await copyFileAtomic(currentPdfPath(id), dest);
  }

  s.originalPath = dest;

  // Keep working copy in sync when annotations were baked into the saved bytes
  if (bytes !== null) {
    const syncPath = nextPdfPath(id);
    await fs.copyFile(dest, syncPath);
    s.versions.push(syncPath);
  }

  const stat = await fs.stat(dest);
  return {
    filePath: dest,
    fileName: path.basename(dest),
    versionCount: s.versions.length,
    fileSizeBytes: stat.size,
  };
}

export async function closePdfSession(id: string): Promise<void> {
  const s = sessions.get(id);
  if (!s) return;
  sessions.delete(id);
  await fs.rm(s.dir, { recursive: true, force: true }).catch(() => {});
}

export function closeAllPdfSessionsSync(): void {
  for (const [id, s] of sessions.entries()) {
    sessions.delete(id);
    try {
      fsSync.rmSync(s.dir, { recursive: true, force: true });
    } catch {
      // Ignore cleanup errors on shutdown
    }
  }
}

export async function cleanupOldPdfSessions(maxAgeDays = 7): Promise<void> {
  const root = pdfTempRoot();
  let entries: string[];
  try {
    entries = await fs.readdir(root);
  } catch {
    return;
  }
  const cutoff = Date.now() - maxAgeDays * 24 * 60 * 60 * 1000;
  await Promise.all(
    entries.map(async (entry) => {
      const full = path.join(root, entry);
      try {
        const stat = await fs.stat(full);
        if (stat.mtimeMs < cutoff) {
          await fs.rm(full, { recursive: true, force: true });
        }
      } catch {
        // Ignore individual entry errors
      }
    }),
  );
}
