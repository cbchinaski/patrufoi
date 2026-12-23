import path from 'node:path';

export type DialogFolderCategory = 'documents' | 'images';

export function resolveDialogDefaultPath(opts: {
  suggestedName?: string;
  lastFolder?: string | null;
  fallbackFolder: string;
}): string {
  const baseDir =
    opts.lastFolder && opts.lastFolder.trim().length > 0
      ? opts.lastFolder.trim()
      : opts.fallbackFolder;
  if (opts.suggestedName && opts.suggestedName.trim().length > 0) {
    return path.join(baseDir, path.basename(opts.suggestedName.trim()));
  }
  return baseDir;
}

export function extractFolderFromFilePath(filePath: string): string | null {
  const trimmed = filePath.trim();
  if (!trimmed) return null;
  const dir = path.dirname(trimmed);
  if (!dir || dir === '.') return null;
  return dir;
}
