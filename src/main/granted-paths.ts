import path from 'node:path';

const granted = new Set<string>();

function normalizeKey(filePath: string): string {
  const resolved = path.resolve(filePath);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

/** Registers a user-approved path (open/save dialog, OS argv, or recent file). */
export function grantPath(filePath: string): string {
  const resolved = path.resolve(filePath);
  granted.add(normalizeKey(resolved));
  return resolved;
}

export function isPathGranted(filePath: string): boolean {
  if (typeof filePath !== 'string' || filePath.trim() === '') return false;
  return granted.has(normalizeKey(filePath));
}
