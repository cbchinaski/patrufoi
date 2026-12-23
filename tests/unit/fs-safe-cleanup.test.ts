import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { cleanupStaleTempFiles } from '../../src/main/fs-safe';

const NOW = Date.parse('2026-12-20T10:00:00Z');
const MAX_AGE_MS = 60 * 60 * 1000;
const OLD = new Date(NOW - 2 * 60 * 60 * 1000);
const NEW = new Date(NOW - 5 * 60 * 1000);

async function exists(p: string): Promise<boolean> {
  return fs.access(p).then(
    () => true,
    () => false,
  );
}

describe('fs-safe: cleanupStaleTempFiles', () => {
  let dir = '';

  beforeEach(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-clean-'));
  });

  afterEach(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  async function writeFileWithMtime(
    target: string,
    mtime: Date,
  ): Promise<string> {
    await fs.writeFile(target, 'x');
    await fs.utimes(target, mtime, mtime);
    return target;
  }

  it('C1 removes stale .patrufoi.tmp files from the directory', async () => {
    const a = await writeFileWithMtime(
      path.join(dir, 'patrufoi-store.json.123.456.patrufoi.tmp'),
      OLD,
    );
    const b = await writeFileWithMtime(
      path.join(dir, 'autosave.json.9.9.patrufoi.tmp'),
      OLD,
    );

    await expect(cleanupStaleTempFiles(dir, MAX_AGE_MS, NOW)).resolves.toBe(2);
    await expect(exists(a)).resolves.toBe(false);
    await expect(exists(b)).resolves.toBe(false);
  });

  it('C2 keeps a recent .patrufoi.tmp file', async () => {
    const p = await writeFileWithMtime(
      path.join(dir, 'patrufoi-store.json.1.2.patrufoi.tmp'),
      NEW,
    );

    await expect(cleanupStaleTempFiles(dir, MAX_AGE_MS, NOW)).resolves.toBe(0);
    await expect(exists(p)).resolves.toBe(true);
  });

  it('C3 ignores files whose name does not end with .patrufoi.tmp', async () => {
    const a = await writeFileWithMtime(path.join(dir, 'patrufoi-store.json'), OLD);
    const b = await writeFileWithMtime(path.join(dir, 'nota.tmp'), OLD);
    const c = await writeFileWithMtime(path.join(dir, 'x.patrufoi.tmp.bak'), OLD);

    await expect(cleanupStaleTempFiles(dir, MAX_AGE_MS, NOW)).resolves.toBe(0);
    await expect(exists(a)).resolves.toBe(true);
    await expect(exists(b)).resolves.toBe(true);
    await expect(exists(c)).resolves.toBe(true);
  });

  it('C4 ignores directories named *.patrufoi.tmp', async () => {
    const d = path.join(dir, 'd.patrufoi.tmp');
    await fs.mkdir(d);
    await fs.utimes(d, OLD, OLD);

    await expect(cleanupStaleTempFiles(dir, MAX_AGE_MS, NOW)).resolves.toBe(0);
    await expect(exists(d)).resolves.toBe(true);
  });

  it('C5 does not recurse into subfolders', async () => {
    await fs.mkdir(path.join(dir, 'sub'));
    const p = await writeFileWithMtime(path.join(dir, 'sub', 'a.patrufoi.tmp'), OLD);

    await expect(cleanupStaleTempFiles(dir, MAX_AGE_MS, NOW)).resolves.toBe(0);
    await expect(exists(p)).resolves.toBe(true);
  });

  it('C6 resolves to 0 when the directory does not exist', async () => {
    await expect(
      cleanupStaleTempFiles(path.join(dir, 'nu-exista'), MAX_AGE_MS, NOW),
    ).resolves.toBe(0);
  });

  it('C7 keeps a file exactly at the age limit', async () => {
    const p = await writeFileWithMtime(
      path.join(dir, 'patrufoi-store.json.7.7.patrufoi.tmp'),
      new Date(NOW - 60 * 60 * 1000),
    );

    await expect(cleanupStaleTempFiles(dir, MAX_AGE_MS, NOW)).resolves.toBe(0);
    await expect(exists(p)).resolves.toBe(true);
  });

  it('C8 removes only the stale temp files in a mixed folder', async () => {
    await writeFileWithMtime(path.join(dir, 'patrufoi-store.json.1.1.patrufoi.tmp'), OLD);
    await writeFileWithMtime(path.join(dir, 'patrufoi-store.json.2.2.patrufoi.tmp'), OLD);
    await writeFileWithMtime(path.join(dir, 'autosave.json.3.3.patrufoi.tmp'), OLD);
    await writeFileWithMtime(path.join(dir, 'patrufoi-store.json.4.4.patrufoi.tmp'), NEW);
    await writeFileWithMtime(path.join(dir, 'patrufoi-store.json'), OLD);

    await expect(cleanupStaleTempFiles(dir, MAX_AGE_MS, NOW)).resolves.toBe(3);

    const rest = await fs.readdir(dir);
    expect(rest).toHaveLength(2);
    expect([...rest].sort()).toEqual([
      'patrufoi-store.json',
      'patrufoi-store.json.4.4.patrufoi.tmp',
    ]);
  });
});
