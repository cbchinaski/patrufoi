import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterAll, beforeEach, describe, expect, it, vi } from 'vitest';

const state = { userData: '' };
vi.mock('electron', () => ({ app: { getPath: () => state.userData } }));

import {
  cleanupOriginals,
  createOriginal,
  findOriginal,
  hashIfExists,
  originalPathFor,
  originalRecord,
  sha256Of,
} from '../../src/main/sheet-originals';
import { readAutosave, writeAutosave } from '../../src/main/store';

const STALE = '11111111-2222-3333-4444-555555555555';
const KEPT = '66666666-7777-8888-9999-aaaaaaaaaaaa';

describe('copiile de la deschidere ale fișierelor .xlsx', () => {
  const roots: string[] = [];
  let root = '';
  const originals = () => path.join(state.userData, 'originals');

  beforeEach(async () => {
    root = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-originals-'));
    roots.push(root);
    state.userData = path.join(root, 'userData');
  });
  afterAll(async () => {
    await Promise.all(roots.map((r) => fs.rm(r, { recursive: true, force: true })));
  });

  it('copiază sursa, îi ține hash-ul și calea și nu moștenește „doar în citire”', async () => {
    const source = path.join(root, 'carte.xlsx');
    await fs.writeFile(source, 'continut');
    await fs.chmod(source, 0o444);
    const made = await createOriginal(source);
    expect(made.path).toBe(originalPathFor(made.originalId));
    expect(await fs.readFile(made.path, 'utf8')).toBe('continut');
    expect(made.sha256).toBe(sha256Of(Buffer.from('continut')));
    expect(originalRecord(made.originalId)).toEqual({ sha256: made.sha256, sourcePath: source });
    expect((await fs.stat(made.path)).mode & 0o200).not.toBe(0);
    expect(await findOriginal(made.originalId)).toBe(made.path);
    await fs.chmod(source, 0o644);
  });

  it('nu primește căi în loc de id și nu lasă nimic când copierea eșuează', async () => {
    for (const bad of ['..\\..\\secret', 'C:/x.xlsx', '', undefined, 42, `${KEPT}/../x`]) {
      expect(originalPathFor(bad)).toBeNull();
      expect(await findOriginal(bad)).toBeNull();
    }
    await expect(createOriginal(path.join(root, 'lipsa.xlsx'))).rejects.toThrow();
    expect(await fs.readdir(originals()).catch(() => [])).toEqual([]);
  });

  it('hash-ul unei ținte lipsă este null', async () => {
    expect(await hashIfExists(path.join(root, 'nimic.xlsx'))).toBeNull();
  });

  it('curăță doar copiile la care nu trimite nicio recuperare și nicio deschidere în curs', async () => {
    await fs.mkdir(originals(), { recursive: true });
    for (const id of [STALE, KEPT]) await fs.writeFile(originalPathFor(id)!, id);
    const source = path.join(root, 'deschis.xlsx');
    await fs.writeFile(source, 'acum');
    const open = await createOriginal(source);
    await writeAutosave({
      docId: 'f_1',
      kind: 'sheets',
      fileName: 'a.xlsx',
      data: '{}',
      originalId: KEPT,
      targetHash: 'ab'.repeat(32),
    });
    // Câmpurile intră în înregistrare și revin la recuperare.
    expect(await readAutosave('f_1')).toMatchObject({ originalId: KEPT, targetHash: 'ab'.repeat(32) });

    expect(await cleanupOriginals()).toBe(1);
    expect((await fs.readdir(originals())).sort()).toEqual(
      [`${KEPT}.xlsx`, `${open.originalId}.xlsx`].sort(),
    );
  });

  it('nu șterge nimic dacă folderul de recuperare nu se poate citi', async () => {
    await fs.mkdir(originals(), { recursive: true });
    await fs.writeFile(originalPathFor(STALE)!, 'x');
    await fs.writeFile(path.join(state.userData, 'autosave'), 'nu e folder');
    expect(await cleanupOriginals()).toBe(0);
    expect(await findOriginal(STALE)).not.toBeNull();
  });
});
