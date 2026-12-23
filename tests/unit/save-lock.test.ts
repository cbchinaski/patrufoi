import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock('electron', () => ({
  app: { getPath: () => 'C:/tmp', getAppPath: () => '.', isPackaged: false },
  BrowserWindow: class {},
  ipcMain: { handle() {} },
}));

import { copyFileAtomic, renameWithRetry, writeFileAtomic } from '../../src/main/fs-safe';
import { formatSaveError } from '../../src/main/ipc/shared';

const LOCKED_MSG = /deschis în alt program/;

// Un fișier ținut deschis împiedică redenumirea peste el doar pe Windows.
describe.runIf(process.platform === 'win32')('salvare peste un fișier ținut deschis', () => {
  let dir = '';
  let target = '';

  beforeEach(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-lock-'));
    target = path.join(dir, 'tinta.docx');
    await fs.writeFile(target, 'vechi');
  });
  afterEach(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  it('așteaptă un blocaj scurt și salvează (scriere și copiere)', async () => {
    const source = path.join(dir, 'sursa.pdf');
    await fs.writeFile(source, 'copiat');
    for (const [save, expected] of [
      [() => writeFileAtomic(target, 'nou'), 'nou'],
      [() => copyFileAtomic(source, target), 'copiat'],
    ] as const) {
      const held = await fs.open(target, 'r');
      const timer = setTimeout(() => void held.close(), 300);
      await save();
      clearTimeout(timer);
      expect(await fs.readFile(target, 'utf8')).toBe(expected);
    }
    expect((await fs.readdir(dir)).sort()).toEqual(['sursa.pdf', 'tinta.docx']);
  });

  it('la un blocaj lung dă eroare, păstrează originalul și nu lasă fișiere temporare', async () => {
    const held = await fs.open(target, 'r');
    try {
      const err = await writeFileAtomic(target, 'nou').catch((e: unknown) => e);
      expect(formatSaveError(err)).toMatch(LOCKED_MSG);
    } finally {
      await held.close();
    }
    expect(await fs.readFile(target, 'utf8')).toBe('vechi');
    expect(await fs.readdir(dir)).toEqual(['tinta.docx']);
  });
});

describe('renameWithRetry și formatSaveError', () => {
  it('nu reîncearcă erorile care nu sunt blocaje', async () => {
    const started = Date.now();
    await expect(
      renameWithRetry(path.join(os.tmpdir(), 'pf-nu-exista-a'), path.join(os.tmpdir(), 'pf-nu-exista-b'), [
        3000,
      ]),
    ).rejects.toMatchObject({ code: 'ENOENT' });
    expect(Date.now() - started).toBeLessThan(1500);
  });

  it('recunoaște blocajul raportat de componenta Rust și lasă restul mesajelor neschimbate', () => {
    for (const n of [5, 32, 33]) {
      expect(formatSaveError(new Error(`Nu am putut finaliza salvarea: x. (os error ${n})`))).toMatch(LOCKED_MSG);
    }
    expect(formatSaveError(new Error('Disc plin (os error 112)'))).toBe('Disc plin (os error 112)');
    expect(formatSaveError(null, 'Eroare la exportul PDF.')).toBe('Eroare la exportul PDF.');
  });
});
