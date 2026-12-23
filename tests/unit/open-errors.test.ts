import { describe, expect, it, vi } from 'vitest';

vi.mock('electron', () => ({
  app: { getPath: () => 'C:/tmp', getAppPath: () => '.', isPackaged: false },
  BrowserWindow: class {},
  ipcMain: { handle() {} },
}));

import { formatOpenError } from '../../src/main/ipc/shared';

function sysError(code: string, message = `${code}: operation failed, open 'C:\\x\\a.docx'`): Error {
  return Object.assign(new Error(message), { code });
}

const GENERIC_FALLBACK = 'Nu s-a putut deschide fișierul.';
const WINDOWS_PATH = 'C:\\x\\a.docx';

function expectNoTechnicalLeak(message: string, forbiddenFragments: string[]): void {
  const lowered = message.toLowerCase();
  for (const englishWord of ['file', 'error', 'zip']) {
    expect(lowered).not.toContain(englishWord);
  }
  for (const fragment of forbiddenFragments) {
    expect(message).not.toContain(fragment);
  }
}

describe('formatOpenError: Romanian messages when opening files (T-031, Q4, F-018)', () => {
  it('E1: maps ENOENT to a "file no longer exists" message without technical details', () => {
    const message = formatOpenError(sysError('ENOENT'));

    expect(message).toContain('nu mai există');
    expectNoTechnicalLeak(message, ['ENOENT', WINDOWS_PATH]);
  });

  it('E2: maps EBUSY to a "open in another program" message without technical details', () => {
    const message = formatOpenError(sysError('EBUSY'));

    expect(message).toContain('deschis în alt program');
    expectNoTechnicalLeak(message, ['EBUSY', WINDOWS_PATH]);
  });

  it('E3: maps EPERM to a "open in another program" message without technical details', () => {
    const message = formatOpenError(sysError('EPERM'));

    expect(message).toContain('deschis în alt program');
    expectNoTechnicalLeak(message, ['EPERM', WINDOWS_PATH]);
  });

  it('E4: maps EACCES to a "open in another program" message without technical details', () => {
    const message = formatOpenError(sysError('EACCES'));

    expect(message).toContain('deschis în alt program');
    expectNoTechnicalLeak(message, ['EACCES', WINDOWS_PATH]);
  });

  it('E5: maps a corrupted-zip error to a "damaged file" message without technical details', () => {
    const message = formatOpenError(
      new Error("Corrupted zip: can't find end of central directory"),
    );

    expect(message).toContain('deteriorat');
    expectNoTechnicalLeak(message, ['Corrupted zip', 'central directory']);
  });

  it('E6: maps an end-of-data zip error to a "damaged file" message without technical details', () => {
    const message = formatOpenError(
      new Error('End of data reached (data length = 0, asked index = 4). Corrupted zip ?'),
    );

    expect(message).toContain('deteriorat');
    expectNoTechnicalLeak(message, ['End of data reached', 'data length', 'asked index']);
  });

  it('E7: keeps an already localized Romanian message unchanged', () => {
    expect(formatOpenError(new Error('Foaia nu are date.'))).toBe('Foaia nu are date.');
  });

  it('E8: falls back to the generic message for a thrown string', () => {
    expect(formatOpenError('un text aruncat')).toBe(GENERIC_FALLBACK);
  });

  it('E9: falls back to the generic message for null', () => {
    expect(formatOpenError(null)).toBe(GENERIC_FALLBACK);
  });

  it('E10: falls back to the generic message for an Error with an empty message', () => {
    expect(formatOpenError(new Error(''))).toBe(GENERIC_FALLBACK);
  });
});
