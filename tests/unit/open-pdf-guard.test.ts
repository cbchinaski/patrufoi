import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const mocks = vi.hoisted(() => ({
  recordRecentFile: vi.fn(async (_filePath: string, _kind: string) => []),
  rustPdfInfo: vi.fn(async (_filePath: string) => ({ pageCount: 1 })),
}));

vi.mock('electron', () => ({
  app: { getPath: () => 'C:/tmp', getAppPath: () => '.', isPackaged: false },
  BrowserWindow: class {},
  ipcMain: { handle() {} },
}));
vi.mock('../../src/main/store', () => ({
  recordRecentFile: mocks.recordRecentFile,
  getLastFolder: async () => undefined,
}));
vi.mock('../../src/main/rust-core', () => ({
  rustPdfInfo: mocks.rustPdfInfo,
  rustXlsxRead: async () => ({ title: 'x', sheets: [] }),
}));

import { openFileAtPath } from '../../src/main/ipc/shared';

const PLAIN_TEXT = 'Acesta nu este un PDF.';
const TRUNCATED_PDF = '%PDF-1.4\n' + 'x'.repeat(5000);
const COMPLETE_PDF = '%PDF-1.4\n1 0 obj\n<<>>\nendobj\ntrailer\n<<>>\n%%EOF\n';

type OpenedFile = { kind?: string; error?: string; pdfData?: Uint8Array };

describe('openFileAtPath: PDF guard before recording recent files (T-037)', () => {
  let dir = '';

  beforeEach(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pdfguard-'));
    mocks.recordRecentFile.mockClear();
    mocks.rustPdfInfo.mockClear();
  });

  afterEach(async () => {
    await fs.rm(dir, { recursive: true, force: true });
  });

  async function writeCase(fileName: string, content: string): Promise<string> {
    const filePath = path.join(dir, fileName);
    await fs.writeFile(filePath, content, 'utf8');
    return filePath;
  }

  it('G1: rejects a plain-text file renamed to .pdf and does not record it as recent', async () => {
    const filePath = await writeCase('text-simplu.pdf', PLAIN_TEXT);

    const r = (await openFileAtPath(filePath)) as OpenedFile;

    expect(r.error).toContain('nu este un PDF');
    expect(r.kind).not.toBe('pdf');
    expect(mocks.recordRecentFile).toHaveBeenCalledTimes(0);
  });

  it('G2: rejects a truncated PDF and does not record it as recent', async () => {
    const filePath = await writeCase('taiat.pdf', TRUNCATED_PDF);

    const r = (await openFileAtPath(filePath)) as OpenedFile;

    expect(r.error).toContain('pe jumătate');
    expect(mocks.recordRecentFile).toHaveBeenCalledTimes(0);
  });

  it('G3: opens a complete PDF, returns its bytes and records it as recent', async () => {
    const filePath = await writeCase('bun.pdf', COMPLETE_PDF);
    const { size } = await fs.stat(filePath);

    const r = (await openFileAtPath(filePath)) as OpenedFile;

    expect(r.kind).toBe('pdf');
    expect(r.error).toBeUndefined();
    expect(r.pdfData?.byteLength).toBe(size);
    expect(mocks.recordRecentFile).toHaveBeenCalledTimes(1);
    expect(mocks.recordRecentFile).toHaveBeenCalledWith(path.resolve(filePath), 'pdf');
  });

  it('G4: rejects a plain-text file with an uppercase .PDF extension', async () => {
    const filePath = await writeCase('fals.PDF', PLAIN_TEXT);

    const r = (await openFileAtPath(filePath)) as OpenedFile;

    expect(r.error).toContain('nu este un PDF');
    expect(mocks.recordRecentFile).toHaveBeenCalledTimes(0);
  });

  it('G5: keeps the rejection messages free of technical English fragments', async () => {
    const notPdfPath = await writeCase('text-simplu.pdf', PLAIN_TEXT);
    const truncatedPath = await writeCase('taiat.pdf', TRUNCATED_PDF);

    const notPdf = (await openFileAtPath(notPdfPath)) as OpenedFile;
    const truncated = (await openFileAtPath(truncatedPath)) as OpenedFile;

    for (const r of [notPdf, truncated]) {
      const message = r.error ?? '';
      expect(message).not.toContain('Invalid');
      expect(message).not.toContain('PDF structure');
      expect(message).not.toContain('file');
    }
  });
});
