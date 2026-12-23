import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { SaveResult, SheetWorkbook } from '../../src/shared/types';

type Handler = (event: unknown, payload: unknown) => Promise<SaveResult>;
interface Box {
  message: string;
  detail: string;
  buttons: string[];
}

const state = vi.hoisted(() => ({
  userData: '',
  handlers: new Map<string, unknown>(),
  boxes: [] as { message: string; detail: string; buttons: string[] }[],
  answers: [] as number[],
  picks: [] as string[],
  patch: { status: 'patched' } as { status: string; reasons?: string[] },
  broken: {} as { brokenFormulas?: { sheet: string; cell: string }[]; brokenFormulaCount?: number },
  calls: [] as string[],
  written: [] as { workbook: unknown; path: string }[],
}));

vi.mock('electron', () => ({
  app: { getPath: () => state.userData, getAppPath: () => '.' },
  BrowserWindow: { fromWebContents: () => ({}), getAllWindows: () => [{}] },
  ipcMain: { handle: (name: string, fn: unknown) => state.handlers.set(name, fn) },
  dialog: {
    showMessageBox: async (_w: unknown, opts: Box) => {
      state.boxes.push(opts);
      return { response: state.answers.shift() ?? opts.buttons.length - 1 };
    },
    showSaveDialog: async () => {
      const filePath = state.picks.shift();
      return filePath ? { canceled: false, filePath } : { canceled: true };
    },
  },
}));

vi.mock('../../src/main/rust-core', async () => {
  const fsp = await import('node:fs/promises');
  return {
    rustXlsxPatch: async (_original: string, _wb: unknown, out: string) => {
      state.calls.push('patch');
      if (state.patch.status === 'patched') await fsp.writeFile(out, 'peticit');
      return state.patch.status === 'patched' ? { ...state.patch, ...state.broken } : state.patch;
    },
    rustXlsxWrite: async (workbook: unknown, out: string) => {
      state.calls.push('write');
      state.written.push({ workbook, path: out });
      await fsp.writeFile(out, 'refacut');
      return state.broken;
    },
    rustXlsxRead: async () => ({ title: 't', sheets: [] }),
    rustPdfInfo: async () => ({}),
  };
});

import { grantPath } from '../../src/main/granted-paths';
import { registerSheetsIpc } from '../../src/main/ipc/sheets';
import { pendingStoreWrites } from '../../src/main/store';
import { createOriginal, sha256Of } from '../../src/main/sheet-originals';

const workbook: SheetWorkbook = {
  title: 't',
  sheets: [
    {
      id: 'sheet-1',
      name: 'A',
      cells: { '0,0': { raw: '=SUM(1; 2)', saveRaw: '=SUM(1,2)', value: 3, valueChanged: true } },
    },
  ],
};

describe('sheets:save / sheets:save-as cu original', () => {
  let dir = '';
  let target = '';
  let originalId = '';
  let targetHash = '';

  const call = (channel: string, extra: Record<string, unknown> = {}) =>
    (state.handlers.get(channel) as Handler)(
      { sender: {} },
      { filePath: target, workbook, originalId, targetHash, ...extra },
    );
  const read = (p: string) => fs.readFile(p, 'utf8');

  beforeEach(async () => {
    dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-save-flow-'));
    state.userData = path.join(dir, 'userData');
    state.boxes = [];
    state.answers = [];
    state.picks = [];
    state.calls = [];
    state.written = [];
    state.broken = {};
    state.patch = { status: 'patched' };
    target = path.join(dir, 'carte.xlsx');
    await fs.writeFile(target, 'original');
    grantPath(target);
    ({ originalId, sha256: targetHash } = await createOriginal(target));
    registerSheetsIpc();
  });
  afterEach(async () => {
    // Recentele se scriu după ce salvarea s-a încheiat.
    await pendingStoreWrites();
    await fs.rm(dir, { recursive: true, force: true });
  });

  it('peticește fără nicio întrebare, păstrează originalul și dă hash-ul nou', async () => {
    const res = await call('sheets:save');
    expect(res).toMatchObject({ filePath: target, originalId, targetHash: sha256Of(Buffer.from('peticit')) });
    expect(state.boxes).toEqual([]);
    expect(state.calls).toEqual(['patch']);
    // A doua salvare, cu hash-ul primit, nu pare „schimbat de alt program”.
    await call('sheets:save', { targetHash: res.targetHash });
    expect(state.boxes).toEqual([]);
  });

  it('needs-rewrite: întreabă cu motivul; Anulează nu scrie nimic', async () => {
    state.patch = { status: 'needs-rewrite', reasons: ['structure'] };
    expect(await call('sheets:save')).toEqual({ canceled: true });
    expect(state.boxes[0].buttons).toEqual(['Salvează o copie…', 'Suprascrie', 'Anulează']);
    expect(state.boxes[0].detail).toContain('inserate sau șterse rânduri');
    expect(await read(target)).toBe('original');
    expect(state.calls).toEqual(['patch']);
  });

  it('needs-rewrite la un element care nu poate fi mutat: spune asta pe înțeles', async () => {
    state.patch = { status: 'needs-rewrite', reasons: ['structure', 'unsupported'] };
    await call('sheets:save');
    expect(state.boxes[0].detail).toContain(
      'fișierul are pe această foaie un element pe care PatruFoi nu îl poate muta sigur',
    );
    expect(state.boxes[0].detail).not.toContain('nu poate modifica fără să-l refacă');
  });

  it('needs-rewrite acceptat: rescrie cu `saveRaw` în `raw` și renunță la original', async () => {
    state.patch = { status: 'needs-rewrite', reasons: ['sheet-added', 'necunoscut'] };
    state.answers = [1];
    const res = await call('sheets:save');
    expect(res.originalId).toBeUndefined();
    expect(res.targetHash).toBe(sha256Of(Buffer.from('refacut')));
    const cell = (state.written[0].workbook as SheetWorkbook).sheets[0].cells['0,0'];
    // Motorul primește și formula tastată: dacă e greșită o scrie ca text; altfel folosește `saveRaw`.
    expect(cell).toEqual({ raw: '=SUM(1; 2)', saveRaw: '=SUM(1,2)', value: 3, valueChanged: true });
  });

  it('needs-rewrite, „Salvează o copie”: rescrierea merge la calea nouă', async () => {
    state.patch = { status: 'needs-rewrite', reasons: ['charts'] };
    const copy = path.join(dir, 'copie.xlsx');
    state.answers = [0];
    state.picks = [copy];
    const res = await call('sheets:save');
    expect(res.filePath).toBe(copy);
    expect(await read(copy)).toBe('refacut');
    expect(await read(target)).toBe('original');
  });

  it('schimbat de alt program: întreabă înainte; Suprascrie peticește, copia lasă ținta în pace', async () => {
    await fs.writeFile(target, 'altcineva');
    expect(await call('sheets:save')).toEqual({ canceled: true });
    expect(state.boxes[0].message).toBe('Fișierul a fost schimbat de alt program după ce l-ai deschis.');
    expect(state.calls).toEqual([]);
    expect(await read(target)).toBe('altcineva');

    const copy = path.join(dir, 'copie.xlsx');
    state.answers = [0];
    state.picks = [copy];
    expect((await call('sheets:save')).filePath).toBe(copy);
    expect(await read(copy)).toBe('peticit');
    expect(await read(target)).toBe('altcineva');

    state.answers = [1];
    expect((await call('sheets:save')).filePath).toBe(target);
    expect(await read(target)).toBe('peticit');
  });

  it('verificarea hash-ului merge și după renunțarea la original; ținta lipsă se scrie normal', async () => {
    await fs.writeFile(target, 'altcineva');
    await call('sheets:save', { originalId: undefined });
    expect(state.boxes).toHaveLength(1);
    await fs.rm(target);
    state.boxes = [];
    expect((await call('sheets:save', { originalId: undefined })).filePath).toBe(target);
    expect(state.boxes).toEqual([]);
    expect(state.calls).toEqual(['write']);
  });

  it('copia originalului pierdută: nu rescrie pe tăcute', async () => {
    await fs.rm(path.join(state.userData, 'originals', `${originalId}.xlsx`));
    expect(await call('sheets:save')).toEqual({ canceled: true });
    expect(state.boxes[0].detail).toContain('nu mai este disponibilă');
    expect(state.calls).toEqual([]);
  });

  it('Salvează ca: petic la calea nouă; needs-rewrite cere doar confirmare', async () => {
    const other = path.join(dir, 'alta.xlsx');
    state.picks = [other];
    const res = await call('sheets:save-as');
    expect(res).toMatchObject({ filePath: other, originalId });
    expect(state.calls).toEqual(['patch']);

    state.patch = { status: 'needs-rewrite', reasons: ['structure'] };
    const third = path.join(dir, 'a-treia.xlsx');
    state.picks = [third];
    state.answers = [1];
    expect(await call('sheets:save-as')).toEqual({ canceled: true });
    expect(state.boxes[0].buttons).toEqual(['Salvează refăcut', 'Anulează']);
    await expect(fs.stat(third)).rejects.toThrow();
  });

  it('Salvează ca fișier refăcut: nu peticește și renunță la original', async () => {
    const other = path.join(dir, 'refacut.xlsx');
    state.picks = [other];
    const res = await call('sheets:save-as', { rebuild: true });
    expect(res.originalId).toBeUndefined();
    expect(state.calls).toEqual(['write']);
  });

  it('CSV și documentele fără original se salvează ca înainte', async () => {
    const csv = path.join(dir, 'date.csv');
    state.picks = [csv];
    const exported = await call('sheets:save-as', { csvOnly: true });
    expect(exported).toEqual({ filePath: csv, fileName: 'date.csv' });
    const fresh = await call('sheets:save', { originalId: undefined, targetHash: undefined });
    expect(fresh).toEqual({ filePath: target, fileName: 'carte.xlsx' });
    expect(state.calls).toEqual(['write']);
  });
  it('formulele greșite ajung în rezultat, și la petic și la rescriere; lista goală nu apare', async () => {
    state.broken = { brokenFormulas: [], brokenFormulaCount: 0 };
    expect(await call('sheets:save')).not.toHaveProperty('brokenFormulas');

    state.broken = { brokenFormulas: [{ sheet: 'A', cell: 'B2' }], brokenFormulaCount: 1 };
    targetHash = sha256Of(Buffer.from('peticit'));
    expect(await call('sheets:save')).toMatchObject(state.broken);
    state.patch = { status: 'needs-rewrite', reasons: ['structure'] };
    state.answers = [1];
    expect(await call('sheets:save')).toMatchObject(state.broken);
  });

  it('o foaie necitită apare între pierderi în dialogul de rescriere', async () => {
    state.patch = { status: 'needs-rewrite', reasons: ['structure'] };
    const sheets = [...workbook.sheets, { id: 'sheet-2', name: 'Note', cells: {}, unreadable: true }];
    await call('sheets:save', { workbook: { ...workbook, sheets } });
    expect(state.boxes[0].detail).toContain('foaia «Note», care nu a putut fi citită');
  });
});
