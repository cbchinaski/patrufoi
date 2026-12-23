import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';

const state = {
  userData: '',
  documents: '',
  pictures: '',
};

vi.mock('electron', () => ({
  app: {
    getPath: (name: string) => {
      if (name === 'userData') return state.userData;
      if (name === 'documents') return state.documents;
      if (name === 'pictures') return state.pictures;
      return state.documents;
    },
  },
}));

describe('store lastFolders separation (V093.10 / F-012)', () => {
  let rootDir = '';
  let docsDirA = '';
  let imgDirB = '';
  let docsDirC = '';

  beforeAll(async () => {
    rootDir = await fs.mkdtemp(path.join(os.tmpdir(), 'patrufoi-folders-'));
    state.userData = path.join(rootDir, 'userData');
    state.documents = path.join(rootDir, 'Documents');
    state.pictures = path.join(rootDir, 'Pictures');
    docsDirA = path.join(rootDir, 'WorkDocs');
    imgDirB = path.join(rootDir, 'Photos');
    docsDirC = path.join(rootDir, 'OtherDocs');
    await Promise.all([
      fs.mkdir(state.userData, { recursive: true }),
      fs.mkdir(state.documents, { recursive: true }),
      fs.mkdir(state.pictures, { recursive: true }),
      fs.mkdir(docsDirA, { recursive: true }),
      fs.mkdir(imgDirB, { recursive: true }),
      fs.mkdir(docsDirC, { recursive: true }),
    ]);
  });

  afterAll(async () => {
    if (rootDir) {
      await fs.rm(rootDir, { recursive: true, force: true });
    }
  });

  it('keeps documents and images last folders independent', async () => {
    const { getLastFolder, rememberFolderFromFile } = await import('../../src/main/store');

    // Defaults on first run
    expect(await getLastFolder('documents')).toBe(state.documents);
    expect(await getLastFolder('images')).toBe(state.pictures);

    // Remember a documents folder
    await rememberFolderFromFile(path.join(docsDirA, 'referat.docx'), 'documents');
    expect(await getLastFolder('documents')).toBe(docsDirA);
    expect(await getLastFolder('images')).toBe(state.pictures);

    // Remember an images folder — must NOT overwrite documents folder
    await rememberFolderFromFile(path.join(imgDirB, 'harta.png'), 'images');
    expect(await getLastFolder('images')).toBe(imgDirB);
    expect(await getLastFolder('documents')).toBe(docsDirA);

    // Update documents folder — must NOT overwrite images folder
    await rememberFolderFromFile(path.join(docsDirC, 'buget.xlsx'), 'documents');
    expect(await getLastFolder('documents')).toBe(docsDirC);
    expect(await getLastFolder('images')).toBe(imgDirB);
  });
});
