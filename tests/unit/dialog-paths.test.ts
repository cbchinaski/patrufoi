import path from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  extractFolderFromFilePath,
  resolveDialogDefaultPath,
} from '../../src/shared/dialog-paths';

describe('dialog-paths (V09.9)', () => {
  it('uses fallback Documents folder on first run when no lastFolder exists', () => {
    const docs = path.join('C:', 'Users', 'Test', 'Documents');
    expect(resolveDialogDefaultPath({ fallbackFolder: docs })).toBe(docs);
    expect(
      resolveDialogDefaultPath({
        suggestedName: 'Referat.docx',
        fallbackFolder: docs,
      }),
    ).toBe(path.join(docs, 'Referat.docx'));
  });

  it('prefers lastFolder and strips any directory prefix from suggestedName', () => {
    const docs = path.join('C:', 'Users', 'Test', 'Documents');
    const last = path.join('D:', 'Scoala', 'Romana');
    expect(
      resolveDialogDefaultPath({
        suggestedName: path.join('C:', 'Other', 'Tema.pdf'),
        lastFolder: last,
        fallbackFolder: docs,
      }),
    ).toBe(path.join(last, 'Tema.pdf'));
  });

  it('extracts folder from a chosen file path', () => {
    const target = path.join('D:', 'Scoala', 'Romana', 'Tema.docx');
    expect(extractFolderFromFilePath(target)).toBe(path.join('D:', 'Scoala', 'Romana'));
    expect(extractFolderFromFilePath('   ')).toBeNull();
  });
});
