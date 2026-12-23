import { describe, expect, it } from 'vitest';
import {
  ensureExtension,
  extractFirstHeading1,
  sanitizeFileName,
  suggestDocsFileName,
  suggestSheetFileName,
  suggestSlidesFileName,
} from '../../src/shared/file-names';

describe('file-names helpers (V09.8c)', () => {
  it('sanitizes illegal characters and enforces max 60 chars', () => {
    expect(sanitizeFileName('  Raport: 2026 / Q1 * <final>?  ')).toBe('Raport 2026 Q1 final');
    const longTitle = 'A'.repeat(80);
    expect(sanitizeFileName(longTitle).length).toBeLessThanOrEqual(60);
    expect(sanitizeFileName('...  ...')).toBe('');
  });

  it('suggests Writer filename from first H1 or falls back to Document fără titlu', () => {
    const docWithH1 = {
      type: 'doc',
      content: [
        { type: 'paragraph', content: [{ type: 'text', text: 'Intro' }] },
        {
          type: 'heading',
          attrs: { level: 1 },
          content: [{ type: 'text', text: 'Referat: Delta Dunării?' }],
        },
      ],
    };
    expect(extractFirstHeading1(docWithH1)).toBe('Referat Delta Dunării');
    expect(suggestDocsFileName(docWithH1, '.docx')).toBe('Referat Delta Dunării.docx');
    expect(suggestDocsFileName({ type: 'doc', content: [] }, '.docx')).toBe(
      'Document fără titlu.docx',
    );
  });

  it('suggests Sheets and Slides filenames from non-default titles', () => {
    expect(suggestSheetFileName('Buget vacanță.xlsx', '.xlsx')).toBe('Buget vacanță.xlsx');
    expect(suggestSheetFileName('Tabel fără titlu.xlsx', '.xlsx')).toBe('Tabel fără titlu.xlsx');
    expect(suggestSheetFileName('Buget vacanță', '.csv')).toBe('Buget vacanță.csv');
    expect(suggestSlidesFileName('Prezentare biologie', '.pptx')).toBe('Prezentare biologie.pptx');
    expect(suggestSlidesFileName('Prezentare fără titlu', '.pptx')).toBe(
      'Prezentare fără titlu.pptx',
    );
  });

  it('ensures clean extension without concatenating old and new names', () => {
    expect(ensureExtension('C:\\tmp\\buget', '.xlsx')).toBe('C:\\tmp\\buget.xlsx');
    expect(ensureExtension('C:\\tmp\\buget.txt', '.xlsx')).toBe('C:\\tmp\\buget.xlsx');
    expect(ensureExtension('C:\\tmp\\doc.md', '.docx', ['.docx', '.md', '.markdown'])).toBe(
      'C:\\tmp\\doc.md',
    );
    expect(ensureExtension('C:\\tmp\\v0.8', '.xlsx')).toBe('C:\\tmp\\v0.8.xlsx');
  });
});
