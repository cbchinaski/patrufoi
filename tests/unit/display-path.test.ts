import { describe, expect, it } from 'vitest';
import { cleanDisplayPath } from '../../src/shared/display-path';

describe('cleanDisplayPath (T-042)', () => {
  it('P1 strips the long-path prefix from a local drive path', () => {
    expect(cleanDisplayPath('\\\\?\\C:\\Users\\ana\\Docs\\a.docx')).toBe(
      'C:\\Users\\…\\Docs\\a.docx',
    );
  });

  it('P2 masks the account name in a plain user profile path', () => {
    expect(cleanDisplayPath('C:\\Users\\ana\\Documents\\referat.docx')).toBe(
      'C:\\Users\\…\\Documents\\referat.docx',
    );
  });

  it('P3 leaves paths outside the user profile unchanged', () => {
    expect(cleanDisplayPath('D:\\Scoala\\referat.docx')).toBe('D:\\Scoala\\referat.docx');
  });

  it('P4 converts a UNC long path back to a plain UNC path', () => {
    expect(cleanDisplayPath('\\\\?\\UNC\\server\\share\\a.pdf')).toBe('\\\\server\\share\\a.pdf');
  });

  it('P5 masks the account name case-insensitively and keeps spaces in the name', () => {
    expect(cleanDisplayPath('c:\\users\\Ana Maria\\x.pdf')).toBe('c:\\users\\…\\x.pdf');
  });

  it('P6 masks the account name when the profile folder is the last segment', () => {
    expect(cleanDisplayPath('C:\\Users\\ana')).toBe('C:\\Users\\…');
  });

  it('P7 leaves a bare Users path unchanged', () => {
    expect(cleanDisplayPath('C:\\Users')).toBe('C:\\Users');
  });

  it('P8 does not mask folders that merely start with Users', () => {
    expect(cleanDisplayPath('C:\\UsersX\\ana\\a.pdf')).toBe('C:\\UsersX\\ana\\a.pdf');
  });

  it('P9 returns an empty string unchanged', () => {
    expect(cleanDisplayPath('')).toBe('');
  });

  it('P10 strips the long-path prefix on a non-system drive', () => {
    expect(cleanDisplayPath('\\\\?\\D:\\Scoala\\a.pdf')).toBe('D:\\Scoala\\a.pdf');
  });

  it('P11 leaves plain UNC paths unchanged', () => {
    expect(cleanDisplayPath('\\\\server\\share\\Users\\ana\\a.pdf')).toBe(
      '\\\\server\\share\\Users\\ana\\a.pdf',
    );
  });

  it('P12 never leaks the account name into the displayed path', () => {
    expect(cleanDisplayPath('C:\\Users\\ana\\Documents\\referat.docx')).not.toContain('ana');
  });
});
