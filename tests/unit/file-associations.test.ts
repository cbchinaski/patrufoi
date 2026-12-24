import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { MODULE_DEFINITIONS } from '../../src/shared/modules-registry';

type Assoc = { ext: string; name: string; description: string; icon: string };

const root = path.resolve(__dirname, '../..');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const assocs: Assoc[] = pkg.build.fileAssociations;

/** Every extension declared by the application modules, taken from the registry. */
const moduleExtensions: string[] = Object.values(MODULE_DEFINITIONS).flatMap((def) => [
  ...def.ext,
]);

describe('installer file associations', () => {
  it('A1: every module extension has a file association, except .txt which stays with Notepad', () => {
    const missing = moduleExtensions.filter((ext) => !assocs.some((a) => a.ext === ext));
    expect(missing).toEqual(['txt']);
  });

  it('A2: association names are unique', () => {
    const names = assocs.map((a) => a.name);
    expect(new Set(names).size).toBe(names.length);
  });

  it('A3: association extensions are unique', () => {
    const exts = assocs.map((a) => a.ext);
    expect(new Set(exts).size).toBe(exts.length);
  });

  it('A4: every association icon exists on disk', () => {
    const missingIcons = assocs
      .filter((a) => !fs.existsSync(path.join(root, a.icon)))
      .map((a) => a.icon);
    expect(missingIcons).toEqual([]);
  });

  it('A5: every association name starts with PatruFoi. and has a non-empty description', () => {
    for (const a of assocs) {
      expect(a.name.startsWith('PatruFoi.')).toBe(true);
      expect(a.description.trim().length > 0).toBe(true);
    }
  });

  it('A6: the .pptx association points to the presentations icon', () => {
    const pptx = assocs.find((a) => a.ext === 'pptx');
    expect(pptx).toBeDefined();
    expect(pptx?.icon).toBe('build/modul-prezentari.ico');
  });

  it('A7: every module extension is mapped to its own module icon', () => {
    const extToIcon: Record<string, string> = {};
    for (const a of assocs) {
      if (moduleExtensions.includes(a.ext)) {
        extToIcon[a.ext] = a.icon;
      }
    }
    expect(extToIcon).toEqual({
      docx: 'build/modul-scriitor.ico',
      md: 'build/modul-scriitor.ico',
      markdown: 'build/modul-scriitor.ico',
      pdf: 'build/modul-pdf.ico',
      pptx: 'build/modul-prezentari.ico',
      xlsx: 'build/modul-tabel.ico',
      csv: 'build/modul-tabel.ico',
    });
  });

  it('A8 (V093.11): NSIS installer is localized to Romanian (ro_RO / 1048)', () => {
    expect(pkg.build.nsis.language).toBe('1048');
    expect(pkg.build.nsis.installerLanguages).toEqual(['ro_RO']);
    expect(pkg.build.nsis.displayLanguageSelector).toBe(false);
  });

  it('A9 (V093.11): installer.nsh registers RegisteredApplications and all file associations', () => {
    const nsh = fs.readFileSync(path.join(root, 'build', 'installer.nsh'), 'utf8');
    expect(nsh).toContain('!macro customInstall');
    expect(nsh).toContain('!macro customUnInstall');
    expect(nsh).toContain('Software\\RegisteredApplications');
    expect(nsh).toContain('Software\\PatruFoi\\Capabilities');
    for (const a of assocs) {
      expect(nsh).toContain(`".${a.ext}" "${a.name}"`);
    }
  });

  it('A10: .txt is offered under "Open with" without becoming the default', () => {
    const nsh = fs.readFileSync(path.join(root, 'build', 'installer.nsh'), 'utf8');
    expect(nsh).toContain('WriteRegNone SHELL_CONTEXT "Software\\Classes\\.txt\\OpenWithProgids" "PatruFoi.Text"');
    expect(nsh).not.toMatch(/WriteRegStr SHELL_CONTEXT "Software\\Classes\\\.txt" ""/);
  });
});
