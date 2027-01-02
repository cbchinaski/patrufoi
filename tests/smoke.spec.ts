import { test, expect, _electron as electron, type Locator } from '@playwright/test';
import type { ElectronApplication, Page } from '@playwright/test';
import { execFileSync, spawn } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import zlib from 'node:zlib';
import { Document, Packer, PageBreak, Paragraph, TextRun } from 'docx';
import JSZip from 'jszip';
import { sheetExtrasXlsx } from './fixtures/sheet-extras-fixture';
import { sheetHiddenXlsx } from './fixtures/sheet-hidden-fixture';

const PROJECT_ROOT = path.resolve(__dirname, '..');
process.env.PATRUFOI_SKIP_TUTORIAL = '1';
const FIXTURES_DIR = path.join(__dirname, 'fixtures');
const SAMPLE_DOCX = path.join(FIXTURES_DIR, 'sample-doc.docx');
const SAMPLE_PDF = path.join(FIXTURES_DIR, 'sample-doc.pdf');
const SAMPLE_FORM_PDF = path.join(FIXTURES_DIR, 'sample-form.pdf');

function sha256(filePath: string): string {
  return crypto.createHash('sha256').update(fs.readFileSync(filePath)).digest('hex');
}

async function launchApp(
  extraArgs: string[] = [],
  opts: { showTutorial?: boolean } = {},
): Promise<{
  app: ElectronApplication;
  page: Page;
  tmpDir: string;
}> {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-smoke-'));
  const userDataDir = path.join(tmpDir, 'user-data');
  const app = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`, ...extraArgs],
    cwd: PROJECT_ROOT,
    env: {
      ...process.env,
      PATRUFOI_SKIP_TUTORIAL: opts.showTutorial ? '0' : '1',
    },
  });
  const page = await app.firstWindow();
  await page.waitForLoadState('domcontentloaded');
  return { app, page, tmpDir };
}

async function mockSaveDialog(app: ElectronApplication, paths: string[]): Promise<void> {
  await app.evaluate(({ dialog }, filePaths) => {
    let idx = 0;
    dialog.showSaveDialog = (async () => {
      const next = filePaths[Math.min(idx, filePaths.length - 1)];
      idx += 1;
      return { canceled: false, filePath: next };
    }) as typeof dialog.showSaveDialog;
  }, paths);
}

async function closeApp(app: ElectronApplication, tmpDir: string): Promise<void> {
  try {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) {
          w.destroy();
        }
      })
      .catch(() => {});
    await app.close();
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
}

test('1. Home se încarcă cu branding PatruFoi, cardurile modulelor și zero descărcări din rețea', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await expect(page).toHaveTitle('PatruFoi');
    await expect(page.getByRole('heading', { name: 'PatruFoi', level: 1 })).toBeVisible();
    await expect(page.getByRole('button', { name: /Scriitor/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /PDF\s+Document \.pdf/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /Prezentări/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /Tabel/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /Deschide fișier/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /Deschide PDF/ })).toBeVisible();

    // D2+D8: no technical jargon on Home; all 4 modules are now active
    for (const forbidden of ['Faza 3', 'Faza 4', 'UniverJS', 'Canvas 2D', 'Rust']) {
      await expect(page.getByText(forbidden, { exact: false })).toHaveCount(0);
    }
    await expect(page.getByText('În curând')).toHaveCount(0);

    // Verify only bundled local dictionaries exist in profile (copied from resources/dictionaries, never downloaded)
    const dictDir = path.join(tmpDir, 'user-data', 'Dictionaries');
    const dicts = fs.existsSync(dictDir)
      ? fs.readdirSync(dictDir).filter((f) => f.endsWith('.bdic')).sort()
      : [];
    expect(dicts).toEqual(['en-GB-10-2.bdic', 'en-US-10-2.bdic', 'fr-FR-3-0.bdic', 'ro-RO-3-0.bdic']);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('2. Deschiderea .docx afișează separatoarele de pagină și stilul Title (P0-2, P1-5)', async () => {
  const { app, page, tmpDir } = await launchApp([SAMPLE_DOCX]);
  try {
    await expect(page.locator('.pf-doc-editor')).toBeVisible();
    await expect.poll(() =>
      app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]?.getTitle()),
    ).toBe('sample-doc.docx — PatruFoi Scriitor');
    await expect(page.locator('.pf-doc-editor h1')).toContainText('Referat de test PatruFoi');
    await expect(page.locator('.pf-doc-editor table')).toBeVisible();
    await expect(page.locator('.pf-doc-editor img[src^="data:image/"]')).toBeVisible();

    await expect
      .poll(async () => page.locator('.pf-page-break-widget').count(), { timeout: 12_000 })
      // Fixtura nu are font în fișier: ca în Word (Times New Roman 10) are 3 pagini.
      .toBeGreaterThanOrEqual(2);

    const widgets = await page.locator('.pf-page-break-widget').count();
    const footerText = (await page.locator('footer').innerText()) ?? '';
    const match = footerText.match(/(\d+)\s+pagin/i);
    expect(match).not.toBeNull();
    const reportedPages = Number(match![1]);
    expect(reportedPages).toBeGreaterThanOrEqual(3);
    expect(widgets).toBe(reportedPages - 1);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('3. PDF pornește, uneltele și cuprinsul merg, link extern blocat, originalul neatins la rotire (P0-1, P0-3, P0-4)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pdf-orig-'));
  const pdfCopy = path.join(workDir, 'sample-doc.pdf');
  fs.copyFileSync(SAMPLE_PDF, pdfCopy);
  const originalHash = sha256(pdfCopy);

  const { app, page, tmpDir } = await launchApp([pdfCopy]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(3);
    await expect(page.getByText('A apărut o eroare')).toHaveCount(0);

    // Wait for annotationEditorUIManager ready and press H
    const hlBtn = page.locator('button[title="Evidențiere (H)"]');
    await expect(hlBtn).toBeEnabled();
    await page.keyboard.press('h');
    await expect(page.getByText('A apărut o eroare')).toHaveCount(0);
    await page.keyboard.press('v');

    // Check bookmarks (Cuprins) tab
    await page.getByRole('button', { name: 'Cuprins', exact: true }).click();
    await expect(page.getByRole('button', { name: 'Capitolul 1' })).toBeVisible();
    await expect(page.getByRole('button', { name: 'Capitolul 2' })).toBeVisible();
    await page.locator('aside').getByRole('button', { name: 'Pagini', exact: true }).click();

    // Click external link -> stays on app://patrufoi/ and shows toast (P0-4)
    const extLink = page.locator('.annotationLayer a[href="https://example.com/patrufoi-smoke"]');
    await expect(extLink).toBeVisible();
    await extLink.click({ noWaitAfter: true });
    await expect(page.getByTestId('pf-toast')).toContainText('Link extern copiat în clipboard');
    expect(page.url().startsWith('app://patrufoi/')).toBe(true);

    // Rotate page via Pagini menu (D4) -> dirty indicator appears, title shows bullet, Undo enabled, original file hash UNCHANGED (P0-3, I6)
    const pagesMenuBtn = page.getByTestId('pf-pdf-pages-menu-btn');
    await expect(pagesMenuBtn).toBeEnabled();
    await pagesMenuBtn.click();
    await page.getByTestId('pf-pdf-pages-menu').getByRole('button', { name: 'Rotește la dreapta' }).click();
    await expect(page.getByText('● Nesalvat')).toBeVisible();
    await expect.poll(() =>
      app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]?.getTitle()),
    ).toBe('• sample-doc.pdf — PatruFoi PDF');
    await expect(page.locator('button[title*="Anulează ultima modificare"]')).toBeEnabled();
    expect(sha256(pdfCopy)).toBe(originalHash);

    // Undo -> returns to clean state, original still untouched
    await page.locator('button[title*="Anulează ultima modificare"]').click();
    await expect(page.getByText('● Nesalvat')).toHaveCount(0);
    expect(sha256(pdfCopy)).toBe(originalHash);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

function makeSolidPngDataUrl(width: number, height: number): string {
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Buffer): number => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type: string, data: Buffer): Buffer => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const typeBuf = Buffer.from(type, 'ascii');
    const crcBuf = Buffer.alloc(4);
    crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
    return Buffer.concat([len, typeBuf, data, crcBuf]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // RGB
  const rowSize = 1 + width * 3;
  const raw = Buffer.alloc(rowSize * height);
  for (let y = 0; y < height; y++) {
    const rowStart = y * rowSize;
    raw[rowStart] = 0;
    for (let x = 0; x < width; x++) {
      raw[rowStart + 1 + x * 3] = 53;
      raw[rowStart + 1 + x * 3 + 1] = 87;
      raw[rowStart + 1 + x * 3 + 2] = 212;
    }
  }
  const idat = zlib.deflateSync(raw);
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const png = Buffer.concat([sig, chunk('IHDR', ihdr), chunk('IDAT', idat), chunk('IEND', Buffer.alloc(0))]);
  return `data:image/png;base64,${png.toString('base64')}`;
}

test('4. Export .docx produce XML valid cu text escapat, tabel și listă (verificat cu jszip)', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'exported-smoke.docx');
  try {
    const pmDoc = {
      type: 'doc',
      content: [
        { type: 'heading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Test export XML' }] },
        {
          type: 'paragraph',
          content: [{ type: 'text', text: 'Formula R&D <test> cu caractere speciale.' }],
        },
        {
          type: 'table',
          content: [
            {
              type: 'tableRow',
              content: [
                { type: 'tableHeader', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Col 1' }] }] },
                { type: 'tableHeader', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Col 2' }] }] },
              ],
            },
            {
              type: 'tableRow',
              content: [
                { type: 'tableCell', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'A' }] }] },
                { type: 'tableCell', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'B' }] }] },
              ],
            },
          ],
        },
        {
          type: 'orderedList',
          content: [
            { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Primul punct' }] }] },
            { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Al doilea punct' }] }] },
          ],
        },
      ],
    };

    await mockSaveDialog(app, [outDocx]);
    const saveRes = await page.evaluate(
      async ({ doc }) => {
        return window.patrufoi.saveDocx({
          doc,
          headerText: 'Antet Test',
          footerText: 'Subsol Test',
          showPageNumbers: true,
        });
      },
      { doc: pmDoc },
    );

    expect(saveRes.error).toBeUndefined();
    expect(fs.existsSync(outDocx)).toBe(true);

    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const docXml = await zip.file('word/document.xml')?.async('string');
    expect(docXml).toBeTruthy();
    expect(docXml!).toContain('Test export XML');
    expect(docXml!).toContain('R&amp;D &lt;test&gt;');
    expect(docXml!).toContain('<w:tbl>');
    expect(docXml!).toContain('w:numId');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('4b. Export .docx din JSON ProseMirror: ilvl=1, numId distincte, gridSpan=2, aspect imagine (P1-4)', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'exported-p1-4.docx');
  try {
    const rectPng = makeSolidPngDataUrl(200, 100); // natural aspect ratio = 0.5
    const pmDoc = {
      type: 'doc',
      content: [
        {
          type: 'paragraph',
          attrs: { lineHeight: '1.5' },
          content: [
            {
              type: 'text',
              text: 'R&D <test>',
              marks: [
                { type: 'bold' },
                { type: 'highlight', attrs: { color: '#BBF7D0' } },
                { type: 'textStyle', attrs: { fontSize: '14pt', color: '#1E293B', fontFamily: 'Georgia, serif' } },
              ],
            },
          ],
        },
        { type: 'pageBreak' },
        {
          type: 'orderedList',
          attrs: { start: 1 },
          content: [
            {
              type: 'listItem',
              content: [
                { type: 'paragraph', content: [{ type: 'text', text: 'Element 1' }] },
                {
                  type: 'orderedList',
                  content: [
                    { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Sub-element 1.a' }] }] },
                  ],
                },
              ],
            },
          ],
        },
        { type: 'paragraph', content: [{ type: 'text', text: 'Paragraf separator' }] },
        {
          type: 'orderedList',
          attrs: { start: 1 },
          content: [
            { type: 'listItem', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'A doua listă' }] }] },
          ],
        },
        {
          type: 'table',
          content: [
            {
              type: 'tableRow',
              content: [
                {
                  type: 'tableHeader',
                  attrs: { colspan: 2, rowspan: 1 },
                  content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Antet îmbinat' }] }],
                },
              ],
            },
            {
              type: 'tableRow',
              content: [
                { type: 'tableCell', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Stânga' }] }] },
                { type: 'tableCell', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Dreapta' }] }] },
              ],
            },
          ],
        },
        {
          type: 'paragraph',
          content: [
            {
              type: 'image',
              attrs: { src: rectPng, width: '50%', naturalWidth: 200, naturalHeight: 100 },
            },
          ],
        },
        {
          type: 'paragraph',
          content: [
            {
              type: 'image',
              attrs: { src: rectPng, width: '300px', naturalWidth: 200, naturalHeight: 100 },
            },
          ],
        },
      ],
    };

    await mockSaveDialog(app, [outDocx]);
    const saveRes = await page.evaluate(
      async ({ doc }) => {
        return window.patrufoi.saveDocx({
          doc,
          pageSize: 'A4',
          orientation: 'portrait',
          margins: 'normal',
        });
      },
      { doc: pmDoc },
    );

    expect(saveRes.error).toBeUndefined();
    expect(fs.existsSync(outDocx)).toBe(true);

    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const docXml = await zip.file('word/document.xml')?.async('string');
    expect(docXml).toBeTruthy();

    // 1. Nested list level 1
    expect(docXml!).toMatch(/<w:ilvl\s+w:val="1"/);

    // 2. Two distinct w:numId values for the two separate ordered lists
    const numIds = new Set([...docXml!.matchAll(/<w:numId\s+w:val="(\d+)"/g)].map((m) => m[1]));
    expect(numIds.size).toBeGreaterThanOrEqual(2);

    // 3. Merged table header spanning 2 columns
    expect(docXml!).toMatch(/<w:gridSpan\s+w:val="2"/);

    // 4. Escaped text, custom highlight shading, font size (14pt=28), line spacing (1.5=360), pageBreak
    expect(docXml!).toContain('R&amp;D &lt;test&gt;');
    expect(docXml!).toContain('BBF7D0');
    expect(docXml!).toMatch(/<w:sz\s+w:val="28"/);
    expect(docXml!).toMatch(/w:line="360"/);
    expect(docXml!).toMatch(/<w:br\s+w:type="page"/);

    // 5. Both images preserve natural aspect ratio 100/200 = 0.5 within +-1%
    const extents = [...docXml!.matchAll(/<wp:extent\s+cx="(\d+)"\s+cy="(\d+)"/g)];
    expect(extents.length).toBe(2);
    for (const [, cxStr, cyStr] of extents) {
      const cx = Number(cxStr);
      const cy = Number(cyStr);
      expect(cx).toBeGreaterThan(0);
      expect(cy / cx).toBeCloseTo(0.5, 2);
      expect(Math.abs(cy / cx - 0.5) / 0.5).toBeLessThanOrEqual(0.01);
    }
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('5. Formular PDF (AcroForm): completare câmp text + checkbox, salvare și persistență la redeschidere (S1)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-form-'));
  const formCopy = path.join(workDir, 'sample-form.pdf');
  fs.copyFileSync(SAMPLE_FORM_PDF, formCopy);

  // First session: fill form fields and save via Ctrl+S (pdf:commit)
  const first = await launchApp([formCopy]);
  try {
    const textInput = first.page.locator('.annotationLayer input[type="text"], .annotationLayer textarea').first();
    const checkInput = first.page.locator('.annotationLayer input[type="checkbox"]').first();
    await expect(textInput).toBeVisible();
    await expect(checkInput).toBeVisible();

    await textInput.fill('Ion Popescu');
    await checkInput.check();
    // Blur text field so pdf.js commits value to annotationStorage
    await textInput.blur();

    await expect(first.page.getByText('Nesalvat')).toBeVisible();
    const saveBtn = first.page.locator('button[title^="Salvează"]');
    await expect(saveBtn).toBeEnabled();
    await saveBtn.click();

    await expect(first.page.locator('footer')).toContainText('Salvat la');
    await expect(first.page.getByText('Nesalvat')).toHaveCount(0);
  } finally {
    await closeApp(first.app, first.tmpDir);
  }

  // Second session: reopen saved PDF and verify persisted field values
  const second = await launchApp([formCopy]);
  try {
    const textInput = second.page.locator('.annotationLayer input[type="text"], .annotationLayer textarea').first();
    const checkInput = second.page.locator('.annotationLayer input[type="checkbox"]').first();
    await expect(textInput).toBeVisible();
    await expect(checkInput).toBeVisible();

    await expect(textInput).toHaveValue('Ion Popescu');
    await expect(checkInput).toBeChecked();
  } finally {
    await closeApp(second.app, second.tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('6. Căutare și înlocuire ProseMirror: găsește R&D, navighează, scrie literal $1, 1 Undo la Înlocuiește tot (P1-7)', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();
    await page.keyboard.type('Departament R&D prima linie');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Proiect R&D a doua linie');

    await page.keyboard.press('Control+f');
    const findBar = page.getByTestId('pf-word-find-bar');
    await expect(findBar).toBeVisible();

    const searchInput = findBar.locator('input[placeholder="Caută text…"]');
    await searchInput.fill('R&D');

    await expect(page.getByTestId('pf-search-counter')).toHaveText('1 din 2');
    await expect(page.locator('.pf-search-hit')).toHaveCount(2);
    await expect(page.locator('.pf-search-hit.is-current')).toHaveCount(1);

    // Navigate to next match via Enter
    await searchInput.press('Enter');
    await expect(page.getByTestId('pf-search-counter')).toHaveText('2 din 2');

    // Replace all with literal "$1" and undo in a single Ctrl+Z
    const replaceInput = findBar.locator('input[placeholder="Înlocuiește cu…"]');
    await replaceInput.fill('$1');
    await findBar.getByRole('button', { name: 'Înlocuiește tot' }).click();

    await expect(editor).toContainText('Departament $1 prima linie');
    await expect(editor).toContainText('Proiect $1 a doua linie');
    await expect(page.getByTestId('pf-search-counter')).toHaveText('0 rezultate');

    // Close find bar and press single Ctrl+Z -> both replacements revert together
    await searchInput.press('Escape');
    await expect(findBar).toHaveCount(0);
    await page.keyboard.press('Control+z');
    await expect(editor).toContainText('Departament R&D prima linie');
    await expect(editor).toContainText('Proiect R&D a doua linie');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('7. Auto-save cu recuperare pe Home după închidere bruscă (P1-8)', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-recovery-'));
  const userDataDir = path.join(sharedDir, 'user-data');

  // Session 1: type text, wait for local auto-save, then terminate abruptly (crash simulation)
  const app1 = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page1 = await app1.firstWindow();
    await page1.waitForLoadState('domcontentloaded');
    await page1.getByRole('button', { name: /Scriitor/ }).click();
    const editor1 = page1.locator('.pf-doc-editor');
    await expect(editor1).toBeVisible();
    await editor1.click();
    await page1.keyboard.type('Referat important înainte de pană de curent');
    await expect(page1.locator('footer')).toContainText('Auto-salvat local la', { timeout: 15_000 });
  } finally {
    await app1
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app1.close();
  }

  // Session 2: relaunch -> Home displays "Documente recuperate" -> "Restaurează" brings text back
  const app2 = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page2 = await app2.firstWindow();
    await page2.waitForLoadState('domcontentloaded');
    const recoveredSection = page2.getByTestId('pf-recovered-docs');
    await expect(recoveredSection).toBeVisible();
    await expect(recoveredSection).toContainText('Documente recuperate');

    await recoveredSection.getByRole('button', { name: 'Restaurează' }).click();
    const editor2 = page2.locator('.pf-doc-editor');
    await expect(editor2).toBeVisible();
    await expect(editor2).toContainText('Referat important înainte de pană de curent');
    await expect(page2.locator('footer')).toContainText('Document recuperat');
  } finally {
    await closeApp(app2, sharedDir);
  }
});

test('8. Store atomic: salvează backup pentru JSON corupt și suportă 50 scrieri concurente fără corupere (P1-9)', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-store-'));
  const userDataDir = path.join(sharedDir, 'user-data');
  fs.mkdirSync(userDataDir, { recursive: true });
  fs.writeFileSync(path.join(userDataDir, 'patrufoi-store.json'), '{invalid-json!!!', 'utf-8');

  const app = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    await expect(page.getByRole('heading', { name: 'PatruFoi', level: 1 })).toBeVisible();

    // Corrupt file should have been renamed to patrufoi-store.corrupt-*.json
    const filesAfterStart = fs.readdirSync(userDataDir);
    expect(filesAfterStart.some((f) => /^patrufoi-store\.corrupt-\d+\.json$/.test(f))).toBe(true);

    // 50 concurrent saveDocx calls -> recordRecentFile runs 50 times in parallel without corrupting store
    const outDir = path.join(sharedDir, 'docs');
    fs.mkdirSync(outDir, { recursive: true });
    const mockPaths = Array.from({ length: 50 }, (_, i) =>
      path.join(outDir, `doc-${String(i + 1).padStart(2, '0')}.docx`),
    );
    await mockSaveDialog(app, mockPaths);
    await page.evaluate(async () => {
      const tasks = Array.from({ length: 50 }, (_, i) =>
        window.patrufoi.saveDocx({
          doc: {
            type: 'doc',
            content: [{ type: 'paragraph', content: [{ type: 'text', text: `Doc ${i + 1}` }] }],
          },
        }),
      );
      await Promise.all(tasks);
    });

    const recent = await page.evaluate(() => window.patrufoi.getRecentFiles());
    expect(recent.length).toBe(20);
    const uniquePaths = new Set(recent.map((r) => r.path.toLowerCase()));
    expect(uniquePaths.size).toBe(20);

    // Verify JSON on disk is valid and complete
    const diskStore = JSON.parse(
      fs.readFileSync(path.join(userDataDir, 'patrufoi-store.json'), 'utf-8'),
    );
    expect(Array.isArray(diskStore.recentFiles)).toBe(true);
    expect(diskStore.recentFiles.length).toBe(20);
  } finally {
    await closeApp(app, sharedDir);
  }
});

test('9. Salvare .docx atomică: fișier read-only întoarce mesaj clar și originalul rămâne identic (I3)', async () => {
  const { app, page, tmpDir } = await launchApp();
  const lockedDocx = path.join(tmpDir, 'blocat.docx');
  try {
    await mockSaveDialog(app, [lockedDocx]);
    const initialRes = await page.evaluate(async () => {
      return window.patrufoi.saveDocx({
        doc: {
          type: 'doc',
          content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Versiune inițială' }] }],
        },
      });
    });
    expect(initialRes.error).toBeUndefined();
    const originalHash = sha256(lockedDocx);
    fs.chmodSync(lockedDocx, 0o444);

    const res = await page.evaluate(async (targetPath) => {
      return window.patrufoi.saveDocx({
        filePath: targetPath,
        doc: {
          type: 'doc',
          content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Modificare nouă' }] }],
        },
      });
    }, lockedDocx);

    expect(res.error).toContain('Fișierul e deschis în alt program');
    expect(res.error).toContain('Salvează ca');
    expect(sha256(lockedDocx)).toBe(originalHash);
    expect(fs.existsSync(`${lockedDocx}.patrufoi.tmp`)).toBe(false);
  } finally {
    try {
      fs.chmodSync(lockedDocx, 0o666);
    } catch {
      // Ignore if file was not created
    }
    await closeApp(app, tmpDir);
  }
});

test('10. Export PDF păstrează antet, subsol, numere de pagină, Ascunde pe pag. 1 și marginea de 2,54 cm (K1, Q3)', async () => {
  const { app, page, tmpDir } = await launchApp();
  const pdfWithNumbers = path.join(tmpDir, 'export-k1-normal.pdf');
  const pdfHideFirst = path.join(tmpDir, 'export-k1-hide-first.pdf');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();
    await page.keyboard.type('Continut pagina unu');
    await page.keyboard.press('Control+Enter');
    await page.keyboard.type('Continut pagina doi');

    // Open Header & Footer bar and configure footer + "Pagina 1 din N"
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.getByRole('button', { name: 'Antet și subsol' }).click();
    await page.locator('input[placeholder*="Text subsol"]').fill('Clasa a VII-a');
    await page.locator('select[title="Format număr pagină"]').selectOption('page-n-of-total');

    // Export PDF #1 (all pages numbered)
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, pdfWithNumbers);
    await page.locator('button[title="Exportă PDF"]').click();
    await expect.poll(() => fs.existsSync(pdfWithNumbers), { timeout: 30_000 }).toBe(true);

    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const readPdfPages = async (fp: string) => {
      const doc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(fp)) }).promise;
      const pages: Array<{ text: string; items: Array<{ str: string; x: number }> }> = [];
      for (let i = 1; i <= doc.numPages; i++) {
        const pg = await doc.getPage(i);
        const tc = await pg.getTextContent();
        const items = (tc.items as Array<{ str?: string; transform?: number[] }>)
          .filter((it) => it.str && it.str.trim())
          .map((it) => ({ str: it.str!, x: it.transform ? it.transform[4] : 0 }));
        pages.push({ text: items.map((it) => it.str).join(' '), items });
      }
      await doc.destroy();
      return pages;
    };

    const pages1 = await readPdfPages(pdfWithNumbers);
    expect(pages1.length).toBe(2);
    expect(pages1[0].text).toContain('Clasa a VII-a');
    expect(pages1[0].text).toContain('Pagina 1 din 2');
    expect(pages1[1].text).toContain('Clasa a VII-a');
    expect(pages1[1].text).toContain('Pagina 2 din 2');

    // Left margin of body text must be 72 +- 3 pt (2.54 cm)
    const bodyItem = pages1[0].items.find((it) => it.str.includes('Continut pagina unu'));
    expect(bodyItem).toBeDefined();
    expect(bodyItem!.x).toBeGreaterThanOrEqual(69);
    expect(bodyItem!.x).toBeLessThanOrEqual(75);

    // Enable "Ascunde pe pag. 1" and export PDF #2
    await page.getByLabel('Ascunde pe pag. 1').check();
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, pdfHideFirst);
    await page.locator('button[title="Exportă PDF"]').click();
    await expect.poll(() => fs.existsSync(pdfHideFirst), { timeout: 30_000 }).toBe(true);

    const pages2 = await readPdfPages(pdfHideFirst);
    expect(pages2.length).toBe(2);
    expect(pages2[0].text).not.toContain('Pagina 1');
    expect(pages2[0].text).not.toContain('Clasa a VII-a');
    expect(pages2[1].text).toContain('Clasa a VII-a');
    expect(pages2[1].text).toContain('Pagina 2 din 2');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('11. Zero rețea dovedit (--log-net-log) și ortografie RO funcțională offline (K2, Q1)', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-netlog-'));
  const userDataDir = path.join(tmpDir, 'user-data');
  const netLogPath = path.join(tmpDir, 'net.json');

  const app = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`, `--log-net-log=${netLogPath}`],
    cwd: PROJECT_ROOT,
  });

  try {
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(page.locator('footer')).toContainText('Ortografie: RO');
    await expect(page.locator('footer')).not.toContainText('EN-UK');

    await editor.click();
    await page.keyboard.type('frumosa scoala Inca ');
    await page.waitForTimeout(800);

    // Check Romanian spellchecker via webContents context-menu params without showing native popup
    const querySpellAt = async (x: number, y: number) => {
      const promise = app.evaluate(({ BrowserWindow }) => {
        return new Promise<{ word: string; suggestions: string[] }>((resolve) => {
          const win = BrowserWindow.getAllWindows()[0];
          win.webContents.removeAllListeners('context-menu');
          win.webContents.once('context-menu', (ev, params) => {
            ev.preventDefault();
            resolve({
              word: params.misspelledWord ?? '',
              suggestions: params.dictionarySuggestions ?? [],
            });
          });
        });
      });
      await page.mouse.click(x, y, { button: 'right' });
      return promise;
    };

    const getWordCenter = async (target: string) => {
      return page.evaluate((word) => {
        const p = document.querySelector('.pf-doc-editor p');
        const textNode = p?.firstChild;
        if (!textNode || textNode.nodeType !== Node.TEXT_NODE) return null;
        const idx = (textNode.textContent ?? '').indexOf(word);
        if (idx < 0) return null;
        const range = document.createRange();
        range.setStart(textNode, idx);
        range.setEnd(textNode, idx + word.length);
        const rect = range.getBoundingClientRect();
        return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
      }, target);
    };

    const pos1 = await getWordCenter('frumosa');
    expect(pos1).not.toBeNull();
    const spell1 = await querySpellAt(pos1!.x, pos1!.y);
    expect(spell1.word).toBe('frumosa');
    expect(spell1.suggestions).toContain('frumos');

    const pos2 = await getWordCenter('scoala');
    expect(pos2).not.toBeNull();
    const spell2 = await querySpellAt(pos2!.x, pos2!.y);
    expect(spell2.word).toBe('scoala');
    expect(spell2.suggestions.some((s) => /școal/i.test(s))).toBe(true);

    // I5: "Inca" must be flagged as misspelled in RO-only mode (was previously hidden by EN/FR)
    const pos3 = await getWordCenter('Inca');
    expect(pos3).not.toBeNull();
    const spell3 = await querySpellAt(pos3!.x, pos3!.y);
    expect(spell3.word).toBe('Inca');

    // Offline EN-US spellcheck check (using bundled en-US-10-2.bdic, zero network)
    await page.evaluate(() => window.patrufoi.setSpellLanguages(['en-US']));
    await expect(page.locator('footer')).toContainText('Ortografie: EN-US');
    await editor.click();
    await page.keyboard.press('End');
    await page.keyboard.type('beautifull ');
    await page.waitForTimeout(800);
    const posEn = await getWordCenter('beautifull');
    expect(posEn).not.toBeNull();
    const spellEn = await querySpellAt(posEn!.x, posEn!.y);
    expect(spellEn.word).toBe('beautifull');
    expect(spellEn.suggestions).toContain('beautiful');

    // Open a PDF too so both engines are exercised under net-log
    await page.evaluate((pdfPath) => window.patrufoi.openFilePath(pdfPath), SAMPLE_PDF);
    await page.waitForTimeout(1000);
  } finally {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app.close();
  }

  try {
    expect(fs.existsSync(netLogPath)).toBe(true);
    const raw = fs.readFileSync(netLogPath, 'utf-8');
    // Match any http:// or https:// URL recorded in Chromium's net-log
    const urls = raw.match(/https?:\/\/[^"\\\s]+/g) ?? [];
    const externalUrls = urls.filter((u) => {
      try {
        const host = new URL(u).hostname;
        return host !== '127.0.0.1' && host !== 'localhost';
      } catch {
        return true;
      }
    });
    expect(externalUrls).toEqual([]);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

function makeSinglePagePdf(label: string): Buffer {
  const stream = `BT /F1 18 Tf 72 720 Td (${label}) Tj ET`;
  const objects = [
    '1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n',
    '2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n',
    '3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>\nendobj\n',
    '4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n',
    `5 0 obj\n<< /Length ${Buffer.byteLength(stream, 'ascii')} >>\nstream\n${stream}\nendstream\nendobj\n`,
  ];
  let body = '%PDF-1.4\n';
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(body, 'ascii'));
    body += obj;
  }
  const xrefPos = Buffer.byteLength(body, 'ascii');
  body += `xref\n0 ${objects.length + 1}\n`;
  body += '0000000000 65535 f \n';
  for (let i = 1; i <= objects.length; i++) {
    body += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  body += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return Buffer.from(body, 'ascii');
}

test('12. Combinare PDF (I9): întreabă de modificări nesalvate, alege ordinea C, A, B și produce paginile C, A, B', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-merge-i9-'));
  const pdfA = path.join(workDir, 'A.pdf');
  const pdfB = path.join(workDir, 'B.pdf');
  const pdfC = path.join(workDir, 'C.pdf');
  const outPdf = path.join(workDir, 'combinat-CAB.pdf');

  fs.writeFileSync(pdfA, makeSinglePagePdf('PAGE_A'));
  fs.writeFileSync(pdfB, makeSinglePagePdf('PAGE_B'));
  fs.writeFileSync(pdfC, makeSinglePagePdf('PAGE_C'));
  const initialHashA = sha256(pdfA);

  const { app, page, tmpDir } = await launchApp([pdfA]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(1);

    // Make A.pdf dirty by rotating page 1 via Pagini menu (D4)
    const pagesMenuBtn = page.getByTestId('pf-pdf-pages-menu-btn');
    await expect(pagesMenuBtn).toBeEnabled();
    await pagesMenuBtn.click();
    await page.getByTestId('pf-pdf-pages-menu').getByRole('button', { name: 'Rotește la dreapta' }).click();
    await expect(page.getByText('● Nesalvat')).toBeVisible();
    expect(sha256(pdfA)).toBe(initialHashA);

    // Mock Electron dialogs: save dirty original (response: 0), pick [B, C], save to outPdf
    await app.evaluate(
      ({ dialog }, cfg) => {
        (globalThis as Record<string, unknown>).__pfLastUnsavedMsg = '';
        dialog.showMessageBox = (async (_winOrOpts: unknown, maybeOpts?: unknown) => {
          const opts = (maybeOpts ?? _winOrOpts) as { message?: string };
          (globalThis as Record<string, unknown>).__pfLastUnsavedMsg = opts?.message ?? '';
          return { response: 0, checkboxChecked: false };
        }) as typeof dialog.showMessageBox;
        dialog.showOpenDialog = (async () => ({
          canceled: false,
          filePaths: cfg.extraFiles,
        })) as typeof dialog.showOpenDialog;
        dialog.showSaveDialog = (async () => ({
          canceled: false,
          filePath: cfg.outPdf,
        })) as typeof dialog.showSaveDialog;
      },
      { extraFiles: [pdfB, pdfC], outPdf },
    );

    // Open Merge dialog via Pagini menu -> prompts to save A.pdf first, saves it, then shows dialog with A.pdf
    await pagesMenuBtn.click();
    await page.getByTestId('pf-pdf-pages-menu').getByRole('button', { name: 'Combină PDF-uri…' }).click();
    const mergeDialog = page.getByRole('dialog', { name: 'Combină PDF-uri' });
    await expect(mergeDialog).toBeVisible();

    const promptMsg = await app.evaluate(
      () => (globalThis as Record<string, unknown>).__pfLastUnsavedMsg as string,
    );
    expect(promptMsg).toContain('înainte de combinare');
    expect(sha256(pdfA)).not.toBe(initialHashA);

    // Initial list has only A.pdf
    await expect(mergeDialog.getByTestId('pdf-merge-item')).toHaveCount(1);
    await expect(mergeDialog.getByTestId('pdf-merge-item').nth(0)).toContainText('A.pdf');

    // Add B.pdf and C.pdf
    await mergeDialog.getByRole('button', { name: 'Adaugă PDF…' }).click();
    await expect(mergeDialog.getByTestId('pdf-merge-item')).toHaveCount(3);

    // Move C.pdf up twice -> C.pdf, A.pdf, B.pdf
    await mergeDialog.getByRole('button', { name: 'Mută C.pdf mai sus' }).click();
    await mergeDialog.getByRole('button', { name: 'Mută C.pdf mai sus' }).click();
    await expect(mergeDialog.getByTestId('pdf-merge-item').nth(0)).toContainText('C.pdf');
    await expect(mergeDialog.getByTestId('pdf-merge-item').nth(1)).toContainText('A.pdf');
    await expect(mergeDialog.getByTestId('pdf-merge-item').nth(2)).toContainText('B.pdf');

    // Confirm merge
    await mergeDialog.getByRole('button', { name: 'Combină și salvează…' }).click();
    await expect(mergeDialog).toHaveCount(0);
    await expect(page.locator('.pdfViewer .page')).toHaveCount(3);
    expect(fs.existsSync(outPdf)).toBe(true);

    // Verify exact page order C, A, B using native Rust core
    const rustExe = path.join(
      PROJECT_ROOT,
      'native',
      'patrufoi-core',
      'dist',
      'x64',
      'patrufoi-core.exe',
    );
    const extracted = JSON.parse(
      execFileSync(rustExe, ['pdf', 'extract-text', outPdf], { encoding: 'utf-8' }),
    ) as { page_count: number; pages: { page: number; text: string }[] };

    expect(extracted.page_count).toBe(3);
    expect(extracted.pages[0].text).toContain('PAGE_C');
    expect(extracted.pages[1].text).toContain('PAGE_A');
    expect(extracted.pages[2].text).toContain('PAGE_B');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('13. Scriitor D3: iconiță modul, simboluri speciale, comutator numere pagină, Tipărește ≥1280px și stare bară de jos', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'test-d3.docx');
  try {
    await page.setViewportSize({ width: 1320, height: 820 });
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    // 1. Iconița modul-scriitor de 20 px în bara de titlu
    const modIcon = page.locator('img[title="PatruFoi Scriitor"]');
    await expect(modIcon).toBeVisible();
    const box = await modIcon.boundingBox();
    expect(box).not.toBeNull();
    expect(Math.round(box!.width)).toBe(20);
    expect(Math.round(box!.height)).toBe(20);

    // 2. Textul "Tipărește" vizibil lângă iconiță la >= 1280 px
    const printBtn = page.locator('button[title="Tipărește (Ctrl+P)"]');
    await expect(printBtn).toContainText('Tipărește');
    await expect(printBtn.locator('span', { hasText: 'Tipărește' })).toBeVisible();

    // 2b. Tooltip rapid la hover peste un buton din ribbon
    await page.locator('button[title="Aldin (Ctrl+B)"]').hover();
    await expect(page.getByTestId('pf-instant-tooltip')).toHaveText('Aldin (Ctrl+B)');

    // 3. Bara de jos: fără "Pregătit", afișează "Nesalvat"
    const footer = page.locator('footer');
    await expect(footer).not.toContainText('Pregătit');
    await expect(footer).toContainText('Nesalvat');

    // 4. Fila Inserare: Simbol ▾ (15 simboluri) + inserare π și ≠
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.getByRole('button', { name: /Simbol/ }).click();
    const symbolMenu = page.getByTestId('pf-symbol-menu');
    await expect(symbolMenu).toBeVisible();
    await expect(symbolMenu.locator('button')).toHaveCount(15);
    await symbolMenu.getByRole('button', { name: 'π', exact: true }).click();
    await expect(symbolMenu).toHaveCount(0);
    await expect(editor).toContainText('π');

    // 5. Comutator cu bifă "Numere de pagină" (text fix, aria-checked comută)
    const pageNumSwitch = page.getByRole('switch', { name: 'Numere de pagină' });
    await expect(pageNumSwitch).toBeVisible();
    await expect(pageNumSwitch).toHaveAttribute('aria-checked', 'true');
    await pageNumSwitch.click();
    await expect(pageNumSwitch).toHaveAttribute('aria-checked', 'false');
    await expect(pageNumSwitch).toHaveText('Numere de pagină');

    // 6. După salvare -> bara de jos afișează "Salvat la HH:MM"
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outDocx);
    await page.locator('button[title="Salvează (Ctrl+S)"]').click();
    await expect(footer).toContainText(/Salvat la \d{2}:\d{2}/);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('14. PDF D4: meniuri Pagini și Exportă, fără Combină/MD în bară, bară de jos curată și filă laterală discretă', async () => {
  const { app, page, tmpDir } = await launchApp([SAMPLE_PDF]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(3);

    // 1. "Combină" și "MD" nu apar ca butoane directe în bara de sus
    const header = page.locator('header');
    await expect(header.getByRole('button', { name: 'Combină', exact: true })).toHaveCount(0);
    await expect(header.getByRole('button', { name: 'MD', exact: true })).toHaveCount(0);

    // 2. Meniurile Pagini ▾ și Exportă ▾ sunt vizibile și conțin acțiunile așteptate
    await page.getByTestId('pf-pdf-pages-menu-btn').click();
    const pagesMenu = page.getByTestId('pf-pdf-pages-menu');
    await expect(pagesMenu).toBeVisible();
    await expect(pagesMenu.getByRole('button', { name: 'Rotește la dreapta' })).toBeVisible();
    await expect(pagesMenu.getByRole('button', { name: 'Combină PDF-uri…' })).toBeVisible();

    await page.getByTestId('pf-pdf-export-menu-btn').click();
    const exportMenu = page.getByTestId('pf-pdf-export-menu');
    await expect(exportMenu).toBeVisible();
    await expect(exportMenu.getByRole('button', { name: 'Exportă text (.md)' })).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(exportMenu).toHaveCount(0);

    // 3. Bara de jos: "Pagina 1 din 3 · X KB", fără Rust / patrufoi-core / Gata
    const footer = page.locator('footer');
    await expect(footer).toContainText(/Pagina 1 din 3\s*·\s*\d+\s*(KB|MB)/);
    await expect(footer).not.toContainText('Rust');
    await expect(footer).not.toContainText('patrufoi-core');
    await expect(footer).not.toContainText('Gata');

    // 4. Panoul lateral: fila activă are fundal discret (bg-accent/12 text-accent), nu bloc plin (bg-accent text-white)
    const pagesTab = page.locator('aside').getByRole('button', { name: 'Pagini', exact: true });
    await expect(pagesTab).toHaveAttribute('aria-pressed', 'true');
    const cls = (await pagesTab.getAttribute('class')) ?? '';
    expect(cls).toContain('bg-accent/12');
    expect(cls).toContain('text-accent');
    expect(cls).not.toContain('text-white');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('15. Scriitor F3: bara de diacritice (ă â î ș ț + Shift majuscule) și scurtături Alt+A/Q/I/S/T', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    const bar = page.getByTestId('pf-diacritics-bar');
    await expect(bar).toBeVisible();
    await expect(bar.locator('button')).toHaveCount(5);

    // Click lowercase diacritics (with comma-below ș/ț)
    await editor.click();
    await bar.getByRole('button', { name: 'ă', exact: true }).click();
    await bar.getByRole('button', { name: 'ș', exact: true }).click();
    await bar.getByRole('button', { name: 'ț', exact: true }).click();
    await expect(editor).toContainText('ășț');

    // Holding Shift switches labels to uppercase and inserts uppercase
    await page.keyboard.down('Shift');
    await expect(bar.getByRole('button', { name: 'Ă', exact: true })).toBeVisible();
    await expect(bar.getByRole('button', { name: 'Ș', exact: true })).toBeVisible();
    await bar.getByRole('button', { name: 'Ț', exact: true }).click();
    await page.keyboard.up('Shift');
    await expect(editor).toContainText('ășțȚ');

    // Keyboard shortcuts Alt+A, Alt+Q, Alt+I, Alt+S, Alt+T and Alt+Shift+A
    await editor.click();
    await page.keyboard.press('Space');
    await page.keyboard.press('Alt+KeyA');
    await page.keyboard.press('Alt+KeyQ');
    await page.keyboard.press('Alt+KeyI');
    await page.keyboard.press('Alt+KeyS');
    await page.keyboard.press('Alt+KeyT');
    await page.keyboard.press('Alt+Shift+KeyA');
    await expect(editor).toContainText('ășțȚ ăâîșțĂ');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('16. Scriitor F4: repară sedilele (Ş/ş/Ţ/ţ → Ș/ș/Ț/ț) la import, lipire și prin butonul Repară diacriticele', async () => {
  const { app, page, tmpDir } = await launchApp();
  const cedillaDocx = path.join(tmpDir, 'sedile-f4.docx');
  try {
    // 1. Creează un .docx cu diacritice cu sedilă și reimportă-l -> trebuie convertite la virgulă
    await mockSaveDialog(app, [cedillaDocx]);
    const saveRes = await page.evaluate(async () => {
      return window.patrufoi.saveDocx({
        doc: {
          type: 'doc',
          content: [
            {
              type: 'paragraph',
              content: [{ type: 'text', text: '\u015Ecoală, \u0163ară, ma\u015Fină, \u0162el' }],
            },
          ],
        },
      });
    });
    expect(saveRes.error).toBeUndefined();

    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showOpenDialog = (async () => ({
        canceled: false,
        filePaths: [targetPath],
      })) as typeof dialog.showOpenDialog;
    }, cedillaDocx);
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor).toContainText('Școală, țară, mașină, Țel');
    const importedText = (await editor.innerText()) ?? '';
    expect(importedText).not.toMatch(/[\u015E\u015F\u0162\u0163]/);

    // 2. Lipire (paste) cu text ce conține sedile -> transformPastedText le repară automat
    await editor.click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await page.evaluate(() => {
      const target = document.querySelector('.pf-doc-editor');
      if (!target) return;
      const dt = new DataTransfer();
      dt.setData('text/plain', 'Lec\u0163ii de \u015Ftiin\u0163e');
      target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    });
    await expect(editor).toContainText('Lecții de științe');

    // 3. Butonul "Repară diacriticele" repară sedile existente în document și raportează în bara de jos
    await page.keyboard.press('Enter');
    await page.keyboard.insertText('\u015Eir \u0163intă');
    await expect(editor).toContainText('\u015Eir \u0163intă');
    await page.getByRole('button', { name: 'Repară diacriticele' }).click();
    await expect(editor).toContainText('Șir țintă');
    const finalText = (await editor.innerText()) ?? '';
    expect(finalText).not.toMatch(/[\u015E\u015F\u0162\u0163]/);
    await expect(page.locator('footer')).toContainText('Reparate 2 diacritice');

    // Al doilea click -> toate diacriticele sunt deja corecte
    await page.getByRole('button', { name: 'Repară diacriticele' }).click();
    await expect(page.locator('footer')).toContainText('Toate diacriticele sunt deja corecte');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('17. Scriitor F5: Tabel ▾ cu grilă 8×10 inserează dimensiunea aleasă (4×5)', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.getByTestId('pf-table-picker-btn').click();
    const picker = page.getByTestId('pf-table-picker');
    await expect(picker).toBeVisible();
    await expect(picker.locator('button')).toHaveCount(80);

    const cell4x5 = picker.getByRole('button', { name: 'Tabel 4×5', exact: true });
    await cell4x5.hover();
    await expect(page.getByTestId('pf-table-picker-label')).toHaveText('Tabel 4 × 5');
    await cell4x5.click();

    await expect(picker).toHaveCount(0);
    await expect(editor.locator('table tr')).toHaveCount(4);
    await expect(editor.locator('table tr').first().locator('th, td')).toHaveCount(5);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('18. Scriitor F11: toast cu butonul „Arată în folder” după Salvare și Export PDF', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'tema-f11.docx');
  const outPdf = path.join(tmpDir, 'tema-f11.pdf');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();
    await page.keyboard.type('Tema pentru școală');

    // Mock shell.showItemInFolder to record calls without opening Explorer
    await app.evaluate(({ shell }) => {
      (globalThis as Record<string, unknown>).__pfShownPaths = [] as string[];
      shell.showItemInFolder = ((fullPath: string) => {
        ((globalThis as Record<string, unknown>).__pfShownPaths as string[]).push(fullPath);
      }) as typeof shell.showItemInFolder;
    });

    // 1. Save .docx -> toast with "Arată în folder"
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outDocx);
    await page.locator('button[title="Salvează (Ctrl+S)"]').click();
    const toast = page.getByTestId('pf-toast');
    await expect(toast).toBeVisible();
    await expect(toast).toContainText('tema-f11.docx');
    await toast.getByRole('button', { name: 'Arată în folder' }).click();
    await expect(toast).toHaveCount(0);

    // 2. Export PDF -> toast with "Arată în folder"
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPdf);
    await page.locator('button[title="Exportă PDF"]').click();
    await expect(toast).toBeVisible();
    await expect(toast).toContainText('tema-f11.pdf');
    await toast.getByRole('button', { name: 'Arată în folder' }).click();

    const shown = await app.evaluate(
      () => (globalThis as Record<string, unknown>).__pfShownPaths as string[],
    );
    expect(shown).toEqual([path.normalize(outDocx), path.normalize(outPdf)]);
  } finally {
    await closeApp(app, tmpDir);
  }
});

function makeMultiPagePdf(pageCount: number): Buffer {
  // Objects: 1=Catalog, 2=Pages, 3=Font, then per page i (0..N-1): pageObj = 4 + 2*i, streamObj = 5 + 2*i
  const kidsRefs: string[] = [];
  const pageObjects: string[] = [];
  for (let i = 0; i < pageCount; i++) {
    const pageId = 4 + i * 2;
    const streamId = 5 + i * 2;
    kidsRefs.push(`${pageId} 0 R`);
    const stream = `BT /F1 14 Tf 72 740 Td (Pagina ${i + 1} din ${pageCount} - test tiparire PatruFoi) Tj ET`;
    pageObjects.push(
      `${pageId} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >> /Contents ${streamId} 0 R >>\nendobj\n`,
    );
    pageObjects.push(
      `${streamId} 0 obj\n<< /Length ${Buffer.byteLength(stream, 'ascii')} >>\nstream\n${stream}\nendstream\nendobj\n`,
    );
  }
  const objects = [
    '1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n',
    `2 0 obj\n<< /Type /Pages /Kids [${kidsRefs.join(' ')}] /Count ${pageCount} >>\nendobj\n`,
    '3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n',
    ...pageObjects,
  ];
  let body = '%PDF-1.4\n';
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(body, 'ascii'));
    body += obj;
  }
  const xrefPos = Buffer.byteLength(body, 'ascii');
  body += `xref\n0 ${objects.length + 1}\n`;
  body += '0000000000 65535 f \n';
  for (let i = 1; i <= objects.length; i++) {
    body += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  body += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return Buffer.from(body, 'ascii');
}

test('19. PDF F12: tipărire pe 50 de pagini (buton + Ctrl+P), fereastră ascunsă distrusă și memorie în buget', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-print-f12-'));
  const bigPdf = path.join(workDir, 'test-50-pagini.pdf');
  fs.writeFileSync(bigPdf, makeMultiPagePdf(50));

  const { app, page, tmpDir } = await launchApp([bigPdf]);
  try {
    await expect(page.locator('footer')).toContainText('Pagina 1 din 50');

    // Intercept webContents.print on newly created hidden BrowserWindows (avoid native OS dialog)
    await app.evaluate(({ app: electronApp }) => {
      const state = {
        printCalls: 0,
        lastUrl: '',
        peakWorkingSetMB: 0,
      };
      (globalThis as Record<string, unknown>).__pfPrintState = state;

      electronApp.on('browser-window-created', (_ev, win) => {
        const wc = win.webContents;
        wc.print = ((_opts: unknown, cb?: (success: boolean, reason: string) => void) => {
          state.printCalls += 1;
          state.lastUrl = wc.getURL();
          const totalKB = electronApp
            .getAppMetrics()
            .reduce((acc, m) => acc + (m.memory?.workingSetSize ?? 0), 0);
          state.peakWorkingSetMB = Math.round(totalKB / 1024);
          cb?.(true, '');
        }) as typeof wc.print;
      });
    });

    // 1. Trigger via toolbar button
    const printBtn = page.locator('button[title="Tipărește (Ctrl+P)"]');
    await expect(printBtn).toBeEnabled();
    await printBtn.click();
    await expect(page.locator('footer')).toContainText('Trimis la imprimantă', { timeout: 30_000 });

    // 2. Trigger via Ctrl+P
    await page.keyboard.press('Control+p');
    await expect.poll(async () => {
      return app.evaluate(
        () => ((globalThis as Record<string, unknown>).__pfPrintState as { printCalls: number }).printCalls,
      );
    }).toBe(2);

    const report = await app.evaluate(({ BrowserWindow }) => {
      const s = (globalThis as Record<string, unknown>).__pfPrintState as {
        printCalls: number;
        lastUrl: string;
        peakWorkingSetMB: number;
      };
      return {
        ...s,
        openWindows: BrowserWindow.getAllWindows().length,
      };
    });

    expect(report.printCalls).toBe(2);
    expect(report.lastUrl).toMatch(/^file:\/\/\/.*\.pdf$/i);
    expect(report.openWindows).toBe(1); // hidden print window destroyed cleanly
    expect(report.peakWorkingSetMB).toBeLessThan(900);
    console.log(`[F12 50-page PDF print] peak workingSet = ${report.peakWorkingSetMB} MB`);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('20. PDF F14: selecție multiplă Shift pe miniaturi și extragere paginile 2–4 ca PDF nou', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-extract-f14-'));
  const srcPdf = path.join(workDir, 'cinci-pagini.pdf');
  const outPdf = path.join(workDir, 'extras-2-4.pdf');
  fs.writeFileSync(srcPdf, makeMultiPagePdf(5));

  const { app, page, tmpDir } = await launchApp([srcPdf]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(5);

    // Click Pagina 2, then Shift+Click Pagina 4 -> 3 pagini selectate (2, 3, 4)
    await page.getByTestId('pf-pdf-thumb-2').locator('button').first().click();
    await page.getByTestId('pf-pdf-thumb-4').locator('button').first().click({ modifiers: ['Shift'] });

    const selBar = page.getByTestId('pf-pdf-selection-bar');
    await expect(selBar).toBeVisible();
    await expect(selBar).toContainText('3 pagini selectate');
    await expect(page.getByTestId('pf-pdf-thumb-2')).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('pf-pdf-thumb-3')).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('pf-pdf-thumb-4')).toHaveAttribute('data-selected', 'true');
    await expect(page.getByTestId('pf-pdf-thumb-1')).toHaveAttribute('data-selected', 'false');

    // Mock save dialog and extract via Pagini menu
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPdf);

    await page.getByTestId('pf-pdf-pages-menu-btn').click();
    await page
      .getByTestId('pf-pdf-pages-menu')
      .getByRole('button', { name: /Extrage paginile selectate \(3\)/ })
      .click();

    await expect(page.locator('footer')).toContainText('Extrase 3 pagini', { timeout: 30_000 });
    expect(fs.existsSync(outPdf)).toBe(true);

    // Original PDF in viewer stays intact at 5 pages
    await expect(page.locator('.pdfViewer .page')).toHaveCount(5);

    // Verify extracted PDF has exactly pages 2, 3, 4
    const rustExe = path.join(
      PROJECT_ROOT,
      'native',
      'patrufoi-core',
      'dist',
      'x64',
      'patrufoi-core.exe',
    );
    const extracted = JSON.parse(
      execFileSync(rustExe, ['pdf', 'extract-text', outPdf], { encoding: 'utf-8' }),
    ) as { page_count: number; pages: { page: number; text: string }[] };

    expect(extracted.page_count).toBe(3);
    expect(extracted.pages[0].text).toContain('Pagina 2 din 5');
    expect(extracted.pages[1].text).toContain('Pagina 3 din 5');
    expect(extracted.pages[2].text).toContain('Pagina 4 din 5');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('21. PDF F15: Rotește la stânga (−90°) și Rotește toate (+90°) din meniul Pagini', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-rot-f15-'));
  const pdfCopy = path.join(workDir, 'trei-pagini.pdf');
  fs.writeFileSync(pdfCopy, makeMultiPagePdf(3));

  const { app, page, tmpDir } = await launchApp([pdfCopy]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(3);

    // 1. Rotește pagina 1 la stânga (−90° -> 270°)
    const pagesMenuBtn = page.getByTestId('pf-pdf-pages-menu-btn');
    await pagesMenuBtn.click();
    await page.getByTestId('pf-pdf-pages-menu').getByRole('button', { name: 'Rotește la stânga' }).click();
    await expect(page.locator('footer')).toContainText('Pagina 1 rotită cu −90°');

    // 2. Rotește toate paginile la dreapta (+90° -> pag 1: 0°, pag 2: 90°, pag 3: 90°)
    await pagesMenuBtn.click();
    await page.getByTestId('pf-pdf-pages-menu').getByRole('button', { name: 'Rotește toate' }).click();
    await expect(page.locator('footer')).toContainText('Toate paginile rotite cu 90°');

    // 3. Salvează și verifică rotațiile reale cu pdfjs-dist
    await page.locator('button[title^="Salvează"]').click();
    await expect(page.locator('footer')).toContainText('Salvat la');

    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const doc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(pdfCopy)) }).promise;
    const rotations: number[] = [];
    for (let i = 1; i <= doc.numPages; i++) {
      const pg = await doc.getPage(i);
      rotations.push(pg.rotate);
    }
    await doc.destroy();
    expect(rotations).toEqual([0, 90, 90]);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('22. PDF F18: Exportă ▾ → Text în Scriitor deschide textul pe pagini într-un document nou', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-text-f18-'));
  const srcPdf = path.join(workDir, 'fisa-istorie.pdf');
  fs.writeFileSync(srcPdf, makeMultiPagePdf(2));

  const { app, page, tmpDir } = await launchApp([srcPdf]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(2);

    await page.getByTestId('pf-pdf-export-menu-btn').click();
    const exportMenu = page.getByTestId('pf-pdf-export-menu');
    await expect(exportMenu.getByRole('button', { name: 'Text în Scriitor' })).toBeVisible();
    await exportMenu.getByRole('button', { name: 'Text în Scriitor' }).click();

    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor.locator('h1')).toContainText('fisa-istorie');
    await expect(editor).toContainText('Pagina 1');
    await expect(editor).toContainText('Pagina 1 din 2 - test tiparire PatruFoi');
    await expect(editor).toContainText('Pagina 2');
    await expect(editor).toContainText('Pagina 2 din 2 - test tiparire PatruFoi');
    await expect.poll(() =>
      app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]?.getTitle()),
    ).toBe('• fisa-istorie.docx — PatruFoi Scriitor');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('23. Setări F19: modal de pe Home, mărime interfață 115% (zoomFactor), temă, auto-save și persistență la repornire', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-settings-f19-'));
  const userDataDir = path.join(sharedDir, 'user-data');

  const app1 = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page1 = await app1.firstWindow();
    await page1.waitForLoadState('domcontentloaded');

    await page1.getByRole('button', { name: 'Setări' }).click();
    const modal = page1.getByTestId('pf-settings-modal');
    await expect(modal).toBeVisible();

    // Change UI scale to 115%, theme to dark, auto-save off
    await modal.getByRole('button', { name: /115%/ }).click();
    await modal.getByRole('button', { name: 'Întunecat' }).click();
    await modal.getByLabel('Salvare automată locală').uncheck();

    await expect.poll(() =>
      app1.evaluate(({ BrowserWindow }) =>
        Number(BrowserWindow.getAllWindows()[0]?.webContents.getZoomFactor().toFixed(2)),
      ),
    ).toBe(1.15);
    await expect(page1.locator('html')).toHaveAttribute('data-theme', 'dark');

    await modal.getByRole('button', { name: 'Închide', exact: true }).click();
    await expect(modal).toHaveCount(0);
  } finally {
    await app1
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app1.close();
  }

  // Relaunch with same userDataDir -> verify settings persisted and zoomFactor restored
  const app2 = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page2 = await app2.firstWindow();
    await page2.waitForLoadState('domcontentloaded');

    await expect(page2.locator('html')).toHaveAttribute('data-theme', 'dark');
    await expect.poll(() =>
      app2.evaluate(({ BrowserWindow }) =>
        Number(BrowserWindow.getAllWindows()[0]?.webContents.getZoomFactor().toFixed(2)),
      ),
    ).toBe(1.15);

    await page2.getByRole('button', { name: 'Setări' }).click();
    const modal2 = page2.getByTestId('pf-settings-modal');
    await expect(modal2.getByLabel('Salvare automată locală')).not.toBeChecked();
  } finally {
    await closeApp(app2, sharedDir);
  }
});

test('24. Ajutor offline F20: 10 întrebări, scurtături și deschidere cu tasta F1 din orice modul', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    // 1. Deschide de pe Home cu butonul Ajutor
    await page.getByRole('button', { name: 'Ajutor', exact: true }).click();
    const modal = page.getByTestId('pf-help-modal');
    await expect(modal).toBeVisible();
    await expect(modal.locator('details')).toHaveCount(10);
    await expect(modal).toContainText('Cum pun numere de pagină');
    await expect(modal).toContainText('Cum trimit tema profesorului');
    await expect(modal).toContainText('Alt + A / Q / I / S / T');

    // Închide cu Escape
    await page.keyboard.press('Escape');
    await expect(modal).toHaveCount(0);

    // 2. Deschide din butonul Ajutor din ribbon-ul Scriitor și închide cu F1
    await page.getByRole('button', { name: /Scriitor/ }).click();
    await expect(page.locator('.pf-doc-editor')).toBeVisible();
    await page.getByRole('button', { name: 'Ajutor', exact: true }).click();
    await expect(modal).toBeVisible();
    await page.keyboard.press('F1');
    await expect(modal).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('25. Despre + licențe + versiune fără rețea (F21, F22)', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    const pkg = JSON.parse(
      fs.readFileSync(path.join(PROJECT_ROOT, 'package.json'), 'utf-8'),
    ) as { version: string };

    await page.getByRole('button', { name: 'Despre', exact: true }).click();
    const modal = page.getByTestId('pf-about-modal');
    await expect(modal).toBeVisible();
    await expect(page.getByTestId('pf-about-version')).toHaveText(`v${pkg.version}`);
    await expect(modal).toContainText('atât elevilor, cât și adulților');
    await expect(modal).toContainText('fără internet, fără cont');
    await expect(modal).toContainText('PatruFoi Scriitor');
    await expect(modal).toContainText('PatruFoi PDF');
    await expect(modal).toContainText('PatruFoi Prezentări');
    await expect(modal).toContainText('PatruFoi Tabel');
    await expect(modal).not.toContainText('în curând');
    await expect(modal).toContainText('github.com/cbchinaski/patrufoi');

    // Copy GitHub link without any network call
    await modal.getByRole('button', { name: /Copiază linkul GitHub/ }).click();
    const clip = await app.evaluate(({ clipboard }) => clipboard.readText());
    expect(clip).toBe('https://github.com/cbchinaski/patrufoi');

    // Third-party licenses list
    await modal.locator('summary', { hasText: 'Licențe componente terțe' }).click();
    await expect(modal).toContainText('Electron');
    await expect(modal).toContainText('PDF.js');
    await expect(modal).toContainText('rospell');

    await modal.getByRole('button', { name: 'Închide', exact: true }).click();
    await expect(modal).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('26. Scriitor: redimensionarea unei imagini pe ultima pagină păstrează înălțimea A4 a paginii', async () => {
  const { app, page, tmpDir } = await launchApp([SAMPLE_DOCX]);
  try {
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect
      .poll(async () => page.locator('.pf-page-break-widget').count(), { timeout: 12_000 })
      .toBeGreaterThanOrEqual(2);

    // Measure full document sheet height before resizing image (wait until pagination settles)
    const pageEl = page.locator('.print-page');
    await expect(page.locator('.pf-last-page-filler')).toHaveCount(1);
    let stableCount = 0;
    let lastHeight = -1;
    let heightBefore = 0;
    await expect
      .poll(
        async () => {
          const h = (await pageEl.boundingBox())?.height ?? -1;
          if (h > 0 && Math.abs(h - lastHeight) <= 1) {
            stableCount += 1;
          } else {
            lastHeight = h;
            stableCount = 1;
          }
          heightBefore = h;
          return stableCount;
        },
        { timeout: 30_000, intervals: [200] },
      )
      .toBeGreaterThanOrEqual(3);

    // Click the image in SAMPLE_DOCX and resize it to 25%
    const img = editor.locator('img[src^="data:image/"]').first();
    await img.click();
    await page.getByRole('button', { name: '25%', exact: true }).click();

    // Wait for pagination RAF to recalculate filler
    const widthAfter = (await pageEl.boundingBox())!.width;

    // Page width stays fixed A4 (794 px) and last page keeps full A4 height (only whole-page jumps allowed)
    expect(Math.round(widthAfter)).toBe(794);
    await expect
      .poll(async () => Math.abs((await pageEl.boundingBox())!.height - heightBefore), {
        timeout: 15_000,
      })
      .toBeLessThanOrEqual(6);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('27. Import .docx: stilurile comune Word (MainTitle, TOC1, BodyText1, NoSpacing) nu generează avertismente', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-styles-docx-'));
  const styledDocx = path.join(workDir, 'stiluri-word.docx');
  const z = new JSZip();
  z.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
  );
  z.file(
    '_rels/.rels',
    '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  z.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
  );
  z.file(
    'word/styles.xml',
    '<?xml version="1.0"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="MainTitle"><w:name w:val="Main Title"/></w:style><w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style><w:style w:type="paragraph" w:styleId="BodyText1"><w:name w:val="BodyText1"/></w:style><w:style w:type="paragraph" w:styleId="NoSpacing"><w:name w:val="No Spacing"/></w:style></w:styles>',
  );
  z.file(
    'word/document.xml',
    '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pStyle w:val="MainTitle"/></w:pPr><w:r><w:t>Titlu Principal</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t>Capitol 1</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="BodyText1"/></w:pPr><w:r><w:t>Text corp</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="NoSpacing"/></w:pPr><w:r><w:t>Fara spatiere</w:t></w:r></w:p></w:body></w:document>',
  );
  fs.writeFileSync(styledDocx, await z.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([styledDocx]);
  try {
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor.locator('h1')).toContainText('Titlu Principal');
    await expect(editor).toContainText('Capitol 1');
    await expect(editor).toContainText('Text corp');
    await expect(editor).toContainText('Fara spatiere');
    await expect(page.getByTestId('pf-import-warnings')).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('28. PDF F16: Semnătură desenată, salvată local și plasată pe pagină ca ștampilă mutabilă', async () => {
  const { app, page, tmpDir } = await launchApp([SAMPLE_PDF]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(3);
    const sigBtn = page.getByRole('button', { name: 'Semnătură', exact: true });
    await expect(sigBtn).toBeEnabled();
    await sigBtn.click();

    const modal = page.getByTestId('pf-signature-modal');
    await expect(modal).toBeVisible();

    // Draw a stroke on the signature canvas
    const canvas = modal.getByTestId('pf-signature-canvas');
    const box = (await canvas.boundingBox())!;
    await page.mouse.move(box.x + 40, box.y + 60);
    await page.mouse.down();
    await page.mouse.move(box.x + 180, box.y + 110, { steps: 6 });
    await page.mouse.up();

    // Saving for later is off by default (F-020): the name field appears only after ticking it.
    const nameInput = modal.locator('input[placeholder*="Nume semnătură"]');
    await expect(nameInput).toHaveCount(0);
    await modal.getByLabel('Salvează local pentru data viitoare').check();
    await nameInput.fill('Semnătura mea');
    await modal.getByRole('button', { name: 'Plasează pe pagină' }).click();
    await expect(modal).toHaveCount(0);

    // Stamp annotation appears on the PDF page and marks document dirty
    await expect(page.locator('.stampEditor')).toHaveCount(1, { timeout: 15_000 });
    await expect(page.getByText('● Nesalvat')).toBeVisible();

    // Reopen modal -> saved signature appears under "Semnăturile mele"
    await sigBtn.click();
    await expect(modal).toBeVisible();
    await expect(modal.getByTestId('pf-saved-signature-item')).toHaveCount(1);
    await expect(modal).toContainText('Semnătura mea');
  } finally {
    await closeApp(app, tmpDir);
  }
});

function makeTablePdf(): Buffer {
  // A title paragraph, then a 3-column table (header + 3 rows) drawn as positioned text,
  // followed by a closing paragraph - like PDFs exported from Word / lab reports.
  const cell = (x: number, y: number, text: string) => `BT /F1 10 Tf ${x} ${y} Td (${text}) Tj ET`;
  const rows: [string, string, string][] = [
    ['Materie', 'Nota', 'Observatii'],
    ['Matematica', '9', 'Foarte bine'],
    ['Istorie', '10', 'Excelent'],
    ['Geografie', '8', 'Bine'],
  ];
  const parts = ['BT /F1 18 Tf 72 760 Td (Situatie scolara) Tj ET'];
  rows.forEach((r, i) => {
    const y = 700 - i * 18;
    parts.push(cell(72, y, r[0]), cell(260, y, r[1]), cell(400, y, r[2]));
  });
  parts.push('BT /F1 10 Tf 72 560 Td (Text final dupa tabel.) Tj ET');
  const stream = parts.join('\n');
  const objects = [
    '1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n',
    '2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n',
    '3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>\nendobj\n',
    '4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n',
    `5 0 obj\n<< /Length ${Buffer.byteLength(stream, 'ascii')} >>\nstream\n${stream}\nendstream\nendobj\n`,
  ];
  let body = '%PDF-1.4\n';
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(body, 'ascii'));
    body += obj;
  }
  const xrefPos = Buffer.byteLength(body, 'ascii');
  body += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i++) {
    body += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  body += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  return Buffer.from(body, 'ascii');
}

test('29. PDF P-05: Text în Scriitor reconstruiește tabelele (coloane aliniate) ca tabel editabil', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pdf-table-'));
  const srcPdf = path.join(workDir, 'situatie.pdf');
  fs.writeFileSync(srcPdf, makeTablePdf());

  const { app, page, tmpDir } = await launchApp([srcPdf]);
  try {
    await expect(page.locator('.pdfViewer .page')).toHaveCount(1);
    await page.getByTestId('pf-pdf-export-menu-btn').click();
    await page.getByTestId('pf-pdf-export-menu').getByRole('button', { name: 'Text în Scriitor' }).click();

    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor.locator('h3')).toContainText('Situatie scolara');
    const table = editor.locator('table');
    await expect(table).toHaveCount(1);
    await expect(table.locator('tr')).toHaveCount(4);
    await expect(table.locator('tr').first().locator('td, th')).toHaveCount(3);
    await expect(table.locator('tr').nth(2).locator('td, th').nth(0)).toHaveText('Istorie');
    await expect(table.locator('tr').nth(2).locator('td, th').nth(1)).toHaveText('10');
    await expect(table.locator('tr').nth(2).locator('td, th').nth(2)).toHaveText('Excelent');
    await expect(editor.locator('p', { hasText: 'Text final dupa tabel.' })).toHaveCount(1);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('30. I8: Încărcare leneșă (index < 500 KB, chunk-uri separate WordEditor și PdfWorkspace)', async () => {
  const assetsDir = path.join(PROJECT_ROOT, 'dist', 'assets');
  const assetFiles = fs.readdirSync(assetsDir);
  const indexJs = assetFiles.find((f) => /^index-.*\.js$/.test(f));
  const wordChunk = assetFiles.find((f) => /^WordEditor-.*\.js$/.test(f));
  const pdfChunk = assetFiles.find((f) => /^PdfWorkspace-.*\.js$/.test(f));

  expect(indexJs).toBeTruthy();
  expect(wordChunk).toBeTruthy();
  expect(pdfChunk).toBeTruthy();
  const indexSizeKB = fs.statSync(path.join(assetsDir, indexJs!)).size / 1024;
  expect(indexSizeKB).toBeLessThan(500);

  // dist/index.html must reference only the main entry chunk, not lazy module chunks
  const indexHtml = fs.readFileSync(path.join(PROJECT_ROOT, 'dist', 'index.html'), 'utf8');
  expect(indexHtml).toContain(indexJs!);
  expect(indexHtml).not.toContain('WordEditor-');
  expect(indexHtml).not.toContain('PdfWorkspace-');

  const { app, page, tmpDir } = await launchApp();
  try {
    await expect(page.getByRole('button', { name: /Scriitor/ })).toBeVisible();
    // Clicking Scriitor lazy-loads WordEditor and renders the editor
    await page.getByRole('button', { name: /Scriitor/ }).click();
    await expect(page.locator('.pf-doc-editor')).toBeVisible();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('31. Scriitor P-08: caseta de dicționare se închide la click în afară și diacriticele au Aa + click dreapta majusculă', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    // 1. Dictionary popover closes on outside click
    await page.getByTestId('pf-spell-lang-btn').click();
    const langMenu = page.getByTestId('pf-spell-lang-menu');
    await expect(langMenu).toBeVisible();
    await editor.click();
    await expect(langMenu).toBeHidden();

    // 2. Aa toggle switches bar to uppercase; right-click inserts uppercase even in lowercase mode
    const bar = page.getByTestId('pf-diacritics-bar');
    await page.getByTestId('pf-diacritics-caps').click();
    await expect(bar.getByRole('button', { name: 'Ă', exact: true })).toBeVisible();
    await bar.getByRole('button', { name: 'Ș', exact: true }).click();
    await page.getByTestId('pf-diacritics-caps').click();
    await expect(bar.getByRole('button', { name: 'ă', exact: true })).toBeVisible();
    await bar.getByRole('button', { name: 'ț', exact: true }).click({ button: 'right' });
    await expect(editor).toContainText('ȘȚ');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('32. Scriitor I7: tabel cu 80 de rânduri — bara de jos arată același număr de pagini ca PDF-ul exportat', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outPdf = path.join(tmpDir, 'tabel-80-i7.pdf');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();

    // Insert an 80-row table directly into the editor
    await editor.evaluate(() => {
      const rows = Array.from({ length: 80 }, (_, idx) => {
        const tag = idx === 0 ? 'th' : 'td';
        const label = idx === 0 ? 'Coloana' : `Randul ${idx}`;
        return `<tr><${tag}>${label}</${tag}><${tag}>Valoare ${idx}</${tag}></tr>`;
      }).join('');
      document.execCommand('insertHTML', false, `<table><tbody>${rows}</tbody></table>`);
    });

    const notice = page.locator('.pf-oversized-notice');
    await expect(notice).toHaveCount(1);
    await expect(notice).toContainText('continuă pe pagina următoare la tipărire');

    const statusBar = page.locator('[data-testid="pf-docs-status"], footer, .border-t').last();
    await expect.poll(async () => {
      const txt = (await page.locator('text=/\\d+ pagin/').first().textContent()) ?? '';
      const m = txt.match(/(\d+)\s+pagin/);
      return m ? Number(m[1]) : 0;
    }).toBeGreaterThan(1);

    const statusText = (await page.locator('text=/\\d+ pagin/').first().textContent()) ?? '';
    const uiPages = Number(statusText.match(/(\d+)\s+pagin/)![1]);

    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPdf);
    await page.locator('button[title="Exportă PDF"]').click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 15_000 }).toBe(true);

    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdfDoc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(outPdf)) }).promise;
    expect(pdfDoc.numPages).toBe(uiPages);
    await pdfDoc.destroy();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('33. Scriitor F1: Cuprins automat din H1–H3, Actualizează și export .docx cu câmp TOC', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'referat-cuprins-f1.docx');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();

    // Write H1 on page 1, page break, H2 on page 2
    await page.locator('select[title*="Stil paragraf"]').selectOption('h1');
    await page.keyboard.type('Introducere');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Control+Enter');
    await page.locator('select[title*="Stil paragraf"]').selectOption('h2');
    await page.keyboard.type('Dezvoltare');
    await page.keyboard.press('Enter');

    // Wait for pagination to assign page 2 to Dezvoltare
    await expect.poll(async () => page.locator('.pf-page-break-widget').count()).toBeGreaterThanOrEqual(1);

    // Move to top and insert Cuprins from Inserare tab
    await page.keyboard.press('Control+Home');
    await page.keyboard.press('Enter');
    await page.keyboard.press('ArrowUp');
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.getByRole('button', { name: 'Cuprins' }).click();

    const toc = page.getByTestId('pf-toc-block');
    await expect(toc).toBeVisible();
    await expect(toc).toContainText('Introducere');
    await expect(toc).toContainText('Dezvoltare');
    await expect(toc).toContainText('2');

    // Add an H3 at the end and click Actualizează
    await page.getByRole('button', { name: 'Acasă' }).click();
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Enter');
    await page.locator('select[title*="Stil paragraf"]').selectOption('h3');
    await page.keyboard.type('Concluzie');
    await page.getByTestId('pf-toc-refresh').click();
    await expect(toc).toContainText('Concluzie');

    // Save .docx and verify TOC field exists in word/document.xml
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outDocx);
    await page.locator('button[title="Salvează (Ctrl+S)"]').click();
    await expect.poll(() => fs.existsSync(outDocx), { timeout: 30_000 }).toBe(true);

    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('TOC \\h \\o &quot;1-3&quot;');
    expect(docXml).toContain('Concluzie');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('34. Home F2: Card „Din șablon”, 5 șabloane și completare formular înainte de deschiderea în Scriitor', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByTestId('pf-open-templates-btn').click();
    const modal = page.getByTestId('pf-template-modal');
    await expect(modal).toBeVisible();

    // All 5 templates are available
    for (const id of ['referat', 'proiect', 'fisa-de-lucru', 'scrisoare', 'cv-simplu']) {
      await expect(page.getByTestId(`pf-tpl-${id}`)).toBeVisible();
    }

    // Fill Referat fields and open in Scriitor
    await page.getByTestId('pf-tpl-referat').click();
    await modal.getByLabel('Titlul referatului').fill('Delta Dunării');
    await modal.getByLabel('Nume elev').fill('Popescu Andrei');
    await modal.getByLabel('Clasa').fill('a VII-a B');
    await page.getByTestId('pf-tpl-create-btn').click();

    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor).toContainText('REFERAT');
    await expect(editor).toContainText('Delta Dunării');
    await expect(editor).toContainText('Popescu Andrei');
    await expect(editor).toContainText('a VII-a B');
    await expect(editor).toContainText('Disciplina: ……');
    await expect(editor).not.toContainText('Nume Prenume');
    await expect(page.locator('.pf-manual-break')).toHaveCount(1);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('35. Scriitor F6: Legendă la imagine („Figura 1. …”) și export .docx cu stilul Caption', async () => {
  const { app, page, tmpDir } = await launchApp([SAMPLE_DOCX]);
  const outDocx = path.join(tmpDir, 'imagine-legenda-f6.docx');
  try {
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    const img = editor.locator('img[src^="data:image/"]').first();
    await img.click();
    await page.getByTestId('pf-img-caption-btn').click();

    const capInput = page.getByTestId('pf-img-caption-input');
    await expect(capInput).toBeVisible();
    await expect(capInput).toHaveValue('Figura 1. ');
    await capInput.fill('Figura 1. Diagramă de flux');
    // Câmpul legendei ține tastele pentru el: se iese din el ca „Salvează ca” să ajungă la aplicație.
    await editor.locator('p').first().click();

    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showMessageBox = async () => ({ response: 0, checkboxChecked: false });
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outDocx);
    // C4: Ctrl+S scrie de acum chiar fișierul deschis; copia la altă cale se cere cu „Salvează ca”.
    await page.keyboard.press('Control+Shift+S');
    await expect.poll(() => fs.existsSync(outDocx), { timeout: 30_000 }).toBe(true);

    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('w:val="Caption"');
    expect(docXml).toContain('Figura 1. Diagramă de flux');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('36. Home + PDF F13: Creează PDF din poze (reordonare, redimensionare, deschidere automată în PDF)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-f13-'));
  const img1 = path.join(workDir, 'pagina-1.png');
  const img2 = path.join(workDir, 'pagina-2.png');
  const outPdf = path.join(workDir, 'tema-scanata.pdf');

  // Write two valid PNGs from base64 data URLs
  const png1Base64 = makeSolidPngDataUrl(200, 300).replace(/^data:image\/png;base64,/, '');
  const png2Base64 = makeSolidPngDataUrl(400, 200).replace(/^data:image\/png;base64,/, '');
  fs.writeFileSync(img1, Buffer.from(png1Base64, 'base64'));
  fs.writeFileSync(img2, Buffer.from(png2Base64, 'base64'));

  const { app, page, tmpDir } = await launchApp();
  try {
    await app.evaluate(
      ({ dialog }, { imgs, targetPdf }) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: imgs });
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPdf });
      },
      { imgs: [img1, img2], targetPdf: outPdf },
    );

    await page.getByTestId('pf-open-images-to-pdf-btn').click();
    const modal = page.getByTestId('pf-images-to-pdf-modal');
    await expect(modal).toBeVisible();

    await page.getByTestId('pf-pick-images-btn').click();
    await expect(page.getByTestId('pf-image-item')).toHaveCount(2);

    // Move second image above first
    await page.getByTestId('pf-image-item').nth(1).getByTitle('Mută mai sus').click();
    await expect(page.getByTestId('pf-image-item').first()).toContainText('pagina-2.png');

    await page.getByTestId('pf-create-images-pdf-btn').click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 15_000 }).toBe(true);

    // Newly created PDF opens in PatruFoi PDF with 2 pages
    await expect(page.locator('.pdfViewer .page')).toHaveCount(2);
    await expect(page.locator('footer')).toContainText('Pagina 1 din 2');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('37. Scriitor I2 (treapta 1): reimport .docx păstrează format Letter peisaj, margini înguste, antet și subsol Pagina 1 din N', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-i2-'));
  const firstDocx = path.join(workDir, 'simetrie-1.docx');
  const secondDocx = path.join(workDir, 'simetrie-2.docx');

  // 1. Export a document with Letter, Peisaj, Înguste, header, footer, Pagina 1 din N
  const s1 = await launchApp();
  try {
    await s1.page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = s1.page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();
    await s1.page.keyboard.type('Test simetrie I2');

    await s1.page.getByRole('button', { name: 'Aspect pagină' }).click();
    await s1.page.getByLabel('Dimensiune:').selectOption('Letter');
    await s1.page.getByLabel('Orientare:').selectOption('landscape');
    await s1.page.getByLabel('Margini:').selectOption('narrow');

    await s1.page.getByRole('button', { name: 'Inserare' }).click();
    await s1.page.getByRole('button', { name: 'Antet și subsol' }).click();
    await s1.page.locator('input[placeholder*="Text antet"]').fill('Biologie');
    await s1.page.locator('input[placeholder*="Text subsol"]').fill('Clasa a VIII-a');
    await s1.page.locator('select[title="Format număr pagină"]').selectOption('page-n-of-total');

    await s1.app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, firstDocx);
    await s1.page.locator('button[title="Salvează (Ctrl+S)"]').click();
    await expect.poll(() => fs.existsSync(firstDocx), { timeout: 30_000 }).toBe(true);
  } finally {
    await closeApp(s1.app, s1.tmpDir);
  }

  // 2. Reopen firstDocx -> verify page settings & header/footer, then export to secondDocx and compare w:pgSz/w:pgMar
  const s2 = await launchApp([firstDocx]);
  try {
    const editor = s2.page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor).toContainText('Test simetrie I2');
    await expect(s2.page.locator('.pf-page-first-header')).toContainText('Biologie');
    await expect(s2.page.locator('.pf-page-last-footer')).toContainText('Clasa a VIII-a');
    await expect(s2.page.locator('.pf-page-last-footer')).toContainText('Pagina 1 din 1');
    await expect(s2.page.locator('text=Letter • Peisaj')).toBeVisible();

    await s2.app.evaluate(({ dialog }, targetPath) => {
      dialog.showMessageBox = async () => ({ response: 0, checkboxChecked: false });
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, secondDocx);
    // C4: Ctrl+S scrie de acum chiar fișierul deschis; copia la altă cale se cere cu „Salvează ca”.
    await s2.page.keyboard.press('Control+Shift+S');
    await expect.poll(() => fs.existsSync(secondDocx), { timeout: 30_000 }).toBe(true);

    const JSZip = (await import('jszip')).default;
    const xml1 = await (await JSZip.loadAsync(fs.readFileSync(firstDocx))).file('word/document.xml')!.async('string');
    const xml2 = await (await JSZip.loadAsync(fs.readFileSync(secondDocx))).file('word/document.xml')!.async('string');
    const pgSz1 = xml1.match(/<w:pgSz\b[^>]*\/>/)?.[0];
    const pgSz2 = xml2.match(/<w:pgSz\b[^>]*\/>/)?.[0];
    const pgMar1 = xml1.match(/<w:pgMar\b[^>]*\/>/)?.[0];
    const pgMar2 = xml2.match(/<w:pgMar\b[^>]*\/>/)?.[0];
    expect(pgSz1).toBeTruthy();
    expect(pgSz2).toBe(pgSz1);
    expect(pgMar1).toBeTruthy();
    expect(pgMar2).toBe(pgMar1);
  } finally {
    await closeApp(s2.app, s2.tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('38. Q1: Zero rețea — nicio cerere HTTP(S) externă în --log-net-log pe profil nou', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-q1-net-'));
  const netLogPath = path.join(tmpDir, 'net.json');
  const app = await electron.launch({
    args: ['.', `--user-data-dir=${tmpDir}`, `--log-net-log=${netLogPath}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');

    // Open a .docx and type 10 words
    await app.evaluate(({ dialog }, docxPath) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [docxPath] });
    }, SAMPLE_DOCX);
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();
    await page.keyboard.type('unu doi trei patru cinci sase sapte opt noua zece');

    // Return Home (discard unsaved edits via native dialog mock) and open a .pdf
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    await page.getByTitle('Înapoi la Home').click();
    await expect(page.getByText('CREEAZĂ')).toBeVisible();
    await app.evaluate(({ dialog }, pdfPath) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [pdfPath] });
    }, SAMPLE_PDF);
    await page.getByRole('button', { name: /Deschide PDF/ }).click();
    await expect(page.locator('.pdfViewer .page').first()).toBeVisible();

    // Wait 5 seconds as required by Q1 to catch any delayed background requests
    await page.waitForTimeout(5_000);
  } finally {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) {
          w.destroy();
        }
      })
      .catch(() => {});
    await app.close();
  }

  expect(fs.existsSync(netLogPath)).toBe(true);
  const netRaw = fs.readFileSync(netLogPath, 'utf8');
  const urls = [...netRaw.matchAll(/https?:\/\/[^\s"'\\]+/gi)].map((m) => m[0]);
  const externalUrls = urls.filter((u) => {
    try {
      const host = new URL(u).hostname.toLowerCase();
      return host !== '127.0.0.1' && host !== 'localhost';
    } catch {
      return false;
    }
  });
  expect(externalUrls).toEqual([]);
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

test('39. Q5: Fixture-uri reale anonimizate din tests/fixtures/real/ se deschid și se salvează fără eroare', async () => {
  const realDir = path.join(PROJECT_ROOT, 'tests', 'fixtures', 'real');
  const files = fs.existsSync(realDir)
    ? fs
        .readdirSync(realDir)
        .filter((f) => /\.(docx|pdf|pptx|xlsx|csv)$/i.test(f))
        .map((f) => path.join(realDir, f))
    : [];
  test.skip(files.length === 0, 'Nu există încă fixture-uri reale în tests/fixtures/real/');

  for (const fp of files) {
    const { app, page, tmpDir } = await launchApp([fp]);
    try {
      if (/\.pdf$/i.test(fp)) {
        await expect(page.locator('.pdfViewer .page').first()).toBeVisible({ timeout: 20_000 });
      } else if (/\.pptx$/i.test(fp)) {
        await expect(page.getByTestId('pf-slide-board')).toBeVisible({ timeout: 20_000 });
      } else if (/\.(xlsx|csv)$/i.test(fp)) {
        await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible({ timeout: 20_000 });
      } else {
        await expect(page.locator('.pf-doc-editor')).toBeVisible({ timeout: 20_000 });
      }
    } finally {
      await closeApp(app, tmpDir);
    }
  }
});

test('40. Prezentări S5-1: deschidere din Home, planșă 1280x720, adăugare slide și casetă de text TipTap', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Prezentări/ }).click();
    const board = page.getByTestId('pf-slide-board');
    await expect(board).toBeVisible();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
    await expect(page.locator('footer')).toContainText('Slide 1 din 1 · 1280 × 720');

    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await page.getByTestId('pf-slide-undo-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
    await page.getByTestId('pf-slide-redo-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await expect(page.locator('footer')).toContainText('Slide 2 din 2');

    await page.getByTestId('pf-add-textbox-btn').click();
    const lastBox = page.getByTestId('pf-slide-box').last();
    await lastBox.locator('.pf-slide-tiptap').click();
    await page.keyboard.type('Text cu diacritice: șțîăâ');
    await expect(lastBox).toContainText('Text cu diacritice: șțîăâ');
    await expect(page.locator('header, .border-b').first()).toContainText('Nesalvat');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('41. Prezentări S5-2+S5-3: schimbare temă, layout Două coloane, duplicare și reordonare slide-uri', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Prezentări/ }).click();
    const board = page.getByTestId('pf-slide-board');
    await expect(board).toBeVisible();

    // Switch theme to slate-dark
    await page.getByTestId('pf-slide-theme-select').selectOption('slate-dark');
    await expect(board).toHaveCSS('background-color', 'rgb(15, 23, 42)');

    // Switch layout to two-columns (3 text boxes: title + 2 columns)
    await page.getByTestId('pf-slide-layout-select').selectOption('two-columns');
    await expect(page.getByTestId('pf-slide-box')).toHaveCount(3);
    await expect(board.locator('[data-placeholder="Coloana 1"]')).toBeVisible();
    await expect(board.locator('[data-placeholder="Coloana 2"]')).toBeVisible();

    // Duplicate slide -> 2 slides, move slide 2 up -> becomes slide 1
    await page.getByTestId('pf-slide-thumb').first().hover();
    await page.getByTestId('pf-slide-thumb').first().getByTitle('Duplică slide').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await page.getByTestId('pf-slide-thumb').nth(1).hover();
    await page.getByTestId('pf-slide-thumb').nth(1).getByTitle('Mută slide-ul mai sus').click();
    await expect(page.locator('footer')).toContainText('Slide 1 din 2');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('42. Prezentări S5-4+S5-5: mod Prezintă (săgeți + Esc) și Exportă PDF (1 slide pe pagină 1280x720)', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outPdf = path.join(tmpDir, 'prezentare-s5.pdf');
  try {
    await page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // Add second slide -> 2 slides
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await page.getByTestId('pf-slide-undo-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
    await page.getByTestId('pf-slide-redo-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);

    // Go back to slide 1, enter presentation, navigate with ArrowRight, exit with Escape
    await page.getByTestId('pf-slide-thumb').first().click();
    await page.getByTestId('pf-slide-present-btn').click();
    const presenter = page.getByTestId('pf-slide-presenter');
    await expect(presenter).toBeVisible();
    await expect(presenter).toContainText('1 / 2');
    await page.keyboard.press('ArrowRight');
    await expect(presenter).toContainText('2 / 2');
    await page.keyboard.press('Escape');
    await expect(presenter).toBeHidden();

    // Export PDF -> 2 pages
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPdf);
    await page.getByTestId('pf-slide-export-pdf-btn').click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 15_000 }).toBe(true);

    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdfDoc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(outPdf)) }).promise;
    expect(pdfDoc.numPages).toBe(2);
    await pdfDoc.destroy();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('43. Prezentări S5-6+S5-7: export .pptx (pptxgenjs) și reimport .pptx (JSZip) cu păstrarea slide-urilor și diacriticelor', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-'));
  const outPptx = path.join(workDir, 'proiect-s5.pptx');

  const s1 = await launchApp();
  try {
    await s1.page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(s1.page.getByTestId('pf-slide-board')).toBeVisible();

    await s1.page.getByTestId('pf-add-slide-btn').click();
    await expect(s1.page.getByTestId('pf-slide-thumb')).toHaveCount(2);

    await s1.page.getByTestId('pf-add-textbox-btn').click();
    const lastBox = s1.page.getByTestId('pf-slide-box').last();
    await lastBox.locator('.pf-slide-tiptap').click();
    await s1.page.keyboard.type('Conținut prezentare șțîăâ');

    await s1.app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPptx);
    await s1.page.getByTestId('pf-slide-save-btn').click();
    await expect.poll(() => fs.existsSync(outPptx), { timeout: 15_000 }).toBe(true);
  } finally {
    await closeApp(s1.app, s1.tmpDir);
  }

  // Reopen exported .pptx from OS arg and verify 2 slides + Romanian text
  const s2 = await launchApp([outPptx]);
  try {
    await expect(s2.page.getByTestId('pf-slide-board')).toBeVisible();
    await expect(s2.page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await s2.page.getByTestId('pf-slide-thumb').nth(1).click();
    await expect(s2.page.getByTestId('pf-slide-board')).toContainText('Conținut prezentare șțîăâ');
  } finally {
    await closeApp(s2.app, s2.tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('44. Scriitor Markdown: deschidere .md (frontmatter, GFM tabel, imagine relativă), editare și salvare round-trip', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-md-'));
  const mdPath = path.join(workDir, 'notite.md');
  const imgPath = path.join(workDir, 'poza.png');

  // 1x1 transparent PNG
  const png1x1 = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=',
    'base64',
  );
  fs.writeFileSync(imgPath, png1x1);

  const initialMd = [
    '---',
    'title: Test MD',
    'author: Claudiu',
    '---',
    '',
    '# Titlu șțîăâ',
    '',
    'Text cu **aldin** și *cursiv*.',
    '',
    '| Coloană 1 | Coloană 2 |',
    '| --- | --- |',
    '| Valoare A | Valoare B |',
    '',
    '![Poza](./poza.png)',
    '',
  ].join('\n');
  fs.writeFileSync(mdPath, initialMd, 'utf8');

  const { app, page, tmpDir } = await launchApp([mdPath]);
  try {
    const editor = page.locator('.ProseMirror');
    await expect(editor).toBeVisible();
    await expect(editor.locator('h1')).toContainText('Titlu șțîăâ');
    await expect(editor.locator('table')).toContainText('Valoare A');
    await expect(editor.locator('img[alt="Poza"]')).toHaveAttribute('src', /^data:image\/png;base64,/);

    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Paragraf adăugat din Scriitor');

    // Switch to raw .md source mode, verify caret synced near edited paragraph, then switch back
    await page.getByTestId('pf-md-mode-source').click();
    const sourceArea = page.getByTestId('pf-md-source-editor');
    await expect(sourceArea).toBeVisible();
    await expect(sourceArea).toHaveValue(/# Titlu șțîăâ/);
    await expect(sourceArea).toHaveValue(/!\[Poza\]\(\.\/poza\.png\)/);
    // Cursorul se așază la scurt timp după ce apare sursa.
    await expect
      .poll(() =>
        sourceArea.evaluate((el: HTMLTextAreaElement) => {
          const expected = el.value.indexOf('Paragraf adăugat din Scriitor');
          return expected > 0 ? Math.abs(el.selectionStart - expected) : -1;
        }),
      )
      .toBeLessThanOrEqual(5);
    expect(await sourceArea.inputValue()).toContain('Paragraf adăugat din Scriitor');

    // Save directly from Sursă .md mode using its Salvează button
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    const currentMd = await sourceArea.inputValue();
    await sourceArea.fill(`${currentMd}\nLinie salvată din sursă\n`);
    await page.getByTestId('pf-md-source-undo-btn').click();
    await expect(sourceArea).not.toHaveValue(/Linie salvată din sursă/);
    await page.getByTestId('pf-md-source-redo-btn').click();
    await expect(sourceArea).toHaveValue(/Linie salvată din sursă/);
    await page.getByTestId('pf-md-source-save-btn').click();
    await expect(page.locator('footer')).toContainText(/Salvat la \d{2}:\d{2}/);

    await page.getByTestId('pf-md-mode-visual').click();
    await expect(editor).toBeVisible();
    await expect(editor).toContainText('Linie salvată din sursă');

    const saved = fs.readFileSync(mdPath, 'utf8');
    expect(saved).toContain('title: Test MD');
    expect(saved).toContain('# Titlu șțîăâ');
    expect(saved).toContain('Valoare A');
    expect(saved).toContain('![Poza](./poza.png)');
    expect(saved).not.toContain('data:image/png;base64');
    expect(saved).toContain('Paragraf adăugat din Scriitor');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('45. UX: Ctrl+scroll zoom în Scriitor, buton Deschide în Prezentări și navigare stânga/dreapta la prezentare', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    // 1. Ctrl+wheel zoom in Scriitor
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const footer = page.locator('footer');
    await expect(footer).toContainText('100%');
    await page.evaluate(() => {
      window.dispatchEvent(new WheelEvent('wheel', { deltaY: -120, ctrlKey: true, cancelable: true }));
    });
    await expect(footer).toContainText('105%');
    await page.evaluate(() => {
      window.dispatchEvent(new WheelEvent('wheel', { deltaY: 120, ctrlKey: true, cancelable: true }));
    });
    await expect(footer).toContainText('100%');

    // 2. Back home -> Prezentări: Deschide button + left/right click navigation in presenting mode
    await page.locator('button[title="Înapoi la Home"]').click();
    await page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page.getByTestId('pf-slide-open-btn')).toBeVisible();
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await page.getByTestId('pf-slide-undo-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
    await page.getByTestId('pf-slide-redo-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await page.getByTestId('pf-slide-thumb').first().click();

    await page.getByTestId('pf-slide-present-btn').click();
    const presenter = page.getByTestId('pf-slide-presenter');
    await expect(presenter).toBeVisible();
    await expect(presenter).toContainText('1 / 2');

    // Click right side -> next slide (2 / 2)
    const box = await presenter.boundingBox();
    expect(box).not.toBeNull();
    await page.mouse.click(box!.x + box!.width * 0.8, box!.y + box!.height * 0.5);
    await expect(presenter).toContainText('2 / 2');

    // Click left side -> previous slide (1 / 2)
    await page.mouse.click(box!.x + box!.width * 0.2, box!.y + box!.height * 0.5);
    await expect(presenter).toContainText('1 / 2');

    await page.getByTestId('pf-slide-exit-present-btn').click();
    await expect(presenter).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('46. Undo/Redo: 3 acțiuni consecutive în Scriitor, PDF și Prezentări', async () => {
  // 1. Scriitor: 3 distinct edits -> 3x Undo -> 3x Redo
  {
    const { app, page, tmpDir } = await launchApp();
    try {
      await page.getByRole('button', { name: /Scriitor/ }).click();
      const editor = page.locator('.ProseMirror');
      await editor.click();
      await page.keyboard.type('PasUnu');
      await page.waitForTimeout(550);
      await page.keyboard.press('Enter');
      await page.keyboard.type('PasDoi');
      await page.waitForTimeout(550);
      await page.keyboard.press('Enter');
      await page.keyboard.type('PasTrei');
      await expect(editor).toContainText('PasUnu');
      await expect(editor).toContainText('PasDoi');
      await expect(editor).toContainText('PasTrei');

      const undoBtn = page.locator('button[title="Anulează (Ctrl+Z)"]');
      const redoBtn = page.locator('button[title="Refă (Ctrl+Y)"]');
      for (let i = 0; i < 3; i += 1) {
        await undoBtn.click();
      }
      await expect(editor).not.toContainText('PasTrei');

      for (let i = 0; i < 3; i += 1) {
        await redoBtn.click();
      }
      await expect(editor).toContainText('PasUnu');
      await expect(editor).toContainText('PasDoi');
      await expect(editor).toContainText('PasTrei');
    } finally {
      await closeApp(app, tmpDir);
    }
  }

  // 2. PDF: 3 page operations (rotate, rotate, delete page 3) -> 3x Undo -> 3x Redo
  {
    const { app, page, tmpDir } = await launchApp([SAMPLE_PDF]);
    try {
      await expect(page.locator('.pdfViewer .page')).toHaveCount(3);
      const rotateBtn = page.locator('button[aria-label="Rotește pagina la dreapta"]');
      const undoBtn = page.getByTestId('pf-pdf-undo-btn');
      const redoBtn = page.getByTestId('pf-pdf-redo-btn');

      await rotateBtn.click();
      await expect(undoBtn).toBeEnabled();
      await expect(rotateBtn).toBeEnabled();
      await rotateBtn.click();
      await expect(rotateBtn).toBeEnabled();
      await page.getByTestId('pf-pdf-thumb-3').locator('button[title="Șterge pagina"]').click();
      await expect(page.locator('.pdfViewer .page')).toHaveCount(2);

      // 3x Undo -> back to 3 pages and undo disabled
      await undoBtn.click();
      await expect(page.locator('.pdfViewer .page')).toHaveCount(3);
      await undoBtn.click();
      await expect(undoBtn).toBeEnabled();
      await undoBtn.click();
      await expect(undoBtn).toBeDisabled();
      await expect(redoBtn).toBeEnabled();

      // 3x Redo -> back to 2 pages and redo disabled
      await redoBtn.click();
      await expect(redoBtn).toBeEnabled();
      await redoBtn.click();
      await expect(redoBtn).toBeEnabled();
      await redoBtn.click();
      await expect(page.locator('.pdfViewer .page')).toHaveCount(2);
      await expect(redoBtn).toBeDisabled();
    } finally {
      await closeApp(app, tmpDir);
    }
  }

  // 3. Prezentări: 3 deck actions (add slide, add slide, change theme) -> 3x Undo -> 3x Redo
  {
    const { app, page, tmpDir } = await launchApp();
    try {
      await page.getByRole('button', { name: /Prezentări/ }).click();
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);

      await page.getByTestId('pf-add-slide-btn').click();
      await page.getByTestId('pf-add-slide-btn').click();
      await page.getByTestId('pf-slide-theme-select').selectOption('forest-green');
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(3);
      await expect(page.getByTestId('pf-slide-theme-select')).toHaveValue('forest-green');

      const undoBtn = page.getByTestId('pf-slide-undo-btn');
      const redoBtn = page.getByTestId('pf-slide-redo-btn');

      await undoBtn.click();
      await expect(page.getByTestId('pf-slide-theme-select')).toHaveValue('classic-blue');
      await undoBtn.click();
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
      await undoBtn.click();
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
      await expect(undoBtn).toBeDisabled();

      await redoBtn.click();
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
      await redoBtn.click();
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(3);
      await redoBtn.click();
      await expect(page.getByTestId('pf-slide-theme-select')).toHaveValue('forest-green');
      await expect(redoBtn).toBeDisabled();
    } finally {
      await closeApp(app, tmpDir);
    }
  }
});

test('47. Diacritice: Aa transformă selecția în majuscule în Scriitor și bara de diacritice funcționează în Prezentări', async () => {
  // 1. Scriitor: selectăm "ăș" și apăsăm Aa -> "ĂȘ", apoi din nou -> "ăș"
  {
    const { app, page, tmpDir } = await launchApp();
    try {
      await page.getByRole('button', { name: /Scriitor/ }).click();
      const editor = page.locator('.ProseMirror');
      await expect(editor).toBeVisible();
      await editor.click();
      await editor.pressSequentially('ăș');
      await expect(editor).toContainText('ăș');

      await page.keyboard.press('Control+a');
      await page.getByTestId('pf-diacritics-caps').click();
      await expect(editor).toContainText('ĂȘ');

      // Al doilea click pe Aa revine la minuscule pe aceeași selecție
      await page.getByTestId('pf-diacritics-caps').click();
      await expect(editor).toContainText('ăș');
    } finally {
      await closeApp(app, tmpDir);
    }
  }

  // 2. Prezentări: bara de diacritice în ribbon, Aa pe selecție și scurtătură Alt+T
  {
    const { app, page, tmpDir } = await launchApp();
    try {
      await page.getByRole('button', { name: /Prezentări/ }).click();
      const boxEditor = page.locator('.pf-slide-tiptap').first();
      await expect(boxEditor).toBeVisible();
      await boxEditor.click();
      await page.keyboard.press('Control+a');
      await page.keyboard.press('Backspace');

      const bar = page.getByTestId('pf-diacritics-bar');
      await expect(bar).toBeVisible();
      await bar.getByRole('button', { name: 'ă', exact: true }).click();
      await expect(boxEditor).toContainText('ă');

      await page.keyboard.press('Control+a');
      await page.getByTestId('pf-diacritics-caps').click();
      await expect(boxEditor).toContainText('Ă');

      await page.keyboard.press('ArrowRight');
      await page.keyboard.press('Alt+t');
      await expect(boxEditor).toContainText('Ăț');
    } finally {
      await closeApp(app, tmpDir);
    }
  }
});

test('48. PatruFoi Tabel: grilă virtualizată, formule (SUM/AVERAGE/IF), Undo/Redo și foi multiple', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // Virtualization check: only visible rows are rendered in DOM (not all 2000)
    const renderedCell0 = page.getByTestId('pf-sheet-cell-0-0');
    await expect(renderedCell0).toBeVisible();
    await expect(page.getByTestId('pf-sheet-cell-1500-0')).toHaveCount(0);

    // Enter 10 in A1, 25 in A2, =SUM(A1:A2) in A3
    await renderedCell0.click();
    await page.getByTestId('pf-formula-input').fill('10');
    await page.getByTestId('pf-formula-input').press('Enter');

    await expect(page.getByTestId('pf-cell-address')).toHaveText('A2');
    await page.getByTestId('pf-formula-input').fill('25');
    await page.getByTestId('pf-formula-input').press('Enter');

    await expect(page.getByTestId('pf-cell-address')).toHaveText('A3');
    await page.getByTestId('pf-formula-input').fill('=SUM(A1:A2)');
    await page.getByTestId('pf-formula-input').press('Enter');

    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('35');

    // Undo / Redo on A3
    await page.getByTestId('pf-sheet-undo-btn').click();
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('');
    await page.getByTestId('pf-sheet-redo-btn').click();
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('35');

    // Add second sheet
    await page.getByTestId('pf-add-sheet-btn').click();
    await expect(page.getByRole('button', { name: 'Foaia 2' })).toBeVisible();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('49. Tabel: selecție multiplă cu Sumă/Count jos, sortare, filtrare și Copy/Paste pe ribbon în Tabel și Scriitor', async () => {
  // 1. Tabel: multi-cell selection + auto sum/count + sort + filter + ribbon copy/paste
  {
    const { app, page, tmpDir } = await launchApp();
    try {
      await page.getByRole('button', { name: /Tabel/ }).click();
      await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

      await page.getByTestId('pf-sheet-cell-0-0').click();
      await page.getByTestId('pf-formula-input').fill('10');
      await page.getByTestId('pf-formula-input').press('Enter');

      await page.getByTestId('pf-formula-input').fill('25');
      await page.getByTestId('pf-formula-input').press('Enter');

      // Select A1 and Shift+Click A2 -> bottom bar shows count + sum
      await page.getByTestId('pf-sheet-cell-0-0').click();
      await page.getByTestId('pf-sheet-cell-1-0').click({ modifiers: ['Shift'] });
      await expect(page.getByTestId('pf-sheet-status-summary')).toContainText(
        'Selectate: 2 celule · Sumă: 35',
      );

      // Copy selection via ribbon and paste at B1
      await page.getByTestId('pf-sheet-copy-btn').click();
      await page.getByTestId('pf-sheet-cell-0-1').click();
      await page.getByTestId('pf-sheet-paste-btn').click();
      await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('10');
      await expect(page.getByTestId('pf-sheet-cell-1-1')).toHaveText('25');

      // Sort descending on column A
      await page.getByTestId('pf-sheet-cell-0-0').click();
      await page.getByTestId('pf-sheet-sort-desc-btn').click();
      await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('25');
      await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('10');

      // Sort ascending on column A
      await page.getByTestId('pf-sheet-sort-asc-btn').click();
      await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('10');
      await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('25');

      // Filter column A > 15 -> row 0 (10) hidden, row 1 (25) visible
      await page.getByTestId('pf-sheet-filter-btn').click();
      await page.getByTestId('pf-sheet-filter-mode').selectOption('gt');
      await page.getByTestId('pf-sheet-filter-input').fill('15');
      await page.getByTestId('pf-sheet-filter-apply-btn').click();
      await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveCount(0);
      await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('25');

      await page.getByTestId('pf-sheet-filter-clear-btn').click();
      await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('10');

      // Paste text from system clipboard (e.g. copied from another program) via ribbon Paste button
      await app.evaluate(({ clipboard }) => clipboard.writeText('7\t8'));
      await page.getByTestId('pf-sheet-cell-0-2').click();
      await page.getByTestId('pf-sheet-paste-btn').click();
      await expect(page.getByTestId('pf-sheet-cell-0-2')).toHaveText('7');
      await expect(page.getByTestId('pf-sheet-cell-0-3')).toHaveText('8');
    } finally {
      await closeApp(app, tmpDir);
    }
  }

  // 2. Scriitor: Copy/Paste buttons on ribbon
  {
    const { app, page, tmpDir } = await launchApp();
    try {
      await page.getByRole('button', { name: /Scriitor/ }).click();
      const editor = page.locator('.ProseMirror');
      await expect(editor).toBeVisible();
      await editor.click();
      await editor.pressSequentially('Salut');

      await page.keyboard.press('Control+a');
      await page.getByTestId('pf-docs-copy-btn').click();
      await page.keyboard.press('ArrowRight');
      await editor.pressSequentially(' ');
      await page.getByTestId('pf-docs-paste-btn').click();
      await expect(editor).toContainText('Salut Salut');
    } finally {
      await closeApp(app, tmpDir);
    }
  }
});

test('50. Tabel: click dreapta păstrează selecția multiplă și oferă Decupează, Copiază, Lipește și Filtrează', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-formula-input').fill('10');
    await page.getByTestId('pf-formula-input').press('Enter');

    await page.getByTestId('pf-formula-input').fill('25');
    await page.getByTestId('pf-formula-input').press('Enter');

    // Select A1:A2 and right-click on A2 -> selection must stay 2 cells
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-cell-1-0').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-cell-1-0').click({ button: 'right' });

    await expect(page.getByTestId('pf-sheet-context-menu')).toBeVisible();
    await expect(page.getByTestId('pf-sheet-status-summary')).toContainText(
      'Selectate: 2 celule · Sumă: 35',
    );

    // Cut from context menu, then right-click B1 and Paste
    await page.getByTestId('pf-sheet-ctx-cut').click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('');
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('');

    await page.getByTestId('pf-sheet-cell-0-1').click({ button: 'right' });
    await page.getByTestId('pf-sheet-ctx-paste').click();
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('10');
    await expect(page.getByTestId('pf-sheet-cell-1-1')).toHaveText('25');

    // Open Filter from context menu
    await page.getByTestId('pf-sheet-cell-0-1').click({ button: 'right' });
    await page.getByTestId('pf-sheet-ctx-filter').click();
    await expect(page.getByTestId('pf-sheet-filter-bar')).toBeVisible();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('51. Tabel R1: Ctrl+S cu celula în editare (fără Enter) salvează valoarea în .xlsx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'r1-pending-edit.xlsx');
  try {
    await app.evaluate(async ({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outXlsx);

    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // Double-click E4 (row 3, col 4) and type without pressing Enter, then Ctrl+S
    await page.getByTestId('pf-sheet-cell-3-4').dblclick();
    await page.keyboard.type('ultima');
    await page.keyboard.press('Control+s');

    await expect(page.getByTestId('pf-toast')).toContainText('Salvat:', { timeout: 30_000 });
    expect(fs.existsSync(outXlsx)).toBe(true);

    const zip = await JSZip.loadAsync(fs.readFileSync(outXlsx));
    const sharedStrings = await zip.file('xl/sharedStrings.xml')?.async('string');
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')?.async('string');
    expect(`${sharedStrings ?? ''}${sheetXml ?? ''}`).toContain('ultima');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('52. Prezentări și Tabel R4: auto-save cu recuperare pe Home după închidere bruscă', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-r4-recovery-'));
  const userDataDir = path.join(sharedDir, 'user-data');

  // Session 1: Prezentări — add a second slide and wait for autosave file on disk
  const app1 = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page1 = await app1.firstWindow();
    await page1.waitForLoadState('domcontentloaded');
    await page1.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page1.getByTestId('pf-slide-board')).toBeVisible();
    await page1.getByTestId('pf-add-slide-btn').click();
    await expect(page1.getByTestId('pf-slide-thumb')).toHaveCount(2);

    const autosaveDir = path.join(userDataDir, 'autosave');
    await expect
      .poll(
        () =>
          fs.existsSync(autosaveDir)
            ? fs.readdirSync(autosaveDir).filter((f) => f.endsWith('.json')).length
            : 0,
        { timeout: 15_000 },
      )
      .toBeGreaterThan(0);
  } finally {
    await app1
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app1.close();
  }

  // Session 2: restore Slides from Home, then test Tabel autosave + restore
  const app2 = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page2 = await app2.firstWindow();
    await page2.waitForLoadState('domcontentloaded');
    const recoveredSection = page2.getByTestId('pf-recovered-docs');
    await expect(recoveredSection).toBeVisible();
    await recoveredSection.getByRole('button', { name: 'Restaurează' }).first().click();
    await expect(page2.getByTestId('pf-slide-board')).toBeVisible();
    await expect(page2.getByTestId('pf-slide-thumb')).toHaveCount(2);

    // Discard via Home -> open Tabel -> edit A1 -> wait for autosave -> destroy
    await app2.evaluate(async ({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    await page2.getByRole('button', { name: 'Înapoi la Home' }).click();
    await expect(page2.getByTestId('pf-recovered-docs')).not.toBeVisible();
    await page2.getByRole('button', { name: /Tabel/ }).click();
    await expect(page2.getByTestId('pf-sheets-workspace')).toBeVisible();
    await page2.getByTestId('pf-sheet-cell-0-0').click();
    await page2.getByTestId('pf-formula-input').fill('RecuperatTabel');
    await page2.getByTestId('pf-formula-input').press('Enter');

    const autosaveDir = path.join(userDataDir, 'autosave');
    await expect
      .poll(
        () =>
          fs.existsSync(autosaveDir)
            ? fs.readdirSync(autosaveDir).filter((f) => f.endsWith('.json')).length
            : 0,
        { timeout: 15_000 },
      )
      .toBeGreaterThan(0);
  } finally {
    await app2
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app2.close();
  }

  // Session 3: restore Tabel from Home
  const app3 = await electron.launch({
    args: ['.', `--user-data-dir=${userDataDir}`],
    cwd: PROJECT_ROOT,
  });
  try {
    const page3 = await app3.firstWindow();
    await page3.waitForLoadState('domcontentloaded');
    const recoveredSection = page3.getByTestId('pf-recovered-docs');
    await expect(recoveredSection).toBeVisible();
    await recoveredSection.getByRole('button', { name: 'Restaurează' }).first().click();
    await expect(page3.getByTestId('pf-sheets-workspace')).toBeVisible();
    await expect(page3.getByTestId('pf-sheet-cell-0-0')).toHaveText('RecuperatTabel');
  } finally {
    await closeApp(app3, sharedDir);
  }
});

test('53. Tabel R4: „Salvează” la închiderea ferestrei salvează fișierul pe disc', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'r4-close-save.xlsx');
  try {
    await app.evaluate(async ({ dialog }, targetPath) => {
      dialog.showMessageBox = async () => ({ response: 0, checkboxChecked: false });
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outXlsx);

    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-formula-input').fill('salvat-la-inchidere');
    await page.getByTestId('pf-formula-input').press('Enter');

    await app.evaluate(({ BrowserWindow }) => {
      const w = BrowserWindow.getAllWindows()[0];
      w?.close();
    });

    await expect.poll(() => fs.existsSync(outXlsx), { timeout: 30_000 }).toBe(true);
    const zip = await JSZip.loadAsync(fs.readFileSync(outXlsx));
    const sharedStrings = await zip.file('xl/sharedStrings.xml')?.async('string');
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')?.async('string');
    expect(`${sharedStrings ?? ''}${sheetXml ?? ''}`).toContain('salvat-la-inchidere');
  } finally {
    await app.close().catch(() => {});
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('54. Tabel R2+R3: =SUM(B2;B3) devine SUM(B2,B3) în .xlsx și IF evaluează lazy ramura aleasă', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'r2-r3-formulas.xlsx');
  try {
    await app.evaluate(async ({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outXlsx);

    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // B2=10, B3=20, C5=0, A1=SUM(B2;B3), A2=IF(C5=0;0;B2/C5)
    await page.getByTestId('pf-sheet-cell-1-1').click();
    await page.getByTestId('pf-formula-input').fill('10');
    await page.getByTestId('pf-formula-input').press('Enter');

    await page.getByTestId('pf-sheet-cell-2-1').click();
    await page.getByTestId('pf-formula-input').fill('20');
    await page.getByTestId('pf-formula-input').press('Enter');

    await page.getByTestId('pf-sheet-cell-4-2').click();
    await page.getByTestId('pf-formula-input').fill('0');
    await page.getByTestId('pf-formula-input').press('Enter');

    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-formula-input').fill('=SUM(B2;B3)');
    await page.getByTestId('pf-formula-input').press('Enter');

    await page.getByTestId('pf-sheet-cell-1-0').click();
    await page.getByTestId('pf-formula-input').fill('=IF(C5=0;0;B2/C5)');
    await page.getByTestId('pf-formula-input').press('Enter');

    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('30');
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('0');

    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('Salvat:', { timeout: 30_000 });

    const zip = await JSZip.loadAsync(fs.readFileSync(outXlsx));
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')?.async('string');
    expect(sheetXml).toContain('<f>SUM(B2,B3)</f>');
    expect(sheetXml).toContain('<f>IF(C5=0,0,B2/C5)</f>');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('55. Prezentări R5: primul Ctrl+S după import .pptx cu avertismente propune copie și nu suprascrie originalul', async () => {
  const { app, page, tmpDir } = await launchApp();
  const origPptx = path.join(tmpDir, 'profesor.pptx');
  const copyPptx = path.join(tmpDir, 'profesor-copie.pptx');
  try {
    // Build a minimal .pptx with a <p:tbl> element so import emits a warning
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>',
    );
    zip.file(
      '_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>',
    );
    zip.file(
      'ppt/presentation.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>',
    );
    zip.file(
      'ppt/slides/slide1.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="5000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>Lectie</a:t></a:r></a:p></p:txBody></p:sp><p:graphicFrame><p:graphic><p:graphicData><a:tbl/></p:graphicData></p:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>',
    );
    fs.writeFileSync(origPptx, await zip.generateAsync({ type: 'nodebuffer' }));
    const origHash = sha256(origPptx);

    await app.evaluate(
      async ({ dialog }, { openPath, savePath }) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
        dialog.showMessageBox = async () => ({ response: 0, checkboxChecked: false }); // 0 = Salvează o copie…
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: savePath });
      },
      { openPath: origPptx, savePath: copyPptx },
    );

    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('Salvat:', { timeout: 30_000 });
    expect(fs.existsSync(copyPptx)).toBe(true);
    expect(sha256(origPptx)).toBe(origHash);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('56. M4: salvează → citește fișierul cu altă unealtă pentru .csv și .pptx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outCsv = path.join(tmpDir, 'm4-export.csv');
  const outPptx = path.join(tmpDir, 'm4-export.pptx');
  try {
    // 1. Tabel -> save .csv -> read raw CSV from disk
    await app.evaluate(async ({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outCsv);

    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-formula-input').fill('Elev');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByTestId('pf-formula-input').fill('Nota');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-export-csv-btn').click();
    await page.getByTestId('pf-csv-confirm-ok').click();
    await expect(page.getByTestId('pf-toast')).toContainText('m4-export.csv', { timeout: 30_000 });

    const csvText = fs.readFileSync(outCsv, 'utf-8');
    expect(csvText).toContain('Elev');
    expect(csvText).toContain('Nota');

    // 2. Return Home -> Prezentări -> add slide -> save .pptx -> inspect XML via JSZip
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    await page.getByRole('button', { name: 'Înapoi la Home' }).click();
    await app.evaluate(async ({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPptx);

    await page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();
    await page.getByTestId('pf-add-slide-btn').click();
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('m4-export.pptx', { timeout: 30_000 });
    await expect.poll(() => fs.existsSync(outPptx), { timeout: 30_000 }).toBe(true);

    const zip = await JSZip.loadAsync(fs.readFileSync(outPptx));
    expect(zip.file('[Content_Types].xml')).not.toBeNull();
    expect(zip.file('ppt/slides/slide1.xml')).not.toBeNull();
    expect(zip.file('ppt/slides/slide2.xml')).not.toBeNull();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('57. Scriitor R8: import .docx păstrează w:jc, w:pStyle, w:sz, w:color și w:highlight (simetrie export → import → export)', async () => {
  const { app, page, tmpDir } = await launchApp();
  const inDocx = path.join(tmpDir, 'r8-input.docx');
  const outDocx = path.join(tmpDir, 'r8-reexported.docx');
  try {
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    );
    zip.file(
      '_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    );
    zip.file(
      'word/document.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pStyle w:val="Title"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="DC2626"/><w:sz w:val="40"/></w:rPr><w:t>Titlu Fisa</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t xml:space="preserve">Text </w:t></w:r><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>evidentiat</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
    );
    fs.writeFileSync(inDocx, await zip.generateAsync({ type: 'nodebuffer' }));

    await app.evaluate(
      async ({ dialog }, { openPath, savePath }) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
        dialog.showMessageBox = async () => ({ response: 0, checkboxChecked: false }); // Salvează o copie
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: savePath });
      },
      { openPath: inDocx, savePath: outDocx },
    );

    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor.locator('h1')).toContainText('Titlu Fisa');
    await expect(editor.locator('h1')).toHaveCSS('text-align', 'center');
    await expect(editor.locator('mark')).toContainText('evidentiat');

    // C4: Ctrl+S scrie de acum chiar fișierul deschis; copia la altă cale se cere cu „Salvează ca”.
    await page.keyboard.press('Control+Shift+S');
    await expect(page.getByTestId('pf-toast')).toContainText('r8-reexported.docx', { timeout: 30_000 });

    const outZip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const docXml = await outZip.file('word/document.xml')?.async('string');
    expect(docXml).toContain('w:val="center"');
    expect(docXml).toContain('w:val="right"');
    expect(docXml).toContain('w:val="40"');
    expect(docXml).toMatch(/w:color w:val="DC2626"/i);
    // Fără editare, fișierul deschis din .docx ajunge neschimbat și la altă cale (evidențierea rămâne a lui).
    expect(docXml).toContain('<w:highlight w:val="yellow"/>');
    expect(sha256(outDocx)).toBe(sha256(inDocx));
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('58. Tabel R9: redeschiderea unui .xlsx păstrează data (28.11.2026), celulele unite, formatarea, zerourile și zecimalele cu virgulă', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'r9-roundtrip.xlsx');
  try {
    // Write an .xlsx via Node/Rust or via UI, then reopen it via openFileDialog
    await app.evaluate(async ({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outXlsx);

    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // A1: "0722123456" (leading zero), B1: "12.5" formatted as number -> "12,50", C1: bold + center
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-formula-input').fill('0722123456');
    await page.getByTestId('pf-formula-input').press('Enter');

    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByTestId('pf-formula-input').fill('12.5');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByLabel('Format număr').selectOption('number');
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('12,50');

    await page.getByTestId('pf-sheet-cell-0-2').click();
    await page.getByTestId('pf-formula-input').fill('Titlu');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-0-2').click();
    await page.getByRole('button', { name: 'Aldin (Ctrl+B)' }).click();

    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('Salvat:', { timeout: 30_000 });

    // Reopen the saved .xlsx and verify leading zero, ro-RO comma decimal, and bold style survive
    await page.getByRole('button', { name: 'Înapoi la Home' }).click();
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('0722123456');
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('12,50');
    await expect(page.getByTestId('pf-sheet-cell-0-2')).toHaveCSS('font-weight', '700');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('59. Prezentări R6+R11: import .pptx moștenește poziții din slideLayout/slideMaster (4:3 fără deformare) și păstrează tema/titlul/pt la reexport', async () => {
  const { app, page, tmpDir } = await launchApp();
  const inPptx = path.join(tmpDir, 'r6-layout-4x3.pptx');
  const outPptx = path.join(tmpDir, 'r11-roundtrip.pptx');
  try {
    // Build a 4:3 .pptx where slide1 has <p:spPr/> empty and inherits <a:xfrm> from slideLayout1 + slideMaster1
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.presentationml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/></Types>',
    );
    zip.file(
      '_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>',
    );
    zip.file(
      'ppt/presentation.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>',
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>',
    );
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>',
    );
    zip.file(
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>',
    );
    zip.file(
      'ppt/slideMasters/slideMaster1.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="1600200"/><a:ext cx="8229600" cy="4525963"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldMaster>',
    );
    zip.file(
      'ppt/slideLayouts/slideLayout1.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="1143000"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldLayout>',
    );
    zip.file(
      'ppt/slides/slide1.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:p><a:r><a:t>Titlu Mostenit</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:p><a:r><a:t>Corp din Master</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>',
    );
    fs.writeFileSync(inPptx, await zip.generateAsync({ type: 'nodebuffer' }));

    await app.evaluate(
      async ({ dialog }, { openPath, savePath }) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: savePath });
      },
      { openPath: inPptx, savePath: outPptx },
    );

    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    const board = page.getByTestId('pf-slide-board');
    await expect(board).toBeVisible();
    await expect(board).toContainText('Titlu Mostenit');
    await expect(board).toContainText('Corp din Master');

    // Change theme to forest-green and save -> verify custom.xml, <p:ph type="title"/>, and sz="2400" (24pt)
    await page.getByTestId('pf-slide-theme-select').selectOption('forest-green');
    await page.keyboard.press('Control+Shift+s');
    await expect(page.getByTestId('pf-toast')).toContainText('r11-roundtrip.pptx', { timeout: 30_000 });

    const outZip = await JSZip.loadAsync(fs.readFileSync(outPptx));
    const customXml = await outZip.file('docProps/custom.xml')?.async('string');
    const slide1Xml = await outZip.file('ppt/slides/slide1.xml')?.async('string');
    expect(customXml).toContain('forest-green');
    expect(slide1Xml).toContain('<p:ph type="title"/>');
    expect(slide1Xml).toContain('sz="2400"');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('60. Tabel R10: CSV cu ;, zecimale cu virgulă (3,5) și fallback Windows-1250', async () => {
  const { app, page, tmpDir } = await launchApp();
  const inCsv = path.join(tmpDir, 'r10-win1250.csv');
  const outCsv = path.join(tmpDir, 'r10-out.csv');
  try {
    // Write a Windows-1250 CSV with ';' delimiter, Romanian diacritics (ș = 0xBA, ț = 0xFE, ă = 0xE3), and "3,5"
    const line1 = Buffer.from([0x50, 0x72, 0x65, 0xfe, 0x3b, 0x56, 0x61, 0x6c, 0x0d, 0x0a]); // "Preț;Val\r\n"
    const line2 = Buffer.from('3,5;6,5\r\n', 'ascii');
    fs.writeFileSync(inCsv, Buffer.concat([line1, line2]));

    await app.evaluate(
      async ({ dialog }, { openPath, savePath }) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: savePath });
      },
      { openPath: inCsv, savePath: outCsv },
    );

    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('Preț');
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('3,5');

    // Sum A2+B2 = 10
    await page.getByTestId('pf-sheet-cell-1-2').click();
    await page.getByTestId('pf-formula-input').fill('=SUM(A2:B2)');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-1-2')).toHaveText('10');

    await page.getByTestId('pf-sheet-export-csv-btn').click();
    await page.getByTestId('pf-csv-confirm-ok').click();
    await expect(page.getByTestId('pf-toast')).toContainText('r10-out.csv', { timeout: 30_000 });
    const savedCsv = fs.readFileSync(outCsv, 'utf-8');
    expect(savedCsv).toContain('Preț;Val');
    expect(savedCsv).toContain('3,5;6,5;');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('61. Tabel R12+R13: ajustare referințe la Copy/Paste ($A$1 păstrat) și ROUND/comparații Excel', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await app.evaluate(({ clipboard }) => clipboard.clear());
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // A1=5, A2=10, C1=100, B1=A1*2+$C$1 -> 110; copy B1 to B2 -> =A2*2+$C$1 -> 120
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('A1');
    await page.getByTestId('pf-formula-input').fill('5');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-1-0').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('A2');
    await page.getByTestId('pf-formula-input').fill('10');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-0-2').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('C1');
    await page.getByTestId('pf-formula-input').fill('100');
    await page.getByTestId('pf-formula-input').press('Enter');

    await page.getByTestId('pf-sheet-cell-0-1').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B1');
    await page.getByTestId('pf-formula-input').fill('=A1*2+$C$1');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('110');

    await page.getByTestId('pf-sheet-cell-0-1').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B1');
    await page.keyboard.press('Control+c');
    await expect.poll(() => app.evaluate(({ clipboard }) => clipboard.readText())).toBe('110');
    await page.getByTestId('pf-sheet-cell-1-1').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B2');
    await page.keyboard.press('Control+v');
    await expect(page.getByTestId('pf-sheet-cell-1-1')).toHaveText('120');
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=A2*2+$C$1');

    // R13: ROUND(-2.5;0)=-3, ROUND(1.005;2)=1,01, "abc"="ABC"=TRUE, empty=0=TRUE
    await page.getByTestId('pf-sheet-cell-2-0').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('A3');
    await page.getByTestId('pf-formula-input').fill('=ROUND(-2.5;0)');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('-3');

    await page.getByTestId('pf-sheet-cell-2-1').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B3');
    await page.getByTestId('pf-formula-input').fill('=ROUND(1.005;2)');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-2-1')).toHaveText('1,01');

    await page.getByTestId('pf-sheet-cell-3-0').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('A4');
    await page.getByTestId('pf-formula-input').fill('="abc"="ABC"');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-3-0')).toHaveText('TRUE');

    await page.getByTestId('pf-sheet-cell-3-1').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B4');
    await page.getByTestId('pf-formula-input').fill('=D10=0');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-3-1')).toHaveText('TRUE');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('62. Simulare pilot elev: temă completă (fișă .docx de la profesor → PDF rotit, catalog .xlsx, prezentare .pptx)', async () => {
  test.setTimeout(90_000);
  const { app, page, tmpDir } = await launchApp();
  const fisaDocx = path.join(tmpDir, 'fisa-romana.docx');
  const fisaCopie = path.join(tmpDir, 'fisa-rezolvata.docx');
  const temaPdf = path.join(tmpDir, 'fisa-rezolvata.pdf');
  const catalogXlsx = path.join(tmpDir, 'note-semestru.xlsx');
  const proiectPptx = path.join(tmpDir, 'proiect-geografie.pptx');

  try {
    // 1. Teacher worksheet (.docx) with centered red 18pt title + right-aligned date
    const docZip = new JSZip();
    docZip.file(
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    );
    docZip.file(
      '_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    );
    docZip.file(
      'word/document.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pStyle w:val="Title"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="1E3A8A"/><w:sz w:val="36"/></w:rPr><w:t>Fişă de lucru — Ştiinţe</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Ţintă: clasa a VII-a</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
    );
    fs.writeFileSync(fisaDocx, await docZip.generateAsync({ type: 'nodebuffer' }));
    const fisaOrigHash = sha256(fisaDocx);

    await app.evaluate(
      async ({ dialog }, { openPath, saveDocxPath }) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
        dialog.showMessageBox = async () => ({ response: 0, checkboxChecked: false }); // Salvează o copie
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: saveDocxPath });
      },
      { openPath: fisaDocx, saveDocxPath: fisaCopie },
    );

    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect(editor.locator('h1')).toContainText('Fișă de lucru — Științe');
    await expect(editor).toContainText('Țintă: clasa a VII-a');
    await expect(editor.locator('h1')).toHaveCSS('text-align', 'center');
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Enter');
    await page.keyboard.type('gresala');
    await page.keyboard.press('Control+z');
    await page.keyboard.type('Răspuns: propoziția conține diacritice corecte (ș, ț, ă, â, î).');
    // C4: Ctrl+S scrie de acum chiar fișierul deschis; copia la altă cale se cere cu „Salvează ca”.
    await page.keyboard.press('Control+Shift+S');
    await expect(page.getByTestId('pf-toast')).toContainText('fisa-rezolvata.docx', { timeout: 30_000 });
    expect(fs.existsSync(fisaCopie)).toBe(true);
    expect(sha256(fisaDocx)).toBe(fisaOrigHash);

    // Export PDF from Scriitor
    await app.evaluate(async ({ dialog }, pdfPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: pdfPath });
    }, temaPdf);
    await page.locator('button[title="Exportă PDF"]').click();
    await expect.poll(() => fs.existsSync(temaPdf), { timeout: 15_000 }).toBe(true);

    // 2. Open PDF, rotate page (+90°), save
    await page.getByRole('button', { name: 'Înapoi la Home' }).click();
    await app.evaluate(async ({ dialog }, pdfPath) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [pdfPath] });
    }, temaPdf);
    await page.getByRole('button', { name: /Deschide PDF/i }).click();
    await expect(page.locator('.pdfViewer .page').first()).toBeVisible({ timeout: 15_000 });
    await page.locator('button[aria-label="Rotește pagina la dreapta"]').click();
    await expect(page.locator('[data-module="pdf"]')).toContainText('● Nesalvat', { timeout: 30_000 });
    await expect(page.locator('button[aria-label="Rotește pagina la dreapta"]')).toBeEnabled();
    await page.keyboard.press('Control+z');
    await expect(page.locator('[data-module="pdf"]')).not.toContainText('● Nesalvat', { timeout: 30_000 });
    await page.locator('button[aria-label="Rotește pagina la dreapta"]').click();
    await expect(page.locator('[data-module="pdf"]')).toContainText('● Nesalvat', { timeout: 30_000 });
    await expect(page.locator('button[aria-label="Rotește pagina la dreapta"]')).toBeEnabled();
    await page.keyboard.press('Control+s');
    await expect(page.locator('[data-module="pdf"]')).not.toContainText('● Nesalvat', { timeout: 30_000 });

    // 3. Create gradebook .xlsx with ; formula + IF guard + leading zero phone + pending Ctrl+S
    await page.getByRole('button', { name: 'Înapoi la Home' }).click();
    await app.evaluate(async ({ dialog }, xlsxPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: xlsxPath });
    }, catalogXlsx);
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-formula-input').fill('0722000111');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-1-0').click();
    await page.getByTestId('pf-formula-input').fill('9');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-2-0').click();
    await page.getByTestId('pf-formula-input').fill('10');
    await page.getByTestId('pf-formula-input').press('Enter');

    // Circular reference trap (#CIRC!) -> fixed with IF + ; + Ctrl+S without Enter
    await page.getByTestId('pf-sheet-cell-3-0').click();
    await page.getByTestId('pf-formula-input').fill('=A4+1');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-3-0')).toHaveText('#CIRC!');

    await page.getByTestId('pf-sheet-cell-3-0').dblclick();
    await page.keyboard.press('Control+a');
    await page.keyboard.type('=IF(C1=0;0;AVERAGE(A2;A3))');
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('note-semestru.xlsx', { timeout: 30_000 });
    const xlsxZip = await JSZip.loadAsync(fs.readFileSync(catalogXlsx));
    const sheetXml = await xlsxZip.file('xl/worksheets/sheet1.xml')?.async('string');
    expect(sheetXml).toContain('<f>IF(C1=0,0,AVERAGE(A2,A3))</f>');

    // 4. Open teacher .pptx with unsupported table warning -> Ctrl+S saves a copy (original untouched)
    const profPptx = path.join(tmpDir, 'suport-curs.pptx');
    const pptZip = new JSZip();
    pptZip.file(
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>',
    );
    pptZip.file(
      '_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>',
    );
    pptZip.file(
      'ppt/presentation.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
    );
    pptZip.file(
      'ppt/_rels/presentation.xml.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>',
    );
    pptZip.file(
      'ppt/slides/slide1.xml',
      '<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="5000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>Geografie</a:t></a:r></a:p></p:txBody></p:sp><p:graphicFrame><p:graphic><p:graphicData><a:tbl/></p:graphicData></p:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>',
    );
    fs.writeFileSync(profPptx, await pptZip.generateAsync({ type: 'nodebuffer' }));
    const pptOrigHash = sha256(profPptx);

    await page.getByRole('button', { name: 'Înapoi la Home' }).click();
    await app.evaluate(
      async ({ dialog }, { openPath, savePath }) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
        dialog.showMessageBox = async () => ({ response: 0, checkboxChecked: false });
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: savePath });
      },
      { openPath: profPptx, savePath: proiectPptx },
    );
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();
    await page.getByTestId('pf-add-slide-btn').click();
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('proiect-geografie.pptx', { timeout: 30_000 });
    expect(sha256(profPptx)).toBe(pptOrigHash);
    const pptxZip = await JSZip.loadAsync(fs.readFileSync(proiectPptx));
    expect(pptxZip.file('ppt/slides/slide2.xml')).not.toBeNull();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('63. Prezentări 0.7: font size/culoare, forme geometrice, Delete/Arrow și export .pptx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outPptx = path.join(tmpDir, 'prezentare-forme.pptx');
  try {
    await page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // 1. Formatare font size și culoare pe prima casetă de text
    const firstBox = page.getByTestId('pf-slide-board').getByTestId('pf-slide-box').first();
    await firstBox.click();
    const editor = firstBox.locator('.ProseMirror');
    await editor.click();
    await page.keyboard.type('Titlu');
    await page.keyboard.press('Control+a');
    await page.getByTestId('pf-slide-fontsize-select').selectOption('48');
    await page.getByTestId('pf-slide-color-input').fill('#d93025');
    await expect(editor.locator('span[style*="font-size: 48px"]')).toBeVisible();

    // 2. Inserare forme geometrice (dreptunghi + săgeată)
    await page.getByTestId('pf-add-shape-rect-btn').click();
    await page.getByTestId('pf-add-shape-arrow-btn').click();
    await expect(page.getByTestId('pf-slide-board').locator('svg rect')).toHaveCount(1);
    await expect(page.getByTestId('pf-slide-board').locator('svg marker')).toHaveCount(1);

    // 3. Mutare cu ArrowRight (când nu edităm text) și ștergere cu Delete
    // După inserarea săgeții, ea este selectată și activeEditor este null
    const arrowBox = page.getByTestId('pf-slide-board').getByTestId('pf-slide-box').last();
    const leftBefore = await arrowBox.evaluate((el) => parseFloat((el as HTMLElement).style.left));
    await page.keyboard.press('ArrowRight');
    const leftAfter = await arrowBox.evaluate((el) => parseFloat((el as HTMLElement).style.left));
    expect(leftAfter).toBe(leftBefore + 8);

    // Ștergem săgeata cu Delete, păstrăm dreptunghiul pentru export
    await page.keyboard.press('Delete');
    await expect(page.getByTestId('pf-slide-board').locator('svg marker')).toHaveCount(0);
    await expect(page.getByTestId('pf-slide-board').locator('svg rect')).toHaveCount(1);

    // 4. Export .pptx și verificare că shape-ul există în slide1.xml
    await app.evaluate(async ({ dialog }, savePath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: savePath });
    }, outPptx);
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('prezentare-forme.pptx', { timeout: 30_000 });
    const zip = await JSZip.loadAsync(fs.readFileSync(outPptx));
    const slide1Xml = await zip.file('ppt/slides/slide1.xml')?.async('string');
    expect(slide1Xml).toContain('prst="roundRect"');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('64. Tabel 0.7: funcții școlare, drag-to-fill handle și grafice SVG offline', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };

    // 1. Date + funcții noi: &, COUNTIF, SUMIF, AVERAGEIF, AND, OR, IFERROR, TODAY, INT, MOD, SQRT, POWER
    await setCell(0, 0, 'Mate');
    await setCell(0, 1, '10');
    await setCell(1, 0, 'Română');
    await setCell(1, 1, '8');
    await setCell(2, 0, 'Mate');
    await setCell(2, 1, '6');

    await setCell(0, 2, '=A1&"-"&B1');
    await expect(page.getByTestId('pf-sheet-cell-0-2')).toHaveText('Mate-10');

    await setCell(1, 2, '=COUNTIF(A1:A3,"Mate")');
    await expect(page.getByTestId('pf-sheet-cell-1-2')).toHaveText('2');

    await setCell(2, 2, '=SUMIF(A1:A3,"Mate",B1:B3)');
    await expect(page.getByTestId('pf-sheet-cell-2-2')).toHaveText('16');

    await setCell(3, 2, '=AVERAGEIF(B1:B3,">=8")');
    await expect(page.getByTestId('pf-sheet-cell-3-2')).toHaveText('9');

    await setCell(4, 2, '=AND(B1>=8,OR(B2=8,B3=99))');
    await expect(page.getByTestId('pf-sheet-cell-4-2')).toHaveText('TRUE');

    await setCell(5, 2, '=IFERROR(10/0,42)');
    await expect(page.getByTestId('pf-sheet-cell-5-2')).toHaveText('42');

    await setCell(6, 2, '=INT(7.9)+MOD(10,3)+SQRT(9)+POWER(2,3)');
    await expect(page.getByTestId('pf-sheet-cell-6-2')).toHaveText('19');

    await setCell(7, 2, '=TODAY()');
    await expect(page.getByTestId('pf-sheet-cell-7-2')).toHaveText(/^\d{2}\.\d{2}\.\d{4}$/);

    // 2. Drag-to-fill handle pe serie numerică (D1=1, D2=2 -> tragem la D4 => 3, 4)
    await setCell(0, 3, '1');
    await setCell(1, 3, '2');
    await page.getByTestId('pf-sheet-cell-0-3').click();
    await page.getByTestId('pf-sheet-cell-1-3').click({ modifiers: ['Shift'] });
    const handleBox = await page.getByTestId('pf-sheet-fill-handle').boundingBox();
    const targetBox = await page.getByTestId('pf-sheet-cell-3-3').boundingBox();
    expect(handleBox).not.toBeNull();
    expect(targetBox).not.toBeNull();
    await page.mouse.move(handleBox!.x + handleBox!.width / 2, handleBox!.y + handleBox!.height / 2);
    await page.mouse.down();
    await page.mouse.move(targetBox!.x + targetBox!.width / 2, targetBox!.y + targetBox!.height / 2, { steps: 5 });
    await page.mouse.up();
    await expect(page.getByTestId('pf-sheet-cell-2-3')).toHaveText('3');
    await expect(page.getByTestId('pf-sheet-cell-3-3')).toHaveText('4');

    // 3. Grafice offline SVG (coloane, linii, plăcintă) pe A1:B3
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-cell-2-1').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    await expect(page.getByTestId('pf-sheet-chart-svg').locator('rect')).toHaveCount(3);
    await page.getByTestId('pf-chart-type-line').click();
    await expect(page.getByTestId('pf-sheet-chart-svg').locator('polyline')).toHaveCount(1);
    await page.getByTestId('pf-chart-type-pie').click();
    await expect(page.getByTestId('pf-sheet-chart-svg').locator('path')).toHaveCount(3);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('65. Comun 0.7: tutorial 60s la prima pornire (4 carduri) și buton „Trimite profesorului”', async () => {
  const { app, page, tmpDir } = await launchApp([], { showTutorial: true });
  const teacherPdf = path.join(tmpDir, 'tema-profesor.pdf');
  try {
    // 1. Tutorial 4 carduri la prima pornire
    const modal = page.getByTestId('pf-onboarding-modal');
    await expect(modal).toBeVisible();
    await expect(modal).toContainText('1 / 4');
    await expect(modal).toContainText('Asta e PatruFoi');
    await page.getByTestId('pf-onboarding-next-btn').click();
    await expect(modal).toContainText('2 / 4');
    await page.getByTestId('pf-onboarding-next-btn').click();
    await expect(modal).toContainText('3 / 4');
    await page.getByTestId('pf-onboarding-next-btn').click();
    await expect(modal).toContainText('4 / 4');
    await page.getByTestId('pf-onboarding-next-btn').click();
    await expect(modal).toBeHidden();

    // 2. Buton „Trimite profesorului” în Scriitor -> exportă PDF și apelează showItemInFolder
    await page.getByRole('button', { name: /Scriitor/ }).click();
    await expect(page.getByTestId('pf-send-teacher-btn')).toBeVisible();
    await app.evaluate(async ({ dialog, shell }, outPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: outPath });
      (globalThis as Record<string, unknown>).__shownFolderPath = '';
      shell.showItemInFolder = (p: string) => {
        (globalThis as Record<string, unknown>).__shownFolderPath = p;
      };
    }, teacherPdf);
    await page.getByTestId('pf-send-teacher-btn').click();
    await expect(page.getByTestId('pf-toast')).toContainText('Pregătit pentru profesor', {
      timeout: 30_000,
    });
    expect(fs.existsSync(teacherPdf)).toBe(true);
    const shownPath = await app.evaluate(
      () => (globalThis as Record<string, unknown>).__shownFolderPath,
    );
    expect(shownPath).toBe(teacherPdf);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('66. Securitate R15 + R16: respinge căi neaprobate în IPC și imagini UNC/traversal în Markdown', async () => {
  const { app, page, tmpDir } = await launchApp();
  const unapprovedDocx = path.join(tmpDir, 'neaprobat.docx');
  const mdFile = path.join(tmpDir, 'test-r16.md');
  try {
    // 1. R15: renderer nu poate scrie sau deschide căi neaprobate de dialog/OS/recente
    const saveBlocked = await page.evaluate(async (p) => {
      return await window.patrufoi.saveDocx({ filePath: p, html: '<p>hack</p>' });
    }, unapprovedDocx);
    expect(saveBlocked.error).toContain('aprobată');
    expect(fs.existsSync(unapprovedDocx)).toBe(false);

    const openBlocked = await page.evaluate(async (p) => {
      return await window.patrufoi.openFilePath(p);
    }, SAMPLE_DOCX);
    expect(openBlocked.error).toContain('aprobată');

    // 2. R16: .md cu cale UNC (//server/share/a.png) și traversal (../secret.png) nu încarcă nimic
    fs.writeFileSync(
      mdFile,
      '# Test\n\n![unc](//127.0.0.1/share/a.png)\n\n![trav](../outside.png)\n',
      'utf8',
    );
    await app.evaluate(async ({ dialog }, p) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [p] });
    }, mdFile);
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.locator('.pf-doc-editor')).toBeVisible();
    const imgs = await page.locator('.pf-doc-editor img').evaluateAll((els) =>
      els.map((el) => el.getAttribute('src') ?? ''),
    );
    expect(imgs.every((s) => !s.startsWith('data:'))).toBe(true);

    // 3. R15 + R16: docs:parse-markdown ignores ungranted filePath so relative images are not embedded
    const ungrantedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-ungranted-md-'));
    try {
      const png1x1 = Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=',
        'base64',
      );
      fs.writeFileSync(path.join(ungrantedDir, 'img.png'), png1x1);
      const ungrantedMd = path.join(ungrantedDir, 'doc.md');
      fs.writeFileSync(ungrantedMd, '![x](img.png)\n', 'utf8');

      const parsed = await page.evaluate(
        (mdPath) => window.patrufoi.docsParseMarkdown('![x](img.png)', mdPath),
        ungrantedMd,
      );
      expect(parsed.html).not.toContain('data:');
      expect(parsed.html).toContain('img.png');
    } finally {
      fs.rmSync(ungrantedDir, { recursive: true, force: true });
    }
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Writer: page break inside a table splits the table', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'split-table.docx');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    const getFooterPages = async (): Promise<number> => {
      const footerText = (await page.locator('footer').innerText()) ?? '';
      const match = footerText.match(/(\d+)\s+pagin/i);
      return match ? Number(match[1]) : 0;
    };

    const getTopLevelSummary = async () =>
      editor.evaluate((el) =>
        Array.from(el.children)
          .filter((child) => !child.classList.contains('pf-page-break-widget'))
          .map((child) => {
          const tableEl =
            child.tagName === 'TABLE'
              ? child
              : child.classList.contains('tableWrapper')
                ? child.querySelector(':scope > table')
                : null;
          if (tableEl) {
            return { type: 'table', rows: tableEl.querySelectorAll(':scope > tbody > tr, :scope > tr').length };
          }
          if (child.hasAttribute('data-page-break')) {
            return { type: 'pageBreak' };
          }
          if (child.tagName === 'UL' || child.tagName === 'OL') {
            return { type: 'list', items: child.querySelectorAll(':scope > li').length };
          }
          return { type: child.tagName.toLowerCase() };
        }),
      );

    const getTableColumnCounts = async () =>
      editor.evaluate((el) => {
        const tables = Array.from(el.querySelectorAll(':scope > table, :scope > .tableWrapper > table'));
        return tables.map((table) => {
          const rows = Array.from(table.querySelectorAll(':scope > tbody > tr, :scope > tr'));
          const activeRowspans: number[] = [];
          return rows.map((row) => {
            let col = 0;
            const cells = Array.from(row.children) as HTMLTableCellElement[];
            for (const cell of cells) {
              while ((activeRowspans[col] ?? 0) > 0) col++;
              const cs = Math.max(1, cell.colSpan || 1);
              const rs = Math.max(1, cell.rowSpan || 1);
              for (let k = 0; k < cs; k++) {
                activeRowspans[col + k] = rs;
              }
              col += cs;
            }
            while ((activeRowspans[col] ?? 0) > 0) col++;
            for (let k = 0; k < activeRowspans.length; k++) {
              if (activeRowspans[k] > 0) activeRowspans[k] -= 1;
            }
            return col;
          });
        });
      });

    // Insert 4x3 table via table picker
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.getByTestId('pf-table-picker-btn').click();
    const picker = page.getByTestId('pf-table-picker');
    await expect(picker).toBeVisible();
    await picker.getByRole('button', { name: 'Tabel 4×3', exact: true }).click();
    await expect(editor.locator('table tr')).toHaveCount(4);

    // Fill distinct text in row 1 and row 3 so we can verify split halves
    const row0Cell0 = editor.locator('table tr').nth(0).locator('th, td').nth(0);
    const row2Cell0 = editor.locator('table tr').nth(2).locator('th, td').nth(0);
    await row0Cell0.click();
    await page.keyboard.type('R1C1');
    await row2Cell0.click();
    await page.keyboard.type('R3C1');

    const pagesBefore = await getFooterPages();
    expect(pagesBefore).toBeGreaterThanOrEqual(1);

    // 1. Cursor in row 3 -> "Pagină nouă" splits into [table(2 rows), pageBreak, table(2 rows)]
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.locator('button[title="Pagină nouă (Ctrl+Enter)"]').click();
    await expect
      .poll(async () => {
        const summary = await getTopLevelSummary();
        return summary.filter((s) => s.type === 'table' || s.type === 'pageBreak');
      })
      .toEqual([
        { type: 'table', rows: 2 },
        { type: 'pageBreak' },
        { type: 'table', rows: 2 },
      ]);
    await expect.poll(getFooterPages).toBe(pagesBefore + 1);
    await expect(
      editor.locator('table div[data-page-break], ul div[data-page-break], ol div[data-page-break], blockquote div[data-page-break]'),
    ).toHaveCount(0);

    // 2. Ctrl+Z -> one table with 4 rows again
    await page.keyboard.press('Control+z');
    await expect
      .poll(async () => {
        const summary = await getTopLevelSummary();
        return summary.filter((s) => s.type === 'table' || s.type === 'pageBreak');
      })
      .toEqual([{ type: 'table', rows: 4 }]);
    await expect.poll(getFooterPages).toBe(pagesBefore);

    // 3. Cursor in row 1 -> pageBreak before the table; table still has 4 rows
    await editor.locator('table tr').nth(0).locator('th, td').nth(0).click();
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.locator('button[title="Pagină nouă (Ctrl+Enter)"]').click();
    await expect
      .poll(async () => {
        const summary = await getTopLevelSummary();
        return summary.filter((s) => s.type === 'table' || s.type === 'pageBreak');
      })
      .toEqual([{ type: 'pageBreak' }, { type: 'table', rows: 4 }]);
    await page.keyboard.press('Control+z');
    await expect(editor.locator('div[data-page-break]')).toHaveCount(0);

    // 4. Merged cell (rowspan 2) across the split (row 2..3 col 1) -> both tables have 3 columns on every row
    const r1c0 = editor.locator('table tr').nth(1).locator('th, td').nth(0);
    const r2c0 = editor.locator('table tr').nth(2).locator('th, td').nth(0);
    const box1 = await r1c0.boundingBox();
    const box2 = await r2c0.boundingBox();
    expect(box1).not.toBeNull();
    expect(box2).not.toBeNull();
    await page.mouse.move(box1!.x + box1!.width / 2, box1!.y + box1!.height / 2);
    await page.mouse.down();
    await page.mouse.move(box2!.x + box2!.width / 2, box2!.y + box2!.height / 2);
    await page.mouse.up();
    await page.getByRole('button', { name: 'Tabel', exact: true }).first().click();
    await page.locator('button[title="Îmbină celulele selectate"]').click();
    await expect(r1c0).toHaveAttribute('rowspan', '2');

    // Click in row 3 (0-indexed row 2), second cell (col 2) and split with Ctrl+Enter (covers #7 too)
    await editor.locator('table tr').nth(2).locator('th, td').nth(0).click();
    await page.keyboard.press('Control+Enter');
    await expect
      .poll(async () => {
        const summary = await getTopLevelSummary();
        return summary.filter((s) => s.type === 'table' || s.type === 'pageBreak');
      })
      .toEqual([
        { type: 'table', rows: 2 },
        { type: 'pageBreak' },
        { type: 'table', rows: 2 },
      ]);
    const colCounts = await getTableColumnCounts();
    expect(colCounts).toEqual([
      [3, 3],
      [3, 3],
    ]);
    await expect(
      editor.locator('table div[data-page-break], ul div[data-page-break], ol div[data-page-break], blockquote div[data-page-break]'),
    ).toHaveCount(0);

    // 6. Save .docx, reopen -> same structure (2 tables + break)
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outDocx);
    await page.locator('button[title="Salvează (Ctrl+S)"]').click();
    await expect(page.getByTestId('pf-toast')).toContainText('Salvat');

    const reopened = await launchApp([outDocx]);
    try {
      const reEditor = reopened.page.locator('.pf-doc-editor');
      await expect(reEditor).toBeVisible();
      await expect
        .poll(async () =>
          reEditor.evaluate((el) =>
            Array.from(el.children)
              .map((child) => {
                const tableEl =
                  child.tagName === 'TABLE'
                    ? child
                    : child.classList.contains('tableWrapper')
                      ? child.querySelector(':scope > table')
                      : null;
                if (tableEl) {
                  return {
                    type: 'table',
                    rows: tableEl.querySelectorAll(':scope > tbody > tr, :scope > tr').length,
                  };
                }
                if (child.hasAttribute('data-page-break')) {
                  return { type: 'pageBreak' };
                }
                return null;
              })
              .filter(Boolean),
          ),
        )
        .toEqual([
          { type: 'table', rows: 2 },
          { type: 'pageBreak' },
          { type: 'table', rows: 2 },
        ]);
    } finally {
      await closeApp(reopened.app, reopened.tmpDir);
    }

    // 5. Cursor in a list item -> pageBreak after the list; list is intact
    await page.keyboard.press('Control+z');
    await expect(editor.locator('div[data-page-break]')).toHaveCount(0);
    await editor.locator('table tr').last().locator('th, td').last().click();
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Enter');
    await page.getByRole('button', { name: 'Acasă' }).click();
    await page.locator('button[title="Listă cu marcatori"]').click();
    await page.keyboard.type('Item 1');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Item 2');
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.locator('button[title="Pagină nouă (Ctrl+Enter)"]').click();

    await expect
      .poll(async () => {
        const summary = await getTopLevelSummary();
        const ulIdx = summary.findIndex((s) => s.type === 'list');
        if (ulIdx < 0) return null;
        return {
          listItems: summary[ulIdx]?.items,
          nextType: summary[ulIdx + 1]?.type,
        };
      })
      .toEqual({ listItems: 2, nextType: 'pageBreak' });
    await expect(editor.locator('ul div[data-page-break]')).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Writer: docx import keeps page break position', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-b11-docx-'));
  const inDocx = path.join(workDir, 'breaks-pos.docx');
  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({ children: [new PageBreak(), new TextRun('Inceput')] }),
          new Paragraph({ children: [new TextRun('Sfarsit'), new PageBreak()] }),
          new Paragraph({ children: [new TextRun('Stanga'), new PageBreak(), new TextRun('Dreapta')] }),
        ],
      },
    ],
  });
  fs.writeFileSync(inDocx, await Packer.toBuffer(doc));

  const { app, page, tmpDir } = await launchApp([inDocx]);
  try {
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await expect
      .poll(async () =>
        editor.evaluate((el) =>
          Array.from(el.children)
            .map((child) => {
              if (child.hasAttribute('data-page-break')) {
                return { type: 'pageBreak' };
              }
              if (child.tagName === 'P') {
                return { type: 'p', text: (child.textContent ?? '').trim() };
              }
              return null;
            })
            .filter(Boolean),
        ),
      )
      .toEqual([
        { type: 'pageBreak' },
        { type: 'p', text: 'Inceput' },
        { type: 'p', text: 'Sfarsit' },
        { type: 'pageBreak' },
        { type: 'p', text: 'Stanga' },
        { type: 'pageBreak' },
        { type: 'p', text: 'Dreapta' },
      ]);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Writer: legacy page break inside a cell is dropped', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();
    await editor.click();

    await page.evaluate(() => {
      const target = document.querySelector('.pf-doc-editor');
      if (!target) return;
      const html = `
        <table>
          <tbody>
            <tr><td><p>R1C1</p></td><td><p>R1C2</p></td></tr>
            <tr><td><p>R2C1<div data-page-break="true" class="pf-manual-break"></div></p></td><td><p>R2C2</p></td></tr>
            <tr><td><p>R3C1</p></td><td><p>R3C2</p></td></tr>
          </tbody>
        </table>
      `;
      const dt = new DataTransfer();
      dt.setData('text/html', html);
      target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    });

    await expect(editor.locator('table')).toHaveCount(1);
    await expect(editor.locator('table tr')).toHaveCount(3);
    await expect(editor.locator('div[data-page-break]')).toHaveCount(0);
    await expect(editor.locator('table')).toContainText('R2C1');

    // Load path (setContent): 3x2 table with a break in a cell + 1 top-level break after the table
    const loadedViaSetContent = await page.evaluate(() => {
      const pm = document.querySelector('.ProseMirror') as {
        editor?: { commands: { setContent: (html: string) => void } };
      } | null;
      if (!pm?.editor) return false;
      pm.editor.commands.setContent(`
        <table>
          <tbody>
            <tr><td><p>R1C1</p></td><td><p>R1C2</p></td></tr>
            <tr><td><p>R2C1</p><div data-page-break="true" class="pf-manual-break"></div></td><td><p>R2C2</p></td></tr>
            <tr><td><p>R3C1</p></td><td><p>R3C2</p></td></tr>
          </tbody>
        </table>
        <div data-page-break="true" class="pf-manual-break"></div>
        <p>Dupa tabel</p>
      `);
      return true;
    });
    expect(loadedViaSetContent).toBe(true);
    await expect(editor.locator('table')).toHaveCount(1);
    await expect(editor.locator('table tr')).toHaveCount(3);
    await expect(editor.locator('table div[data-page-break]')).toHaveCount(0);
    await expect(editor.locator(':scope > div[data-page-break]')).toHaveCount(1);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Writer: pasted page break is kept', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    const ok = await page.evaluate(() => {
      const pm = document.querySelector('.ProseMirror') as {
        editor?: { commands: { setContent: (html: string) => void; setTextSelection: (pos: number) => void } };
      } | null;
      if (!pm?.editor) return false;
      pm.editor.commands.setContent('<p>Unu</p><p>Doi</p>');
      pm.editor.commands.setTextSelection(4); // end of "Unu"
      return true;
    });
    expect(ok).toBe(true);

    await page.evaluate(() => {
      const target = document.querySelector('.pf-doc-editor');
      if (!target) return;
      const dt = new DataTransfer();
      dt.setData(
        'text/html',
        '<p>Lipit</p><div data-page-break="true" class="pf-manual-break"></div><p>Dupa salt</p>',
      );
      target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    });

    await expect(editor.locator(':scope > div[data-page-break]')).toHaveCount(1);
    const order = await editor.evaluate((el) =>
      Array.from(el.children)
        .map((child) => {
          if (child.hasAttribute('data-page-break')) return 'pageBreak';
          if (child.tagName === 'P') return (child.textContent ?? '').trim();
          return null;
        })
        .filter((x): x is string => Boolean(x)),
    );
    const breakIdx = order.indexOf('pageBreak');
    const lipitIdx = order.findIndex((t) => t.includes('Lipit'));
    const dupaIdx = order.findIndex((t) => t.includes('Dupa salt'));
    expect(breakIdx).toBeGreaterThan(-1);
    expect(lipitIdx).toBeGreaterThan(-1);
    expect(dupaIdx).toBeGreaterThan(-1);
    expect(lipitIdx).toBeLessThan(breakIdx);
    expect(breakIdx).toBeLessThan(dupaIdx);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Writer: page break pasted into a table cell is dropped', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Scriitor/ }).click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    const ok = await page.evaluate(() => {
      const pm = document.querySelector('.ProseMirror') as {
        editor?: { commands: { setContent: (html: string) => void } };
      } | null;
      if (!pm?.editor) return false;
      pm.editor.commands.setContent(`
        <table>
          <tbody>
            <tr><td><p>R1C1</p></td><td><p>R1C2</p></td></tr>
            <tr><td><p>R2C1</p></td><td><p>R2C2</p></td></tr>
            <tr><td><p>R3C1</p></td><td><p>R3C2</p></td></tr>
          </tbody>
        </table>
      `);
      return true;
    });
    expect(ok).toBe(true);

    await editor.locator('table tr').nth(1).locator('td').nth(0).click();
    await page.evaluate(() => {
      const target = document.querySelector('.pf-doc-editor');
      if (!target) return;
      const dt = new DataTransfer();
      dt.setData(
        'text/html',
        '<p>Lipit</p><div data-page-break="true" class="pf-manual-break"></div><p>Dupa salt</p>',
      );
      target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    });

    await expect(editor.locator('table')).toHaveCount(1);
    await expect(editor.locator('table tr')).toHaveCount(3);
    await expect(editor.locator('div[data-page-break]')).toHaveCount(0);
    await expect(editor).toContainText('Lipit');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Writer Markdown: visual formatting produces correct Markdown source', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-md-e2e-'));
  const mdPath = path.join(workDir, 'visual.md');
  fs.writeFileSync(mdPath, 'alpha beta gamma delta epsilon\n', 'utf8');

  const { app, page, tmpDir } = await launchApp([mdPath]);
  try {
    const editor = page.locator('.ProseMirror');
    await expect(editor).toBeVisible();
    await expect(editor).toContainText('alpha beta gamma delta epsilon');

    // Helper to select an exact word inside the first paragraph
    const selectWord = async (word: string) => {
      const ok = await page.evaluate((target) => {
        const pm = document.querySelector('.ProseMirror') as {
          editor?: {
            state: { doc: { textBetween: (a: number, b: number) => string; content: { size: number } } };
            commands: { setTextSelection: (range: { from: number; to: number }) => void };
          };
        } | null;
        if (!pm?.editor) return false;
        const text = pm.editor.state.doc.textBetween(1, pm.editor.state.doc.content.size, '\n');
        const idx = text.indexOf(target);
        if (idx < 0) return false;
        pm.editor.commands.setTextSelection({ from: idx + 1, to: idx + 1 + target.length });
        return true;
      }, word);
      expect(ok).toBe(true);
    };

    // 5. Underline button is disabled with tooltip and Ctrl+U adds no <u>
    const underlineBtn = page.locator(
      'button[title="Nu există în Markdown — salvează ca .docx pentru această formatare"]',
    ).nth(2);
    // Find specifically the underline button by its SVG/class or check all disabled buttons include underline
    await selectWord('alpha');
    const underlineDisabled = await page.evaluate(() => {
      const btns = Array.from(document.querySelectorAll('button[disabled]'));
      return btns.some(
        (b) =>
          b.getAttribute('title') ===
            'Nu există în Markdown — salvează ca .docx pentru această formatare' &&
          b.querySelector('svg.lucide-underline'),
      );
    });
    expect(underlineDisabled).toBe(true);
    void underlineBtn;
    await page.keyboard.press('Control+u');
    await expect(editor.locator('u')).toHaveCount(0);
    await page.keyboard.press('Control+Shift+h');
    await expect(editor.locator('mark')).toHaveCount(0);

    // 2. Select beta -> Bold; gamma -> Italic; delta -> Strike; epsilon -> Link
    await selectWord('beta');
    await page.locator('button[title="Aldin (Ctrl+B)"]').click();

    await selectWord('gamma');
    await page.locator('button[title="Cursiv (Ctrl+I)"]').click();

    await selectWord('delta');
    await page.locator('button[title="Tăiat"]').click();

    await selectWord('epsilon');
    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.locator('button[title="Inserează sau editează link"]').click();
    const linkInput = page.locator('input[placeholder="https://exemplu.ro"]');
    await expect(linkInput).toBeVisible();
    await linkInput.fill('https://exemplu.ro');
    await page.getByRole('button', { name: 'Aplică link' }).click();
    await expect(editor.locator('a[href="https://exemplu.ro"]')).toContainText('epsilon');
    await expect(editor).toBeFocused();

    // Add heading line, bullet list of 2 items, and 2x2 table with | in one cell
    await page.keyboard.press('ArrowRight');
    await page.keyboard.press('Enter');
    await page.getByRole('button', { name: 'Acasă' }).click();
    await page.getByTestId('pf-docs-style-select').selectOption('h1');
    await expect(editor.locator('h1')).toHaveCount(1);
    await editor.locator('h1').click();
    await page.keyboard.type('Titlu nou');
    await page.keyboard.press('Enter');

    await page.locator('button[title="Listă cu marcatori"]').click();
    await page.keyboard.type('Primul item');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Al doilea item');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Enter');

    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.getByTestId('pf-table-picker-btn').click();
    await page.getByRole('button', { name: 'Tabel 2×2' }).click();
    await expect(editor.locator('table')).toHaveCount(1);
    await editor.locator('table tr').nth(0).locator('th, td').nth(0).click();
    await page.keyboard.type('ColA');
    await editor.locator('table tr').nth(0).locator('th, td').nth(1).click();
    await page.keyboard.type('ColB');
    await editor.locator('table tr').nth(1).locator('th, td').nth(0).click();
    await page.keyboard.type('a | b');
    await editor.locator('table tr').nth(1).locator('th, td').nth(1).click();
    await page.keyboard.type('c');

    // 3. Switch to Sursă mode and assert exact Markdown substrings
    await page.getByTestId('pf-md-mode-source').click();
    const sourceArea = page.getByTestId('pf-md-source-editor');
    await expect(sourceArea).toBeVisible();
    const src = await sourceArea.inputValue();
    expect(src).toContain('**beta**');
    expect(src).toContain('*gamma*');
    expect(src).toContain('~~delta~~');
    expect(src).toContain('[epsilon](');
    expect(src).toContain('# Titlu nou');
    expect(src).toContain('- Primul item');
    expect(src).toContain('\\|');

    // 4. Save, close, reopen, verify formatting in visual mode
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    await page.getByTestId('pf-md-source-save-btn').click();
    await expect(page.locator('footer')).toContainText(/Salvat la \d{2}:\d{2}/);
  } finally {
    await closeApp(app, tmpDir);
  }

  const reopened = await launchApp([mdPath]);
  try {
    const editor = reopened.page.locator('.ProseMirror');
    await expect(editor).toBeVisible();
    await expect(editor.locator('strong')).toContainText('beta');
    await expect(editor.locator('em')).toContainText('gamma');
    await expect(editor.locator('s')).toContainText('delta');
    await expect(editor.locator('a[href="https://exemplu.ro"]')).toContainText('epsilon');
    await expect(editor.locator('h1')).toContainText('Titlu nou');
    await expect(editor.locator('ul li')).toHaveCount(2);
    await expect(editor.locator('table tr').first().locator('th, td')).toHaveCount(2);
  } finally {
    await closeApp(reopened.app, reopened.tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Writer Markdown: clean paste strips unsupported formatting and unchanged save skips rewrite', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-md-t67-'));
  const mdPath = path.join(workDir, 'unchanged.md');
  const originalContent = '* item\n\n__x__\n';
  fs.writeFileSync(mdPath, originalContent, 'utf8');
  const mtimeBefore = fs.statSync(mdPath).mtimeMs;

  const { app, page, tmpDir } = await launchApp([mdPath]);
  try {
    const editor = page.locator('.ProseMirror');
    await expect(editor).toBeVisible();

    // T7: Ctrl+S with no edit does not rewrite the file
    await page.keyboard.press('Control+s');
    await expect(page.locator('footer')).toContainText(/Salvat la \d{2}:\d{2}/);
    expect(fs.readFileSync(mdPath, 'utf8')).toBe(originalContent);
    expect(fs.statSync(mdPath).mtimeMs).toBe(mtimeBefore);

    // T6: paste with <u> and <span style="color:red"> strips unsupported marks and shows notice
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Enter');
    await page.evaluate(() => {
      const target = document.querySelector('.pf-doc-editor');
      if (!target) return;
      const dt = new DataTransfer();
      dt.setData('text/html', '<p><u>a</u> <span style="color:red">b</span></p>');
      target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    });
    await expect(editor).toContainText('a b');
    await expect(editor.locator('u')).toHaveCount(0);
    await expect(page.locator('footer')).toContainText(
      'Formatările fără echivalent în Markdown au fost eliminate la lipire.',
    );

    // T7: after editing, save writes the file with accepted normalizations
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    await page.keyboard.press('Control+s');
    await expect(page.locator('footer')).toContainText(/Salvat la \d{2}:\d{2}/);
    const saved = fs.readFileSync(mdPath, 'utf8');
    expect(saved).toContain('- item');
    expect(saved).toContain('**x**');
    expect(saved).toContain('a b');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('PDF: fast rotate and undo cycles never crash the module', async () => {
  test.setTimeout(120_000);
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pdf-s2-'));
  const pdfCopy = path.join(workDir, 'sample-copy.pdf');
  fs.copyFileSync(SAMPLE_PDF, pdfCopy);

  const { app, page, tmpDir } = await launchApp([pdfCopy]);
  const pageErrors: string[] = [];
  page.on('pageerror', (err) => pageErrors.push(err.message));

  try {
    await expect(page.locator('.pdfViewer .page').first()).toBeVisible({ timeout: 15_000 });
    const rotateBtn = page.locator('button[aria-label="Rotește pagina la dreapta"]');

    for (let i = 0; i < 15; i++) {
      await rotateBtn.click();
      await expect(rotateBtn).toBeEnabled();
      await page.keyboard.press('Control+z');
      await expect(rotateBtn).toBeEnabled();
      await rotateBtn.click();
      await expect(rotateBtn).toBeEnabled();
    }

    await expect(page.getByText('A apărut o eroare în modul')).toHaveCount(0);
    expect(pageErrors).toEqual([]);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('67. Tabel RC1: inserare și ștergere de rânduri și coloane, cu formule, Undo și salvare .xlsx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'rc1-structure.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // 1. Type 10, 20, 30 in A1-A3 and =SUM(A1:A3) in A4 -> A4 shows 60
    const setCell = async (r: number, c: number, addr: string, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await expect(page.getByTestId('pf-cell-address')).toHaveText(addr);
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };
    await setCell(0, 0, 'A1', '10');
    await setCell(1, 0, 'A2', '20');
    await setCell(2, 0, 'A3', '30');
    await setCell(3, 0, 'A4', '=SUM(A1:A3)');
    await expect(page.getByTestId('pf-sheet-cell-3-0')).toHaveText('60');

    // 2. Right-click A2 -> pf-sheet-insert-row-above
    await page.getByTestId('pf-sheet-cell-1-0').click({ button: 'right' });
    await expect(page.getByTestId('pf-sheet-context-menu')).toBeVisible();
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('20');
    await expect(page.getByTestId('pf-sheet-cell-4-0')).toHaveText('60');
    await page.getByTestId('pf-sheet-cell-4-0').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=SUM(A1:A4)');

    // 3. Type 5 in the new A2 -> A5 shows 65
    await setCell(1, 0, 'A2', '5');
    await expect(page.getByTestId('pf-sheet-cell-4-0')).toHaveText('65');

    // 4. Select A2-A3, use ribbon pf-sheet-rc-btn -> pf-sheet-rc-delete-rows -> A3 shows 40, =SUM(A1:A2)
    await page.getByTestId('pf-sheet-cell-1-0').click();
    await page.getByTestId('pf-sheet-cell-2-0').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-rc-btn').click();
    await page.getByTestId('pf-sheet-rc-delete-rows').click();
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('40');
    await page.getByTestId('pf-sheet-cell-2-0').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=SUM(A1:A2)');

    // 5. Ctrl+Z -> A5=65; Ctrl+Y -> A3=40
    await page.keyboard.press('Control+z');
    await expect(page.getByTestId('pf-sheet-cell-4-0')).toHaveText('65');
    await page.keyboard.press('Control+y');
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('40');

    // 6. Column check: B1=1, C1==B1*2, insert col left of B -> D1=2, =C1*2
    await setCell(0, 1, 'B1', '1');
    await setCell(0, 2, 'C1', '=B1*2');
    await expect(page.getByTestId('pf-sheet-cell-0-2')).toHaveText('2');
    await page.getByTestId('pf-sheet-cell-0-1').click({ button: 'right' });
    await page.getByTestId('pf-sheet-insert-col-left').click();
    await expect(page.getByTestId('pf-sheet-cell-0-3')).toHaveText('2');
    await page.getByTestId('pf-sheet-cell-0-3').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=C1*2');

    // 7. Delete the column that holds 1 (C1) -> formula cell (now C1) shows #REF!
    await page.getByTestId('pf-sheet-cell-0-2').click({ button: 'right' });
    await page.getByTestId('pf-sheet-delete-cols').click();
    await expect(page.getByTestId('pf-sheet-cell-0-2')).toHaveText('#REF!');

    // 8. Save to temp .xlsx and verify sheet1.xml contains shifted formula and #REF! formula
    await mockSaveDialog(app, [outXlsx]);
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('rc1-structure.xlsx');
    const zip = await JSZip.loadAsync(fs.readFileSync(outXlsx));
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')?.async('string');
    expect(sheetXml).toBeTruthy();
    expect(sheetXml!).toContain('SUM(A1:A2)');
    expect(sheetXml!).toContain('#REF!');

    // 8b. Select AZ1 -> insert-col-right is disabled, insert-col-left is enabled
    // Se desenează doar coloanele din fereastră: întâi se derulează la antetul coloanei.
    await page.getByTestId('pf-sheet-col-header-51').scrollIntoViewIfNeeded();
    const az1Cell = page.getByTestId('pf-sheet-cell-0-51');
    await az1Cell.scrollIntoViewIfNeeded();
    await az1Cell.click();
    await page.getByTestId('pf-sheet-rc-btn').click();
    await expect(page.getByTestId('pf-sheet-rc-insert-col-right')).toBeDisabled();
    await expect(page.getByTestId('pf-sheet-rc-insert-col-left')).toBeEnabled();
    await page.keyboard.press('Escape');

    // 9. Activate filter -> actions disabled; clear filter -> actions enabled
    await page.getByTestId('pf-sheet-filter-btn').click();
    await page.getByTestId('pf-sheet-filter-mode').selectOption('gt');
    await page.getByTestId('pf-sheet-filter-input').fill('0');
    await page.getByTestId('pf-sheet-filter-apply-btn').click();

    await page.getByTestId('pf-sheet-rc-btn').click();
    await expect(page.getByTestId('pf-sheet-rc-insert-row-above')).toBeDisabled();
    await expect(page.getByTestId('pf-sheet-rc-delete-cols')).toBeDisabled();
    await page.keyboard.press('Escape');

    await page.getByTestId('pf-sheet-filter-clear-btn').click();
    await page.getByTestId('pf-sheet-rc-btn').click();
    await expect(page.getByTestId('pf-sheet-rc-insert-row-above')).toBeEnabled();
    await expect(page.getByTestId('pf-sheet-rc-delete-cols')).toBeEnabled();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('68. Prezentări TR1: tranziții (Estompare, Împingere), Aplică la toate, prezentare și round-trip .pptx', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-tr1-'));
  const outPptx = path.join(workDir, 'tranzitii.pptx');
  const altPptx = path.join(workDir, 'tranzitii-alt.pptx');

  const s1 = await launchApp();
  try {
    const { app, page } = s1;
    await page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // 1. Two slides
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);

    // 2. Set fade on slide 2
    await page.getByTestId('pf-slide-thumb').nth(1).click();
    await page.getByTestId('pf-slide-transition-select').selectOption('fade');
    await expect(
      page.getByTestId('pf-slide-thumb').nth(1).getByTestId('pf-slide-thumb-transition'),
    ).toBeVisible();
    await expect(
      page.getByTestId('pf-slide-thumb').nth(0).getByTestId('pf-slide-thumb-transition'),
    ).toHaveCount(0);

    // 3. Undo / Redo
    await page.keyboard.press('Control+z');
    await expect(page.getByTestId('pf-slide-transition-select')).toHaveValue('none');
    await expect(
      page.getByTestId('pf-slide-thumb').nth(1).getByTestId('pf-slide-thumb-transition'),
    ).toHaveCount(0);
    await page.keyboard.press('Control+y');
    await expect(page.getByTestId('pf-slide-transition-select')).toHaveValue('fade');
    await expect(
      page.getByTestId('pf-slide-thumb').nth(1).getByTestId('pf-slide-thumb-transition'),
    ).toBeVisible();

    // 4. Presentation mode from slide 1
    await page.getByTestId('pf-slide-thumb').nth(0).click();
    await page.getByTestId('pf-slide-present-btn').click();
    await expect(page.getByTestId('pf-slide-presenter')).toBeVisible();
    const scaledContainer = page.locator('[data-testid="pf-slide-presenter"] [data-transition]');
    await expect(scaledContainer).toHaveAttribute('data-transition', 'none');
    await page.keyboard.press('ArrowRight');
    await expect(scaledContainer).toHaveAttribute('data-transition', 'fade');
    await page.keyboard.press('ArrowLeft');
    await expect(scaledContainer).toHaveAttribute('data-transition', 'none');
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('pf-slide-presenter')).toHaveCount(0);

    // 5. Push and "Aplică la toate"
    await page.getByTestId('pf-slide-thumb').nth(1).click();
    await page.getByTestId('pf-slide-transition-select').selectOption('push');
    await page.getByTestId('pf-slide-transition-all').click();
    await expect(
      page.getByTestId('pf-slide-thumb').nth(0).getByTestId('pf-slide-thumb-transition'),
    ).toBeVisible();
    await expect(
      page.getByTestId('pf-slide-thumb').nth(1).getByTestId('pf-slide-thumb-transition'),
    ).toBeVisible();

    // 9 (run before export/close): Reduced motion
    await page.emulateMedia({ reducedMotion: 'reduce' });
    await page.getByTestId('pf-slide-thumb').nth(0).click();
    await page.getByTestId('pf-slide-present-btn').click();
    await page.keyboard.press('ArrowRight');
    await expect(scaledContainer).toHaveAttribute('data-transition', 'none');
    await page.keyboard.press('Escape');
    await page.emulateMedia({ reducedMotion: 'no-preference' });

    // 6. Export .pptx and verify XML with JSZip
    await mockSaveDialog(app, [outPptx]);
    await page.getByTestId('pf-slide-save-btn').click();
    await expect.poll(() => fs.existsSync(outPptx), { timeout: 15_000 }).toBe(true);
  } finally {
    await closeApp(s1.app, s1.tmpDir);
  }

  const exportedZip = await JSZip.loadAsync(fs.readFileSync(outPptx));
  for (const slideName of ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml']) {
    const xml = await exportedZip.file(slideName)?.async('string');
    expect(xml).toBeTruthy();
    expect(xml!).toContain('<p:push dir="l"/>');
    const cSldEndIdx = xml!.indexOf('</p:cSld>');
    const trIdx = xml!.indexOf('<p:transition');
    expect(cSldEndIdx).toBeGreaterThan(-1);
    expect(trIdx).toBeGreaterThan(cSldEndIdx);
  }

  // 7. Reimport and verify both slides have push
  const s2 = await launchApp([outPptx]);
  try {
    await expect(s2.page.getByTestId('pf-slide-board')).toBeVisible();
    await expect(s2.page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await s2.page.getByTestId('pf-slide-thumb').nth(0).click();
    await expect(s2.page.getByTestId('pf-slide-transition-select')).toHaveValue('push');
    await s2.page.getByTestId('pf-slide-thumb').nth(1).click();
    await expect(s2.page.getByTestId('pf-slide-transition-select')).toHaveValue('push');
  } finally {
    await closeApp(s2.app, s2.tmpDir);
  }

  // 8. Import PowerPoint 2010+ style mc:AlternateContent transition on slide 1
  const altZip = await JSZip.loadAsync(fs.readFileSync(outPptx));
  let slide1Xml = (await altZip.file('ppt/slides/slide1.xml')?.async('string'))!;
  if (!slide1Xml.includes('xmlns:mc=')) {
    slide1Xml = slide1Xml.replace(
      '<p:sld ',
      '<p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" ',
    );
  }
  slide1Xml = slide1Xml.replace(
    /<p:transition\b[^>]*>[\s\S]*?<\/p:transition>/i,
    '<mc:AlternateContent><mc:Choice Requires="p14"><p:transition spd="med"><p14:prism/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>',
  );
  altZip.file('ppt/slides/slide1.xml', slide1Xml);
  fs.writeFileSync(altPptx, await altZip.generateAsync({ type: 'nodebuffer' }));

  const s3 = await launchApp();
  try {
    await s3.app.evaluate(async ({ dialog }, openPath) => {
      (globalThis as unknown as { __warnBoxCalled?: boolean }).__warnBoxCalled = false;
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
      dialog.showMessageBox = async () => {
        (globalThis as unknown as { __warnBoxCalled?: boolean }).__warnBoxCalled = true;
        return { response: 1, checkboxChecked: false };
      };
    }, altPptx);
    await s3.page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(s3.page.getByTestId('pf-slide-board')).toBeVisible();
    await expect(s3.page.getByTestId('pf-slide-transition-select')).toHaveValue('fade');

    await s3.page.keyboard.press('Control+s');
    await expect(s3.page.getByTestId('pf-toast')).toContainText('Salvat:', { timeout: 30_000 });
    const warnCalled = await s3.app.evaluate(
      () => (globalThis as unknown as { __warnBoxCalled?: boolean }).__warnBoxCalled,
    );
    expect(warnCalled).toBe(false);
  } finally {
    await closeApp(s3.app, s3.tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('69. Prezentări PH1: textele implicite sunt indicații (nu se exportă, nu se lipesc de text)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-ph1-'));
  const outPptx = path.join(workDir, 'ph1-test.pptx');

  const s1 = await launchApp();
  try {
    const { app, page } = s1;
    await page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // 1. New deck: first box has data-placeholder="Titlul prezentării", innerText has no "Titlul prezentării"
    const firstBox = page.getByTestId('pf-slide-box').first();
    await expect(firstBox.locator('[data-placeholder="Titlul prezentării"]')).toBeVisible();
    const initialInnerText = await firstBox.evaluate((el) => (el as HTMLElement).innerText.trim());
    expect(initialInnerText).not.toContain('Titlul prezentării');

    // 2. Typing replaces the hint
    await firstBox.locator('.pf-slide-tiptap').click();
    await page.keyboard.type('Fotosinteza');
    await expect(firstBox.locator('.pf-slide-tiptap')).toHaveText('Fotosinteza');
    await expect(firstBox.locator('[data-placeholder]')).toHaveCount(0);

    // 3. New slide + new text box
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await page.getByTestId('pf-add-textbox-btn').click();
    const addedBox = page.getByTestId('pf-slide-box').last();
    await addedBox.locator('.pf-slide-tiptap').click();
    await page.keyboard.type('Test');
    await expect(addedBox.locator('.pf-slide-tiptap')).toHaveText('Test');
    const addedText = await addedBox.locator('.pf-slide-tiptap').innerText();
    expect(addedText.trim()).toBe('Test');
    expect(addedText).not.toContain('Scrie aici');

    // 4. Thumbnail of slide 2: contains Test, no Titlu slide, no Primul punct, no li
    const thumb2 = page.getByTestId('pf-slide-thumb').nth(1);
    await expect(thumb2).toContainText('Test');
    await expect(thumb2).not.toContainText('Titlu slide');
    await expect(thumb2).not.toContainText('Primul punct');
    await expect(thumb2.locator('li')).toHaveCount(0);

    // 5. Presentation on slide 2
    await page.getByTestId('pf-slide-present-btn').click();
    const presenter = page.getByTestId('pf-slide-presenter');
    await expect(presenter).toBeVisible();
    await expect(presenter).toContainText('Test');
    await expect(presenter).not.toContainText('Titlu slide');
    await expect(presenter).not.toContainText('Primul punct');
    await expect(presenter.locator('li')).toHaveCount(0);
    await page.keyboard.press('Escape');
    await expect(presenter).toHaveCount(0);

    // 5b. PH1.1: typing into a list box shows listStyleType === 'disc' in editor, thumbnail, and presenter
    const bodyListBox = page.getByTestId('pf-slide-box').nth(1);
    // Aproape de marginea de jos, sub caseta adăugată, oricât de mare e diapozitivul pe ecran.
    const listArea = (await bodyListBox.locator('.pf-slide-tiptap').boundingBox())!;
    await page.mouse.click(listArea.x + listArea.width * 0.1, listArea.y + listArea.height * 0.85);
    await page.keyboard.type('Punct listă');
    await expect(bodyListBox.locator('li')).toHaveCount(1);
    expect(
      await bodyListBox.locator('li').evaluate((el) => getComputedStyle(el).listStyleType),
    ).toBe('disc');
    await expect(thumb2.locator('li')).toHaveCount(1);
    expect(
      await thumb2.locator('li').evaluate((el) => getComputedStyle(el).listStyleType),
    ).toBe('disc');
    await page.getByTestId('pf-slide-present-btn').click();
    await expect(presenter).toBeVisible();
    await expect(presenter.locator('li')).toHaveCount(1);
    expect(
      await presenter.locator('li').evaluate((el) => getComputedStyle(el).listStyleType),
    ).toBe('disc');
    await page.keyboard.press('Escape');
    await expect(presenter).toHaveCount(0);

    // 6. Export .pptx and verify XML with JSZip
    await mockSaveDialog(app, [outPptx]);
    await page.getByTestId('pf-slide-save-btn').click();
    await expect.poll(() => fs.existsSync(outPptx), { timeout: 15_000 }).toBe(true);
  } finally {
    await closeApp(s1.app, s1.tmpDir);
  }

  const zip = await JSZip.loadAsync(fs.readFileSync(outPptx));
  const slide1Xml = (await zip.file('ppt/slides/slide1.xml')?.async('string')) ?? '';
  const slide2Xml = (await zip.file('ppt/slides/slide2.xml')?.async('string')) ?? '';
  expect(slide1Xml).toContain('Fotosinteza');
  expect(slide2Xml).toContain('Test');
  for (const xml of [slide1Xml, slide2Xml]) {
    expect(xml).not.toContain('Titlul prezentării');
    expect(xml).not.toContain('Nume elev');
    expect(xml).not.toContain('Titlu slide');
    expect(xml).not.toContain('Primul punct');
    expect(xml).not.toContain('Scrie aici');
  }

  // 7. Reimport: 2 slides, Fotosinteza on slide 1, no data-placeholder anywhere
  const s2 = await launchApp([outPptx]);
  try {
    await expect(s2.page.getByTestId('pf-slide-board')).toBeVisible();
    await expect(s2.page.getByTestId('pf-slide-thumb')).toHaveCount(2);
    await expect(s2.page.getByTestId('pf-slide-board')).toContainText('Fotosinteza');
    await expect(s2.page.locator('[data-placeholder]')).toHaveCount(0);
  } finally {
    await closeApp(s2.app, s2.tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('70. Tabel XS1: formule între foi (calcul, inserare, redenumire, ștergere, .xlsx)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-xs1-'));
  const outXlsx = path.join(workDir, 'xs1-foi-legate.xlsx');

  const s1 = await launchApp();
  try {
    const { app, page } = s1;
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    const setCell = async (r: number, c: number, addr: string, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await expect(page.getByTestId('pf-cell-address')).toHaveText(addr);
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };
    const tabBtn = (name: string) => page.getByRole('button', { name, exact: true });
    const deleteTabBtn = (name: string) =>
      page
        .locator('div.inline-flex', { has: page.getByRole('button', { name, exact: true }) })
        .getByTitle('Șterge foaia');

    // 1. New workbook: Foaia 1 A1=10, A2=20 -> add Foaia 2 -> formulas
    await setCell(0, 0, 'A1', '10');
    await setCell(1, 0, 'A2', '20');

    await page.getByTestId('pf-add-sheet-btn').click();
    await expect(tabBtn('Foaia 2')).toBeVisible();

    await setCell(0, 0, 'A1', "='Foaia 1'!A1*2");
    await setCell(1, 0, 'A2', "=SUM('Foaia 1'!A1:A2)");
    await setCell(2, 0, 'A3', '=Lipsa!A1');
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('20');
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('30');
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('#REF!');

    // 2. Recalculation: Foaia 1 A1=15 -> Foaia 2 A1=30, A2=35
    await tabBtn('Foaia 1').click();
    await setCell(0, 0, 'A1', '15');
    await tabBtn('Foaia 2').click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('30');
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('35');

    // 3. Insert row above row 1 in Foaia 1 -> Foaia 2 A1='Foaia 1'!A2*2 (30), A2=SUM('Foaia 1'!A2:A3)
    await tabBtn('Foaia 1').click();
    await page.getByTestId('pf-sheet-cell-0-0').click({ button: 'right' });
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await tabBtn('Foaia 2').click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('30');
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue("='Foaia 1'!A2*2");
    await page.getByTestId('pf-sheet-cell-1-0').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue("=SUM('Foaia 1'!A2:A3)");

    // 4. Rename Foaia 1 -> Date; then try invalid rename to Foaia 2
    await tabBtn('Foaia 1').dblclick();
    const renameInput = page.getByTestId('pf-sheet-tab-rename-input');
    await expect(renameInput).toBeVisible();
    await renameInput.fill('Date');
    await renameInput.press('Enter');
    await expect(tabBtn('Date')).toBeVisible();

    await tabBtn('Foaia 2').click();
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=Date!A2*2');
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('30');

    await tabBtn('Date').dblclick();
    await expect(renameInput).toBeVisible();
    await renameInput.fill('Foaia 2');
    await renameInput.press('Enter');
    await expect(page.getByTestId('pf-sheet-structure-notice')).toBeVisible();
    await expect(tabBtn('Date')).toBeVisible();

    // 5. Cycle across sheets -> #CIRC! in both, then clear
    await tabBtn('Date').click();
    await setCell(0, 1, 'B1', "='Foaia 2'!B1");
    await tabBtn('Foaia 2').click();
    await setCell(0, 1, 'B1', '=Date!B1');
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('#CIRC!');
    await tabBtn('Date').click();
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('#CIRC!');

    await setCell(0, 1, 'B1', '');
    await tabBtn('Foaia 2').click();
    await setCell(0, 1, 'B1', '');

    // 6. Save as .xlsx and verify with JSZip
    await mockSaveDialog(app, [outXlsx]);
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('Salvat:', { timeout: 30_000 });
  } finally {
    await closeApp(s1.app, s1.tmpDir);
  }

  const zip = await JSZip.loadAsync(fs.readFileSync(outXlsx));
  const workbookXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  expect(workbookXml).toContain('name="Date"');
  expect(workbookXml).toContain('name="Foaia 2"');
  const sheet2Xml = (await zip.file('xl/worksheets/sheet2.xml')?.async('string')) ?? '';
  expect(sheet2Xml).toContain('<f>Date!A2*2</f>');

  // Reopen .xlsx: same formulas, same values, then test 7 (delete + Ctrl+Z) and 8 (unique names)
  const s2 = await launchApp([outXlsx]);
  try {
    const { page } = s2;
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();
    const tabBtn = (name: string) => page.getByRole('button', { name, exact: true });
    const deleteTabBtn = (name: string) =>
      page
        .locator('div.inline-flex', { has: page.getByRole('button', { name, exact: true }) })
        .getByTitle('Șterge foaia');

    await tabBtn('Foaia 2').click();
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=Date!A2*2');
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('30');

    // 7. Delete Date -> Foaia 2!A1 shows #REF! and notice appears; Ctrl+Z restores Date and 30
    await deleteTabBtn('Date').click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('#REF!');
    await expect(page.getByTestId('pf-sheet-structure-notice')).toContainText('#REF!');

    await page.keyboard.press('Control+z');
    await expect(tabBtn('Date')).toBeVisible();
    await tabBtn('Foaia 2').click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('30');

    // 8. Unique names: add two sheets, delete middle, add another -> all tab names unique
    await page.getByTestId('pf-add-sheet-btn').click();
    await page.getByTestId('pf-add-sheet-btn').click();
    await deleteTabBtn('Foaia 3').click();
    await page.getByTestId('pf-add-sheet-btn').click();
    const tabBar = page.getByTestId('pf-add-sheet-btn').locator('..');
    const tabNames = await tabBar.locator('div > button:first-child').allInnerTexts();
    const filtered = tabNames.map((n) => n.trim()).filter(Boolean);
    expect(new Set(filtered).size).toBe(filtered.length);
  } finally {
    await closeApp(s2.app, s2.tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('71. Prezentări SB1: casetă golită își păstrează forma; bulina goală e gri', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Prezentări/ }).click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // 1. New presentation, title box (h1, centred)
    const titleBox = page.getByTestId('pf-slide-box').nth(0);
    const titleEd = titleBox.locator('.pf-slide-tiptap');
    await titleEd.click();
    await page.keyboard.type('Abc');
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Backspace');
    await expect(titleEd.locator('h1')).toHaveCount(1);
    expect(await titleEd.locator('h1').evaluate((el) => (el as HTMLElement).style.textAlign)).toBe('center');
    await expect(titleEd.locator('[data-placeholder="Titlul prezentării"]')).toBeVisible();

    await page.keyboard.type('X');
    await expect(titleEd.locator('h1')).toHaveText('X');

    await page.keyboard.press('Control+a');
    await page.keyboard.type('Y');
    await expect(titleEd.locator('h1')).toHaveText('Y');

    await page.keyboard.press('Control+a');
    await page.keyboard.press('Control+x');
    await expect(titleEd.locator('h1')).toHaveCount(1);
    await expect(titleEd.locator('h1')).toHaveText('');

    await page.keyboard.press('Backspace');
    await page.keyboard.press('Backspace');
    await expect(titleEd.locator('h1')).toHaveCount(1);

    // 1b. SB1.1: empty lines (Enter, Enter -> Backspace, Backspace) and line break (Shift+Enter -> Backspace)
    await page.keyboard.press('Enter');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Backspace');
    await page.keyboard.press('Backspace');
    await expect(titleEd.locator('h1')).toHaveCount(1);
    await expect(titleEd.locator('p')).toHaveCount(0);
    expect(await titleEd.locator('h1').evaluate((el) => (el as HTMLElement).style.textAlign)).toBe('center');

    await page.keyboard.press('Shift+Enter');
    await page.keyboard.press('Backspace');
    await expect(titleEd.locator('h1')).toHaveCount(1);
    await expect(titleEd.locator('br:not(.ProseMirror-trailingBreak)')).toHaveCount(0);

    await page.keyboard.press('Backspace');
    await expect(titleEd.locator('h1')).toHaveCount(1);
    await expect(titleEd.locator('[data-placeholder="Titlul prezentării"]')).toBeVisible();

    // 2. Subtitle: type, then Ctrl+A, Delete -> empty p with text-align: center
    const subBox = page.getByTestId('pf-slide-box').nth(1);
    const subEd = subBox.locator('.pf-slide-tiptap');
    await subEd.click();
    await page.keyboard.type('Elev');
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Delete');
    await expect(subEd.locator('p')).toHaveCount(1);
    expect(await subEd.locator('p').evaluate((el) => (el as HTMLElement).style.textAlign)).toBe('center');

    // 3. New slide: bullet colour, body list shape, title h2
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);

    const s2TitleEd = page.getByTestId('pf-slide-box').nth(0).locator('.pf-slide-tiptap');
    const s2BodyEd = page.getByTestId('pf-slide-box').nth(1).locator('.pf-slide-tiptap');

    // Empty body list ::marker colour equals placeholder colour (#94a3b8 = rgb(148, 163, 184))
    const emptyMarkerColor = await s2BodyEd
      .locator('li')
      .evaluate((el) => getComputedStyle(el, '::marker').color);
    const placeholderColor = await s2BodyEd
      .locator('p')
      .evaluate((el) => getComputedStyle(el, '::before').color);
    expect(emptyMarkerColor).toBe(placeholderColor);

    // Body: type a, Enter, b, Ctrl+A, Backspace -> ul > li > p; type c -> ul > li > p('c')
    await s2BodyEd.click();
    await page.keyboard.type('a');
    await page.keyboard.press('Enter');
    await page.keyboard.type('b');
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Backspace');
    await expect(s2BodyEd.locator('ul > li > p')).toHaveCount(1);

    await page.keyboard.type('c');
    await expect(s2BodyEd.locator('ul > li > p')).toHaveText('c');

    // 3b. SB1.1: extra empty bullet removed by Backspace
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Backspace');
    await page.keyboard.type('a');
    await page.keyboard.press('Enter');
    await expect(s2BodyEd.locator('ul > li')).toHaveCount(2);
    await page.keyboard.press('Backspace');
    await expect(s2BodyEd.locator('ul > li')).toHaveCount(1);
    await page.keyboard.press('Backspace');
    await expect(s2BodyEd.locator('ul > li > p')).toHaveCount(1);
    await expect(s2BodyEd.locator('ul > li > p')).toHaveText('a');
    const filledMarkerColor = await s2BodyEd
      .locator('li')
      .evaluate((el) => getComputedStyle(el, '::marker').color);
    const textColor = await s2BodyEd.locator('p').evaluate((el) => getComputedStyle(el).color);
    expect(filledMarkerColor).toBe(textColor);

    // Title (h2): type Cap, Home, Shift+End, Backspace -> empty h2
    await s2TitleEd.click();
    await page.keyboard.type('Cap');
    await page.keyboard.press('Home');
    await page.keyboard.press('Shift+End');
    await page.keyboard.press('Backspace');
    await expect(s2TitleEd.locator('h2')).toHaveCount(1);
    await expect(s2TitleEd.locator('h2')).toHaveText('');

    // 4. Buttons still work: list toggle on empty body box, right align on selected text
    await s2BodyEd.click();
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Backspace');
    await expect(s2BodyEd.locator('ul > li > p')).toHaveCount(1);

    await page.getByTitle('Listă cu puncte').click();
    await expect(s2BodyEd.locator('ul')).toHaveCount(0);
    await page.getByTitle('Listă cu puncte').click();
    await expect(s2BodyEd.locator('ul > li > p')).toHaveCount(1);

    await page.keyboard.type('Aliniat');
    await page.keyboard.press('Control+a');
    await page.getByTitle('Aliniere dreapta').click();
    expect(
      await s2BodyEd.locator('p').evaluate((el) => (el as HTMLElement).style.textAlign),
    ).toBe('right');

    // 5. Undo: switch to slide 1, type Fotosinteza, wait 1.5s, Ctrl+A, Backspace, Ctrl+Z -> h1 Fotosinteza
    await page.getByTestId('pf-slide-thumb').nth(0).click();
    const s1TitleEd = page.getByTestId('pf-slide-box').nth(0).locator('.pf-slide-tiptap');
    await s1TitleEd.click();
    await page.keyboard.type('Fotosinteza');
    await page.waitForTimeout(1500);
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Backspace');
    await expect(s1TitleEd.locator('h1')).toHaveText('');
    await page.keyboard.press('Control+z');
    await expect(s1TitleEd.locator('h1')).toHaveText('Fotosinteza');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('72. PDF: cardul modulului deschide ecranul de start, nu dialogul', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    // Mock dialog.showOpenDialog și numără apelurile în procesul principal
    await app.evaluate(({ dialog }) => {
      const g = globalThis as Record<string, unknown>;
      g.__pdfOpenDialogCalls = 0;
      g.__pdfOpenDialogResult = { canceled: true, filePaths: [] };
      dialog.showOpenDialog = async () => {
        g.__pdfOpenDialogCalls = Number(g.__pdfOpenDialogCalls || 0) + 1;
        return g.__pdfOpenDialogResult as { canceled: boolean; filePaths: string[] };
      };
    });

    // 1. Clic pe cardul PDF din grila „Module” -> ecranul de start, 0 apeluri la dialog
    await page.getByRole('button', { name: /Document \.pdf/ }).click();
    await expect(page.getByTestId('pf-pdf-start-open')).toBeVisible();
    const callsAfterCard = await app.evaluate(
      () => (globalThis as Record<string, unknown>).__pdfOpenDialogCalls,
    );
    expect(callsAfterCard).toBe(0);

    // 2. Mock { canceled: true } -> clic pe pf-pdf-start-open -> 1 apel și rămâne pe ecranul de start
    await page.getByTestId('pf-pdf-start-open').click();
    await expect
      .poll(() =>
        app.evaluate(() => (globalThis as Record<string, unknown>).__pdfOpenDialogCalls),
      )
      .toBe(1);
    await expect(page.getByTestId('pf-pdf-start-open')).toBeVisible();

    // 3. Mock cu SAMPLE_PDF -> clic pe pf-pdf-start-open -> .pdfViewer .page vizibil
    await app.evaluate((_, pdfPath) => {
      const g = globalThis as Record<string, unknown>;
      g.__pdfOpenDialogResult = { canceled: false, filePaths: [pdfPath] };
    }, SAMPLE_PDF);
    await page.getByTestId('pf-pdf-start-open').click();
    await expect(page.locator('.pdfViewer .page').first()).toBeVisible({ timeout: 15_000 });

    // 4. Înapoi la Home -> card PDF -> clic pe pf-pdf-start-images -> modalul „Creează PDF din poze” vizibil; închide-l
    await page.getByTitle('Înapoi la Home').click();
    await expect(page.getByText('CREEAZĂ')).toBeVisible();
    await page.getByRole('button', { name: /Document \.pdf/ }).click();
    await expect(page.getByTestId('pf-pdf-start-images')).toBeVisible();
    await page.getByTestId('pf-pdf-start-images').click();
    const modal = page.getByTestId('pf-images-to-pdf-modal');
    await expect(modal).toBeVisible();
    await expect(modal).toContainText('Creează PDF din poze');
    await modal.getByRole('button', { name: 'Închide' }).click();
    await expect(modal).toBeHidden();

    // 5. „Înapoi la Home” din ecranul de start -> textul CREEAZĂ vizibil
    await page.getByTitle('Înapoi la Home').click();
    await expect(page.getByText('CREEAZĂ')).toBeVisible();
  } finally {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) {
          w.destroy();
        }
      })
      .catch(() => {});
    await closeApp(app, tmpDir);
  }
});

test('73. Tabel V09.1: grafic multi-serie în foaie, mutare cu mouse, Undo/Redo și round-trip .xlsx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'grafic-v09.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };

    await setCell(0, 0, 'Categorie');
    await setCell(0, 1, 'Previzionat (lei)');
    await setCell(0, 2, 'Real (lei)');
    await setCell(1, 0, 'Transport');
    await setCell(1, 1, '1200');
    await setCell(1, 2, '1150');
    await setCell(2, 0, 'Cazare');
    await setCell(2, 1, '2400');
    await setCell(2, 2, '2600');
    await setCell(3, 0, 'Masă');
    await setCell(3, 1, '1500');
    await setCell(3, 2, '1680');

    // Select A1:C4 and open chart modal
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-cell-3-2').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    await expect(page.getByTestId('pf-sheet-chart-modal')).toBeVisible();

    // Title input starts empty with default placeholder from headers (A23)
    const titleInput = page.getByTestId('pf-chart-title-input');
    await expect(titleInput).toHaveValue('');
    await expect(titleInput).toHaveAttribute('placeholder', 'Previzionat (lei) vs Real (lei)');
    await titleInput.fill('Buget vacanță');

    // Insert into sheet
    await page.getByTestId('pf-chart-insert-btn').click();
    await expect(page.getByTestId('pf-sheet-chart-modal')).toBeHidden();

    const chartEl = page.getByTestId('pf-sheet-chart');
    await expect(chartEl).toBeVisible();
    await expect(chartEl.getByTestId('pf-chart-legend')).toContainText('Previzionat (lei)');
    await expect(chartEl.getByTestId('pf-chart-legend')).toContainText('Real (lei)');
    await expect(chartEl.locator('svg rect')).toHaveCount(6);

    // Move chart with stepped mouse drag
    const beforeBox = await chartEl.boundingBox();
    expect(beforeBox).not.toBeNull();
    const cx = beforeBox!.x + beforeBox!.width / 2;
    const cy = beforeBox!.y + 30;
    await page.mouse.move(cx, cy);
    await page.mouse.down();
    await page.mouse.move(cx + 120, cy + 80, { steps: 8 });
    await page.mouse.up();

    const afterBox = await chartEl.boundingBox();
    expect(afterBox).not.toBeNull();
    expect(afterBox!.x).toBeGreaterThan(beforeBox!.x + 40);
    expect(afterBox!.y).toBeGreaterThan(beforeBox!.y + 30);

    // Undo move -> back to original position; second Undo -> removes chart; Redo -> restores chart
    await page.keyboard.press('Control+z');
    await expect
      .poll(async () => Math.round((await chartEl.boundingBox())!.x))
      .toBe(Math.round(beforeBox!.x));

    await page.keyboard.press('Control+z');
    await expect(chartEl).toHaveCount(0);

    await page.keyboard.press('Control+y');
    await expect(chartEl).toHaveCount(1);

    // Opening modal again for a new chart must have empty title input (not "Buget vacanță")
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-cell-3-2').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    await expect(page.getByTestId('pf-chart-title-input')).toHaveValue('');
    await page.getByTestId('pf-chart-cancel-btn').click();

    // Save .xlsx and reopen -> chart returns with 2 series and legend
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outXlsx);

    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outXlsx)).toBe(true);

    // Open saved file via Ctrl+O
    await page.keyboard.press('Control+o');
    await expect(chartEl).toBeVisible();
    await expect(chartEl).toContainText('Buget vacanță');
    await expect(chartEl.getByTestId('pf-chart-legend')).toContainText('Previzionat (lei)');
    await expect(chartEl.getByTestId('pf-chart-legend')).toContainText('Real (lei)');
    await expect(chartEl.locator('svg rect')).toHaveCount(6);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('74. Tabel V09.1-R1: redimensionarea graficului se păstrează la salvare și redeschidere .xlsx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'grafic-resize.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };

    await setCell(0, 0, 'Lună');
    await setCell(0, 1, 'Venit');
    await setCell(1, 0, 'Ian');
    await setCell(1, 1, '100');
    await setCell(2, 0, 'Feb');
    await setCell(2, 1, '200');

    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-cell-2-1').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    await page.getByTestId('pf-chart-insert-btn').click();

    const chartEl = page.getByTestId('pf-sheet-chart');
    await expect(chartEl).toBeVisible();
    const initialBox = await chartEl.boundingBox();
    expect(initialBox).not.toBeNull();

    // Drag resize handle (+120px width, +72px height)
    const handle = chartEl.getByTestId('pf-sheet-chart-resize-handle');
    const hBox = await handle.boundingBox();
    expect(hBox).not.toBeNull();
    const hx = hBox!.x + hBox!.width / 2;
    const hy = hBox!.y + hBox!.height / 2;
    await page.mouse.move(hx, hy);
    await page.mouse.down();
    await page.mouse.move(hx + 120, hy + 72, { steps: 6 });
    await page.mouse.up();

    const resizedBox = await chartEl.boundingBox();
    expect(resizedBox).not.toBeNull();
    expect(resizedBox!.width).toBeGreaterThan(initialBox!.width + 100);
    expect(resizedBox!.height).toBeGreaterThan(initialBox!.height + 50);

    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outXlsx);

    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outXlsx)).toBe(true);

    await page.keyboard.press('Control+o');
    await expect(chartEl).toBeVisible();
    const reopenedBox = await chartEl.boundingBox();
    expect(reopenedBox).not.toBeNull();
    expect(Math.abs(reopenedBox!.width - resizedBox!.width)).toBeLessThanOrEqual(2);
    expect(Math.abs(reopenedBox!.height - resizedBox!.height)).toBeLessThanOrEqual(2);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('75. Tabel V09.2: potrivire automată la dublu-clic, meniu lățime și persistență în .xlsx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'latimi-coloane.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };

    // Put a long text + currency formatted number in column A
    await setCell(0, 0, 'Cheltuieli neprevăzute de vacanță');
    await setCell(1, 0, '1200');
    await page.getByTestId('pf-sheet-cell-1-0').click();
    await page.getByLabel('Format număr').selectOption('currency');
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText(/1\.200,00\s*lei/);

    const beforeW = (await page.getByTestId('pf-sheet-cell-0-0').boundingBox())!.width;
    expect(Math.round(beforeW)).toBe(104);

    // Double-click column A resize handle -> auto-fits wider than 104px
    await page.getByTestId('pf-col-resize-0').dblclick();
    const afterAutoW = (await page.getByTestId('pf-sheet-cell-0-0').boundingBox())!.width;
    expect(afterAutoW).toBeGreaterThan(150);

    // Set column B width via menu "Rânduri și coloane -> Lățime coloană…" to 180px
    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByTestId('pf-sheet-rc-btn').click();
    await page.getByTestId('pf-sheet-rc-col-width').click();
    await expect(page.getByTestId('pf-col-width-modal')).toBeVisible();
    await page.getByTestId('pf-col-width-input').fill('180');
    await page.getByTestId('pf-col-width-apply-btn').click();
    await expect(page.getByTestId('pf-col-width-modal')).toBeHidden();
    const colBW = (await page.getByTestId('pf-sheet-cell-0-1').boundingBox())!.width;
    expect(Math.round(colBW)).toBe(180);

    // Save .xlsx and reopen -> both column widths persist
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outXlsx);

    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outXlsx)).toBe(true);

    await page.keyboard.press('Control+o');
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('Cheltuieli neprevăzute de vacanță');
    const reopenedAW = (await page.getByTestId('pf-sheet-cell-0-0').boundingBox())!.width;
    const reopenedBW = (await page.getByTestId('pf-sheet-cell-0-1').boundingBox())!.width;
    expect(Math.abs(reopenedAW - afterAutoW)).toBeLessThanOrEqual(2);
    expect(Math.abs(reopenedBW - 180)).toBeLessThanOrEqual(2);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('76. Tabel V09.3: confirmare export CSV (Anulează nu scrie) și valori evaluate în CSV', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outCsv = path.join(tmpDir, 'export-valori.csv');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };

    await setCell(0, 0, '1000');
    await setCell(0, 1, '1630');
    await setCell(0, 2, '=B1-A1');
    await expect(page.getByTestId('pf-sheet-cell-0-2')).toHaveText('630');

    await app.evaluate(({ dialog }, targetPath) => {
      const g = globalThis as Record<string, unknown>;
      g.__csvSaveDialogCalls = 0;
      dialog.showSaveDialog = async () => {
        g.__csvSaveDialogCalls = Number(g.__csvSaveDialogCalls || 0) + 1;
        return { canceled: false, filePath: targetPath };
      };
    }, outCsv);

    // 1. Click Exportă CSV -> confirm dialog appears -> Anulează does NOT open dialog or write file
    await page.getByTestId('pf-sheet-export-csv-btn').click();
    await expect(page.getByTestId('pf-csv-confirm-modal')).toBeVisible();
    await expect(page.getByTestId('pf-csv-confirm-modal')).toContainText(
      'CSV păstrează doar foaia activă',
    );
    await page.getByTestId('pf-csv-confirm-cancel').click();
    await expect(page.getByTestId('pf-csv-confirm-modal')).toBeHidden();
    const callsAfterCancel = await app.evaluate(
      () => (globalThis as Record<string, unknown>).__csvSaveDialogCalls,
    );
    expect(callsAfterCancel).toBe(0);
    expect(fs.existsSync(outCsv)).toBe(false);

    // 2. Click Exportă CSV -> Continuă -> writes CSV with 630, not =B1-A1
    await page.getByTestId('pf-sheet-export-csv-btn').click();
    await page.getByTestId('pf-csv-confirm-ok').click();
    await expect.poll(() => fs.existsSync(outCsv)).toBe(true);
    const csvText = fs.readFileSync(outCsv, 'utf-8');
    expect(csvText).toContain('630');
    expect(csvText).not.toContain('=B1-A1');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('77. Tabel V09.4: Ctrl+D, Ctrl+R, lipire multiplă, Tab…Enter și explicație #CIRC!', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };

    // 1. Ctrl+D: fill down formula across A2:A6 (relative references)
    await setCell(0, 0, '10');
    await setCell(1, 0, '20');
    await setCell(2, 0, '30');
    await setCell(3, 0, '40');
    await setCell(0, 1, '=A1*2');
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('20');

    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByTestId('pf-sheet-cell-3-1').click({ modifiers: ['Shift'] });
    await page.keyboard.press('Control+d');
    await expect(page.getByTestId('pf-sheet-cell-1-1')).toHaveText('40');
    await expect(page.getByTestId('pf-sheet-cell-2-1')).toHaveText('60');
    await expect(page.getByTestId('pf-sheet-cell-3-1')).toHaveText('80');

    // 2. Multi-cell paste: copy C1 (=B1+1) and paste into C1:C4
    await setCell(0, 2, '=B1+1');
    await page.getByTestId('pf-sheet-cell-0-2').click();
    await page.keyboard.press('Control+c');
    await page.getByTestId('pf-sheet-cell-1-2').click();
    await page.getByTestId('pf-sheet-cell-3-2').click({ modifiers: ['Shift'] });
    await page.keyboard.press('Control+v');
    await expect(page.getByTestId('pf-sheet-cell-1-2')).toHaveText('41');
    await expect(page.getByTestId('pf-sheet-cell-2-2')).toHaveText('61');
    await expect(page.getByTestId('pf-sheet-cell-3-2')).toHaveText('81');

    // 3. Ctrl+R: fill right from D1 into D1:E1
    await setCell(0, 3, '5');
    await page.getByTestId('pf-sheet-cell-0-3').click();
    await page.getByTestId('pf-sheet-cell-0-4').click({ modifiers: ['Shift'] });
    await page.keyboard.press('Control+r');
    await expect(page.getByTestId('pf-sheet-cell-0-4')).toHaveText('5');

    // 4. Tab...Enter returns to start column (B6 -> Tab -> C6 -> Tab -> D6 -> Enter -> B7)
    await page.getByTestId('pf-sheet-cell-5-1').click();
    await page.keyboard.type('x');
    await page.keyboard.press('Tab');
    await page.keyboard.type('y');
    await page.keyboard.press('Tab');
    await page.keyboard.type('z');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B7');

    // 5. #CIRC! error hint on hover title and under formula bar
    await setCell(7, 1, '=SUM(B1:B8)');
    await page.getByTestId('pf-sheet-cell-7-1').click();
    await expect(page.getByTestId('pf-sheet-cell-7-1')).toHaveText('#CIRC!');
    await expect(page.getByTestId('pf-sheet-cell-7-1')).toHaveAttribute('title', /Referință circulară/);
    await expect(page.getByTestId('pf-formula-error-hint')).toContainText('Referință circulară');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('78. Tabel V09.3-R2: dialogul Salvează ca nu mai oferă filtrul .csv', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    await app.evaluate(({ dialog }) => {
      const g = globalThis as Record<string, unknown>;
      g.__lastSaveFilters = null;
      dialog.showSaveDialog = async (_win: unknown, opts?: { filters?: { extensions: string[] }[] }) => {
        const realOpts = (opts ?? _win) as { filters?: { extensions: string[] }[] };
        g.__lastSaveFilters = realOpts?.filters ?? [];
        return { canceled: true, filePath: '' };
      };
    });

    await page.getByRole('button', { name: 'Salvează ca' }).click();
    await expect
      .poll(() => app.evaluate(() => (globalThis as Record<string, unknown>).__lastSaveFilters))
      .not.toBeNull();

    const filters = (await app.evaluate(
      () => (globalThis as Record<string, unknown>).__lastSaveFilters,
    )) as { extensions: string[] }[];
    const allExts = filters.flatMap((f) => f.extensions);
    expect(allExts).toContain('xlsx');
    expect(allExts).not.toContain('csv');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('79. Scriitor V09.5: imagine pe rând propriu, centrare reală, mâner pe poza redusă și fără Wrap', async () => {
  const { app, page, tmpDir } = await launchApp();
  // Create a 200x100 PNG image file in tmpDir
  const imgPath = path.join(tmpDir, 'test-photo.png');
  const pngBase64 =
    'iVBORw0KGgoAAAANSUhEUgAAAMgAAABkCAYAAADDhn8LAAAAWklEQVR42u3BMQEAAADCoPVP7WkJoAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA4GsG5QABmQ4Q0AAAAABJRU5ErkJggg==';
  fs.writeFileSync(imgPath, Buffer.from(pngBase64, 'base64'));

  try {
    await page.getByRole('button', { name: /Scriitor/ }).first().click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    // Write 2 paragraphs, put cursor in the middle of the first ("Prima parte | a doua")
    await editor.click();
    await page.keyboard.type('Prima parte a doua');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Al doilea paragraf');

    // Place cursor right after "Prima parte" in paragraph 1
    await page.evaluate(() => {
      const p1 = document.querySelector('.pf-doc-editor p');
      if (!p1 || !p1.firstChild) return;
      const range = document.createRange();
      range.setStart(p1.firstChild, 11);
      range.collapse(true);
      const sel = window.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(range);
    });

    await app.evaluate(({ dialog }, filePath) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [filePath] });
    }, imgPath);

    await page.getByRole('button', { name: 'Inserare' }).click();
    await page.getByRole('button', { name: 'Imagine' }).click();

    const img = editor.locator('img[src^="data:image/"]').first();
    await expect(img).toBeVisible();

    // Verify paragraph split: 4 paragraphs total (Prima parte, [image only], a doua, Al doilea paragraf)
    const paraTexts = await editor.locator('p').evaluateAll((ps) =>
      ps.map((p) => ({
        text: (p.textContent ?? '').trim(),
        hasImg: p.querySelector('img') !== null,
      })),
    );
    const imgPara = paraTexts.find((p) => p.hasImg);
    expect(imgPara).toBeDefined();
    expect(imgPara!.text).toBe('');
    expect(paraTexts[0].text).toBe('Prima parte');
    expect(paraTexts[1].hasImg).toBe(true);
    expect(paraTexts[2].text).toBe('a doua');

    // Select image -> toolbar visible, no Wrap stânga/dreapta, click Centrat -> image centered
    await img.click();
    const toolbar = page.getByTestId('pf-img-toolbar');
    await expect(toolbar).toBeVisible();
    await expect(toolbar).not.toContainText('Wrap stânga');
    await expect(toolbar).not.toContainText('Wrap dreapta');

    await toolbar.getByRole('button', { name: 'Centrat' }).click();
    const editorBox = (await editor.boundingBox())!;
    const imgBoxCentered = (await img.boundingBox())!;
    const editorCenter = editorBox.x + editorBox.width / 2;
    const imgCenter = imgBoxCentered.x + imgBoxCentered.width / 2;
    expect(Math.abs(imgCenter - editorCenter)).toBeLessThan(20);

    // Click 50% -> handle hugs the resized image (not the column right edge)
    await toolbar.getByRole('button', { name: '50%' }).click();
    const imgBox50 = (await img.boundingBox())!;
    const handleBox = (await page.getByTestId('pf-img-resize-handle').boundingBox())!;
    expect(Math.abs(handleBox.x + handleBox.width / 2 - (imgBox50.x + imgBox50.width))).toBeLessThan(12);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('80. PDF V09.6: pagină goală, zoom plafonat ≤125%, bară stabilă și selectare/mutare notă', async () => {
  const { app, page, tmpDir } = await launchApp([SAMPLE_PDF]);
  const outPdf = path.join(tmpDir, 'cu-pagina-goala.pdf');
  try {
    await expect(page.locator('.pdfViewer .page').first()).toBeVisible({ timeout: 15_000 });

    // 1. Zoom capped at <= 125% on open
    const zoomSelect = page.getByTestId('pf-pdf-zoom-select');
    await expect(zoomSelect).toBeVisible();
    const initialZoom = Number(await zoomSelect.inputValue());
    expect(initialZoom).toBeLessThanOrEqual(125);

    // 2. Stable toolbar: switching from cursor to marker does not shift zoom select X
    const zoomXBefore = (await zoomSelect.boundingBox())!.x;
    await page.getByTitle('Evidențiere (H)').click();
    const zoomXAfter = (await zoomSelect.boundingBox())!.x;
    expect(Math.abs(zoomXAfter - zoomXBefore)).toBeLessThanOrEqual(2);
    await page.getByTitle('Selectare text (V)').click();

    // 3. Add blank page after current page -> count increments -> save & reopen keeps count
    const initialPages = await page.locator('.pdfViewer .page').count();
    await page.getByTestId('pf-pdf-pages-menu-btn').click();
    await page.getByTestId('pf-pdf-add-blank-after').click();
    await expect.poll(() => page.locator('.pdfViewer .page').count(), { timeout: 15_000 }).toBe(initialPages + 1);

    // Save As to outPdf
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outPdf);
    await page.keyboard.press('Control+Shift+s');
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 30_000 }).toBe(true);

    // Reopen saved PDF and verify page count persisted. Documentul vechi are deja același număr de pagini,
    // deci așteptăm întâi să dispară pagina lui; altfel nota de mai jos poate ajunge pe documentul înlocuit.
    const oldPage = (await page.locator('.pdfViewer .page').first().elementHandle())!;
    await page.getByTitle('Deschide alt PDF').click();
    await expect.poll(() => oldPage.evaluate((el) => el.isConnected), { timeout: 15_000 }).toBe(false);
    await expect.poll(() => page.locator('.pdfViewer .page').count(), { timeout: 15_000 }).toBe(initialPages + 1);

    // 4. Place a FreeText note, switch to Selectare, select/move it with mouse.move, Delete, Ctrl+Z
    const firstPage = page.locator('.pdfViewer .page').first();
    await expect(firstPage.locator('canvas').first()).toBeVisible({ timeout: 30_000 });
    const noteBtn = page.getByTitle('Casetă text (T)');
    await expect(noteBtn).toBeEnabled({ timeout: 30_000 });
    await noteBtn.click();
    const editorLayer = firstPage.locator('.annotationEditorLayer');
    await expect(editorLayer).toBeVisible({ timeout: 30_000 });
    const pBox = (await editorLayer.boundingBox())!;
    await page.mouse.click(pBox.x + 140, pBox.y + 140);
    await page.keyboard.type('Notă V09');
    await page.keyboard.press('Escape');

    const noteEditor = firstPage.locator('.freeTextEditor').first();
    await expect(noteEditor).toBeVisible();
    await expect(page.getByTestId('pf-pdf-undo-btn')).toBeEnabled();

    // Switch to Selectare (V), click to select note, then drag with mouse.move in steps
    await page.getByTitle('Selectare text (V)').click();
    const nBoxBefore = (await noteEditor.boundingBox())!;
    const nx = nBoxBefore.x + nBoxBefore.width / 2;
    const ny = nBoxBefore.y + nBoxBefore.height / 2;
    await page.mouse.click(nx, ny);
    await page.mouse.move(nx, ny);
    await page.mouse.down();
    await page.mouse.move(nx + 80, ny + 40, { steps: 6 });
    await page.mouse.up();

    const nBoxAfter = (await noteEditor.boundingBox())!;
    expect(nBoxAfter.x).toBeGreaterThan(nBoxBefore.x + 20);

    // Delete removes the selected note, Ctrl+Z brings it back
    await page.keyboard.press('Delete');
    await expect(firstPage.locator('.freeTextEditor')).toHaveCount(0);
    await page.keyboard.press('Control+z');
    await expect(firstPage.locator('.freeTextEditor')).toHaveCount(1);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('81. Prezentări V09.7: slot imagine, formă editabilă cu text și culoare, tranziție wipe cu durată în .pptx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const imgPath = path.join(tmpDir, 'slide-img.png');
  const outPptx = path.join(tmpDir, 'v097-slides.pptx');
  const pngBase64 =
    'iVBORw0KGgoAAAANSUhEUgAAAMgAAABkCAYAAADDhn8LAAAAWklEQVR42u3BMQEAAADCoPVP7WkJoAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA4GsG5QABmQ4Q0AAAAABJRU5ErkJggg==';
  fs.writeFileSync(imgPath, Buffer.from(pngBase64, 'base64'));

  try {
    await page.getByRole('button', { name: /Prezentări/ }).first().click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // 1. Switch to layout "Titlu + imagine" -> image slot appears -> insert image fills slot
    await page.getByTestId('pf-slide-layout-select').selectOption('title-image');
    const slot = page.getByTestId('pf-slide-image-slot');
    await expect(slot).toBeVisible();

    await app.evaluate(({ dialog }, p) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [p] });
    }, imgPath);
    await slot.click();
    await expect(page.getByTestId('pf-slide-board').locator('img')).toBeVisible();
    await expect(slot).toHaveCount(0);

    // 2. Insert rectangle shape, double-click to write "Test", change fill color
    await page.getByTestId('pf-add-shape-rect-btn').click();
    await expect(page.getByTestId('pf-shape-style-bar')).toBeVisible();
    await page.getByTestId('pf-shape-fill-input').fill('#fde047');

    const shapeBox = page.getByTestId('pf-slide-box').last();
    await shapeBox.dblclick();
    const shapeInput = page.getByTestId('pf-shape-text-input');
    await expect(shapeInput).toBeVisible();
    await shapeInput.fill('Test');
    await shapeInput.blur();
    await expect(page.getByTestId('pf-shape-text')).toHaveText('Test');

    // 3. Select wipe transition + 1.5s duration -> save .pptx -> inspect XML & reopen
    await page.getByTestId('pf-slide-transition-select').selectOption('wipe');
    await page.getByTestId('pf-slide-transition-dur').selectOption('1.5');

    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outPptx);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outPptx), { timeout: 30_000 }).toBe(true);

    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync(fs.readFileSync(outPptx));
    const slide1Xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect(slide1Xml).toContain('<p:wipe');
    expect(slide1Xml).toContain('spd="slow"');
    expect(slide1Xml).toContain('p14:dur="1500"');
    expect(slide1Xml).toContain('Test');

    // Reopen .pptx -> wipe + 1.5s + shape text "Test" survive round-trip
    await page.getByTestId('pf-slide-open-btn').click();
    await expect(page.getByTestId('pf-slide-transition-select')).toHaveValue('wipe');
    await expect(page.getByTestId('pf-slide-transition-dur')).toHaveValue('1.5');
    await expect(page.getByTestId('pf-shape-text')).toHaveText('Test');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('82. Scriitor V09.8b: paletă culori, Esc fără aplicare și stiluri noi cu round-trip .docx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'v098b-styles.docx');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).first().click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    // 1. Color palette + Esc leaves old color intact
    await editor.click();
    await page.keyboard.type('Colorat');
    await page.keyboard.press('Control+a');
    await page.getByTestId('pf-text-color-btn').click();
    await expect(page.getByTestId('pf-text-color-popover')).toBeVisible();
    await page.getByTestId('pf-text-color-swatch-dc2626').click();
    await expect(page.getByTestId('pf-text-color-popover')).toHaveCount(0);

    // Open again, pick another color in custom input, press Escape -> color stays #DC2626
    await page.getByTestId('pf-text-color-btn').click();
    await expect(page.getByTestId('pf-text-color-popover')).toBeVisible();
    await page.getByTestId('pf-text-color-custom-input').fill('#16a34a');
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('pf-text-color-popover')).toHaveCount(0);
    const appliedColor = await editor.locator('span').first().evaluate((el) => getComputedStyle(el).color);
    expect(appliedColor).toBe('rgb(220, 38, 38)');

    // 2. Extra styles: Titlu 4, Subtitlu, Citat, Cod
    await editor.click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await page.getByTestId('pf-docs-style-select').selectOption('h4');
    await page.keyboard.type('Sectiune patru');
    await page.keyboard.press('Enter');
    await page.getByTestId('pf-docs-style-select').selectOption('h5');
    await page.keyboard.type('Un subtitlu');
    await page.keyboard.press('Enter');
    await page.getByTestId('pf-docs-style-select').selectOption('blockquote');
    await page.keyboard.type('Un citat scurt');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Enter');
    await page.getByTestId('pf-docs-style-select').selectOption('codeBlock');
    await page.keyboard.type('const x = 1;');

    await expect(editor.locator('h4')).toContainText('Sectiune patru');
    await expect(editor.locator('h5')).toContainText('Un subtitlu');
    await expect(editor.locator('blockquote')).toContainText('Un citat scurt');
    await expect(editor.locator('pre')).toContainText('const x = 1;');

    // 3. Save .docx and reopen -> styles survive round-trip
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outDocx);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outDocx), { timeout: 30_000 }).toBe(true);

    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('Heading4');
    expect(docXml).toContain('Subtitle');
    expect(docXml).toContain('Quote');
    expect(docXml).toContain('Code');

    await page.getByTitle(/Deschide/).first().click();
    await expect(editor.locator('h4')).toContainText('Sectiune patru');
    await expect(editor.locator('h5')).toContainText('Un subtitlu');
    await expect(editor.locator('blockquote')).toContainText('Un citat scurt');
    await expect(editor.locator('pre')).toContainText('const x = 1;');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('83. Scriitor V09.8c: nume implicit din Titlu 1, metadate PDF și fișiere recente', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outPdf = path.join(tmpDir, 'referat-export.pdf');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).first().click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toBeVisible();

    await editor.click();
    await page.getByTestId('pf-docs-style-select').selectOption('h1');
    await page.keyboard.type('Referat despre păsări');

    // Intercept Save dialog to inspect suggested defaultPath from H1
    await app.evaluate(({ dialog }) => {
      (globalThis as Record<string, unknown>).__v098cDefaultPath = null;
      dialog.showSaveDialog = async (_win: unknown, opts?: { defaultPath?: string }) => {
        (globalThis as Record<string, unknown>).__v098cDefaultPath = opts?.defaultPath ?? null;
        return { canceled: true, filePath: undefined };
      };
    });
    await page.keyboard.press('Control+s');
    const suggestedDocx = await app.evaluate(
      () => (globalThis as Record<string, unknown>).__v098cDefaultPath as string | null,
    );
    expect(suggestedDocx).toBeTruthy();
    expect(path.basename(suggestedDocx!)).toBe('Referat despre păsări.docx');

    // Export PDF -> check PDF Title metadata != "PatruFoi" and Producer == "PatruFoi"
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPdf);
    await page.getByTitle('Exportă PDF', { exact: true }).click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 15_000 }).toBe(true);

    const { execFileSync } = await import('node:child_process');
    const coreBin = path.join(
      process.cwd(),
      'native',
      'patrufoi-core',
      'dist',
      'x64',
      'patrufoi-core.exe',
    );
    const metaJson = execFileSync(coreBin, ['pdf', 'info', outPdf], { encoding: 'utf8' });
    const meta = JSON.parse(metaJson) as { title?: string; producer?: string };
    expect(meta.title).toBe('Referat despre păsări');
    expect(meta.title).not.toBe('PatruFoi');
    expect(meta.producer).toBe('PatruFoi');

    // Exported PDF appears in Recent files
    await expect
      .poll(
        async () => {
          const recents = await page.evaluate(
            () =>
              (
                window as unknown as {
                  patrufoi: { getRecentFiles: () => Promise<Array<{ path: string; name: string }>> };
                }
              ).patrufoi.getRecentFiles(),
          );
          return recents.some((r) => r.name === 'referat-export.pdf');
        },
        { timeout: 15_000 },
      )
      .toBe(true);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('84. Prezentări V093.1: fundal blocat din aranjament și model (editor și prezentare F5)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-v093-1-'));
  const pptxPath = path.join(workDir, 'fundal-blocat.pptx');
  const NS =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
  const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relsXml = (items: [string, string, string][]) =>
    `<Relationships ${REL_NS}>${items
      .map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`)
      .join('')}</Relationships>`;
  const pngB64 =
    'iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAYAAACNMs+9AAAAFUlEQVR42mP8z8BQz0AEYBxVSF+FABJADveWkH6oAAAAAElFTkSuQmCC';

  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    relsXml([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
      ['rId2', 'slide', 'slides/slide1.xml'],
    ]),
  );
  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<p:sldMaster ${NS}><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="3" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill><p:spPr><a:xfrm><a:off x="457200" y="285750"/><a:ext cx="1905000" cy="952500"/></a:xfrm></p:spPr></p:pic></p:spTree></p:cSld></p:sldMaster>`,
  );
  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    relsXml([
      ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
      ['rId2', 'image', '../media/logo.png'],
    ]),
  );
  zip.file('ppt/media/logo.png', Buffer.from(pngB64, 'base64'));
  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<p:sldLayout ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="F4F1EA"/></a:solidFill></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="10" name="Slogan"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="5715000"/><a:ext cx="5715000" cy="476250"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Text fix de fundal</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sldLayout>`,
  );
  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    relsXml([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Titlu"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="2286000"/><a:ext cx="8229600" cy="952500"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Titlu editabil</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
  );
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    const board = page.getByTestId('pf-slide-board');
    await expect(board).toBeVisible();

    // Backdrop image is loaded on the board
    const backdrop = board.getByTestId('pf-slide-backdrop');
    await expect(backdrop).toBeVisible();
    const bdImg = backdrop.locator('img').first();
    await expect(bdImg).toBeVisible();
    const imgLoaded = await bdImg.evaluate(
      (el) => (el as HTMLImageElement).complete && (el as HTMLImageElement).naturalWidth > 0,
    );
    expect(imgLoaded).toBe(true);
    await expect(backdrop).toContainText('Text fix de fundal');

    // Clicking on the backdrop image selects nothing (no selected ring or floating Mută toolbar)
    const imgBox = (await bdImg.boundingBox())!;
    await page.mouse.click(imgBox.x + imgBox.width / 2, imgBox.y + imgBox.height / 2);
    await expect(board.getByTitle('Trage pentru a muta caseta')).toHaveCount(0);

    // Ctrl+A does not select or include the locked backdrop
    await page.keyboard.press('Control+a');
    await expect(board.getByTitle('Trage pentru a muta caseta')).toHaveCount(0);
    await expect(board.getByTestId('pf-slide-box')).toHaveCount(1);

    // Presentation mode (F5) shows the backdrop image too
    await page.keyboard.press('F5');
    const presenter = page.getByTestId('pf-slide-presenter');
    await expect(presenter).toBeVisible();
    const presentBdImg = presenter.getByTestId('pf-slide-present-backdrop').locator('img').first();
    await expect(presentBdImg).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(presenter).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('85. Prezentări V093.2: tranziția Ștergere păstrează slide-ul anterior dedesubt și ecran de sfârșit', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Prezentări/ }).first().click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // Slide 1 content
    const box1 = page.getByTestId('pf-slide-box').first().locator('.ProseMirror');
    await box1.click();
    await page.keyboard.type('Slide anterior vizibil');

    // Add Slide 2 with wipe (Ștergere) 1.5s
    await page.getByTestId('pf-add-slide-btn').click();
    const box2 = page.getByTestId('pf-slide-box').first().locator('.ProseMirror');
    await box2.click();
    await page.keyboard.type('Slide nou deasupra');
    await page.getByTestId('pf-slide-transition-select').selectOption('wipe');
    await page.getByTestId('pf-slide-transition-dur').selectOption('1.5');

    // Go back to slide 1 and start presentation
    await page.getByTestId('pf-slide-thumb').first().click();
    await page.getByTestId('pf-slide-present-btn').click();
    const presenter = page.getByTestId('pf-slide-presenter');
    await expect(presenter).toBeVisible();
    await expect(presenter).toContainText('1 / 2');

    // Advance to slide 2 -> mid-animation, previous slide content is rendered underneath
    await page.keyboard.press('ArrowRight');
    const prevLayer = presenter.getByTestId('pf-slide-present-prev-layer');
    await expect(prevLayer).toBeVisible();
    await expect(prevLayer).toContainText('Slide anterior vizibil');
    const activeLayer = presenter.locator('[data-transition="wipe"]');
    await expect(activeLayer).toBeVisible();
    await expect(activeLayer).toContainText('Slide nou deasupra');
    await expect(presenter).toContainText('2 / 2');

    // Advance past last slide -> end-of-show screen, indicator stays visible
    await page.keyboard.press('ArrowRight');
    const endScreen = presenter.getByTestId('pf-slide-present-end');
    await expect(endScreen).toBeVisible();
    await expect(endScreen).toContainText('Sfârșitul prezentării. Clic sau Esc pentru ieșire.');
    await expect(presenter).toContainText('2 / 2');

    // One more ArrowRight -> exits presentation
    await page.keyboard.press('ArrowRight');
    await expect(presenter).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('86. Prezentări + Tabel V093.3: bară „Șters — Anulează” la ștergerea unui slide și a unei foi', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    // Part 1: Slides — 3 slides with distinct titles, delete slide 2 -> undo bar -> restore 3 slides in order
    await page.getByRole('button', { name: /Prezentări/ }).first().click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    await page.getByTestId('pf-slide-box').first().locator('.ProseMirror').click();
    await page.keyboard.type('Slide Alpha');

    await page.getByTestId('pf-add-slide-btn').click();
    await page.getByTestId('pf-slide-box').first().locator('.ProseMirror').click();
    await page.keyboard.type('Slide Beta');

    await page.getByTestId('pf-add-slide-btn').click();
    await page.getByTestId('pf-slide-box').first().locator('.ProseMirror').click();
    await page.keyboard.type('Slide Gamma');

    const thumbs = page.getByTestId('pf-slide-thumb');
    await expect(thumbs).toHaveCount(3);

    // Delete slide 2 via thumbnail trash button
    await thumbs.nth(1).hover();
    await thumbs.nth(1).getByTitle('Șterge slide').click();
    await expect(thumbs).toHaveCount(2);

    const slideUndoBar = page.getByTestId('pf-slide-delete-undo-bar');
    await expect(slideUndoBar).toBeVisible();
    await expect(slideUndoBar).toContainText('șters');
    await page.getByTestId('pf-slide-delete-undo-btn').click();

    await expect(thumbs).toHaveCount(3);
    await expect(thumbs.nth(0)).toContainText('Slide Alpha');
    await expect(thumbs.nth(1)).toContainText('Slide Beta');
    await expect(thumbs.nth(2)).toContainText('Slide Gamma');

    // Return to Home (discard unsaved) and test Sheets
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    await page.getByTitle('Înapoi la Home').click();
    await page.getByRole('button', { name: /Tabel/ }).first().click();
    await expect(page.getByTestId('pf-add-sheet-btn')).toBeVisible();

    // Create 3 sheets (Foaie 1, Foaie 2, Foaie 3), delete Foaie 2 -> undo bar -> restore 3 sheets in order
    await page.getByTestId('pf-add-sheet-btn').click();
    await page.getByTestId('pf-add-sheet-btn').click();
    const deleteButtons = page.locator('button[title="Șterge foaia"]');
    await expect(deleteButtons).toHaveCount(3);

    await deleteButtons.nth(1).click();
    await expect(deleteButtons).toHaveCount(2);

    const sheetUndoBar = page.getByTestId('pf-sheet-delete-undo-bar');
    await expect(sheetUndoBar).toBeVisible();
    await expect(sheetUndoBar).toContainText('ștearsă');
    await page.getByTestId('pf-sheet-delete-undo-btn').click();

    await expect(deleteButtons).toHaveCount(3);
    const sheetBarText = await page.locator('[data-testid="pf-add-sheet-btn"]').locator('..').innerText();
    const i1 = sheetBarText.indexOf('Foaia 1');
    const i2 = sheetBarText.indexOf('Foaia 2');
    const i3 = sheetBarText.indexOf('Foaia 3');
    expect(i1).toBeGreaterThanOrEqual(0);
    expect(i2).toBeGreaterThan(i1);
    expect(i3).toBeGreaterThan(i2);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('87. Prezentări V093.4: derulare miniatură la slide nou și curățare „Nesalvat” după Anulează', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outPptx = path.join(tmpDir, 'v093-4-undo.pptx');
  try {
    await page.getByRole('button', { name: /Prezentări/ }).first().click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();

    // Save initial deck -> clean state ("Gata")
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
    }, outPptx);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outPptx), { timeout: 30_000 }).toBe(true);
    await expect(page.locator('footer')).toContainText('Gata');
    await expect(page.locator('text=● Nesalvat')).toHaveCount(0);

    // Add 1 slide -> becomes Nesalvat -> Undo -> back to Gata (not Nesalvat)
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.locator('footer')).toContainText('Nesalvat');
    await expect(page.locator('text=● Nesalvat')).toHaveCount(1);

    await page.getByTestId('pf-slide-undo-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
    await expect(page.locator('footer')).toContainText('Gata');
    await expect(page.locator('text=● Nesalvat')).toHaveCount(0);

    // Add 9 slides so the thumbnail pane overflows -> scrollTop > 0 and last thumb is in view
    for (let i = 0; i < 9; i++) {
      await page.getByTestId('pf-add-slide-btn').click();
    }
    const thumbs = page.getByTestId('pf-slide-thumb');
    await expect(thumbs).toHaveCount(10);

    const scrollMetrics = await page.evaluate(() => {
      const allThumbs = document.querySelectorAll('[data-testid="pf-slide-thumb"]');
      const last = allThumbs[allThumbs.length - 1] as HTMLElement | undefined;
      const list = last?.parentElement;
      if (!last || !list) return null;
      const listRect = list.getBoundingClientRect();
      const lastRect = last.getBoundingClientRect();
      return {
        scrollTop: list.scrollTop,
        scrollHeight: list.scrollHeight,
        clientHeight: list.clientHeight,
        lastBottom: lastRect.bottom,
        listBottom: listRect.bottom,
      };
    });
    expect(scrollMetrics).not.toBeNull();
    expect(scrollMetrics!.scrollHeight).toBeGreaterThan(scrollMetrics!.clientHeight);
    expect(scrollMetrics!.scrollTop).toBeGreaterThan(0);
    expect(scrollMetrics!.lastBottom).toBeLessThanOrEqual(scrollMetrics!.listBottom + 2);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('88. Prezentări V093.1-R1: textul din fundal nu e tăiat când depășește cutia (overflow visible + bodyPr insets)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-v093-r1-'));
  const pptxPath = path.join(workDir, 'backdrop-overflow.pptx');
  const NS =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
  const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relsXml = (items: [string, string, string][]) =>
    `<Relationships ${REL_NS}>${items
      .map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`)
      .join('')}</Relationships>`;

  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    relsXml([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
      ['rId2', 'slide', 'slides/slide1.xml'],
    ]),
  );
  // Master has a short text box (cy=228600 -> 24px) with 3 paragraphs (much taller than 24px) and 0 insets
  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<p:sldMaster ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="3" name="Slogan"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="952500"/><a:ext cx="4762500" cy="228600"/></a:xfrm></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>Rândul unu</a:t></a:r></a:p><a:p><a:r><a:rPr sz="2400"/><a:t>Rândul doi</a:t></a:r></a:p><a:p><a:r><a:rPr sz="2400"/><a:t>Ultimul rând vizibil</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sldMaster>`,
  );
  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
  );
  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<p:sldLayout ${NS}><p:cSld><p:spTree/></p:cSld></p:sldLayout>`,
  );
  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    relsXml([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Titlu"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="4572000"/><a:ext cx="8229600" cy="952500"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Slide 1</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
  );
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    const backdrop = page.getByTestId('pf-slide-board').getByTestId('pf-slide-backdrop');
    await expect(backdrop).toBeVisible();
    const lastPara = backdrop.locator('p', { hasText: 'Ultimul rând vizibil' });
    await expect(lastPara).toBeVisible();

    const metrics = await lastPara.evaluate((pEl) => {
      const boxEl = pEl.closest('.pf-slide-html')?.parentElement as HTMLElement | null;
      if (!boxEl) return null;
      const boxStyle = getComputedStyle(boxEl);
      const boxRect = boxEl.getBoundingClientRect();
      const pRect = pEl.getBoundingClientRect();
      return {
        overflow: boxStyle.overflow,
        paddingTop: boxStyle.paddingTop,
        boxBottom: boxRect.bottom,
        pBottom: pRect.bottom,
        pHeight: pRect.height,
      };
    });
    expect(metrics).not.toBeNull();
    expect(metrics!.overflow).toBe('visible');
    expect(metrics!.paddingTop).toBe('0px');
    expect(metrics!.pHeight).toBeGreaterThan(0);
    // The last line sits below the 24px box boundary and is not clipped
    expect(metrics!.pBottom).toBeGreaterThan(metrics!.boxBottom);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('89. Prezentări V093.1-R2: Slide nou moștenește fundalul și Ctrl+Z îl elimină', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-v093-r2-'));
  const pptxPath = path.join(workDir, 'inherit-backdrop-new-slide.pptx');
  const NS =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
  const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relsXml = (items: [string, string, string][]) =>
    `<Relationships ${REL_NS}>${items
      .map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`)
      .join('')}</Relationships>`;

  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    relsXml([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
      ['rId2', 'slide', 'slides/slide1.xml'],
    ]),
  );
  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<p:sldMaster ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="3" name="Subsol"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="6000000"/><a:ext cx="4762500" cy="400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Subsol moștenit pe slide nou</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sldMaster>`,
  );
  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
  );
  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<p:sldLayout ${NS}><p:cSld><p:spTree/></p:cSld></p:sldLayout>`,
  );
  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    relsXml([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Titlu"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="952500"/><a:ext cx="8229600" cy="952500"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Slide 1</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
  );
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);

    // New slide inherits the backdrop
    const backdrop = page.getByTestId('pf-slide-board').getByTestId('pf-slide-backdrop');
    await expect(backdrop).toBeVisible();
    await expect(backdrop).toContainText('Subsol moștenit pe slide nou');

    // Ctrl+Z removes the newly added slide
    await page.keyboard.press('Control+z');
    await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(1);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('90. Prezentări V093.1-R5: ancorarea verticală (valign bottom) lipește textul de marginea de jos', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-v093-r5-'));
  const pptxPath = path.join(workDir, 'valign-bottom.pptx');
  const NS =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
  const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relsXml = (items: [string, string, string][]) =>
    `<Relationships ${REL_NS}>${items
      .map(([id, type, target]) => `<Relationship Id="${id}" Type="${T}/${type}" Target="${target}"/>`)
      .join('')}</Relationships>`;

  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    relsXml([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
      ['rId2', 'slide', 'slides/slide1.xml'],
    ]),
  );
  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<p:sldMaster ${NS}><p:cSld><p:spTree/></p:cSld></p:sldMaster>`,
  );
  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
  );
  // Layout sets anchor="b" on title placeholder
  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<p:sldLayout ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr anchor="b"/><a:lstStyle/><a:p><a:r><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sldLayout>`,
  );
  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    relsXml([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
  );
  // Tall box (cy=3810000 -> 400px) with single-line title inheriting anchor="b"
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Titlu"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="952500"/><a:ext cx="8229600" cy="3810000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Ancorat jos</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
  );
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    const box = page.getByTestId('pf-slide-board').getByTestId('pf-slide-box').first();
    await expect(box).toBeVisible();
    const heading = box.locator('h2', { hasText: 'Ancorat jos' });
    await expect(heading).toBeVisible();

    const pos = await heading.evaluate((hEl) => {
      const boxEl = hEl.closest('[data-testid="pf-slide-box"]') as HTMLElement | null;
      if (!boxEl) return null;
      const boxRect = boxEl.getBoundingClientRect();
      const hRect = hEl.getBoundingClientRect();
      return {
        distFromTop: hRect.top - boxRect.top,
        distFromBottom: boxRect.bottom - hRect.bottom,
        boxHeight: boxRect.height,
      };
    });
    expect(pos).not.toBeNull();
    // Text is anchored near the bottom edge, far from the top of the 400px box
    expect(pos!.distFromTop).toBeGreaterThan(pos!.boxHeight * 0.5);
    expect(pos!.distFromBottom).toBeLessThan(25);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('91. Tabel V093.5: virgulă zecimală la reeditarea celulei și în etichetele graficului', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).first().click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    // Populate A1:B3 with decimal comma 850,5
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.keyboard.type('Produs');
    await page.keyboard.press('Tab');
    await page.keyboard.type('Preț');
    await page.keyboard.press('Enter');

    await page.getByTestId('pf-sheet-cell-1-0').click();
    await page.keyboard.type('Mere');
    await page.keyboard.press('Tab');
    await page.keyboard.type('850,5');
    await page.keyboard.press('Enter');

    await page.getByTestId('pf-sheet-cell-2-0').click();
    await page.keyboard.type('Pere');
    await page.keyboard.press('Tab');
    await page.keyboard.type('120,25');
    await page.keyboard.press('Enter');

    // Display shows 850,5
    await expect(page.getByTestId('pf-sheet-cell-1-1')).toContainText('850,5');

    // Double-click B2 -> inline edit input shows "850,5" (not "850.5")
    await page.getByTestId('pf-sheet-cell-1-1').dblclick();
    const inlineInput = page.getByTestId('pf-cell-inline-input');
    await expect(inlineInput).toBeVisible();
    await expect(inlineInput).toHaveValue('850,5');
    await page.keyboard.press('Escape');

    // Formula bar also shows "850,5"
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('850,5');

    // Select A1:B3 and open Chart modal -> chart labels show "850,5" (not "850.5")
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-cell-2-1').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    const chartSvg = page.getByTestId('pf-sheet-chart-svg');
    await expect(chartSvg).toBeVisible();
    await expect(chartSvg).toContainText('850,5');
    await expect(chartSvg).not.toContainText('850.5');

    // Pie legend also shows "850,5"
    await page.getByTestId('pf-chart-type-pie').click();
    await expect(chartSvg).toContainText('850,5');
    await expect(chartSvg).not.toContainText('850.5');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('92. Tabel V093.6: Ctrl+săgeți, Ctrl+Home/End pe tabel lung (>2000 rânduri), reset derulare la fișier nou și verificare F-021', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-v093-6-'));
  const longCsv = path.join(workDir, 'lung.csv');
  const shortCsv = path.join(workDir, 'scurt.csv');
  // 2100 rows (> MAX_GRID_ROWS = 2000) + gap in column A after row 3
  const lines: string[] = ['ColA;ColB;ColC;ColD;ColE;ColF;ColG;ColH;ColI;ColJ;ColK;ColL;ColM;ColN;ColO'];
  for (let i = 1; i <= 2099; i++) {
    const colA = i <= 2 || i === 5 || i === 2099 ? `R${i}` : '';
    lines.push(`${colA};V${i};;;;;;;;;;;;;Z${i}`);
  }
  fs.writeFileSync(longCsv, lines.join('\n'), 'utf8');
  fs.writeFileSync(shortCsv, 'A1;B1\n10;20\n', 'utf8');

  const { app, page, tmpDir } = await launchApp([longCsv]);
  try {
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    // 1. Ctrl+ArrowDown from A1 -> A3 (end of contiguous block R1..R2) -> A6 (next cell R5)
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.keyboard.press('Control+ArrowDown');
    await expect(page.getByTestId('pf-sheet-status-summary')).toContainText('Celula A3');
    await page.keyboard.press('Control+ArrowDown');
    await expect(page.getByTestId('pf-sheet-status-summary')).toContainText('Celula A6');

    // 2. Ctrl+End brings the last row (2100) into view and selects O2100
    await page.keyboard.press('Control+End');
    await expect(page.getByTestId('pf-sheet-status-summary')).toContainText('Celula O2100');
    await expect(page.getByTestId('pf-sheet-cell-2099-14')).toBeVisible();
    await expect(page.getByTestId('pf-sheet-cell-2099-14')).toContainText('Z2099');

    // 3. Ctrl+Home jumps back to A1
    await page.keyboard.press('Control+Home');
    await expect(page.getByTestId('pf-sheet-status-summary')).toContainText('Celula A1');
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    // 4. Scroll right & down, then open a new file -> scroll resets to A1 (0, 0)
    await page.keyboard.press('Control+End');
    await expect(page.getByTestId('pf-sheet-cell-2099-14')).toBeVisible();
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, shortCsv);
    await page.keyboard.press('Control+o');
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toContainText('A1');
    const scrollPos = await page.evaluate(() => {
      const cell = document.querySelector('[data-testid="pf-sheet-cell-0-0"]');
      let p = cell?.parentElement ?? null;
      while (p && getComputedStyle(p).overflow !== 'auto' && getComputedStyle(p).overflowX !== 'auto') {
        p = p.parentElement;
      }
      return p ? { top: p.scrollTop, left: p.scrollLeft } : null;
    });
    expect(scrollPos).toEqual({ top: 0, left: 0 });

    // 5. F-021 reproduction check: copy + inline edit + Ctrl+V + Enter confirms value
    await page.getByTestId('pf-sheet-cell-1-0').click();
    await page.keyboard.press('Control+c');
    await page.getByTestId('pf-sheet-cell-1-1').dblclick();
    await expect(page.getByTestId('pf-cell-inline-input')).toBeVisible();
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Control+v');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('pf-cell-inline-input')).toHaveCount(0);
    await expect(page.getByTestId('pf-sheet-cell-1-1')).toContainText('10');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('93. Tabel V093.7: dublu-clic pe mânerul de umplere umple până la capătul coloanei vecine', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).first().click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();

    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };

    // Column A has 5 contiguous rows (A1..A5); B1 has formula =A1*10
    await setCell(0, 0, '1');
    await setCell(1, 0, '2');
    await setCell(2, 0, '3');
    await setCell(3, 0, '4');
    await setCell(4, 0, '5');
    await setCell(0, 1, '=A1*10');
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toHaveText('10');

    // Select B1 and double-click fill handle -> fills B2..B5 (=A2*10 .. =A5*10 => 20..50)
    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByTestId('pf-sheet-fill-handle').dblclick();

    await expect(page.getByTestId('pf-sheet-cell-1-1')).toHaveText('20');
    await expect(page.getByTestId('pf-sheet-cell-2-1')).toHaveText('30');
    await expect(page.getByTestId('pf-sheet-cell-3-1')).toHaveText('40');
    await expect(page.getByTestId('pf-sheet-cell-4-1')).toHaveText('50');
    // Row 6 (B6) stays empty because A6 is empty
    await expect(page.getByTestId('pf-sheet-cell-5-1')).toHaveText('');
  } finally {
    await closeApp(app, tmpDir);
  }
});

function buildEncryptedPdfV1R2(userPassword: string, ownerPassword: string): Buffer {
  const PAD = Buffer.from(
    '28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A',
    'hex',
  );
  const padPwd = (p: string) =>
    Buffer.concat([Buffer.from(p, 'latin1'), PAD]).subarray(0, 32);
  const rc4 = (key: Buffer, data: Buffer): Buffer => {
    const S = new Uint8Array(256);
    for (let i = 0; i < 256; i++) S[i] = i;
    let j = 0;
    for (let i = 0; i < 256; i++) {
      j = (j + S[i] + key[i % key.length]) & 255;
      const tmp = S[i];
      S[i] = S[j];
      S[j] = tmp;
    }
    const out = Buffer.alloc(data.length);
    let i = 0;
    j = 0;
    for (let k = 0; k < data.length; k++) {
      i = (i + 1) & 255;
      j = (j + S[i]) & 255;
      const tmp = S[i];
      S[i] = S[j];
      S[j] = tmp;
      out[k] = data[k] ^ S[(S[i] + S[j]) & 255];
    }
    return out;
  };
  const md5 = (...parts: Buffer[]) => {
    const h = crypto.createHash('md5');
    for (const p of parts) h.update(p);
    return h.digest();
  };

  const fileId = Buffer.from('0123456789abcdef0123456789abcdef', 'hex');
  const pVal = -4; // 0xFFFFFFFC
  const pBuf = Buffer.alloc(4);
  pBuf.writeInt32LE(pVal, 0);

  const ownerKey = md5(padPwd(ownerPassword)).subarray(0, 5);
  const O = rc4(ownerKey, padPwd(userPassword));
  const fileKey = md5(padPwd(userPassword), O, pBuf, fileId).subarray(0, 5);
  const U = rc4(fileKey, PAD);

  const obj4Key = md5(fileKey, Buffer.from([4, 0, 0, 0, 0])).subarray(0, 10);
  const plainStream = Buffer.from('BT /F1 18 Tf 72 720 Td (Parola acceptata) Tj ET', 'latin1');
  const encStream = rc4(obj4Key, plainStream);

  const chunks: Buffer[] = [Buffer.from('%PDF-1.4\n', 'latin1')];
  const offsets: number[] = [0];
  let cursor = chunks[0].length;
  const pushObj = (num: number, body: Buffer | string) => {
    offsets[num] = cursor;
    const head = Buffer.from(`${num} 0 obj\n`, 'latin1');
    const mid = typeof body === 'string' ? Buffer.from(body, 'latin1') : body;
    const tail = Buffer.from('\nendobj\n', 'latin1');
    chunks.push(head, mid, tail);
    cursor += head.length + mid.length + tail.length;
  };

  pushObj(1, '<< /Type /Catalog /Pages 2 0 R >>');
  pushObj(2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>');
  pushObj(
    3,
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',
  );
  pushObj(
    4,
    Buffer.concat([
      Buffer.from(`<< /Length ${encStream.length} >>\nstream\n`, 'latin1'),
      encStream,
      Buffer.from('\nendstream', 'latin1'),
    ]),
  );
  pushObj(5, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
  pushObj(
    6,
    `<< /Filter /Standard /V 1 /R 2 /P ${pVal} /O <${O.toString('hex')}> /U <${U.toString('hex')}> >>`,
  );

  const xrefOffset = cursor;
  const xrefLines = [`xref\n0 7\n0000000000 65535 f \n`];
  for (let i = 1; i <= 6; i++) {
    xrefLines.push(`${String(offsets[i]).padStart(10, '0')} 00000 n \n`);
  }
  const trailer =
    `trailer\n<< /Size 7 /Root 1 0 R /Encrypt 6 0 R /ID [<${fileId.toString('hex')}> <${fileId.toString('hex')}>] >>\n` +
    `startxref\n${xrefOffset}\n%%EOF\n`;
  chunks.push(Buffer.from(xrefLines.join('') + trailer, 'latin1'));
  return Buffer.concat(chunks);
}

test('94. PDF V093.10: modal parolă pentru PDF criptat (eroare la parolă greșită, deschidere la parolă corectă)', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-encpdf-'));
  const encPdf = path.join(workDir, 'protejat.pdf');
  fs.writeFileSync(encPdf, buildEncryptedPdfV1R2('secret123', 'owner456'));

  const { app, page, tmpDir } = await launchApp([encPdf]);
  try {
    await expect(page.getByTestId('pdf-password-modal')).toBeVisible({ timeout: 15_000 });

    // Wrong password shows Romanian error and keeps modal open
    await page.getByTestId('pdf-password-input').fill('parola-gresita');
    await page.getByTestId('pdf-password-submit').click();
    await expect(page.getByTestId('pdf-password-error')).toContainText('Parolă incorectă');

    // Correct password unlocks and renders page 1 of 1
    await page.getByTestId('pdf-password-input').fill('secret123');
    await page.getByTestId('pdf-password-submit').click();
    await expect(page.getByTestId('pdf-password-modal')).toHaveCount(0, { timeout: 15_000 });
    await expect(page.getByText('Pagina 1 din 1')).toBeVisible({ timeout: 15_000 });
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('95. PDF W3-R2: PDF criptat dezactivează operațiile pe pagini și nu raportează Salvat fără modificări', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-encpdf-w3r2-'));
  const encPdf = path.join(workDir, 'protejat-blocat.pdf');
  const origBytes = buildEncryptedPdfV1R2('secret123', 'owner456');
  fs.writeFileSync(encPdf, origBytes);

  const { app, page, tmpDir } = await launchApp([encPdf]);
  try {
    await expect(page.getByTestId('pdf-password-modal')).toBeVisible({ timeout: 15_000 });
    await page.getByTestId('pdf-password-input').fill('secret123');
    await page.getByTestId('pdf-password-submit').click();
    await expect(page.getByTestId('pdf-password-modal')).toHaveCount(0, { timeout: 15_000 });
    await expect(page.getByText('Pagina 1 din 1')).toBeVisible({ timeout: 15_000 });

    const rotateLeft = page.getByRole('button', { name: 'Rotește pagina la stânga' });
    const rotateRight = page.getByRole('button', { name: 'Rotește pagina la dreapta' });
    const pagesMenu = page.getByTestId('pf-pdf-pages-menu-btn');

    await expect(rotateLeft).toBeDisabled();
    await expect(rotateRight).toBeDisabled();
    await expect(pagesMenu).toBeDisabled();
    await expect(rotateLeft).toHaveAttribute(
      'title',
      'PDF cu parolă: operațiile pe pagini nu sunt disponibile',
    );
    await expect(page.getByTestId('pf-pdf-encrypted-notice')).toContainText(
      'PDF cu parolă: operațiile pe pagini nu sunt disponibile',
    );

    // Ctrl+S with no modifications must NOT report "Salvat" and must leave disk bytes untouched
    await page.keyboard.press('Control+s');
    const footer = page.locator('footer');
    await expect(footer).toContainText('nu există modificări de salvat');
    await expect(footer).not.toContainText('Salvat la');
    expect(Buffer.compare(fs.readFileSync(encPdf), origBytes)).toBe(0);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('96. Tabel: clic pe antet selectează coloana / rândul, clic dreapta pe antet oferă inserare și ștergere', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();
    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };
    await setCell(0, 0, '1');
    await setCell(1, 0, '2');
    const sel = (r: number, c: number) => page.getByTestId(`pf-sheet-cell-${r}-${c}`);

    // 1. Clic pe antetul B: toată coloana B selectată (B1:B2000).
    await page.getByTestId('pf-sheet-col-header-1').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B1:B2000');
    await expect(sel(0, 1)).toHaveAttribute('data-selected', 'true');
    await expect(sel(15, 1)).toHaveAttribute('data-selected', 'true');
    await expect(sel(0, 0)).toHaveAttribute('data-selected', 'false');
    // Shift+clic pe C extinde la B:C.
    await page.getByTestId('pf-sheet-col-header-2').click({ modifiers: ['Shift'] });
    await expect(sel(10, 2)).toHaveAttribute('data-selected', 'true');
    await expect(sel(10, 3)).toHaveAttribute('data-selected', 'false');

    // 2. Clic pe numărul rândului 2: tot rândul 2 selectat.
    await page.getByTestId('pf-sheet-row-header-1').click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('A2:AZ2');
    await expect(sel(1, 8)).toHaveAttribute('data-selected', 'true');
    await expect(sel(0, 0)).toHaveAttribute('data-selected', 'false');

    // 3. Clic dreapta pe antetul A: meniu doar cu acțiuni pe coloane.
    await page.getByTestId('pf-sheet-col-header-0').click({ button: 'right' });
    const menu = page.getByTestId('pf-sheet-context-menu');
    await expect(menu).toBeVisible();
    await expect(menu).toHaveAttribute('data-scope', 'col');
    await expect(page.getByTestId('pf-sheet-insert-col-left')).toHaveText('Inserează coloană la stânga');
    await expect(page.getByTestId('pf-sheet-insert-row-above')).toHaveCount(0);
    await expect(page.getByTestId('pf-sheet-ctx-cut')).toHaveCount(0);
    await expect(sel(5, 0)).toHaveAttribute('data-selected', 'true');
    await page.getByTestId('pf-sheet-insert-col-left').click();
    await expect(menu).toHaveCount(0);
    await expect(sel(0, 1)).toHaveText('1');
    await expect(sel(0, 0)).toHaveText('');

    // 4. Clic dreapta pe rândul 1: meniu doar cu acțiuni pe rânduri.
    await page.getByTestId('pf-sheet-row-header-0').click({ button: 'right' });
    await expect(menu).toHaveAttribute('data-scope', 'row');
    await expect(page.getByTestId('pf-sheet-insert-col-left')).toHaveCount(0);
    await expect(page.getByTestId('pf-sheet-ctx-filter')).toHaveCount(0);
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await expect(sel(1, 1)).toHaveText('1');
    await expect(sel(2, 1)).toHaveText('2');

    // 5. Rândurile 2–3 selectate din antet; clic dreapta în selecție o păstrează.
    await page.getByTestId('pf-sheet-row-header-1').click();
    await page.getByTestId('pf-sheet-row-header-2').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-row-header-1').click({ button: 'right' });
    await expect(page.getByTestId('pf-sheet-insert-row-above')).toHaveText('Inserează 2 rânduri deasupra');
    await page.getByTestId('pf-sheet-delete-rows').click();
    await expect(sel(1, 1)).toHaveText('');
    await page.keyboard.press('Control+z');
    await expect(sel(1, 1)).toHaveText('1');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('97. Tabel: un .xlsx din Excel nu se suprascrie fără avertisment, iar formulele, moneda și textele rămân ce erau', async () => {
  const { app, page, tmpDir } = await launchApp();
  const file = path.join(tmpDir, 'din-excel.xlsx');
  try {
    const zip = new JSZip();
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const pkg = 'http://schemas.openxmlformats.org/package/2006';
    const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
    zip.file(
      '[Content_Types].xml',
      `<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${type}.styles+xml"/></Types>`,
    );
    zip.file(
      '_rels/.rels',
      `<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    );
    zip.file(
      'xl/_rels/workbook.xml.rels',
      `<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
    );
    zip.file(
      'xl/workbook.xml',
      `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Date" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    );
    zip.file(
      'xl/styles.xml',
      `<styleSheet xmlns="${main}"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`,
    );
    zip.file(
      'xl/worksheets/sheet1.xml',
      `<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1" s="1"><v>1470</v></c><c r="B1" t="inlineStr"><is><t>12,50</t></is></c></row><row r="2"><c r="A2" s="1"><f>A1*2</f><v>2940</v></c></row><row r="3"><c r="A3"><f>SUM(Vanzari[Pret])</f><v>77</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells><conditionalFormatting sqref="A1"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting></worksheet>`,
    );
    fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }));
    const original = fs.readFileSync(file);

    // Răspunsul la dialog se schimbă pe parcurs; fiecare text afișat se ține minte.
    await app.evaluate(({ dialog }, openPath) => {
      const g = globalThis as unknown as { pfDialogs: string[]; pfAnswer: number };
      g.pfDialogs = [];
      g.pfAnswer = 2; // Anulează
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [openPath] });
      dialog.showMessageBox = (async (_w: unknown, opts: { detail?: string }) => {
        g.pfDialogs.push(opts.detail ?? '');
        return { response: g.pfAnswer, checkboxChecked: false };
      }) as typeof dialog.showMessageBox;
    }, file);
    const dialogs = () =>
      app.evaluate(() => (globalThis as unknown as { pfDialogs: string[] }).pfDialogs);

    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('$1.470');
    // Formatarea condiționată se vede acum în Tabel, deci nu mai e anunțată la deschidere.
    await expect(page.getByTestId('pf-sheet-import-warnings')).toHaveCount(0);
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('$2.940');
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('77');

    await page.getByTestId('pf-sheet-cell-4-0').click();
    await page.getByTestId('pf-formula-input').fill('nou');
    await page.getByTestId('pf-formula-input').press('Enter');

    // Codul text confirmat fără modificări rămâne text.
    await page.getByTestId('pf-sheet-cell-0-1').dblclick();
    await page.keyboard.press('Enter');

    // Salvarea obișnuită păstrează originalul; refacerea fișierului se cere din meniu și anunță pierderile.
    await mockSaveDialog(app, [file]);
    const rebuild = async () => {
      await page.getByTestId('pf-sheet-saveas-menu-btn').click();
      await page.getByTestId('pf-sheet-saveas-rebuild').click();
    };

    // 1. Anulează: fișierul rămâne neatins.
    await app.evaluate(() => {
      (globalThis as unknown as { pfAnswer: number }).pfAnswer = 1; // Anulează
    });
    await rebuild();
    await expect.poll(async () => (await dialogs()).length).toBe(1);
    expect((await dialogs())[0]).toContain('formatarea condiționată');
    expect((await dialogs())[0]).not.toContain('Word');
    expect(Buffer.compare(fs.readFileSync(file), original)).toBe(0);

    // 2. Continuă, peste același fișier: datele rămân ce erau.
    await app.evaluate(() => {
      (globalThis as unknown as { pfAnswer: number }).pfAnswer = 0;
    });
    await rebuild();
    await expect(page.getByTestId('pf-toast')).toContainText('din-excel.xlsx', { timeout: 30_000 });
    const saved = await JSZip.loadAsync(fs.readFileSync(file));
    const sheetXml = (await saved.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
    const stylesXml = (await saved.file('xl/styles.xml')?.async('string')) ?? '';
    expect(sheetXml).toMatch(/<c r="A2"[^>]*><f>A1\*2<\/f><v>2940<\/v>/);
    // Tabelul „Vanzari” nu se scrie, deci formula ar da #REF! în Excel: rămâne valoarea ei.
    expect(sheetXml).toMatch(/<c r="A3"[^>]*><v>77<\/v>/);
    expect(sheetXml).toMatch(/<c r="B1"[^>]*t="s"/);
    expect(await saved.file('xl/sharedStrings.xml')?.async('string')).toContain('<t>12,50</t>');
    expect(stylesXml).toContain('&quot;$&quot;#,##0"');
    expect(stylesXml).not.toContain('lei');

    // 3. După refacere nu mai întreabă.
    await page.getByTestId('pf-sheet-cell-5-0').click();
    await page.getByTestId('pf-formula-input').fill('iar');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.keyboard.press('Control+s');
    await expect
      .poll(async () => {
        const z = await JSZip.loadAsync(fs.readFileSync(file));
        return (await z.file('xl/sharedStrings.xml')?.async('string')) ?? '';
      })
      .toContain('iar');
    expect(await dialogs()).toHaveLength(2);
  } finally {
    await closeApp(app, tmpDir);
  }
});

/** Ține fișierul deschis ca Word sau Excel (alții îl pot citi, dar nu înlocui); întoarce funcția care îl eliberează. */
async function holdFileOpen(filePath: string): Promise<() => Promise<void>> {
  const script =
    "$f=[IO.File]::Open($env:PF_LOCK,'Open','Read','Read');[Console]::Out.WriteLine('gata');[void][Console]::In.ReadLine();$f.Close()";
  const child = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', script], {
    env: { ...process.env, PF_LOCK: filePath },
    stdio: ['pipe', 'pipe', 'inherit'],
    windowsHide: true,
  });
  const exited = new Promise<void>((resolve) => child.once('exit', () => resolve()));
  await new Promise<void>((resolve, reject) => {
    child.stdout.once('data', () => resolve());
    child.once('exit', () => reject(new Error('Procesul care ține fișierul deschis s-a oprit.')));
  });
  return async () => {
    if (!child.stdin.writableEnded) child.stdin.end('\n');
    await exited;
  };
}

test('98. Salvare peste un fișier ținut deschis: blocajul scurt trece, cel lung lasă eroarea pe ecran', async () => {
  test.skip(process.platform !== 'win32', 'Blocajul la redenumire există doar pe Windows');
  test.setTimeout(120_000);

  for (const kind of ['docx', 'xlsx'] as const) {
    const { app, page, tmpDir } = await launchApp();
    let release = async () => {};
    try {
      const file = path.join(tmpDir, `blocat.${kind}`);
      await mockSaveDialog(app, [file]);
      const toast = page.getByTestId('pf-toast');
      const title = () =>
        app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]?.getTitle());

      let row = 0;
      const write = async (text: string) => {
        if (kind === 'docx') {
          await page.locator('.pf-doc-editor').click();
          await page.keyboard.press('Control+End');
          await page.keyboard.type(` ${text}`);
          return;
        }
        await page.getByTestId(`pf-sheet-cell-${row}-0`).click();
        await page.getByTestId('pf-formula-input').fill(text);
        await page.getByTestId('pf-formula-input').press('Enter');
        row += 1;
      };
      const contentOf = async () => {
        const zip = await JSZip.loadAsync(fs.readFileSync(file));
        const part = kind === 'docx' ? 'word/document.xml' : 'xl/sharedStrings.xml';
        return (await zip.file(part)?.async('string')) ?? '';
      };

      await page.getByRole('button', { name: kind === 'docx' ? /Scriitor/ : /Tabel/ }).click();
      await write('unu');
      await page.keyboard.press('Control+s');
      await expect(toast).toContainText('Salvat', { timeout: 30_000 });

      // 1. Blocaj lung: eroarea rămâne și după ce scrii mai departe (bara de stare trece pe „Nesalvat”) și după
      // cele 6 secunde ale mesajelor obișnuite.
      await write('doi');
      const before = fs.readFileSync(file);
      release = await holdFileOpen(file);
      await page.keyboard.press('Control+s');
      await expect(toast).toContainText('Nu s-a salvat. Fișierul e deschis în alt program', {
        timeout: 30_000,
      });
      await expect(toast).toHaveAttribute('role', 'alert');
      await write('și');
      if (kind === 'docx') await expect(page.getByText('Nesalvat', { exact: true })).toBeVisible();
      await page.waitForTimeout(7_000);
      await expect(toast).toContainText('Nu s-a salvat');
      expect(await title()).toContain('•');
      await release();
      expect(Buffer.compare(fs.readFileSync(file), before)).toBe(0);

      // 2. Blocaj scurt: salvarea reușește, iar ce s-a scris între timp rămâne marcat ca nesalvat.
      release = await holdFileOpen(file);
      await page.keyboard.press('Control+s');
      await write('trei');
      await release();
      await expect(toast).toContainText('Salvat:', { timeout: 30_000 });
      expect(await contentOf()).toContain('doi');
      expect(await contentOf()).not.toContain('trei');
      expect(await title()).toContain('•');

      // 3. Fără blocaj, următoarea salvare le cuprinde pe toate.
      await page.keyboard.press('Control+s');
      await expect.poll(contentOf).toContain('trei');
      await expect.poll(title).not.toContain('•');
      expect(fs.readdirSync(tmpDir).filter((f) => f.endsWith('.tmp'))).toEqual([]);
    } finally {
      await release();
      await closeApp(app, tmpDir);
    }
  }
});

test('99. Scriitor: copia de recuperare cuprinde și ce scrii mai târziu, și în modul Sursă .md', async () => {
  test.setTimeout(90_000);
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-autosave-'));
  const userDataDir = path.join(sharedDir, 'user-data');
  const mdFile = path.join(sharedDir, 'notite.md');
  fs.writeFileSync(mdFile, '# Titlu\n\nText vechi\n');
  const launch = async (args: string[] = []) => {
    const app = await electron.launch({
      args: ['.', `--user-data-dir=${userDataDir}`, ...args],
      cwd: PROJECT_ROOT,
    });
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    return { app, page };
  };
  const crash = async (app: ElectronApplication) => {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app.close();
  };
  const copies = () => {
    const dir = path.join(userDataDir, 'autosave');
    if (!fs.existsSync(dir)) return '';
    return fs
      .readdirSync(dir)
      .filter((f) => f.endsWith('.json'))
      .map((f) => fs.readFileSync(path.join(dir, f), 'utf8'))
      .join('\n');
  };

  try {
    // 1. Pauză, apoi scris din nou: copia se reface.
    const first = await launch();
    try {
      await first.page.getByRole('button', { name: /Scriitor/ }).click();
      await first.page.locator('.pf-doc-editor').click();
      await first.page.keyboard.type('primulcuvant');
      await expect.poll(copies, { timeout: 6_000 }).toContain('primulcuvant');
      await first.page.keyboard.type(' aldoilea');
      await expect.poll(copies, { timeout: 6_000 }).toContain('primulcuvant aldoilea');

      // 2. Scris neîntrerupt: copia se face și fără nicio pauză de 2 secunde.
      await first.page.keyboard.type(' neintrerupt');
      const started = Date.now();
      let savedWhileTyping = false;
      while (!savedWhileTyping && Date.now() - started < 14_000) {
        await first.page.keyboard.type('x');
        await first.page.waitForTimeout(250);
        savedWhileTyping = copies().includes('neintrerupt');
      }
      expect(savedWhileTyping).toBe(true);
      await expect(first.page.getByText(/Auto-salvat local/)).toBeVisible();
    } finally {
      await crash(first.app);
    }

    // 3. După închiderea bruscă, documentul restaurat are tot textul. Apoi un .md editat în „Sursă .md”.
    const second = await launch();
    try {
      const recovered = second.page.getByTestId('pf-recovered-docs');
      await recovered.getByRole('button', { name: 'Restaurează' }).first().click();
      await expect(second.page.locator('.pf-doc-editor')).toContainText('primulcuvant aldoilea neintrerupt');
    } finally {
      await crash(second.app);
    }

    const third = await launch([mdFile]);
    try {
      await third.page.getByTestId('pf-md-mode-source').click();
      const area = third.page.getByTestId('pf-md-source-editor');
      await expect(area).toHaveValue(/Text vechi/);
      await area.press('Control+End');
      await third.page.keyboard.type('**scrisinsursa**');
      await expect.poll(copies, { timeout: 6_000 }).toContain('<strong>scrisinsursa</strong>');
    } finally {
      await crash(third.app);
    }
  } finally {
    fs.rmSync(sharedDir, { recursive: true, force: true });
  }
});

test('100. Tabel: încadrare text, înălțimea rândului, revărsare peste vecine și Alt+Enter, cu salvare și redeschidere', async () => {
  const { app, page, tmpDir } = await launchApp();
  const out = path.join(tmpDir, 'incadrare.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    const cell = (r: number, c: number) => page.getByTestId(`pf-sheet-cell-${r}-${c}`);
    const header = (r: number) => page.getByTestId(`pf-sheet-row-header-${r}`);
    const formula = page.getByTestId('pf-formula-input');
    // Numărul rândului stă în rând, deasupra liniei de 1 px: înălțimea e a rândului întreg.
    const height = (r: number) =>
      header(r).evaluate((el) => (el.parentElement as HTMLElement).offsetHeight);
    const setCell = async (r: number, c: number, val: string) => {
      await cell(r, c).click();
      await formula.fill(val);
      await formula.press('Enter');
    };
    const dragRow = async (r: number, dy: number) => {
      const box = (await page.getByTestId(`pf-row-resize-${r}`).boundingBox())!;
      const x = box.x + box.width / 2;
      const y = box.y + box.height / 2;
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x, y + dy, { steps: 5 });
      await page.mouse.up();
    };
    await expect(cell(0, 0)).toBeVisible();

    // Încadrarea face rândul mai înalt; Anulează și Refă.
    const long = 'Un text destul de lung care nu încape într-o singură coloană';
    await setCell(0, 0, long);
    expect(await height(0)).toBe(26);
    await cell(0, 0).click();
    await page.getByTestId('pf-sheet-wrap-btn').click();
    await expect(page.getByTestId('pf-sheet-wrap-btn')).toHaveAttribute('aria-pressed', 'true');
    await expect.poll(() => height(0)).toBeGreaterThan(50);
    const autoHeight = await height(0);
    // Textul încape întreg în rândul crescut.
    expect(
      await cell(0, 0).locator('span').first().evaluate((el) => el.scrollHeight <= el.clientHeight),
    ).toBe(true);
    await page.getByTestId('pf-sheet-undo-btn').click();
    await expect.poll(() => height(0)).toBe(26);
    await page.getByTestId('pf-sheet-redo-btn').click();
    await expect.poll(() => height(0)).toBe(autoHeight);

    // Tragerea fixează înălțimea (un singur pas de Anulează); dublu-clic revine la automat.
    await dragRow(2, 60);
    expect(await height(2)).toBe(86);
    await page.getByTestId('pf-sheet-undo-btn').click();
    await expect.poll(() => height(2)).toBe(26);
    await page.getByTestId('pf-sheet-redo-btn').click();
    await expect.poll(() => height(2)).toBe(86);
    await dragRow(0, -200);
    expect(await height(0)).toBe(18);
    await page.getByTestId('pf-row-resize-0').dblclick();
    await expect.poll(() => height(0)).toBe(autoHeight);

    // Mai multe rânduri întregi selectate se redimensionează împreună.
    await header(8).click();
    await header(10).click({ modifiers: ['Shift'] });
    await dragRow(9, 14);
    for (const r of [8, 9, 10]) expect(await height(r)).toBe(40);
    expect(await height(11)).toBe(26);

    // Revărsare: peste vecina goală, oprită la prima plină; clicul ajunge la celula acoperită.
    const spill = page.getByTestId('pf-sheet-spill-4-0');
    await setCell(4, 0, long);
    await expect(spill).toBeVisible();
    const freeWidth = (await spill.boundingBox())!.width;
    expect(freeWidth).toBeGreaterThan(300);
    await cell(4, 1).click();
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B5');
    await setCell(4, 2, 'x');
    await expect
      .poll(async () => Math.round((await spill.boundingBox())!.width))
      .toBeLessThanOrEqual(208);
    await setCell(4, 1, 'y');
    await expect(spill).toHaveCount(0);

    // Numerele nu curg: cele care nu încap arată ####, cu valoarea întreagă în title.
    await setCell(5, 0, '12345678901234567890');
    await expect(cell(5, 0)).toHaveText('####');
    await expect(cell(5, 0)).toHaveAttribute('title', /^123456789012/);

    // Alt+Enter: rând nou în celulă, încadrare activă.
    await cell(6, 0).dblclick();
    const editor = page.getByTestId('pf-cell-inline-input');
    await editor.pressSequentially('sus');
    await editor.press('Alt+Enter');
    await editor.pressSequentially('jos');
    await editor.press('Enter');
    await expect(editor).toHaveCount(0);
    expect(await cell(6, 0).textContent()).toBe('sus\njos');
    expect(await height(6)).toBe(38);
    await cell(6, 0).click();
    await expect(page.getByTestId('pf-sheet-wrap-btn')).toHaveAttribute('aria-pressed', 'true');
    await formula.press('Enter');
    expect(await cell(6, 0).textContent()).toBe('sus\njos');

    // Grafic ancorat pe rândul lui și derulare la o celulă de jos, cu rânduri înalte deasupra.
    await setCell(11, 0, 'Cat');
    await setCell(11, 1, 'Val');
    await setCell(12, 0, 'a');
    await setCell(12, 1, '5');
    await dragRow(3, 200);
    await cell(11, 0).click();
    await cell(12, 1).click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    await page.getByTestId('pf-chart-insert-btn').click();
    const chart = page.getByTestId('pf-sheet-chart');
    const anchorGap = async () =>
      Math.round((await chart.boundingBox())!.y - (await header(11).boundingBox())!.y);
    await expect(chart).toBeVisible();
    const chartRow = await chart.evaluate((el) => parseFloat((el as HTMLElement).style.top));
    const rowTopOf = (r: number) =>
      header(r).evaluate((el) => parseFloat((el.parentElement as HTMLElement).style.top));
    expect(chartRow).toBe(await rowTopOf(11));
    expect(await anchorGap()).toBe(0);
    await chart.click();
    await page.keyboard.press('Escape');

    // Pe un ecran mic primul rând a ieșit din vedere.
    await page.keyboard.press('Control+Home');
    await cell(0, 1).click();
    for (let i = 0; i < 25; i++) await page.keyboard.press('ArrowDown');
    await expect(page.getByTestId('pf-cell-address')).toHaveText('B26');
    await expect(cell(25, 1)).toBeInViewport();

    // Salvare: doar rândurile fixate primesc ht.
    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, out);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(out)).toBe(true);
    const zip = await JSZip.loadAsync(fs.readFileSync(out));
    const sheetXml = (await zip.file('xl/worksheets/sheet1.xml')!.async('string')) ?? '';
    const rowTag = (r: number) => sheetXml.match(new RegExp(`<row r="${r}"[^>]*>`))?.[0] ?? '';
    expect(rowTag(3)).toContain('ht="64.5" customHeight="1"');
    expect(rowTag(1)).not.toContain('ht=');
    expect(rowTag(7)).not.toContain('ht=');
    expect(await zip.file('xl/styles.xml')!.async('string')).toContain('wrapText="1"');

    await reopenSheet(page);
    await cell(0, 0).click();
    await expect(page.getByTestId('pf-sheet-wrap-btn')).toHaveAttribute('aria-pressed', 'true');
    await expect.poll(() => height(0)).toBe(autoHeight);
    expect(await height(2)).toBe(86);
    expect(await height(3)).toBe(226);
    expect(await height(9)).toBe(40);
    expect(await cell(6, 0).textContent()).toBe('sus\njos');
    // Pe un ecran mic graficul e sub marginea ferestrei: coboară până la el, apoi înapoi.
    for (let i = 0; i < 12; i++) await page.keyboard.press('ArrowDown');
    expect(await chart.evaluate((el) => parseFloat((el as HTMLElement).style.top))).toBe(
      await rowTopOf(11),
    );
    await page.keyboard.press('Control+Home');

    // Inserarea unui rând deasupra mută înălțimile fixate.
    await header(0).click({ button: 'right' });
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await expect.poll(() => height(3)).toBe(86);
    expect(await height(2)).toBe(26);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('101. Tabel: formatare ca tabel, font, chenare, ambele teme, grafic peste rânduri înalte, salvare și redeschidere', async () => {
  const { app, page, tmpDir } = await launchApp();
  const out = path.join(tmpDir, 'aspect.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    const cell = (r: number, c: number) => page.getByTestId(`pf-sheet-cell-${r}-${c}`);
    const formula = page.getByTestId('pf-formula-input');
    const setCell = async (r: number, c: number, val: string) => {
      await cell(r, c).click();
      await formula.fill(val);
      await formula.press('Enter');
    };
    const css = (r: number, c: number, prop: string) =>
      cell(r, c).evaluate((el, p) => getComputedStyle(el).getPropertyValue(p), prop);
    const rowHeight = (r: number) =>
      page
        .getByTestId(`pf-sheet-row-header-${r}`)
        .evaluate((el) => (el.parentElement as HTMLElement).offsetHeight);
    await expect(cell(0, 0)).toBeVisible();

    // La lățimea minimă a ferestrei, toate butoanele rămân în fereastră.
    await app.evaluate(({ BrowserWindow }) => {
      const win = BrowserWindow.getAllWindows()[0];
      win.unmaximize();
      win.setSize(960, 620);
    });
    await expect.poll(() => page.evaluate(() => window.innerWidth)).toBeLessThanOrEqual(970);
    for (const id of ['pf-sheet-table-format-btn', 'pf-sheet-borders-btn', 'pf-sheet-fontsize-select', 'pf-send-teacher-btn']) {
      const box = (await page.getByTestId(id).boundingBox())!;
      expect(box.x + box.width, id).toBeLessThanOrEqual(await page.evaluate(() => window.innerWidth));
    }
    // Mărime de fereastră maximizată, fără `maximize()`: acela ar aduce fereastra pe ecran.
    await app.evaluate(({ BrowserWindow, screen }) => {
      const { width, height } = screen.getPrimaryDisplay().workArea;
      BrowserWindow.getAllWindows()[0].setSize(width, height);
    });

    const data = [['Produs', 'Preț'], ['Mere', '5'], ['Pere', '7'], ['Prune', '4']];
    for (let r = 0; r < data.length; r++) for (let c = 0; c < 2; c++) await setCell(r, c, data[r][c]);

    // O singură celulă selectată: se formatează tot blocul, într-un singur pas de Anulează.
    await cell(2, 1).click();
    await page.getByTestId('pf-sheet-table-format-btn').click();
    await page.getByTestId('pf-table-style-blue').click();
    await page.getByTestId('pf-table-apply-btn').click();
    await cell(6, 6).click();
    const lightTheme = async () => {
      expect(await css(0, 0, 'background-color')).toBe('rgb(31, 78, 121)');
      expect(await css(0, 1, 'color')).toBe('rgb(255, 255, 255)');
      expect(await css(1, 0, 'background-color')).toBe('rgb(221, 235, 247)');
    };
    await lightTheme();
    await expect(page.getByTestId('pf-sheet-border-3-1')).toHaveCount(1);
    await page.getByTestId('pf-sheet-undo-btn').click();
    await expect(page.getByTestId('pf-sheet-border-3-1')).toHaveCount(0);
    expect(await css(0, 0, 'background-color')).not.toBe('rgb(31, 78, 121)');
    await page.getByTestId('pf-sheet-redo-btn').click();
    await lightTheme();

    // Selecția se vede peste fundalul celulei.
    await cell(0, 0).click();
    await cell(1, 1).click({ modifiers: ['Shift'] });
    expect(await css(1, 0, 'background-image')).toContain('linear-gradient');

    // Temă întunecată: fundalul deschis primește text închis.
    await page.getByTitle('Schimbă tema').click();
    await cell(6, 6).click();
    await lightTheme();
    expect(await css(1, 0, 'color')).toBe('rgb(27, 31, 36)');
    await page.getByTitle('Schimbă tema').click();

    // Cursiv, subliniat, culoare, font și mărime; rândul cu text mare crește fără încadrare.
    await setCell(5, 0, 'Mare');
    await cell(5, 0).click();
    await page.keyboard.press('Control+i');
    await page.keyboard.press('Control+u');
    await expect(page.getByTestId('pf-sheet-italic-btn')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.getByTestId('pf-sheet-underline-btn')).toHaveAttribute('aria-pressed', 'true');
    await page.getByTestId('pf-sheet-textcolor-input').fill('#c00000');
    await page.getByTestId('pf-sheet-font-select').selectOption('Arial');
    await page.getByTestId('pf-sheet-fontsize-select').selectOption('28');
    expect(await css(5, 0, 'font-style')).toBe('italic');
    expect(await css(5, 0, 'color')).toBe('rgb(192, 0, 0)');
    expect(await css(5, 0, 'font-family')).toContain('Arial');
    expect(parseFloat(await css(5, 0, 'font-size'))).toBeCloseTo((12 * 28) / 11, 1);
    await expect.poll(() => rowHeight(5)).toBe(47);
    expect(
      await cell(5, 0).locator('span').first().evaluate((el) => getComputedStyle(el).textDecorationLine),
    ).toBe('underline');
    await cell(5, 0).dblclick();
    expect(
      parseFloat(await page.getByTestId('pf-cell-inline-input').evaluate((el) => getComputedStyle(el).fontSize)),
    ).toBeCloseTo((12 * 28) / 11, 1);
    await page.getByTestId('pf-cell-inline-input').press('Escape');

    // Contur pe un bloc.
    await cell(7, 0).click();
    await cell(8, 1).click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-borders-btn').click();
    await page.getByTestId('pf-sheet-borders-outline').click();
    await expect(page.getByTestId('pf-sheet-border-8-1')).toHaveCount(1);

    // Grafic tras peste rânduri înalte: rămâne unde îi dai drumul (la începutul celui mai apropiat rând).
    await cell(0, 0).click();
    await cell(3, 1).click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    await page.getByTestId('pf-chart-insert-btn').click();
    const chart = page.getByTestId('pf-sheet-chart');
    const before = (await chart.boundingBox())!;
    const target = (await page.getByTestId('pf-sheet-row-header-9').boundingBox())!;
    await page.mouse.move(before.x + 60, before.y + 20);
    await page.mouse.down();
    await page.mouse.move(before.x + 60, before.y + 20 + (target.y - before.y) + 4, { steps: 8 });
    await page.mouse.up();
    await expect
      .poll(async () => Math.round((await chart.boundingBox())!.y - target.y))
      .toBe(0);

    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, out);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(out)).toBe(true);
    await page.keyboard.press('Control+o');
    await expect(cell(5, 0)).toHaveText('Mare');
    await cell(6, 6).click();
    await lightTheme();
    expect(await css(5, 0, 'font-style')).toBe('italic');
    expect(await css(5, 0, 'color')).toBe('rgb(192, 0, 0)');
    expect(await css(5, 0, 'font-family')).toContain('Arial');
    await expect.poll(() => rowHeight(5)).toBe(47);
    await expect(page.getByTestId('pf-sheet-border-8-1')).toHaveCount(1);
    await expect(page.getByTestId('pf-sheet-border-0-0')).toHaveCount(1);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('102. Tabel: recuperarea după închidere bruscă păstrează înălțimile de rând și stilurile', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-look-recovery-'));
  const userDataDir = path.join(sharedDir, 'user-data');
  const start = async () => {
    const app = await electron.launch({
      args: ['.', `--user-data-dir=${userDataDir}`],
      cwd: PROJECT_ROOT,
    });
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    return { app, page };
  };

  const first = await start();
  try {
    const { page } = first;
    await page.getByRole('button', { name: /Tabel/ }).click();
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-formula-input').fill('Recuperat');
    await page.getByTestId('pf-formula-input').press('Enter');
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-italic-btn').click();
    await page.getByTestId('pf-sheet-borders-btn').click();
    await page.getByTestId('pf-sheet-borders-all').click();
    const handle = (await page.getByTestId('pf-row-resize-2').boundingBox())!;
    await page.mouse.move(handle.x + 10, handle.y + 3);
    await page.mouse.down();
    await page.mouse.move(handle.x + 10, handle.y + 53, { steps: 5 });
    await page.mouse.up();

    const autosaveDir = path.join(userDataDir, 'autosave');
    await expect
      .poll(
        () =>
          fs.existsSync(autosaveDir)
            ? fs
                .readdirSync(autosaveDir)
                .filter((f) => f.endsWith('.json'))
                .map((f) => fs.readFileSync(path.join(autosaveDir, f), 'utf-8'))
                .join('')
            : '',
        { timeout: 20_000 },
      )
      .toContain('rowHeights');
  } finally {
    await first.app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await first.app.close();
  }

  const second = await start();
  try {
    const { page } = second;
    await page.getByTestId('pf-recovered-docs').getByRole('button', { name: 'Restaurează' }).first().click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('Recuperat');
    expect(
      await page.getByTestId('pf-sheet-cell-0-0').evaluate((el) => getComputedStyle(el).fontStyle),
    ).toBe('italic');
    await expect(page.getByTestId('pf-sheet-border-0-0')).toHaveCount(1);
    expect(
      await page
        .getByTestId('pf-sheet-row-header-2')
        .evaluate((el) => (el.parentElement as HTMLElement).offsetHeight),
    ).toBe(76);
  } finally {
    await closeApp(second.app, sharedDir);
  }
});

test('103. Tabel: tipurile noi de grafic se inserează, se schimbă și rămân după salvare în .xlsx', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outXlsx = path.join(tmpDir, 'grafice-d3.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    const setCell = async (r: number, c: number, val: string) => {
      await page.getByTestId(`pf-sheet-cell-${r}-${c}`).click();
      await page.getByTestId('pf-formula-input').fill(val);
      await page.getByTestId('pf-formula-input').press('Enter');
    };
    const rows = [
      ['Luna', 'Venit', 'Cost'],
      ['Ian', '10', '30'],
      ['Feb', '-5', ''],
      ['Mar', '20', '20'],
    ];
    for (let r = 0; r < rows.length; r++) {
      for (let c = 0; c < 3; c++) if (rows[r][c]) await setCell(r, c, rows[r][c]);
    }

    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-cell-3-2').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    const preview = page.getByTestId('pf-sheet-chart-svg');
    const rects = preview.locator('g > g > rect');
    await expect(rects).toHaveCount(5);
    const width = async () => (await rects.first().boundingBox())!.width;
    const height = async () => (await rects.first().boundingBox())!.height;
    expect(await height()).toBeGreaterThan(await width());

    // Bare: aceleași date, culcate.
    await page.getByTestId('pf-chart-type-bar').click();
    await expect(rects).toHaveCount(5);
    expect(await width()).toBeGreaterThan(await height());

    // Stivuit 100%: axa în procente, gruparea apare doar unde are sens.
    await page.getByTestId('pf-chart-grouping').selectOption('percentStacked');
    await expect(preview).toContainText('100%');
    await page.getByTestId('pf-chart-type-line').click();
    await expect(page.getByTestId('pf-chart-grouping')).toHaveCount(0);
    // Celula goală din „Cost” întrerupe linia: rămâne doar linia lui „Venit”.
    await expect(preview.locator('polyline')).toHaveCount(1);
    await expect(preview.locator('circle')).toHaveCount(5);
    await page.getByTestId('pf-chart-type-area').click();
    await expect(preview.locator('polygon')).toHaveCount(2);
    await page.getByTestId('pf-chart-type-scatter').click();
    await expect(preview.locator('circle')).toHaveCount(5);
    await expect(preview.locator('polyline')).toHaveCount(0);
    await page.getByTestId('pf-chart-type-doughnut').click();
    await expect(preview.locator('path')).toHaveCount(4);

    await page.getByTestId('pf-chart-type-column').click();
    await page.getByTestId('pf-chart-grouping').selectOption('stacked');
    await page.getByTestId('pf-chart-title-input').fill('Buget');
    await page.getByTestId('pf-chart-insert-btn').click();
    const chartEl = page.getByTestId('pf-sheet-chart');
    await expect(chartEl.locator('svg g > g > rect')).toHaveCount(5);

    // Editare prin dublu-clic: bare, legendă jos, fără valori.
    await chartEl.dblclick();
    await expect(page.getByTestId('pf-chart-grouping')).toHaveValue('stacked');
    // Legenda neatinsă urmează tipul: plăcinta o primește la dreapta, coloanele sus.
    await expect(page.getByTestId('pf-chart-legend-pos')).toHaveValue('top');
    await page.getByTestId('pf-chart-type-pie').click();
    await expect(page.getByTestId('pf-chart-legend-pos')).toHaveValue('right');
    await page.getByTestId('pf-chart-type-bar').click();
    await page.getByTestId('pf-chart-legend-pos').selectOption('bottom');
    await page.getByTestId('pf-chart-values').uncheck();
    await page.getByTestId('pf-chart-insert-btn').click();
    await expect(chartEl.locator('[data-chart-value]')).toHaveCount(0);

    await app.evaluate(({ dialog }, targetPath) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: targetPath });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [targetPath] });
    }, outXlsx);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outXlsx)).toBe(true);

    const zip = await JSZip.loadAsync(fs.readFileSync(outXlsx));
    const xml = await zip.file('xl/charts/chart1.xml')!.async('string');
    expect(xml).toContain('<c:barDir val="bar"/>');
    expect(xml).toContain('<c:grouping val="stacked"/>');
    expect(xml).toContain('<c:legendPos val="b"/>');
    expect(xml).not.toContain('<c:showVal val="1"/>');

    await page.keyboard.press('Control+o');
    await expect(chartEl).toContainText('Buget');
    await chartEl.dblclick();
    await expect(page.getByTestId('pf-chart-type-bar')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.getByTestId('pf-chart-grouping')).toHaveValue('stacked');
    await expect(page.getByTestId('pf-chart-legend-pos')).toHaveValue('bottom');
    await expect(page.getByTestId('pf-chart-values')).not.toBeChecked();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('104. Prezentări B2–B4: rânduri, buline, majuscule, titlu neîngroșat și formă umplută din .pptx, cu salvare și redeschidere', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-b2-'));
  const pptxPath = path.join(workDir, 'text-umpleri.pptx');
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const xfrm = (y: number) => `<a:xfrm><a:off x="1000000" y="${y}"/><a:ext cx="6000000" cy="1500000"/></a:xfrm>`;
  const shape = (ph: string, spPr: string, body: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>',
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${ns}><p:cSld><p:spTree>${shape(
      '<p:ph type="title"/>',
      xfrm(300000),
      '<a:p><a:r><a:rPr lang="ro-RO" cap="all"/><a:t>titlu</a:t></a:r><a:br/><a:r><a:rPr lang="ro-RO"/><a:t>al doilea rând</a:t></a:r></a:p>',
    )}${shape(
      '',
      `${xfrm(2500000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill>`,
      '<a:p><a:pPr><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="ro-RO" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Punct</a:t></a:r></a:p>',
    )}</p:spTree></p:cSld></p:sld>`,
  );
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    const board = page.getByTestId('pf-slide-board');
    const title = board.getByTestId('pf-slide-box').first();
    const filled = board.getByTestId('pf-slide-box').nth(1);
    const check = async () => {
      await expect(title.locator('h2 br:not(.ProseMirror-trailingBreak)')).toHaveCount(1);
      await expect(title).toHaveCSS('font-weight', '400');
      await expect(title.locator('span[data-cap="all"]')).toHaveCSS('text-transform', 'uppercase');
      await expect(title.locator('h2')).toContainText('al doilea rând');
      await expect(filled).toHaveCSS('background-color', 'rgb(79, 129, 189)');
      await expect(filled.locator('ul li strong')).toHaveText('Punct');
    };
    await check();

    // O literă în plus, ca fișierul să aibă ce salva.
    await filled.locator('li p').click();
    await page.keyboard.press('End');
    await page.keyboard.type('!');
    const before = fs.statSync(pptxPath).mtimeMs;
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.statSync(pptxPath).mtimeMs, { timeout: 15_000 }).not.toBe(before);

    const saved = await JSZip.loadAsync(fs.readFileSync(pptxPath));
    const xml = await saved.file('ppt/slides/slide1.xml')!.async('string');
    expect(xml).toContain('<a:br>');
    expect(xml).toContain('cap="all"');
    expect(xml).toContain('<a:t>titlu</a:t>');
    expect(xml).toContain('<a:srgbClr val="4F81BD"/>');

    const again = await launchApp([pptxPath]);
    try {
      const reopened = again.page.getByTestId('pf-slide-board').getByTestId('pf-slide-box');
      await expect(reopened.first()).toHaveCSS('font-weight', '400');
      await expect(reopened.first().locator('span[data-cap="all"]')).toHaveText('titlu');
      await expect(reopened.nth(1)).toHaveCSS('background-color', 'rgb(79, 129, 189)');
      await expect(reopened.nth(1).locator('ul li')).toHaveText('Punct!');
    } finally {
      await closeApp(again.app, again.tmpDir);
    }
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('105. Prezentări B2–B4-R1: caseta cu text umplută are controalele formelor, „Fără” scoate câmpul, un Undo pe schimbare', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-r1-'));
  const pptxPath = path.join(workDir, 'caseta-umpluta.pptx');
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>',
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${ns}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="6000000" cy="1500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4F81BD"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="ro-RO"/><a:t>Umplută</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  );
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    const box = page.getByTestId('pf-slide-board').getByTestId('pf-slide-box').first();
    const blue = 'rgb(79, 129, 189)';
    const clear = 'rgba(0, 0, 0, 0)';
    await expect(box).toHaveCSS('background-color', blue);
    // Marginile din fișier (zero) în planșă, miniatură și prezentare.
    const padded = (root: Locator) => root.locator('div[style*="padding"]').filter({ hasText: 'Umplută' }).last();
    await expect(padded(box)).toHaveCSS('padding', '0px');
    await expect(page.getByTestId('pf-slide-thumb').first().getByText('Umplută').locator('xpath=ancestor::div[contains(@style,"left")][1]')).toHaveCSS('padding', '0px');
    await page.getByTestId('pf-slide-present-btn').click();
    await expect(
      page.getByTestId('pf-slide-presenter').getByText('Umplută').locator('xpath=ancestor::div[contains(@style,"left")][1]'),
    ).toHaveCSS('padding', '0px');
    await page.keyboard.press('Escape');
    // Bara de sus are aceeași înălțime cu sau fără selecție (la 1440 px, controalele formei nu mai încăpeau pe rând).
    const bar = page.getByTestId('pf-shape-style-bar');
    const undo = page.getByTestId('pf-slide-undo-btn');
    const toolbarHeight = () => page.locator('[data-module="slides"] > div').first().evaluate((el) => el.clientHeight);
    for (const width of [944, 1440]) {
      await app.evaluate(({ BrowserWindow }, w) => {
        const win = BrowserWindow.getAllWindows()[0];
        win.unmaximize();
        win.setContentSize(w, 760);
      }, width);
      await expect.poll(() => page.evaluate(() => window.innerWidth)).toBe(width);
      await page.getByTestId('pf-slide-thumb').first().click();
      await expect(bar).toBeHidden();
      const plain = await toolbarHeight();
      await box.getByText('Umplută').click();
      await expect(bar).toBeVisible();
      expect(await toolbarHeight()).toBe(plain);
    }

    await bar.getByTestId('pf-shape-fill-input').fill('#00ff00');
    await expect(box).toHaveCSS('background-color', 'rgb(0, 255, 0)');
    await undo.click();
    await expect(box).toHaveCSS('background-color', blue);
    await expect(undo).toBeDisabled();

    await box.getByText('Umplută').click();
    await bar.getByRole('button', { name: 'Fără' }).first().click();
    await expect(box).toHaveCSS('background-color', clear);
    await bar.getByRole('button', { name: 'Fără' }).last().click();
    await expect(box).toHaveCSS('outline-style', 'none');
    // Fără umplere și fără contur nu mai e ce controla.
    await expect(bar).toBeHidden();
    await undo.click();
    await expect(box).toHaveCSS('outline-style', 'solid');
    await expect(box).toHaveCSS('background-color', clear);
    await undo.click();
    await expect(box).toHaveCSS('background-color', blue);
    await expect(undo).toBeDisabled();
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('106. Prezentări B5: notele vorbitorului se citesc, se scriu cu Undo pe reprize, se văd în prezentare cu N și se salvează', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-note-'));
  const pptxPath = path.join(workDir, 'note.pptx');
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const rel = (type: string, target: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/></Relationships>`;
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rel('slide', 'slides/slide1.xml'));
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${ns}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="6000000" cy="1500000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:r><a:t>Pe slide</a:t></a:r></a:p><a:p><a:pPr marL="457200"/><a:r><a:t>Indentat</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  );
  zip.file('ppt/slides/_rels/slide1.xml.rels', rel('notesSlide', '../notesSlides/notesSlide3.xml'));
  zip.file(
    'ppt/notesSlides/notesSlide3.xml',
    `<p:notes ${ns}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="3" name="N"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Salută clasa</a:t></a:r></a:p><a:p><a:r><a:t>Arată harta</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`,
  );
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    const notes = page.getByTestId('pf-slide-notes');
    const board = page.getByTestId('pf-slide-board');
    const boxes = board.getByTestId('pf-slide-box');
    const undo = page.getByTestId('pf-slide-undo-btn');
    const original = 'Salută clasa\nArată harta';
    await expect(notes).toHaveValue(original);
    await expect(page.getByTestId('pf-slide-thumb-notes')).toHaveCount(1);
    await expect(boxes.first()).toHaveClass(/absolute/);
    await expect(boxes.first().locator('.pf-slide-tiptap')).toHaveCSS('white-space', 'pre');

    // Marginea paragrafului rămâne și după ce editorul rescrie textul.
    const indented = boxes.first().locator('p', { hasText: 'Indentat' });
    await indented.click();
    await page.keyboard.press('End');
    await page.keyboard.type('!');
    await expect(indented).toHaveCSS('margin-left', '48px');

    // Tastele din note nu ajung la planșă; o repriză de tastare = un pas de Undo.
    await boxes.first().getByText('Pe slide').click();
    await notes.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.type(' pe perete');
    await page.keyboard.press('ArrowLeft');
    await page.keyboard.press('Delete');
    await page.keyboard.press('Backspace');
    await page.keyboard.press('Control+b');
    await expect(boxes).toHaveCount(1);
    await expect(notes).toHaveValue(`${original} pe pere`);
    await expect(page.getByText('● Nesalvat')).toBeVisible();
    await page.keyboard.press('Control+z');
    await expect(notes).toHaveValue(original);
    await expect(undo).toBeDisabled();
    await expect(indented).toHaveText('Indentat!');
    await page.keyboard.press('Control+y');
    await expect(notes).toHaveValue(`${original} pe pere`);

    // Copia de recuperare le cuprinde.
    const userData = path.join(tmpDir, 'user-data', 'autosave');
    await expect
      .poll(
        () =>
          fs.existsSync(userData)
            ? fs.readdirSync(userData).map((f) => fs.readFileSync(path.join(userData, f), 'utf8')).join('')
            : '',
        { timeout: 15_000 },
      )
      .toContain('pe pere');

    // Duplicarea copiază notele; un slide nou nu are.
    await page.getByTestId('pf-slide-thumb').first().hover();
    await page.getByTitle('Duplică slide').first().click();
    await expect(notes).toHaveValue(`${original} pe pere`);
    await page.getByTestId('pf-add-slide-btn').click();
    await expect(notes).toHaveValue('');

    // Schimbarea aranjamentului nu pierde notele.
    await page.getByTestId('pf-slide-thumb').first().click();
    await page.getByTestId('pf-slide-layout-select').selectOption('two-columns');
    await expect(notes).toHaveValue(`${original} pe pere`);
    await undo.click();
    await expect(boxes.getByText('Pe slide')).toBeVisible();
    await page.getByTestId('pf-slide-thumb').nth(2).click();

    // Zona se ascunde și starea rămâne.
    const toggle = page.getByTestId('pf-slide-notes-toggle');
    await toggle.click();
    await expect(notes).toHaveCount(0);
    expect(await page.evaluate(() => window.localStorage.getItem('pf.slides.notesVisible'))).toBe('0');
    await toggle.click();
    await expect(notes).toBeVisible();

    // Modul Prezintă: ascunse implicit, N le arată și le ascunde.
    await page.getByTestId('pf-slide-thumb').first().click();
    await page.getByTestId('pf-slide-present-btn').click();
    const presenter = page.getByTestId('pf-slide-presenter');
    const band = page.getByTestId('pf-slide-present-notes');
    await expect(presenter).toContainText('1 / 3');
    await expect(band).toHaveCount(0);
    await page.keyboard.press('n');
    await expect(band).toContainText('Arată harta');
    await expect(presenter).toContainText('1 / 3');
    // Slide-ul se micșorează: banda nu îl acoperă.
    await expect
      .poll(async () => {
        const slideBox = await presenter.locator('[data-transition]').boundingBox();
        const bandBox = await band.boundingBox();
        return bandBox!.y - (slideBox!.y + slideBox!.height);
      })
      .toBeGreaterThanOrEqual(-1);
    await page.keyboard.press('ArrowRight');
    await page.keyboard.press('ArrowRight');
    await expect(band).toContainText('Fără note la acest slide.');
    await page.keyboard.press('n');
    await expect(band).toHaveCount(0);
    await page.keyboard.press('Escape');

    const before = fs.statSync(pptxPath).mtimeMs;
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.statSync(pptxPath).mtimeMs, { timeout: 15_000 }).not.toBe(before);
    await expect(page.getByTestId('pf-slides-import-warnings')).toHaveCount(0);
    const saved = await JSZip.loadAsync(fs.readFileSync(pptxPath));
    expect(await saved.file('ppt/notesSlides/notesSlide1.xml')!.async('string')).toContain('Arată harta pe pere</a:t>');
    expect(saved.file('ppt/notesSlides/notesSlide3.xml')).toBeNull();
    expect(await saved.file('ppt/slides/slide1.xml')!.async('string')).toMatch(/<a:pPr[^>]* marL="457200"/);

    const again = await launchApp([pptxPath]);
    try {
      await expect(again.page.getByTestId('pf-slide-notes')).toHaveValue(`${original} pe pere`);
      await expect(again.page.getByTestId('pf-slide-thumb-notes')).toHaveCount(2);
    } finally {
      await closeApp(again.app, again.tmpDir);
    }
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('107. Prezentări B6: un .pptx 4:3 se vede fără benzi, iese în PDF și se salvează cu mărimea lui; un slide portret nu iese din fereastră', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-4x3-'));
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const deckFile = async (name: string, cx: number, cy: number) => {
    const zip = new JSZip();
    zip.file(
      'ppt/presentation.xml',
      `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="${cx}" cy="${cy}"/></p:presentation>`,
    );
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`,
    );
    zip.file(
      'ppt/slides/slide1.xml',
      `<p:sld ${ns}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${(cx * 3) / 4}" y="${(cy * 3) / 4}"/><a:ext cx="${cx / 4}" cy="${cy / 4}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Colț</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    );
    const file = path.join(workDir, name);
    fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }));
    return file;
  };
  const pptxPath = await deckFile('patru-trei.pptx', 9144000, 6858000);
  const outPdf = path.join(workDir, 'patru-trei.pdf');
  const ratio = (b: { width: number; height: number }) => b.width / b.height;

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await app.evaluate(({ dialog }, pdf) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: pdf });
    }, outPdf);
    const board = page.getByTestId('pf-slide-board');
    const box = board.getByTestId('pf-slide-box').first();
    await expect(box).toContainText('Colț');
    await expect(page.getByTestId('pf-slides-import-warnings')).toHaveCount(0);
    await expect(page.getByText('1280 × 960')).toBeVisible();
    expect(ratio((await board.boundingBox())!)).toBeCloseTo(4 / 3, 2);
    const thumb = (await page.getByTestId('pf-slide-thumb').first().locator(':scope > div').nth(1).boundingBox())!;
    expect(ratio(thumb)).toBeCloseTo(4 / 3, 1);

    // Caseta din colț stă în colț și nu poate fi împinsă sub marginea de jos.
    const inside = async () => {
      const b = (await board.boundingBox())!;
      const c = (await box.boundingBox())!;
      return { right: (c.x + c.width - b.x) / b.width, bottom: (c.y + c.height - b.y) / b.height };
    };
    expect((await inside()).right).toBeCloseTo(1, 2);
    expect((await inside()).bottom).toBeCloseTo(1, 2);
    await box.click({ position: { x: 4, y: 4 } });
    await page.keyboard.press('Escape');
    await box.click({ position: { x: 4, y: 4 } });
    for (let i = 0; i < 3; i += 1) await page.keyboard.press('Shift+ArrowDown');
    expect((await inside()).bottom).toBeCloseTo(1, 2);

    await page.getByTestId('pf-slide-present-btn').click();
    const slide = page.getByTestId('pf-slide-presenter').locator('[data-transition]');
    await expect.poll(async () => ratio((await slide.boundingBox())!)).toBeCloseTo(4 / 3, 2);
    const view = await page.evaluate(() => ({ w: window.innerWidth, h: window.innerHeight }));
    const shown = (await slide.boundingBox())!;
    expect(shown.height).toBeLessThanOrEqual(view.h + 1);
    expect(shown.width).toBeLessThanOrEqual(view.w + 1);
    await page.keyboard.press('Escape');

    await page.getByTestId('pf-slide-export-pdf-btn').click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 15_000 }).toBe(true);
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdfDoc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(outPdf)) }).promise;
    expect(pdfDoc.numPages).toBe(1);
    const size = (await pdfDoc.getPage(1)).getViewport({ scale: 1 });
    expect([Math.round(size.width), Math.round(size.height)]).toEqual([960, 720]);
    await pdfDoc.destroy();

    await page.getByTestId('pf-add-slide-btn').click();
    const before = fs.statSync(pptxPath).mtimeMs;
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.statSync(pptxPath).mtimeMs, { timeout: 15_000 }).not.toBe(before);
    const saved = await JSZip.loadAsync(fs.readFileSync(pptxPath));
    expect(await saved.file('ppt/presentation.xml')!.async('string')).toContain('<p:sldSz cx="9144000" cy="6858000"/>');

    const tall = await launchApp([await deckFile('portret.pptx', 3048000, 12192000)]);
    try {
      await tall.app.evaluate(({ BrowserWindow }) => {
        const win = BrowserWindow.getAllWindows()[0];
        win.unmaximize();
        win.setContentSize(1000, 640);
      });
      const tallBoard = tall.page.getByTestId('pf-slide-board');
      await expect(tallBoard).toBeVisible();
      await expect
        .poll(async () => {
          const b = (await tallBoard.boundingBox())!;
          const height = await tall.page.evaluate(() => window.innerHeight);
          return b.y >= 0 && b.y + b.height <= height;
        })
        .toBe(true);
      expect(ratio((await tallBoard.boundingBox())!)).toBeCloseTo(3048000 / 12192000, 2);
      const tallThumb = (await tall.page.getByTestId('pf-slide-thumb').first().boundingBox())!;
      expect(tallThumb.height).toBeLessThan(230);
    } finally {
      await closeApp(tall.app, tall.tmpDir);
    }
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('108. Prezentări B7: grupuri, conectori, tabel cu celule unite și imagine decupată se văd, se editează și rămân după salvare', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-obiecte-'));
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const rel = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
  const rels = (...items: string[]) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  // 16:9: un px de planșă = 9525 EMU.
  const E = 9525;
  const xfrm = (x: number, y: number, w: number, h: number, attrs = '') =>
    `<a:xfrm${attrs}><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`;
  const groupXml =
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${100 * E}" y="${60 * E}"/><a:ext cx="${400 * E}" cy="${200 * E}"/><a:chOff x="0" y="0"/><a:chExt cx="${200 * E}" cy="${100 * E}"/></a:xfrm><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:grpSpPr>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="3" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(100, 50, 100, 50)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:grpFill/></p:spPr></p:sp></p:grpSp>`;
  const line = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="C"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(700, 100, 300, 150, ' flipV="1"')}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="38100"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>`;
  const cell = (text: string, attrs = '') =>
    `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ro-RO" sz="1800"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
  const table =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${100 * E}" y="${360 * E}"/><a:ext cx="${600 * E}" cy="${120 * E}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="${300 * E}"/><a:gridCol w="${300 * E}"/></a:tblGrid>` +
    `<a:tr h="${60 * E}">${cell('Antet unit', ' gridSpan="2"')}${cell('', ' hMerge="1"')}</a:tr><a:tr h="${60 * E}">${cell('Stânga')}${cell('Dreapta')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const pic = `<p:pic><p:nvPicPr><p:cNvPr id="6" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:srcRect l="25000" r="25000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(900, 400, 200, 150)}</p:spPr></p:pic>`;
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml')));
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree>${groupXml}${line}${table}${pic}</p:spTree></p:cSld></p:sld>`);
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels(rel('rId2', 'image', '../media/image1.png')));
  zip.file(
    'ppt/media/image1.png',
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    { base64: true },
  );
  const pptxPath = path.join(workDir, 'obiecte.pptx');
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));
  const outPdf = path.join(workDir, 'obiecte.pdf');

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await app.evaluate(({ dialog }, pdf) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: pdf });
    }, outPdf);
    const board = page.getByTestId('pf-slide-board');
    const boxes = board.getByTestId('pf-slide-box');
    await expect(boxes).toHaveCount(4);
    await expect(page.getByTestId('pf-slides-import-warnings')).not.toContainText('grup');
    await expect(page.getByTestId('pf-slides-import-warnings')).not.toContainText(/un tabel|conector/);

    // Poziții în px de planșă, oricare ar fi mărirea.
    const at = async (locator: Locator) => {
      const b = (await board.boundingBox())!;
      const c = (await locator.boundingBox())!;
      const k = 1280 / b.width;
      return [(c.x - b.x) * k, (c.y - b.y) * k, c.width * k, c.height * k].map((v) => Math.round(v / 4) * 4);
    };
    expect(await at(boxes.nth(0))).toEqual([300, 160, 200, 100]);
    const arrow = board.getByTestId('pf-slide-line');
    await expect(arrow).toHaveAttribute('marker-end', /url/);
    expect(Number(await arrow.getAttribute('y1'))).toBeGreaterThan(Number(await arrow.getAttribute('y2')));
    const tableView = board.getByTestId('pf-slide-table');
    await expect(tableView.locator('td')).toHaveCount(3);
    await expect(tableView.locator('td').first()).toHaveAttribute('colspan', '2');
    await expect(board.getByTestId('pf-slide-crop').locator('img')).toHaveAttribute('style', /width: 200%/);
    await expect(page.getByTestId('pf-slide-thumb').first().getByTestId('pf-slide-table')).toHaveCount(1);

    await tableView.locator('td').nth(2).dblclick();
    const editor = page.getByTestId('pf-slide-cell-editor').locator('.ProseMirror');
    await expect(editor).toBeFocused();
    await page.keyboard.press('Control+a');
    await page.keyboard.type('Editată');
    await page.keyboard.press('Backspace');
    await page.keyboard.type('ă');
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('pf-slide-cell-editor')).toHaveCount(0);
    await expect(tableView.locator('td').nth(2)).toHaveText('Editată');
    await expect(boxes).toHaveCount(4);

    await page.getByTestId('pf-slide-present-btn').click();
    await expect(page.getByTestId('pf-slide-presenter').getByTestId('pf-slide-table')).toContainText('Editată');
    await page.keyboard.press('Escape');

    await page.getByTestId('pf-slide-export-pdf-btn').click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 15_000 }).toBe(true);
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdfDoc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(outPdf)) }).promise;
    const content = await (await pdfDoc.getPage(1)).getTextContent();
    const printed = content.items.map((i) => ('str' in i ? i.str : '')).join('');
    expect(printed).toContain('Antet unit');
    expect(printed).toContain('Editată');
    await pdfDoc.destroy();

    const before = fs.statSync(pptxPath).mtimeMs;
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.statSync(pptxPath).mtimeMs, { timeout: 15_000 }).not.toBe(before);
    const saved = await (await JSZip.loadAsync(fs.readFileSync(pptxPath))).file('ppt/slides/slide1.xml')!.async('string');
    expect(saved).toContain('<a:tbl>');
    expect(saved).toContain('gridSpan="2"');
    expect(saved).toContain('Editată');
    expect(saved).toContain('<a:srcRect l="25000" t="0" r="25000" b="0"/>');
    expect(saved).toContain('flipV="1"');

    const again = await launchApp([pptxPath]);
    try {
      const reopened = again.page.getByTestId('pf-slide-board');
      await expect(reopened.getByTestId('pf-slide-box')).toHaveCount(4);
      await expect(reopened.getByTestId('pf-slide-table').locator('td').first()).toHaveAttribute('colspan', '2');
      await expect(reopened.getByTestId('pf-slide-table').locator('td').nth(2)).toHaveText('Editată');
      await expect(reopened.getByTestId('pf-slide-line')).toHaveAttribute('marker-end', /url/);
      await expect(reopened.getByTestId('pf-slide-crop')).toHaveCount(1);
    } finally {
      await closeApp(again.app, again.tmpDir);
    }
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('109. Prezentări B8: graficele se văd cu datele și culorile din fișier, ies în PDF și rămân grafice PowerPoint', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-grafice-'));
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const rel = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
  const rels = (...items: string[]) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  const cache = (tag: 'str' | 'num', values: (string | number)[]) =>
    `<c:${tag}Ref><c:f>F!A1</c:f><c:${tag}Cache><c:ptCount val="${values.length}"/>${values
      .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
      .join('')}</c:${tag}Cache></c:${tag}Ref>`;
  const chart = (type: string) =>
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${ns}><c:chart><c:plotArea><c:${type}><c:barDir val="col"/><c:ser><c:idx val="0"/><c:tx>${cache('str', ['Vânzări'])}</c:tx><c:spPr><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></c:spPr><c:cat>${cache('str', ['Ian', 'Feb', 'Mar'])}</c:cat><c:val>${cache('num', [10, 30, 20])}</c:val></c:ser><c:dLbls><c:showVal val="1"/></c:dLbls></c:${type}></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>`;
  const frame = (id: number, x: number, rId: string) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${x}" y="1000000"/><a:ext cx="5000000" cy="3500000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml')));
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${ns}><p:cSld><p:spTree>${frame(2, 500000, 'rId2')}${frame(3, 6500000, 'rId3')}</p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    rels(rel('rId2', 'chart', '../charts/chart1.xml'), rel('rId3', 'chart', '../charts/chart2.xml')),
  );
  zip.file('ppt/charts/chart1.xml', chart('barChart'));
  zip.file('ppt/charts/chart2.xml', chart('radarChart'));
  const pptxPath = path.join(workDir, 'grafice.pptx');
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));
  const outPdf = path.join(workDir, 'grafice.pdf');

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await app.evaluate(({ dialog }, pdf) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: pdf });
    }, outPdf);
    const board = page.getByTestId('pf-slide-board');
    await expect(board.getByTestId('pf-slide-box')).toHaveCount(2);
    const warnings = page.getByTestId('pf-slides-import-warnings');
    await expect(warnings).toContainText('un grafic');
    await expect(warnings).toContainText('detalii ale graficelor');
    const shown = board.getByTestId('pf-slide-chart');
    await expect(shown).toContainText('Vânzări');
    await expect(shown).toContainText('Feb');
    await expect(shown.locator('rect[fill="#aa0000"]')).toHaveCount(3);
    await expect(shown.locator('[data-chart-value]')).toHaveText(['10', '30', '20']);
    await expect(board.getByTestId('pf-slide-chart-missing')).toHaveText('Grafic care nu poate fi afișat');
    await expect(page.getByTestId('pf-slide-thumb').first().getByTestId('pf-slide-chart')).toHaveCount(1);

    await page.getByTestId('pf-slide-present-btn').click();
    await expect(page.getByTestId('pf-slide-presenter').locator('rect[fill="#aa0000"]')).toHaveCount(3);
    await page.keyboard.press('Escape');

    await page.getByTestId('pf-slide-export-pdf-btn').click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 15_000 }).toBe(true);
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdfDoc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(outPdf)) }).promise;
    const content = await (await pdfDoc.getPage(1)).getTextContent();
    expect(content.items.map((i) => ('str' in i ? i.str : '')).join('')).toContain('Feb');
    await pdfDoc.destroy();

    await page.getByTestId('pf-add-slide-btn').click();
    const before = fs.statSync(pptxPath).mtimeMs;
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.statSync(pptxPath).mtimeMs, { timeout: 15_000 }).not.toBe(before);
    const saved = await JSZip.loadAsync(fs.readFileSync(pptxPath));
    const parts = Object.keys(saved.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    expect(parts).toHaveLength(1);
    expect(await saved.file(parts[0])!.async('string')).toContain('AA0000');

    const again = await launchApp([pptxPath]);
    try {
      const reopened = again.page.getByTestId('pf-slide-board').getByTestId('pf-slide-chart');
      await expect(reopened.locator('rect[fill="#aa0000"]')).toHaveCount(3);
      await expect(reopened.locator('[data-chart-value]')).toHaveText(['10', '30', '20']);
    } finally {
      await closeApp(again.app, again.tmpDir);
    }
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('110. Prezentări B7-B8: tabelul, graficul și imaginea decupată se redimensionează, se șterg cu Undo, se duplică și se recuperează; caseta rotită rămâne la locul ei', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-ops-'));
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const rel = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
  const rels = (...items: string[]) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  const E = 9525;
  const place = (x: number, y: number, w: number, h: number) =>
    `<a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/>`;
  const frame = (id: number, pos: string, uri: string, inner: string) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="F${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${pos}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/${uri}">${inner}</a:graphicData></a:graphic></p:graphicFrame>`;
  const cell = (text: string) =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
  const table = `<a:tbl><a:tblGrid><a:gridCol w="${200 * E}"/><a:gridCol w="${200 * E}"/></a:tblGrid><a:tr h="${50 * E}">${cell('Unu')}${cell('Doi')}</a:tr><a:tr h="${50 * E}">${cell('Trei')}${cell('Patru')}</a:tr></a:tbl>`;
  const cache = (tag: 'str' | 'num', values: (string | number)[]) =>
    `<c:${tag}Ref><c:f>F!A1</c:f><c:${tag}Cache><c:ptCount val="${values.length}"/>${values
      .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
      .join('')}</c:${tag}Cache></c:${tag}Ref>`;
  const chart = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ${ns}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:tx>${cache('str', ['S'])}</c:tx><c:cat>${cache('str', ['A', 'B'])}</c:cat><c:val>${cache('num', [1, 2])}</c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const pic = `<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/><a:srcRect l="25000" r="25000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm>${place(900, 450, 200, 150)}</a:xfrm></p:spPr></p:pic>`;
  // O bandă îngustă rotită la 90°, lipită de marginea din stânga: caseta ei nerotită începe la x = -80.
  const turned = `<p:sp><p:nvSpPr><p:cNvPr id="5" name="R"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="5400000">${place(-80, 300, 200, 40)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></p:spPr></p:sp>`;
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml')));
  zip.file(
    'ppt/slides/slide1.xml',
    `<p:sld ${ns}><p:cSld><p:spTree>${frame(2, place(200, 60, 400, 100), 'table', table)}${frame(
      3,
      place(700, 60, 400, 300),
      'chart',
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId2"/>',
    )}${pic}${turned}</p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    rels(rel('rId2', 'chart', '../charts/chart1.xml'), rel('rId3', 'image', '../media/image1.png')),
  );
  zip.file('ppt/charts/chart1.xml', chart);
  zip.file(
    'ppt/media/image1.png',
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    { base64: true },
  );
  const pptxPath = path.join(workDir, 'ops.pptx');
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const userDataDir = path.join(workDir, 'user-data');
  const start = async (args: string[]) => {
    const app = await electron.launch({
      args: ['.', `--user-data-dir=${userDataDir}`, ...args],
      cwd: PROJECT_ROOT,
      env: { ...process.env, PATRUFOI_SKIP_TUTORIAL: '1' },
    });
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    return { app, page };
  };
  const kill = async (app: ElectronApplication) => {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app.close();
  };

  try {
    const first = await start([pptxPath]);
    try {
      const { page } = first;
      const board = page.getByTestId('pf-slide-board');
      const boxes = board.getByTestId('pf-slide-box');
      await expect(boxes).toHaveCount(4);
      const at = async (locator: Locator) => {
        const b = (await board.boundingBox())!;
        const c = (await locator.boundingBox())!;
        const k = 1280 / b.width;
        return [(c.x - b.x) * k, (c.y - b.y) * k, c.width * k, c.height * k].map((v) => Math.round(v / 4) * 4);
      };

      for (const index of [0, 1, 2]) {
        const box = boxes.nth(index);
        const before = await at(box);
        await box.click({ position: { x: 8, y: 8 } });
        const handle = box.getByTitle('Trage pentru a redimensiona caseta');
        const h = (await handle.boundingBox())!;
        await page.mouse.move(h.x + h.width / 2, h.y + h.height / 2);
        await page.mouse.down();
        await page.mouse.move(h.x + 40, h.y + 30, { steps: 4 });
        await page.mouse.up();
        const after = await at(box);
        expect(after[2]).toBeGreaterThan(before[2]);
        expect([after[0], after[1]]).toEqual([before[0], before[1]]);

        await box.getByRole('button', { name: 'Șterge caseta' }).click();
        await expect(boxes).toHaveCount(3);
        await page.getByTestId('pf-slide-undo-btn').click();
        await expect(boxes).toHaveCount(4);
        expect(await at(boxes.nth(index))).toEqual(after);
      }

      // Caseta rotită se vede pe slide și, trasă un pic în jos, nu sare spre dreapta.
      const turnedBox = boxes.nth(3);
      const seen = await at(turnedBox);
      expect([seen[0], seen[2], seen[3]]).toEqual([0, 40, 200]);
      await turnedBox.click();
      const move = turnedBox.getByTitle('Trage pentru a muta caseta');
      await expect(move).toBeVisible();
      await page.keyboard.press('ArrowDown');
      expect((await at(turnedBox))[0]).toBe(0);
      await page.keyboard.press('ArrowLeft');
      expect((await at(turnedBox))[0]).toBe(0);

      const widths = async () => [(await at(board.getByTestId('pf-slide-table')))[2], (await at(boxes.nth(1)))[2]];
      const original = await widths();
      await page.getByTitle('Duplică slide').first().click();
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
      await page.getByTestId('pf-slide-thumb').nth(1).click();
      await expect(board.getByTestId('pf-slide-table').locator('td')).toHaveText(['Unu', 'Doi', 'Trei', 'Patru']);
      await expect(board.getByTestId('pf-slide-chart')).toHaveCount(1);
      await expect(board.getByTestId('pf-slide-crop')).toHaveCount(1);
      await boxes.nth(1).click({ position: { x: 8, y: 8 } });
      await boxes.nth(1).getByRole('button', { name: 'Șterge caseta' }).click();
      await expect(board.getByTestId('pf-slide-chart')).toHaveCount(0);
      await page.getByTestId('pf-slide-thumb').first().click();
      expect(await widths()).toEqual(original);

      const autosaveDir = path.join(userDataDir, 'autosave');
      await expect
        .poll(
          () =>
            fs.existsSync(autosaveDir)
              ? fs
                  .readdirSync(autosaveDir)
                  .filter((f) => f.endsWith('.json'))
                  .map((f) => fs.readFileSync(path.join(autosaveDir, f), 'utf8'))
                  .join('')
                  .split('table').length
              : 0,
          { timeout: 30_000 },
        )
        .toBeGreaterThan(2);
      // Ultima modificare (ștergerea de pe copie) ajunge și ea în copie.
      await page.waitForTimeout(4000);
    } finally {
      await kill(first.app);
    }

    const second = await start([]);
    try {
      const { page } = second;
      await page.getByTestId('pf-recovered-docs').getByRole('button', { name: 'Restaurează' }).first().click();
      const board = page.getByTestId('pf-slide-board');
      await expect(page.getByTestId('pf-slide-thumb')).toHaveCount(2);
      await expect(board.getByTestId('pf-slide-table').locator('td')).toHaveText(['Unu', 'Doi', 'Trei', 'Patru']);
      await expect(board.getByTestId('pf-slide-chart')).toContainText('B');
      await expect(board.getByTestId('pf-slide-crop').locator('img')).toHaveAttribute('style', /width: 200%/);
      await page.getByTestId('pf-slide-thumb').nth(1).click();
      await expect(board.getByTestId('pf-slide-table')).toHaveCount(1);
      await expect(board.getByTestId('pf-slide-chart')).toHaveCount(0);
    } finally {
      await kill(second.app);
    }
  } finally {
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('111. Prezentări B7-B8: spațiile de la începutul rândului se văd, iar rândurile mici de tabel nu se lățesc', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-pptx-spaces-'));
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const E = 9525;
  const line = (text: string) => `<a:p><a:r><a:rPr sz="1400"/><a:t>${text}</a:t></a:r></a:p>`;
  const textBox = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${100 * E}" y="${100 * E}"/><a:ext cx="${400 * E}" cy="${100 * E}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${line('clasa {')}${line('        corp')}</p:txBody></p:sp>`;
  const cell = `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="800"/><a:t>mic</a:t></a:r></a:p></a:txBody><a:tcPr marT="0" marB="0"/></a:tc>`;
  const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Tabel"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${100 * E}" y="${300 * E}"/><a:ext cx="${200 * E}" cy="${70 * E}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid><a:gridCol w="${200 * E}"/></a:tblGrid>${`<a:tr h="${14 * E}">${cell}</a:tr>`.repeat(5)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>',
  );
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree>${textBox}${table}</p:spTree></p:cSld></p:sld>`);
  const pptxPath = path.join(workDir, 'spatii.pptx');
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const app = await electron.launch({
    args: ['.', `--user-data-dir=${path.join(workDir, 'user-data')}`, pptxPath],
    cwd: PROJECT_ROOT,
    env: { ...process.env, PATRUFOI_SKIP_TUTORIAL: '1' },
  });
  try {
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    const board = page.getByTestId('pf-slide-board');
    const box = board.getByTestId('pf-slide-box').first();
    await expect(box).toContainText('corp');
    // Cât de departe de marginea casetei începe cuvântul de pe al doilea rând față de primul.
    const shift = (where: Locator) =>
      where.evaluate((el) => {
        const left = (word: string) => {
          const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
          for (let node = walker.nextNode(); node; node = walker.nextNode()) {
            const at = node.textContent!.indexOf(word);
            if (at < 0) continue;
            const range = document.createRange();
            range.setStart(node, at);
            range.setEnd(node, at + word.length);
            return range.getBoundingClientRect().left;
          }
          return NaN;
        };
        return left('corp') - left('clasa');
      });
    // În editorul de pe planșă și în miniatură (HTML static).
    expect(await shift(box)).toBeGreaterThan(10);
    expect(await shift(page.getByTestId('pf-slide-thumb').first())).toBeGreaterThan(2);

    const height = await board.getByTestId('pf-slide-table').evaluate((el) => {
      return (el as HTMLElement).offsetHeight;
    });
    expect(height).toBeLessThanOrEqual(72);
  } finally {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app.close();
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('112. Prezentări: mutarea, redimensionarea și săgețile se anulează cu câte un singur Undo', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Prezentări/ }).first().click();
    await expect(page.getByTestId('pf-slide-board')).toBeVisible();
    await page.getByTestId('pf-add-shape-rect-btn').click();
    const shape = page.getByTestId('pf-slide-box').last();
    const place = () => shape.evaluate((el: HTMLElement) => [el.style.left, el.style.top, el.style.width, el.style.height].join(' '));
    const start = await place();
    const drag = async (title: string) => {
      const r = (await shape.getByTitle(title).boundingBox())!;
      const [x, y] = [r.x + r.width / 2, r.y + r.height / 2];
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x + 20, y + 15);
      await page.mouse.move(x + 60, y + 40);
      await page.mouse.up();
    };
    const undoOnce = async () => {
      await page.getByTestId('pf-slide-undo-btn').click();
      await expect.poll(place).toBe(start);
      // Undo scoate selecția.
      await shape.click();
    };

    await drag('Trage pentru a muta caseta');
    expect(await place()).not.toBe(start);
    await undoOnce();

    await drag('Trage pentru a redimensiona caseta');
    expect(await place()).not.toBe(start);
    await undoOnce();

    for (let i = 0; i < 3; i++) await page.keyboard.press('ArrowRight');
    expect(await place()).not.toBe(start);
    await undoOnce();

    // Un clic pe mâner, fără mișcare, nu lasă un pas gol: următorul Undo scoate forma.
    await shape.getByTitle('Trage pentru a muta caseta').click();
    const boxes = await page.getByTestId('pf-slide-box').count();
    await page.getByTestId('pf-slide-undo-btn').click();
    await expect(page.getByTestId('pf-slide-box')).toHaveCount(boxes - 1);
  } finally {
    await closeApp(app, tmpDir);
  }
});

/** Un .xlsx cu ce PatruFoi nu arată: imagine, tabel Excel, formatare condiționată, nume definit, formulă partajată. */
async function writeRichXlsx(file: string): Promise<void> {
  const zip = new JSZip();
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pkg = 'http://schemas.openxmlformats.org/package/2006';
  const type = 'application/vnd.openxmlformats-officedocument';
  const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const rels = (items: [string, string, string][]) =>
    `<Relationships xmlns="${pkg}/relationships">${items
      .map(([id, kind, target]) => `<Relationship Id="${id}" Type="${rel}/${kind}" Target="${target}"/>`)
      .join('')}</Relationships>`;
  const text = (ref: string, value: string) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
  zip.file(
    '[Content_Types].xml',
    `<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="${type}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${type}.spreadsheetml.styles+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="${type}.spreadsheetml.table+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="${type}.drawing+xml"/></Types>`,
  );
  zip.file('_rels/.rels', rels([['rId1', 'officeDocument', 'xl/workbook.xml']]));
  zip.file(
    'xl/_rels/workbook.xml.rels',
    rels([
      ['rId1', 'worksheet', 'worksheets/sheet1.xml'],
      ['rId2', 'styles', 'styles.xml'],
    ]),
  );
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Date" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Preturi">Date!$B$2:$B$3</definedName></definedNames></workbook>`,
  );
  zip.file(
    'xl/styles.xml',
    `<styleSheet xmlns="${main}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`,
  );
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${main}" xmlns:r="${rel}"><sheetData><row r="1">${text('A1', 'Produs')}${text('B1', 'Pret')}</row><row r="2">${text('A2', 'Pix')}<c r="B2"><v>5</v></c><c r="C2"><f t="shared" ref="C2:C3" si="0">B2*2</f><v>10</v></c></row><row r="3">${text('A3', 'Caiet')}<c r="B3"><v>10</v></c><c r="C3"><f t="shared" si="0"/><v>20</v></c></row><row r="4"><c r="B4"><f>SUM(B2:B3)</f><v>15</v></c></row></sheetData><conditionalFormatting sqref="B2:B3"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>6</formula></cfRule></conditionalFormatting><drawing r:id="rId1"/><tableParts count="1"><tablePart r:id="rId2"/></tableParts></worksheet>`,
  );
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    rels([
      ['rId1', 'drawing', '../drawings/drawing1.xml'],
      ['rId2', 'table', '../tables/table1.xml'],
    ]),
  );
  zip.file(
    'xl/tables/table1.xml',
    `<table xmlns="${main}" id="1" name="Preturile" displayName="Preturile" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Produs"/><tableColumn id="2" name="Pret"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
  );
  zip.file(
    'xl/drawings/drawing1.xml',
    `<xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:r="${rel}"><xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="952500"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Poza"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`,
  );
  zip.file('xl/drawings/_rels/drawing1.xml.rels', rels([['rId1', 'image', '../media/image1.png']]));
  zip.file(
    'xl/media/image1.png',
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpBawAAAABJRU5ErkJggg==',
      'base64',
    ),
  );
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

const KEPT_PARTS = [
  'xl/media/image1.png',
  'xl/drawings/drawing1.xml',
  'xl/drawings/_rels/drawing1.xml.rels',
  'xl/tables/table1.xml',
  'xl/worksheets/_rels/sheet1.xml.rels',
  'xl/styles.xml',
];

async function partsOf(file: string, names: string[]): Promise<Buffer[]> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return Promise.all(names.map(async (name) => (await zip.file(name)?.async('nodebuffer')) ?? Buffer.alloc(0)));
}

async function sheetXmlOf(file: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
}

/** Dialogurile simulate: se răspunde cu următorul din listă (implicit „Anulează”) și se ține minte textul. */
async function recordDialogs(app: ElectronApplication, openPath: string): Promise<void> {
  await app.evaluate(({ dialog }, filePath) => {
    const g = globalThis as unknown as { pfBoxes: string[]; pfAnswers: number[] };
    g.pfBoxes = [];
    g.pfAnswers = [];
    dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [filePath] });
    dialog.showMessageBox = (async (_w: unknown, opts: { message: string; detail?: string; buttons: string[] }) => {
      g.pfBoxes.push(`${opts.message}\n${opts.detail ?? ''}`);
      return { response: g.pfAnswers.shift() ?? opts.buttons.length - 1, checkboxChecked: false };
    }) as typeof dialog.showMessageBox;
  }, openPath);
}

const boxesOf = (app: ElectronApplication) =>
  app.evaluate(() => (globalThis as unknown as { pfBoxes: string[] }).pfBoxes);

const answerDialogs = (app: ElectronApplication, answers: number[]) =>
  app.evaluate((_electron, list) => {
    (globalThis as unknown as { pfAnswers: number[] }).pfAnswers = list;
  }, answers);

/** Redeschide registrul cu Ctrl+O și așteaptă încărcarea: selecția pleacă de pe F6 și revine la A1. */
async function reopenSheet(page: Page) {
  const address = page.getByTestId('pf-cell-address');
  await page.getByTestId('pf-sheet-cell-5-5').click();
  await expect(address).toHaveText('F6');
  await page.keyboard.press('Control+o');
  await expect(address).toHaveText('A1');
}

async function typeInCell(page: Page, row: number, col: number, text: string): Promise<void> {
  await page.getByTestId(`pf-sheet-cell-${row}-${col}`).click();
  await page.getByTestId('pf-formula-input').fill(text);
  await page.getByTestId('pf-formula-input').press('Enter');
}

async function openRichXlsx(): Promise<{ app: ElectronApplication; page: Page; tmpDir: string; file: string }> {
  const launched = await launchApp();
  const file = path.join(launched.tmpDir, 'bogat.xlsx');
  await writeRichXlsx(file);
  await recordDialogs(launched.app, file);
  await launched.page.getByRole('button', { name: /Deschide fișier/ }).click();
  await expect(launched.page.getByTestId('pf-sheet-cell-3-1')).toHaveText('15');
  return { ...launched, file };
}

const originalsIn = (tmpDir: string) => {
  const dir = path.join(tmpDir, 'user-data', 'originals');
  return fs.existsSync(dir) ? fs.readdirSync(dir) : [];
};

async function expectSaved(page: Page, file: string): Promise<void> {
  await expect(page.getByTestId('pf-toast')).toContainText(path.basename(file), { timeout: 30_000 });
  await expect(page.getByText('• Nesalvat')).toHaveCount(0);
}

test('113. Tabel: .xlsx se deschide din copie, informează ce rămâne, iar „fișier refăcut” arată întâi ce se pierde', async () => {
  const { app, page, tmpDir, file } = await openRichXlsx();
  try {
    const original = fs.readFileSync(file);
    expect(originalsIn(tmpDir)).toHaveLength(1);
    expect(fs.readFileSync(path.join(tmpDir, 'user-data', 'originals', originalsIn(tmpDir)[0]))).toEqual(original);
    const warning = page.getByTestId('pf-sheet-import-warnings');
    await expect(warning).toContainText('Nu se văd în PatruFoi, dar rămân în fișier:');
    await expect(warning).not.toContainText('formatarea condiționată'); // se vede în Tabel
    await expect(warning).not.toContainText('se pierd');

    await typeInCell(page, 6, 0, 'nou');

    // Schimbat de alt program: întreabă înainte de orice scriere; „Anulează” lasă fișierul în pace.
    fs.appendFileSync(file, 'x');
    await page.keyboard.press('Control+s');
    await expect.poll(async () => (await boxesOf(app)).length).toBe(1);
    expect((await boxesOf(app))[0]).toContain('Fișierul a fost schimbat de alt program după ce l-ai deschis.');
    expect(fs.readFileSync(file)).toEqual(Buffer.concat([original, Buffer.from('x')]));

    // „Fișier refăcut”: întâi ce se pierde; „Anulează” nu deschide dialogul de salvare.
    const rebuilt = path.join(tmpDir, 'refacut.xlsx');
    await mockSaveDialog(app, [rebuilt]);
    await page.getByTestId('pf-sheet-saveas-menu-btn').click();
    await page.getByTestId('pf-sheet-saveas-rebuild').click();
    await expect.poll(async () => (await boxesOf(app)).length).toBe(2);
    expect((await boxesOf(app))[1]).toContain('Din original se pierd:');
    expect((await boxesOf(app))[1]).toContain('o imagine');
    expect(fs.existsSync(rebuilt)).toBe(false);

    await answerDialogs(app, [0]);
    await page.getByTestId('pf-sheet-saveas-menu-btn').click();
    await page.getByTestId('pf-sheet-saveas-rebuild').click();
    await expectSaved(page, rebuilt);
    expect(await sheetXmlOf(rebuilt)).toContain('<f>SUM(B2:B3)</f><v>15</v>');
    // După rescriere nu mai e original: meniul dispare și Ctrl+S nu întreabă.
    await expect(page.getByTestId('pf-sheet-saveas-menu-btn')).toHaveCount(0);
    await typeInCell(page, 7, 0, 'iar');
    await page.keyboard.press('Control+s');
    await expectSaved(page, rebuilt);
    expect(await boxesOf(app)).toHaveLength(3);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('114. Tabel: Salvează peticește originalul fără întrebare, totalul primește valoarea nouă, și a doua oară', async () => {
  const { app, page, tmpDir, file } = await openRichXlsx();
  try {
    const kept = await partsOf(file, KEPT_PARTS);
    await typeInCell(page, 1, 1, '7');
    await expect(page.getByTestId('pf-sheet-cell-3-1')).toHaveText('17');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);
    expect(await partsOf(file, KEPT_PARTS)).toEqual(kept);
    let xml = await sheetXmlOf(file);
    expect(xml).toMatch(/<c r="B2"[^>]*><v>7<\/v>/);
    expect(xml).toMatch(/<c r="B4"[^>]*><f>SUM\(B2:B3\)<\/f><v>17<\/v>/);
    expect(xml).toContain('<conditionalFormatting');
    expect(xml).toContain('<tableParts');

    await typeInCell(page, 2, 1, '20');
    await page.keyboard.press('Control+s');
    await expect.poll(async () => sheetXmlOf(file)).toMatch(/<v>27<\/v>/);
    await expect(page.getByText('• Nesalvat')).toHaveCount(0);
    xml = await sheetXmlOf(file);
    expect(xml).toMatch(/<c r="B2"[^>]*><v>7<\/v>/);
    expect(await boxesOf(app)).toHaveLength(0);
    expect(await partsOf(file, KEPT_PARTS)).toEqual(kept);
    await expect(page.getByTestId('pf-sheet-saveas-menu-btn')).toBeVisible();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('115. Tabel: un rând inserat se salvează fără întrebare; Undo readuce fișierul de la deschidere', async () => {
  const { app, page, tmpDir, file } = await openRichXlsx();
  try {
    const original = fs.readFileSync(file);
    await page.getByTestId('pf-sheet-cell-1-0').click({ button: 'right' });
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);
    expect(await sheetXmlOf(file)).toContain('<conditionalFormatting sqref="B3:B4"');

    await page.getByTestId('pf-sheet-undo-btn').click();
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);
    expect(fs.readFileSync(file)).toEqual(original);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('116. Tabel: „Salvează ca” păstrează originalul; schimbat de alt program, „Suprascrie” peticește', async () => {
  const { app, page, tmpDir, file } = await openRichXlsx();
  try {
    const kept = await partsOf(file, KEPT_PARTS);
    const original = fs.readFileSync(file);
    const other = path.join(tmpDir, 'alta.xlsx');
    await mockSaveDialog(app, [other]);
    await typeInCell(page, 1, 1, '8');
    await page.getByTestId('pf-sheet-saveas-menu-btn').click();
    await page.getByTestId('pf-sheet-saveas-keep').click();
    await expectSaved(page, other);
    expect(await partsOf(other, KEPT_PARTS)).toEqual(kept);
    expect(fs.readFileSync(file)).toEqual(original);

    fs.writeFileSync(other, original);
    await answerDialogs(app, [1]); // Suprascrie
    await typeInCell(page, 2, 1, '2');
    await page.keyboard.press('Control+s');
    await expectSaved(page, other);
    expect(await boxesOf(app)).toHaveLength(1);
    expect(await sheetXmlOf(other)).toMatch(/<c r="B2"[^>]*><v>8<\/v>/);
    expect(await partsOf(other, KEPT_PARTS)).toEqual(kept);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('117. Tabel: după închidere forțată, documentul recuperat se salvează tot peste original', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-petic-recuperare-'));
  const userData = path.join(workDir, 'user-data');
  const file = path.join(workDir, 'bogat.xlsx');
  await writeRichXlsx(file);
  const kept = await partsOf(file, KEPT_PARTS);
  const start = async () => {
    const app = await electron.launch({ args: ['.', `--user-data-dir=${userData}`], cwd: PROJECT_ROOT });
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    return { app, page };
  };
  try {
    const first = await start();
    try {
      await recordDialogs(first.app, file);
      await first.page.getByRole('button', { name: /Deschide fișier/ }).click();
      await typeInCell(first.page, 1, 1, '7');
      const autosaveDir = path.join(userData, 'autosave');
      await expect
        .poll(
          () =>
            fs.existsSync(autosaveDir)
              ? fs
                  .readdirSync(autosaveDir)
                  .filter((f) => f.endsWith('.json'))
                  .map((f) => fs.readFileSync(path.join(autosaveDir, f), 'utf8'))
                  .join('')
              : '',
          { timeout: 30_000 },
        )
        .toContain('"originalId"');
    } finally {
      // Închidere forțată, cu tot cu procesele ferestrei: altfel rămân și țin profilul.
      const child = first.app.process();
      const gone = new Promise((resolve) => child.once('exit', resolve));
      if (process.platform === 'win32') {
        execFileSync('taskkill', ['/PID', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
      } else {
        child.kill('SIGKILL');
      }
      await gone;
    }

    const second = await start();
    try {
      await recordDialogs(second.app, file);
      await second.page.getByTestId('pf-recovered-docs').getByRole('button', { name: 'Restaurează' }).first().click();
      await expect(second.page.getByTestId('pf-sheet-cell-1-1')).toHaveText('7');
      await expect(second.page.getByTestId('pf-sheet-saveas-menu-btn')).toBeVisible();
      expect(originalsIn(workDir)).toHaveLength(1);
      await second.page.keyboard.press('Control+s');
      await expectSaved(second.page, file);
      expect(await boxesOf(second.app)).toHaveLength(0);
      expect(await partsOf(file, KEPT_PARTS)).toEqual(kept);
      expect(await sheetXmlOf(file)).toMatch(/<c r="B4"[^>]*><f>SUM\(B2:B3\)<\/f><v>17<\/v>/);
    } finally {
      await second.app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows().forEach((w) => w.destroy())).catch(() => {});
      await second.app.close();
    }
  } finally {
    fs.rmSync(workDir, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
  }
});

test('118. Tabel: formula greșită se salvează ca text, cu anunț; necunoscută rămâne formulă; corectată redevine formulă', async () => {
  const { app, page, tmpDir, file } = await openRichXlsx();
  try {
    await typeInCell(page, 0, 3, '=SUM(B2');
    await typeInCell(page, 1, 3, '=FUNCTIEMEA(B2)');
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('Salvat. Formula din D1 e greșită și a rămas ca text.');
    await expect(page.getByText('• Nesalvat')).toHaveCount(0);
    expect(await boxesOf(app)).toHaveLength(0);
    let xml = await sheetXmlOf(file);
    expect(xml).toMatch(/<c r="D1"[^>]*t="(?:s|inlineStr)"/);
    expect(xml).toContain('<f>FUNCTIEMEA(B2)</f>');
    expect(xml).not.toContain('<f>SUM(B2</f>');

    // Redeschis: tot text, iar salvarea nu schimbă niciun octet.
    const saved = fs.readFileSync(file);
    await page.getByTestId('pf-sheet-open-btn').click();
    await expect(page.getByTestId('pf-sheet-cell-0-3')).toHaveText('=SUM(B2');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(fs.readFileSync(file)).toEqual(saved);

    await typeInCell(page, 0, 3, '=SUM(B2:B3)');
    await expect(page.getByTestId('pf-sheet-cell-0-3')).toHaveText('15');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    xml = await sheetXmlOf(file);
    expect(xml).toMatch(/<c r="D1"[^>]*><f>SUM\(B2:B3\)<\/f><v>15<\/v>/);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('119. Tabel: rescrierea păstrează formulele greșite exact cum au fost tastate și le numără', async () => {
  const { app, page, tmpDir } = await openRichXlsx();
  try {
    const rebuilt = path.join(tmpDir, 'refacut.xlsx');
    await mockSaveDialog(app, [rebuilt]);
    await answerDialogs(app, [0]); // Continuă
    await typeInCell(page, 0, 3, '=SUM(B2');
    await typeInCell(page, 1, 3, '=B2+');
    await typeInCell(page, 2, 3, '=ABS(1;2;3)');
    await typeInCell(page, 3, 3, '=SUM(B2;B3)');
    await page.getByTestId('pf-sheet-saveas-menu-btn').click();
    await page.getByTestId('pf-sheet-saveas-rebuild').click();
    await expect(page.getByTestId('pf-toast')).toContainText(
      'Salvat. Formulele din D1, D2 și D3 sunt greșite și au rămas ca text.',
    );
    const xml = await sheetXmlOf(rebuilt);
    expect(xml).toContain('<f>SUM(B2,B3)</f>');
    expect(xml).not.toContain('ABS');

    await recordDialogs(app, rebuilt);
    await page.getByTestId('pf-sheet-open-btn').click();
    await expect(page.getByTestId('pf-sheet-cell-2-3')).toHaveText('=ABS(1;2;3)');
    await expect(page.getByTestId('pf-sheet-cell-1-3')).toHaveText('=B2+');
    const saved = fs.readFileSync(rebuilt);
    await page.keyboard.press('Control+s');
    await expectSaved(page, rebuilt);
    expect(fs.readFileSync(rebuilt)).toEqual(saved);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('120. Tabel: o foaie care nu poate fi citită e anunțată, rămâne în fișier și e trecută la pierderi', async () => {
  const launched = await launchApp();
  const { app, page, tmpDir } = launched;
  try {
    const file = path.join(tmpDir, 'necitita.xlsx');
    await writeRichXlsx(file);
    const zip = await JSZip.loadAsync(fs.readFileSync(file));
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const edit = async (name: string, from: string, to: string) =>
      zip.file(name, (await zip.file(name)!.async('string')).replace(from, to));
    const hidden = `<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1"><v>5</v><extLst/></c></row></sheetData></worksheet>`;
    zip.file('xl/worksheets/sheet2.xml', hidden);
    await edit('xl/workbook.xml', '</sheets>', '<sheet name="Ascunsă" sheetId="9" r:id="rId9"/></sheets>');
    await edit(
      'xl/_rels/workbook.xml.rels',
      '</Relationships>',
      '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
    );
    fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
    await recordDialogs(app, file);
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.getByTestId('pf-sheet-import-warnings')).toContainText(
      'Foaia «Ascunsă» nu a putut fi citită și apare goală. Rămâne neschimbată în fișier.',
    );

    await typeInCell(page, 6, 0, 'nou');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);
    expect((await partsOf(file, ['xl/worksheets/sheet2.xml']))[0].toString('utf8')).toBe(hidden);

    await mockSaveDialog(app, [path.join(tmpDir, 'refacut.xlsx')]);
    await page.getByTestId('pf-sheet-saveas-menu-btn').click();
    await page.getByTestId('pf-sheet-saveas-rebuild').click();
    await expect.poll(async () => (await boxesOf(app)).length).toBe(1);
    expect((await boxesOf(app))[0]).toContain('foaia «Ascunsă», care nu a putut fi citită');
  } finally {
    await closeApp(app, tmpDir);
  }
});

const C1_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const C1_R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** Un .docx „de la altcineva”: Georgia 14 implicit, rând simplu, antet la dreapta și subsol fără `w:jc`. */
async function writeForeignDocx(filePath: string): Promise<void> {
  const zip = new JSZip();
  const p = (text: string, pPr = '', rPr = '') =>
    `<w:p><w:pPr>${pPr}</w:pPr>${text ? `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>` : ''}</w:p>`;
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>',
  );
  zip.file(
    'word/styles.xml',
    `<w:styles ${C1_NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="28"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="200" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`,
  );
  zip.file(
    'word/header1.xml',
    `<w:hdr ${C1_NS}>${p('Antet de probă', '<w:jc w:val="right"/>', '<w:color w:val="FF0000"/><w:sz w:val="24"/>')}</w:hdr>`,
  );
  zip.file('word/footer1.xml', `<w:ftr ${C1_NS}>${p('Subsol de probă')}</w:ftr>`);
  zip.file(
    'word/document.xml',
    `<w:document ${C1_NS} ${C1_R}><w:body>` +
      p('Primul paragraf') +
      p('') +
      p('Retras', '<w:ind w:left="720" w:firstLine="360"/><w:spacing w:before="240" w:line="480" w:lineRule="auto"/>') +
      p('   Alt  font', '', '<w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:sz w:val="21"/>') +
      '<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:footerReference w:type="default" r:id="rId3"/></w:sectPr></w:body></w:document>',
  );
  fs.writeFileSync(filePath, await zip.generateAsync({ type: 'nodebuffer' }));
}

const pxOfPt = (pt: number) => (pt * 4) / 3;

test('121. Scriitor C1: un .docx străin arată cu fontul, mărimea, spațierea și antetul lui și le păstrează la salvare', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c1-'));
  const inDocx = path.join(tmp, 'strain.docx');
  const outDocx = path.join(tmp, 'salvat.docx');
  await writeForeignDocx(inDocx);
  const { app, page, tmpDir } = await launchApp([inDocx]);
  try {
    const paragraphs = page.locator('.pf-doc-editor p');
    await expect(paragraphs.first()).toHaveText('Primul paragraf');
    const css = (i: number, prop: string) =>
      paragraphs.nth(i).evaluate((el, name) => getComputedStyle(el).getPropertyValue(name), prop);
    expect(await css(0, 'font-family')).toContain('Georgia');
    expect(parseFloat(await css(0, 'font-size'))).toBeCloseTo(pxOfPt(14), 1);
    expect(parseFloat(await css(0, 'margin-bottom'))).toBeCloseTo(pxOfPt(10), 1);
    // „1,0” = rândul natural al fontului (Georgia: 1,14), nu înălțimea literei.
    expect(parseFloat(await css(0, 'line-height'))).toBeCloseTo(pxOfPt(14) * 1.14, 0);
    // Rândul gol își ține înălțimea.
    expect((await paragraphs.nth(1).boundingBox())!.height).toBeGreaterThan(pxOfPt(14));
    expect(parseFloat(await css(2, 'margin-left'))).toBeCloseTo(pxOfPt(36), 1);
    expect(parseFloat(await css(2, 'text-indent'))).toBeCloseTo(pxOfPt(18), 1);
    expect(parseFloat(await css(2, 'margin-top'))).toBeCloseTo(pxOfPt(12), 1);
    expect(parseFloat(await css(2, 'line-height'))).toBeCloseTo(pxOfPt(14) * 2 * 1.14, 0);

    const header = page.locator('.pf-page-first-header');
    await expect(header).toContainText('Antet de probă');
    await expect(header).toHaveCSS('justify-content', 'flex-end');
    await expect(header.locator('.pf-page-header-text')).toHaveCSS('color', 'rgb(255, 0, 0)');
    const footer = page.locator('.pf-page-last-footer');
    await expect(footer).toHaveCSS('justify-content', 'flex-start');
    await expect(footer.locator('.pf-page-footer-text')).toHaveCSS('font-family', /Georgia/);
    const printCss = await page.locator('#pf-page-style').textContent();
    expect(printCss).toMatch(/@top-right \{ content: "Antet de probă"; font: 12pt "Georgia"/);
    expect(printCss).toContain('@bottom-left');

    // Bara arată valorile reale, și pentru un font care nu e în listă.
    const font = page.getByTestId('pf-docs-font-select');
    const size = page.getByTestId('pf-docs-size-select');
    await paragraphs.nth(0).click();
    await expect(size).toHaveValue('14');
    await expect(font.locator('option:checked')).toHaveText('Georgia');
    // Spațiile de la început și cele duble sunt text, ca în Word.
    expect(await paragraphs.nth(3).textContent()).toBe('   Alt  font');
    await paragraphs.nth(3).click();
    await expect(size).toHaveValue('10.5');
    await expect(font.locator('option:checked')).toHaveText('Verdana');

    // Butoanele lucrează peste retragerea și distanța din fișier, cu Undo.
    await paragraphs.nth(2).click();
    const left = () => css(2, 'margin-left').then(parseFloat);
    await page.keyboard.press('Tab');
    await expect.poll(left).toBeCloseTo(pxOfPt(36) + 36, 1);
    await page.keyboard.press('Shift+Tab');
    await page.keyboard.press('Shift+Tab');
    await expect.poll(left).toBeCloseTo(pxOfPt(9), 1);
    await page.keyboard.press('Control+z');
    await page.keyboard.press('Control+z');
    await page.keyboard.press('Control+z');
    await expect.poll(left).toBeCloseTo(pxOfPt(36), 1);
    await paragraphs.nth(2).click();
    await page.getByTitle('Spațiere între rânduri').click();
    await page.getByRole('button', { name: '1,0', exact: true }).click();
    await expect.poll(() => css(2, 'line-height').then(parseFloat)).toBeCloseTo(pxOfPt(14) * 1.14, 0);
    await page.keyboard.press('Control+z');
    await expect.poll(() => css(2, 'line-height').then(parseFloat)).toBeCloseTo(pxOfPt(14) * 2 * 1.14, 0);

    // Textul scris ia fontul documentului.
    await paragraphs.nth(1).click();
    await page.keyboard.type('Scris acum');
    await expect(paragraphs.nth(1)).toHaveCSS('font-family', /Georgia/);

    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target });
    }, outDocx);
    await page.keyboard.press('Control+Shift+S');
    await expect(page.getByTestId('pf-toast')).toContainText('salvat.docx', { timeout: 30_000 });
    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const styles = await zip.file('word/styles.xml')!.async('string');
    const body = await zip.file('word/document.xml')!.async('string');
    const headerName = Object.keys(zip.files).find((n) => /word\/header\d*\.xml$/.test(n))!;
    expect(styles).toMatch(/<w:docDefaults>.*w:ascii="Georgia".*<w:sz w:val="28"\/>.*w:after="200".*<\/w:docDefaults>/s);
    expect(body).toContain('w:left="720"');
    expect(body).toContain('w:firstLine="360"');
    expect(body).toContain('w:line="480"');
    expect(body).toContain('>   Alt  font<');
    // Textul scris de om nu poartă font propriu: îl ia din document.
    expect(body).toMatch(/<w:r><w:t xml:space="preserve">Scris acum/);
    expect(await zip.file(headerName)!.async('string')).toMatch(/w:val="right".*FF0000/s);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('122. Scriitor C1: documentul nou scrie Calibri 11 în docx și se redeschide cu aspectul aplicației', async () => {
  const { app, page, tmpDir } = await launchApp();
  const outDocx = path.join(tmpDir, 'nou-c1.docx');
  try {
    await page.getByRole('button', { name: /Scriitor/ }).first().click();
    const editor = page.locator('.pf-doc-editor');
    await editor.click();
    await page.keyboard.type('Rând unu');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Rând trei');
    const look = () =>
      editor.locator('p').evaluateAll((els) =>
        els.map((el) => {
          const s = getComputedStyle(el);
          return [s.fontFamily, s.fontSize, s.lineHeight, s.marginBottom, el.textContent].join('|');
        }),
      );
    const before = await look();
    expect(before).toHaveLength(3);
    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [target] });
    }, outDocx);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(outDocx), { timeout: 30_000 }).toBe(true);
    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    expect(await zip.file('word/styles.xml')!.async('string')).toMatch(
      /<w:docDefaults>.*w:ascii="Calibri".*<w:sz w:val="22"\/>.*w:line="276".*<\/w:docDefaults>/s,
    );
    await page.getByTitle(/Deschide/).first().click();
    await expect(page.getByText(/Deschis: nou-c1\.docx/)).toBeVisible();
    await expect(page.locator('.pf-docx-style')).toHaveCount(0);
    expect(await look()).toEqual(before);
  } finally {
    await closeApp(app, tmpDir);
  }
});

/** Listă cu bifă Wingdings, tabel mai lat decât textul, margini care nu se potrivesc cu nicio presetare. */
async function writeLayoutDocx(filePath: string): Promise<void> {
  const zip = new JSZip();
  const p = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const b = (edge: string) => `<w:${edge} w:val="single" w:sz="12" w:color="auto"/>`;
  const tc = (text: string, fill = '') =>
    `<w:tc><w:tcPr>${fill ? `<w:shd w:val="clear" w:fill="${fill}"/>` : ''}</w:tcPr>${p(text)}</w:tc>`;
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>',
  );
  zip.file(
    'word/styles.xml',
    `<w:styles ${C1_NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
  );
  zip.file(
    'word/numbering.xml',
    `<w:numbering ${C1_NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\uF0FC"/><w:pPr><w:ind w:left="1080" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  );
  zip.file('word/header1.xml', `<w:hdr ${C1_NS}>${p('Antet sus')}</w:hdr>`);
  zip.file('word/footer1.xml', `<w:ftr ${C1_NS}>${p('Subsol jos')}</w:ftr>`);
  zip.file(
    'word/document.xml',
    `<w:document ${C1_NS} ${C1_R}><w:body>` +
      p('Element bifat', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') +
      `<w:tbl><w:tblPr><w:tblW w:w="11000" w:type="dxa"/><w:tblBorders>${b('top')}${b('left')}${b('bottom')}${b('right')}${b('insideH')}${b('insideV')}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="8000"/></w:tblGrid><w:tr>${tc('stânga', 'FFFF00')}${tc('dreapta')}</w:tr></w:tbl>` +
      p('După tabel') +
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:t>Rând în Calibri</w:t></w:r></w:p>' +
      '<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:footerReference w:type="default" r:id="rId3"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1300" w:right="700" w:bottom="1300" w:left="1700" w:header="400" w:footer="500"/></w:sectPr></w:body></w:document>',
  );
  fs.writeFileSync(filePath, await zip.generateAsync({ type: 'nodebuffer' }));
}

test('123. Scriitor C2: lista, tabelul și foaia din fișier pe ecran, în PDF, la salvare și după recuperare', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c2-'));
  const userDataDir = path.join(sharedDir, 'user-data');
  const inDocx = path.join(sharedDir, 'foaie.docx');
  const outPdf = path.join(sharedDir, 'foaie.pdf');
  const outDocx = path.join(sharedDir, 'salvat.docx');
  await writeLayoutDocx(inDocx);
  const env = { ...process.env, PATRUFOI_SKIP_TUTORIAL: '1' };
  const launch = (args: string[]) =>
    electron.launch({ args: ['.', `--user-data-dir=${userDataDir}`, ...args], cwd: PROJECT_ROOT, env });
  const check = async (page: Page) => {
    const editor = page.locator('.pf-doc-editor');
    const item = editor.locator('li p').first();
    await expect(item).toHaveAttribute('data-pf-marker', '✓');
    // Marcatorul stă la 36 pt, textul la 54 pt de marginea textului.
    const textLeft = await editor.evaluate((el) => el.getBoundingClientRect().left + parseFloat(getComputedStyle(el).paddingLeft));
    const glyphX = await item.evaluate((el) => {
      const range = document.createRange();
      range.selectNodeContents(el);
      return range.getClientRects()[0].left;
    });
    expect(glyphX - textLeft).toBeCloseTo(pxOfPt(54), 0);
    const cells = editor.locator('td');
    expect((await cells.nth(0).boundingBox())!.width).toBeCloseTo(200, -1);
    // Rândul e al fontului folosit pe el (Calibri 1,22), nu al fontului de bază (Arial 1,15).
    const calibri = await editor.locator('p', { hasText: 'Rând în Calibri' }).boundingBox();
    expect(Math.abs(calibri!.height - pxOfPt(12) * 1.22)).toBeLessThan(0.7);
    await expect(cells.nth(0)).toHaveCSS('background-color', 'rgb(255, 255, 0)');
    await expect(cells.nth(0)).toHaveCSS('border-top-color', 'rgb(0, 0, 0)');
    // Marginea din stânga: 1700 twips (85 pt), nu presetarea cea mai apropiată.
    const margin = await editor.evaluate((el) => {
      const sheet = el.closest('.print-page')!;
      return el.getBoundingClientRect().left + parseFloat(getComputedStyle(el).paddingLeft) - sheet.getBoundingClientRect().left;
    });
    expect(Math.abs(margin - pxOfPt(85))).toBeLessThan(2.5);
  };

  let app = await launch([inDocx]);
  try {
    let page = await app.firstWindow();
    await check(page);
    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target });
    }, outPdf);
    await page.locator('button[title="Exportă PDF"]').click();
    await expect.poll(() => fs.existsSync(outPdf), { timeout: 30_000 }).toBe(true);
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(outPdf)) }).promise;
    const first = await pdf.getPage(1);
    const items = ((await first.getTextContent()).items as { str: string; transform: number[] }[]).filter((i) => i.str.trim());
    const find = (s: string) => items.find((i) => i.str.includes(s))!;
    const [, , width, height] = first.view;
    expect(width).toBeCloseTo(595.3, 0);
    // Tabelul depășește textul: documentul nu se micșorează.
    expect(Math.abs(find('După tabel').transform[0])).toBeCloseTo(12, 1);
    expect(find('După tabel').transform[4]).toBeCloseTo(85, 0);
    expect(find('Antet sus').transform[4]).toBeCloseTo(85, 0);
    // Antetul la 20 pt de marginea de sus, subsolul la 25 pt de cea de jos.
    expect(height - find('Antet sus').transform[5]).toBeGreaterThan(20);
    expect(height - find('Antet sus').transform[5]).toBeLessThan(36);
    expect(find('Subsol jos').transform[5]).toBeGreaterThan(25);
    expect(find('Subsol jos').transform[5]).toBeLessThan(36);
    await pdf.destroy();

    // Rândul nou ia aspectul celui de deasupra și dispare la Undo.
    const cells = page.locator('.pf-doc-editor td');
    await cells.nth(1).click();
    await page.keyboard.press('Tab');
    await expect(cells).toHaveCount(4);
    await expect(cells.nth(2)).toHaveCSS('background-color', 'rgb(255, 255, 0)');
    await expect(cells.nth(2)).toHaveCSS('border-left-color', 'rgb(0, 0, 0)');
    await page.keyboard.press('Control+z');
    await expect(cells).toHaveCount(2);

    await page.locator('.pf-doc-editor > p', { hasText: 'După tabel' }).click();
    await page.keyboard.press('End');
    await page.keyboard.type(' acum');
    await expect(page.locator('footer')).toContainText('Auto-salvat local la', { timeout: 15_000 });
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows().forEach((w) => w.destroy())).catch(() => {});
    await app.close();

    app = await launch([]);
    page = await app.firstWindow();
    await page.getByTestId('pf-recovered-docs').getByRole('button', { name: 'Restaurează' }).click();
    await expect(page.locator('.pf-doc-editor')).toContainText('După tabel acum');
    await check(page);

    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target });
    }, outDocx);
    await page.keyboard.press('Control+Shift+S');
    await expect(page.getByTestId('pf-toast')).toContainText('salvat.docx', { timeout: 30_000 });
    const zip = await JSZip.loadAsync(fs.readFileSync(outDocx));
    const body = await zip.file('word/document.xml')!.async('string');
    const numbering = await zip.file('word/numbering.xml')!.async('string');
    const mar = body.match(/<w:pgMar [^>]*>/)![0];
    expect(mar).toContain('w:left="1700"');
    expect(mar).toContain('w:header="400"');
    expect(mar).toContain('w:footer="500"');
    expect(body).toContain('<w:gridCol w:w="3000"/><w:gridCol w:w="8000"/>');
    expect(body).toContain('w:fill="FFFF00"');
    expect(numbering).toContain('w:lvlText w:val="\uF0FC"');
    expect(numbering).toMatch(/w:left="1080" w:hanging="360"/);
  } finally {
    await closeApp(app, sharedDir);
  }
});

test('124. Scriitor C2: coloana îngustă și înălțimea rândului sunt ca în Word; coloana nouă și cea trasă merg cu Undo', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c2t-'));
  const inDocx = path.join(tmp, 'ingust.docx');
  await writeLayoutDocx(inDocx);
  const zip = await JSZip.loadAsync(fs.readFileSync(inDocx));
  const xml = (await zip.file('word/document.xml')!.async('string'))
    .replace('w:w="3000"/><w:gridCol w:w="8000"', 'w:w="3000"/><w:gridCol w:w="150"/><w:gridCol w:w="4000"')
    .replace('w:w="11000"', 'w:w="7150"')
    .replace('<w:tblLayout w:type="fixed"/>', '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="100" w:type="dxa"/></w:tblCellMar>')
    .replace('<w:tr>', '<w:tr><w:trPr><w:trHeight w:val="600"/></w:trPr>')
    .replace(/(<w:tc>(?:(?!<w:tc>).)*?dreapta)/, '<w:tc><w:tcPr/><w:p/></w:tc>$1');
  zip.file('word/document.xml', xml);
  fs.writeFileSync(inDocx, await zip.generateAsync({ type: 'nodebuffer' }));
  const { app, page, tmpDir } = await launchApp([inDocx]);
  try {
    const cells = page.locator('.pf-doc-editor td');
    await expect(cells).toHaveCount(3);
    const width = (i: number) => cells.nth(i).evaluate((el) => el.getBoundingClientRect().width);
    // 150 twips = 10 px, sub minimul de 25 px al tabelelor făcute în aplicație.
    expect(Math.abs((await width(1)) - 10)).toBeLessThan(2.5);
    // 30 pt înălțimea, 5 pt marginea de sus, 0,75 pt jumătate din chenar.
    const height = await page.locator('.pf-doc-editor tr').first().evaluate((el) => el.getBoundingClientRect().height);
    expect(Math.abs(height - pxOfPt(35.75))).toBeLessThan(1.5);

    await cells.nth(0).click();
    await page.getByRole('button', { name: 'Tabel', exact: true }).last().click();
    await page.getByTitle('Adaugă coloană la stânga').click();
    await expect(cells).toHaveCount(4);
    await expect(cells.nth(0)).toHaveCSS('background-color', 'rgb(255, 255, 0)');
    await expect(cells.nth(0)).toHaveCSS('border-top-color', 'rgb(0, 0, 0)');
    await page.keyboard.press('Control+z');
    await expect(cells).toHaveCount(3);

    const before = await width(0);
    const box = (await cells.nth(0).boundingBox())!;
    await page.mouse.move(box.x + box.width - 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width + 38, box.y + box.height / 2, { steps: 5 });
    await page.mouse.up();
    await expect.poll(async () => (await width(0)) - before).toBeGreaterThan(30);
    await expect(cells.nth(0)).toHaveCSS('background-color', 'rgb(255, 255, 0)');
    await page.keyboard.press('Control+z');
    await expect.poll(async () => Math.abs((await width(0)) - before)).toBeLessThan(2);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('125. Scriitor C2R: elementul de nivel 2 fără părinte nu aduce bulină goală; Tab, Shift+Tab și Undo îi schimbă nivelul', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c2r-'));
  const inDocx = path.join(tmp, 'orfan.docx');
  const zip = new JSZip();
  const lvl = (i: number, mark: string) =>
    `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${mark}"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
  const p = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  zip.file(
    'word/numbering.xml',
    `<w:numbering ${C1_NS}><w:abstractNum w:abstractNumId="0">${lvl(0, '•')}${lvl(1, '–')}${lvl(2, '+')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  );
  zip.file(
    'word/document.xml',
    `<w:document ${C1_NS}><w:body>${p('simplu')}${p('orfan', '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>')}</w:body></w:document>`,
  );
  fs.writeFileSync(inDocx, await zip.generateAsync({ type: 'nodebuffer' }));
  const { app, page, tmpDir } = await launchApp([inDocx]);
  try {
    const items = page.locator('.pf-doc-editor li');
    const item = items.locator('p');
    await expect(items).toHaveCount(1);
    await expect(item).toHaveAttribute('data-pf-marker', '–');
    // La deschidere editorul își pune singur cursorul la început: se apasă până rămâne în element.
    await expect
      .poll(async () => {
        await item.click();
        await page.waitForTimeout(200);
        return page.evaluate(() => window.getSelection()?.anchorNode?.textContent);
      })
      .toBe('orfan');
    await page.keyboard.press('Tab');
    await expect(item).toHaveAttribute('data-pf-marker', '+');
    await page.keyboard.press('Shift+Tab');
    await expect(item).toHaveAttribute('data-pf-marker', '–');
    await page.keyboard.press('Shift+Tab');
    await expect(item).toHaveAttribute('data-pf-marker', '•');
    await expect(items).toHaveCount(1);
    await page.keyboard.press('Control+z');
    await expect(item).toHaveAttribute('data-pf-marker', '–');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('126. Scriitor C3: „pagină nouă înainte” și „împreună cu următorul” se văd pe ecran; Enter nu le copiază', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c3-'));
  const inDocx = path.join(tmp, 'pagini.docx');
  const zip = new JSZip();
  const p = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  // Foaie de 400 pt cu margini de 50 pt; rânduri de exact 30 pt: 10 pe pagină.
  const row = (text: string, more = '') => p(text, `${more}<w:spacing w:line="600" w:lineRule="exact"/>`);
  zip.file(
    'word/document.xml',
    `<w:document ${C1_NS}><w:body>${row('primul')}${row('Capitol', '<w:pageBreakBefore/>')}` +
      Array.from({ length: 8 }, (_, i) => row(`r${i}`)).join('') +
      `${row('legat', '<w:keepNext/>')}${row('urmatorul')}` +
      '<w:sectPr><w:pgSz w:w="8000" w:h="8000"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000"/></w:sectPr></w:body></w:document>',
  );
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  fs.writeFileSync(inDocx, await zip.generateAsync({ type: 'nodebuffer' }));
  const { app, page, tmpDir } = await launchApp([inDocx]);
  try {
    const afterBreaks = () =>
      page.locator('.pf-doc-editor').evaluate((el) =>
        [...el.querySelectorAll('.pf-page-break-widget')].map((w) => {
          let next = w.nextElementSibling;
          while (next && next.tagName !== 'P') next = next.nextElementSibling;
          return next?.textContent;
        }),
      );
    await expect.poll(afterBreaks).toEqual(['Capitol', 'legat']);
    await page.locator('.pf-doc-editor p', { hasText: 'Capitol' }).click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await page.keyboard.type('nou');
    await expect(page.locator('.pf-doc-editor p', { hasText: 'nou' })).not.toHaveAttribute('data-pf-flow', /./);
    await expect(page.locator('.pf-doc-editor p', { hasText: 'Capitol' })).toHaveAttribute('data-pf-flow', 'page');
    await expect.poll(async () => (await afterBreaks())[0]).toBe('Capitol');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('130. Scriitor C5: o listă lungă se împarte pe pagini, iar un document semnat cere acordul la salvare', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c5-'));
  const file = path.join(tmp, 'semnat.docx');
  const zip = new JSZip();
  // Foaie de 400 pt cu margini de 50 pt; rânduri de exact 30 pt: 10 pe pagină.
  const item = (text: string) =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="0" w:after="0" w:line="600" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  zip.file('word/document.xml', `<w:document ${C1_NS}><w:body>${Array.from({ length: 25 }, (_, i) => item(`punct${i + 1}`)).join('')}<w:sectPr><w:pgSz w:w="8000" w:h="8000"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000"/></w:sectPr></w:body></w:document>`);
  zip.file('word/numbering.xml', `<w:numbering ${C1_NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`);
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>');
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/></Types>');
  zip.file('_xmlsignatures/origin.sigs', '');
  zip.file('_xmlsignatures/sig1.xml', '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>');
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }));
  const signed = sha256(file);
  const { app, page, tmpDir } = await launchApp([file]);
  try {
    const pages = () =>
      page.locator('.pf-doc-editor').evaluate((el) => {
        const text = el.getBoundingClientRect();
        return [...el.querySelectorAll('.pf-page-break-widget')].map((w) => {
          const gap = w.querySelector('.pf-page-gap')!.getBoundingClientRect();
          // Marginile de 50 pt sunt 67 px.
          return [w.nextElementSibling?.textContent, Math.round(text.left - gap.left), Math.round(gap.right - text.right)];
        });
      });
    await expect.poll(pages).toEqual([['punct11', 67, 67], ['punct21', 67, 67]]);
    await expect(page.locator('text=/^3 pagini/').first()).toBeVisible();

    const answer = (response: number, target?: string) =>
      app.evaluate(({ dialog }, [r, t]) => {
        dialog.showMessageBox = (async (...args: unknown[]) => {
          Object.assign(globalThis, { pfMessage: (args[args.length - 1] as Electron.MessageBoxOptions).message });
          return { response: r, checkboxChecked: false };
        }) as typeof dialog.showMessageBox;
        dialog.showSaveDialog = (async () => ({ canceled: false, filePath: t })) as unknown as typeof dialog.showSaveDialog;
      }, [response, target] as const);
    const asked = () => app.evaluate(() => (globalThis as unknown as { pfMessage?: string }).pfMessage);

    await page.locator('.pf-doc-editor p', { hasText: 'punct25' }).click();
    await expect.poll(() => page.evaluate(() => window.getSelection()?.anchorNode?.textContent)).toBe('punct25');
    await page.keyboard.press('End');
    await page.keyboard.type(' nou');
    await answer(2);
    await page.keyboard.press('Control+s');
    await expect.poll(asked).toContain('este semnat digital');
    expect(sha256(file)).toBe(signed);

    const copy = path.join(tmp, 'copie.docx');
    await answer(0, copy);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(copy)).toBe(true);
    const parts = await docxParts(copy);
    expect(Object.keys(parts).some((n) => n.startsWith('_xmlsignatures'))).toBe(false);
    expect(parts['word/document.xml']).toContain('>punct25 nou<');
    expect(sha256(file)).toBe(signed);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

/** Docx cu ce PatruFoi nu știe să scrie: grafic, comentariu, notă de subsol și casetă de text. */
async function writeKeptDocx(target: string): Promise<void> {
  const ns = [
    ['w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'],
    ['r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
    ['wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
    ['a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
    ['c', 'http://schemas.openxmlformats.org/drawingml/2006/chart'],
    ['v', 'urn:schemas-microsoft-com:vml'],
  ]
    .map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
    .join(' ');
  const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const rel = (id: string, type: string, file: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${file}"/>`;
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}" ContentType="application/vnd.openxmlformats-officedocument.${kind}+xml"/>`;
  const chart =
    '<w:r><w:drawing><wp:inline><wp:extent cx="2857500" cy="1905000"/><wp:docPr id="1" name="Vânzări"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId2"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const box = `<w:r><w:pict><v:shape id="s1" style="width:150pt;height:50pt"><v:textbox><w:txbxContent>${p('Text din casetă')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  const body = [
    '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Paragraf comentat</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>',
    '<w:p><w:r><w:t>Cu notă</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
    `<w:p>${chart}</w:p>`,
    `<w:p>${box}</w:p>`,
    p('Ultimul rând'),
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417"/></w:sectPr>',
  ].join('');
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${type('document.xml', 'wordprocessingml.document.main')}${type('comments.xml', 'wordprocessingml.comments')}${type('footnotes.xml', 'wordprocessingml.footnotes')}${type('charts/chart1.xml', 'drawingml.chart')}</Types>`,
  );
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'officeDocument', 'word/document.xml')}</Relationships>`);
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${ns}><w:body>${body}</w:body></w:document>`);
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId2', 'chart', 'charts/chart1.xml')}${rel('rId3', 'comments', 'comments.xml')}${rel('rId4', 'footnotes', 'footnotes.xml')}</Relationships>`,
  );
  zip.file('word/comments.xml', `<w:comments ${ns}><w:comment w:id="0" w:author="Ana">${p('De verificat')}</w:comment></w:comments>`);
  zip.file('word/footnotes.xml', `<w:footnotes ${ns}><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Nota de jos</w:t></w:r></w:p></w:footnote></w:footnotes>`);
  zip.file('word/charts/chart1.xml', `<c:chartSpace ${ns}><c:chart><c:plotArea/></c:chart></c:chartSpace>`);
  fs.writeFileSync(target, await zip.generateAsync({ type: 'nodebuffer' }));
}

async function docxParts(file: string): Promise<Record<string, string>> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  return Object.fromEntries(await Promise.all(names.map(async (name) => [name, await zip.file(name)!.async('string')])));
}

test('127. Scriitor C4: salvarea schimbă în .docx doar ce s-a editat, și după recuperare', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c4-'));
  const userDataDir = path.join(sharedDir, 'user-data');
  const file = path.join(sharedDir, 'pastrat.docx');
  await writeKeptDocx(file);
  const before = await docxParts(file);
  const env = { ...process.env, PATRUFOI_SKIP_TUTORIAL: '1' };
  const launch = async (args: string[]) => {
    const app = await electron.launch({ args: ['.', `--user-data-dir=${userDataDir}`, ...args], cwd: PROJECT_ROOT, env });
    const page = await app.firstWindow();
    // Orice dialog la salvare e o greșeală aici: se notează și se anulează.
    await app.evaluate(({ dialog }) => {
      const asked: string[] = [];
      Object.assign(globalThis, { pfAsked: asked });
      dialog.showMessageBox = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as Electron.MessageBoxOptions;
        asked.push(options.message);
        return { response: options.cancelId ?? 0, checkboxChecked: false };
      }) as typeof dialog.showMessageBox;
    });
    return { app, page };
  };
  const asked = (app: ElectronApplication) => app.evaluate(() => (globalThis as unknown as { pfAsked: string[] }).pfAsked);
  const typeAtEndOf = async (page: Page, text: string, added: string) => {
    await page.locator('.pf-doc-editor p', { hasText: text }).first().click();
    await page.keyboard.press('End');
    await page.keyboard.type(added);
  };
  const expectOnlyText = async (from: string, to: string) => {
    await expect.poll(async () => (await docxParts(file))['word/document.xml'], { timeout: 30_000 }).toContain(to);
    const after = await docxParts(file);
    expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
    for (const name of Object.keys(before)) {
      if (name !== 'word/document.xml') expect(after[name], name).toBe(before[name]);
    }
    expect(after['word/document.xml']).toBe(before['word/document.xml'].replace(from, to));
  };

  let { app, page } = await launch([file]);
  try {
    await expect(page.locator('.pf-doc-editor')).toContainText('Ultimul rând');
    const warnings = page.getByTestId('pf-import-warnings');
    await warnings.getByRole('button', { name: 'Detalii' }).click();
    await expect(warnings).toContainText('se păstrează');
    await typeAtEndOf(page, 'Ultimul rând', ' nou');
    await page.keyboard.press('Control+s');
    await expectOnlyText('>Ultimul rând<', '>Ultimul rând nou<');

    // A doua salvare pornește tot din original.
    await page.keyboard.type('!');
    await page.keyboard.press('Control+s');
    await expectOnlyText('>Ultimul rând<', '>Ultimul rând nou!<');
    expect(await asked(app)).toEqual([]);

    await page.keyboard.type(' încă');
    await expect(page.locator('footer')).toContainText('Auto-salvat local la', { timeout: 15_000 });
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows().forEach((w) => w.destroy())).catch(() => {});
    await app.close();

    ({ app, page } = await launch([]));
    await page.getByTestId('pf-recovered-docs').getByRole('button', { name: 'Restaurează' }).click();
    await expect(page.locator('.pf-doc-editor')).toContainText('Ultimul rând nou! încă');
    await page.locator('.pf-doc-editor p', { hasText: 'Ultimul rând' }).click();
    await page.keyboard.press('Control+s');
    await expectOnlyText('>Ultimul rând<', '>Ultimul rând nou! încă<');
    expect(await asked(app)).toEqual([]);

    // Fișier schimbat între timp de altcineva: aceeași întrebare ca la .xlsx, iar „Anulează” nu scrie nimic.
    fs.appendFileSync(file, ' ');
    const changed = sha256(file);
    await page.keyboard.type('?');
    await page.keyboard.press('Control+s');
    await expect.poll(() => asked(app)).toEqual(['Fișierul a fost schimbat de alt program după ce l-ai deschis.']);
    expect(sha256(file)).toBe(changed);
  } finally {
    await closeApp(app, sharedDir);
  }
});

/** Document minim cu un grafic pe coloane și două comentarii (unul cu răspuns). */
async function writeChartAndCommentsDocx(target: string): Promise<void> {
  const ns = [
    ['w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'],
    ['r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
    ['wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
    ['a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
    ['c', 'http://schemas.openxmlformats.org/drawingml/2006/chart'],
    ['w14', 'http://schemas.microsoft.com/office/word/2010/wordml'],
    ['w15', 'http://schemas.microsoft.com/office/word/2012/wordml'],
  ]
    .map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
    .join(' ');
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const commented = (id: number, text: string) =>
    `<w:commentRangeStart w:id="${id}"/>${run(text)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
  const comment = (id: number, author: string, text: string) =>
    `<w:comment w:id="${id}" w:author="${author}" w:date="2026-03-05T14:07:00Z"><w:p w14:paraId="0000000${id + 1}">${run(text)}</w:p></w:comment>`;
  const cache = (values: (string | number)[], kind: 'str' | 'num') =>
    `<c:${kind}Ref><c:f>A</c:f><c:${kind}Cache><c:ptCount val="${values.length}"/>${values
      .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
      .join('')}</c:${kind}Cache></c:${kind}Ref>`;
  const chart = `<c:chartSpace ${ns}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat>${cache(['ian', 'feb', 'mar'], 'str')}</c:cat><c:val>${cache([4, 9, 6], 'num')}</c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`;
  const rel = (id: string, type: string, file: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${file}"/>`;
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}" ContentType="application/vnd.openxmlformats-officedocument.${kind}+xml"/>`;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${type('document.xml', 'wordprocessingml.document.main')}${type('comments.xml', 'wordprocessingml.comments')}${type('charts/chart1.xml', 'drawingml.chart')}</Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'officeDocument', 'word/document.xml')}</Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId2', 'chart', 'charts/chart1.xml')}${rel('rId3', 'comments', 'comments.xml')}</Relationships>`);
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body><w:p>${run('Primul rand cu ')}${commented(0, 'text comentat')}</w:p><w:p>${commented(1, 'al doilea comentariu')}</w:p><w:p><w:r><w:drawing><wp:inline><wp:extent cx="4572000" cy="2743200"/><wp:docPr id="1" name="Grafic"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId2"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:p>${run('Ultimul rand')}</w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`);
  zip.file('word/comments.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${ns}>${comment(0, 'Ana &lt;b&gt;', 'Verifică cifra &amp; data')}${comment(1, 'Dan', 'Gata?')}${comment(2, 'Ion', 'Da, gata.')}</w:comments>`);
  zip.file('word/commentsExtended.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx ${ns}><w15:commentEx w15:paraId="00000002" w15:done="1"/><w15:commentEx w15:paraId="00000003" w15:paraIdParent="00000002"/></w15:commentsEx>`);
  zip.file('word/charts/chart1.xml', chart);
  fs.writeFileSync(target, await zip.generateAsync({ type: 'nodebuffer' }));
}

test('128. Scriitor C5: graficul din .docx se vede desenat și rămâne cel din Word la salvare', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c5g-'));
  const file = path.join(sharedDir, 'grafic.docx');
  await writeChartAndCommentsDocx(file);
  const before = await docxParts(file);
  const { app, page, tmpDir } = await launchApp([file]);
  try {
    const image = page.locator('.pf-doc-editor img[alt="Grafic"]');
    await expect(image).toBeVisible();
    const svg = await image.evaluate((img: HTMLImageElement) => fetch(img.src).then((r) => r.text()));
    expect([...svg.matchAll(/data-v="(\d+)"/g)].map((m) => m[1])).toEqual(['4', '9', '6']);
    expect(await image.evaluate((img: HTMLImageElement) => [img.naturalWidth, Math.round(img.getBoundingClientRect().width)])).toEqual([480, 480]);

    // Cursorul ajunge la locul clicului după câteva milisecunde; tastele trimise mai repede ar cădea în alt paragraf.
    await expect(async () => {
      await page.locator('.pf-doc-editor p', { hasText: 'Ultimul rand' }).click();
      await page.waitForTimeout(200);
      expect(await page.evaluate(() => window.getSelection()?.anchorNode?.textContent)).toBe('Ultimul rand');
    }).toPass();
    await page.keyboard.press('End');
    await page.keyboard.type(' nou');
    await page.keyboard.press('Control+s');
    await expect.poll(async () => (await docxParts(file))['word/document.xml'], { timeout: 30_000 }).toContain('Ultimul rand nou');
    const after = await docxParts(file);
    expect(after['word/charts/chart1.xml']).toBe(before['word/charts/chart1.xml']);
    expect(after['word/document.xml']).toBe(before['word/document.xml'].replace('>Ultimul rand<', '>Ultimul rand nou<'));
    expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(sharedDir, { recursive: true, force: true });
  }
});

test('129. Scriitor C5: comentariile din .docx se citesc în panou, fără să schimbe foaia sau fișierul', async () => {
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pf-c5c-'));
  const file = path.join(sharedDir, 'comentarii.docx');
  await writeChartAndCommentsDocx(file);
  const before = await docxParts(file);
  const { app, page, tmpDir } = await launchApp([file]);
  try {
    const editor = page.locator('.pf-doc-editor');
    const panel = page.getByTestId('pf-comments-panel');
    const toggle = page.getByTestId('pf-comments-toggle');
    await expect(toggle).toHaveText('Comentarii (2)');
    await expect(panel).toContainText('Ana <b>');
    await expect(panel).toContainText('05.03.2026 14:07');
    await expect(panel).toContainText('Verifică cifra & data');
    await expect(panel).toContainText('Rezolvat');
    await expect(panel).toContainText('Da, gata.');
    await expect(editor.locator('.pf-comment[data-pf-comment="0"]')).toHaveText('text comentat');

    const background = (id: string) =>
      editor.locator(`.pf-comment[data-pf-comment="${id}"]`).evaluate((el) => getComputedStyle(el).backgroundColor);
    const idle = await background('1');
    expect(idle).not.toBe('rgba(0, 0, 0, 0)');
    await panel.locator('[data-comment-item="1"]').click();
    await expect.poll(() => background('1')).not.toBe(idle);
    await editor.locator('.pf-comment[data-pf-comment="0"]').click();
    await expect(panel.locator('[data-comment-item="0"]')).toHaveAttribute('aria-current', 'true');

    // Panoul nu schimbă foaia.
    const sheet = () => editor.evaluate((el: HTMLElement) => [el.offsetWidth, el.offsetHeight]);
    const withPanel = await sheet();
    await toggle.click();
    await expect(panel).toHaveCount(0);
    expect(await sheet()).toEqual(withPanel);
    await toggle.click();
    await expect(panel).toBeVisible();

    // Pe hârtie: fără panou și fără fundal.
    await page.emulateMedia({ media: 'print' });
    await expect(panel).toBeHidden();
    expect(await background('1')).toBe('rgba(0, 0, 0, 0)');
    await page.emulateMedia({ media: null });

    await editor.locator('.pf-comment[data-pf-comment="0"]').evaluate((el) => {
      window.getSelection()!.selectAllChildren(el);
    });
    await page.keyboard.press('Delete');
    await expect(panel.locator('[data-comment-item="0"]')).toContainText('textul comentat a fost șters');
    await page.keyboard.press('Control+z');
    await expect(panel).not.toContainText('textul comentat a fost șters');

    await editor.locator('p', { hasText: 'Ultimul rand' }).click();
    await page.keyboard.press('End');
    await page.keyboard.type(' nou');
    await page.keyboard.press('Control+s');
    await expect.poll(async () => (await docxParts(file))['word/document.xml'], { timeout: 30_000 }).toContain('Ultimul rand nou');
    const after = await docxParts(file);
    expect(after['word/document.xml']).toBe(before['word/document.xml'].replace('>Ultimul rand<', '>Ultimul rand nou<'));
    expect(after['word/comments.xml']).toBe(before['word/comments.xml']);
    await expect(toggle).toHaveText('Comentarii (2)');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(sharedDir, { recursive: true, force: true });
  }
});

/** `writeRichXlsx` plus o validare de date și o a doua foaie care citește din prima. */
async function writeStructureXlsx(file: string): Promise<void> {
  await writeRichXlsx(file);
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const edit = async (name: string, change: (xml: string) => string) =>
    zip.file(name, change(await zip.file(name)!.async('string')));
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  await edit('xl/worksheets/sheet1.xml', (xml) =>
    xml.replace(
      '</conditionalFormatting>',
      '</conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="D2:D3"><formula1>$B$2:$B$3</formula1></dataValidation></dataValidations>',
    ),
  );
  zip.file(
    'xl/worksheets/sheet2.xml',
    `<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1"><f>Date!B4</f><v>15</v></c></row></sheetData></worksheet>`,
  );
  await edit('xl/workbook.xml', (xml) =>
    xml.replace('</sheets>', '<sheet name="Note" sheetId="2" r:id="rId3"/></sheets>'),
  );
  await edit('xl/_rels/workbook.xml.rels', (xml) =>
    xml.replace(
      '</Relationships>',
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
    ),
  );
  await edit('[Content_Types].xml', (xml) =>
    xml.replace(
      '</Types>',
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    ),
  );
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

async function openStructureXlsx(write = writeStructureXlsx) {
  const launched = await launchApp();
  const file = path.join(launched.tmpDir, 'structura.xlsx');
  await write(file);
  await recordDialogs(launched.app, file);
  await launched.page.getByRole('button', { name: /Deschide fișier/ }).click();
  await expect(launched.page.getByTestId('pf-sheet-cell-0-0')).toBeVisible();
  return { ...launched, file };
}

async function xmlPart(file: string, name: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return (await zip.file(name)?.async('string')) ?? '';
}

const sheetTabDelete = (page: Page, name: string) =>
  page
    .locator('div.inline-flex', { has: page.getByRole('button', { name, exact: true }) })
    .getByTitle('Șterge foaia');

async function renameSheetTab(page: Page, from: string, to: string): Promise<void> {
  await page.getByRole('button', { name: from, exact: true }).dblclick();
  const input = page.getByTestId('pf-sheet-tab-rename-input');
  await input.fill(to);
  await input.press('Enter');
}

async function insertRowAndColumn(page: Page): Promise<void> {
  await page.getByTestId('pf-sheet-cell-2-0').click({ button: 'right' });
  await page.getByTestId('pf-sheet-insert-row-above').click();
  await page.getByTestId('pf-sheet-cell-0-1').click({ button: 'right' });
  await page.getByTestId('pf-sheet-insert-col-left').click();
}

test('Tabel F1: rând și coloană inserate se salvează fără întrebare, cu CF, validare, imagine, tabel și nume mutate', async () => {
  const { app, page, tmpDir, file } = await openStructureXlsx();
  try {
    const image = await partsOf(file, ['xl/media/image1.png']);
    await insertRowAndColumn(page);
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);

    const sheet = await sheetXmlOf(file);
    expect(sheet).toContain('<conditionalFormatting sqref="C2:C4"');
    expect(sheet).toMatch(/<dataValidation [^>]*sqref="E2:E4"/);
    expect(sheet).toContain('<formula1>$C$2:$C$4</formula1>');
    expect(sheet).toMatch(/<c r="C5"[^>]*><f>SUM\(C2:C4\)<\/f><v>15<\/v>/);
    expect(sheet).toContain('<tableParts');
    expect(await xmlPart(file, 'xl/workbook.xml')).toContain('Date!$C$2:$C$4');
    const table = await xmlPart(file, 'xl/tables/table1.xml');
    expect(table).toMatch(/<table [^>]*ref="A1:C4"/);
    expect(table).toContain('<tableColumns count="3"');
    expect(await xmlPart(file, 'xl/drawings/drawing1.xml')).toContain('<xdr:col>5</xdr:col>');
    expect(await partsOf(file, ['xl/media/image1.png'])).toEqual(image);
    expect(await xmlPart(file, 'xl/worksheets/sheet2.xml')).toContain('<f>Date!C5</f>');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel F2: foaie redenumită, ștearsă și adăugată se salvează fără întrebare', async () => {
  const { app, page, tmpDir, file } = await openStructureXlsx();
  try {
    const image = await partsOf(file, ['xl/media/image1.png']);
    await renameSheetTab(page, 'Date', 'Lista nouă');
    await sheetTabDelete(page, 'Note').click();
    await page.getByTestId('pf-add-sheet-btn').click();
    await typeInCell(page, 0, 0, "='Lista nouă'!B4");
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);

    const book = await xmlPart(file, 'xl/workbook.xml');
    expect(book).toContain('name="Lista nouă"');
    expect(book).not.toContain('name="Note"');
    expect(book).toContain('name="Foaia 2"');
    expect(book).toContain("'Lista nouă'!$B$2:$B$3");
    expect(await sheetXmlOf(file)).toContain('<conditionalFormatting sqref="B2:B3"');
    expect(await xmlPart(file, 'xl/tables/table1.xml')).toContain('ref="A1:B3"');
    expect(await partsOf(file, ['xl/media/image1.png'])).toEqual(image);
    const zip = await JSZip.loadAsync(fs.readFileSync(file));
    const sheets = await Promise.all(
      zip.file(/^xl\/worksheets\/[^/]+\.xml$/).map((entry) => entry.async('string')),
    );
    expect(sheets).toHaveLength(2);
    expect(sheets.join('')).toContain("<f>'Lista nouă'!B4</f>");
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel F3: structură și foi anulate cu Undo înainte de salvare dau fișierul identic octet cu octet', async () => {
  const { app, page, tmpDir, file } = await openStructureXlsx();
  try {
    const original = fs.readFileSync(file);
    await insertRowAndColumn(page);
    await renameSheetTab(page, 'Date', 'Altceva');
    await sheetTabDelete(page, 'Note').click();
    await page.getByTestId('pf-add-sheet-btn').click();
    const undo = page.getByTestId('pf-sheet-undo-btn');
    for (let i = 0; i < 5; i++) await undo.click();
    await expect(undo).toBeDisabled();
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);
    expect(fs.readFileSync(file)).toEqual(original);
  } finally {
    await closeApp(app, tmpDir);
  }
});

/** 2500 de rânduri: numărul în A, iar în B2500 suma coloanei. */
async function writeLongXlsx(file: string): Promise<void> {
  await writeRichXlsx(file);
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rows = Array.from({ length: 2500 }, (_, i) => {
    const total = i === 2499 ? '<c r="B2500"><f>SUM(A1:A2500)</f><v>3126250</v></c>' : '';
    return `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c>${total}</row>`;
  }).join('');
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${main}"><sheetData>${rows}</sheetData></worksheet>`);
  zip.remove('xl/worksheets/_rels/sheet1.xml.rels');
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

test('Tabel F4: 2500 de rânduri, 3 șterse și 5 inserate: nimic nu se pierde dincolo de grilă', async () => {
  const { app, page, tmpDir, file } = await openStructureXlsx(writeLongXlsx);
  try {
    await page.getByTestId('pf-sheet-cell-9-0').click();
    await page.getByTestId('pf-sheet-cell-11-0').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-cell-10-0').click({ button: 'right' });
    await page.getByTestId('pf-sheet-delete-rows').click();
    await page.getByTestId('pf-sheet-cell-9-0').click();
    await page.getByTestId('pf-sheet-cell-13-0').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-cell-11-0').click({ button: 'right' });
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await expect(page.getByTestId('pf-sheet-structure-notice')).toHaveCount(0);
    await expect(page.getByTestId('pf-sheet-cell-14-0')).toHaveText('13');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);

    const xml = await sheetXmlOf(file);
    const values = new Map(
      [...xml.matchAll(/<c r="A(\d+)"[^>]*><v>(\d+)<\/v>/g)].map((m) => [Number(m[1]), Number(m[2])]),
    );
    expect(values.size).toBe(2497);
    for (let row = 1; row <= 2502; row++) {
      const expected = row <= 9 ? row : row <= 14 ? undefined : row - 2;
      expect(values.get(row), `A${row}`).toBe(expected);
    }
    expect(xml).toMatch(/<c r="B2502"[^>]*><f>SUM\(A1:A2502\)<\/f><v>3126217<\/v>/);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel F5: grafic adăugat într-un fișier cu imagine și CF, salvat fără dialog', async () => {
  const { app, page, tmpDir, file } = await openStructureXlsx();
  try {
    const image = await partsOf(file, ['xl/media/image1.png']);
    const drawing = await xmlPart(file, 'xl/drawings/drawing1.xml');
    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByTestId('pf-sheet-cell-3-1').click({ modifiers: ['Shift'] });
    await page.getByTestId('pf-sheet-chart-btn').click();
    await page.getByTestId('pf-chart-title-input').fill('Grafic nou & vechi');
    await page.getByTestId('pf-chart-insert-btn').click();
    await expect(page.getByTestId('pf-sheet-chart')).toBeVisible();
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);

    expect(await partsOf(file, ['xl/media/image1.png'])).toEqual(image);
    expect(await sheetXmlOf(file)).toContain('<conditionalFormatting');
    const next = await xmlPart(file, 'xl/drawings/drawing1.xml');
    expect(next).toContain('<xdr:pic');
    expect(next).toContain('<c:chart ');
    expect(next.length).toBeGreaterThan(drawing.length);
    expect(await xmlPart(file, 'xl/charts/chart1.xml')).toContain('Grafic nou &amp; vechi');

    // Titlul schimbat apoi: același grafic, tot fără întrebare.
    await page.getByTestId('pf-sheet-chart').dblclick();
    await page.getByTestId('pf-chart-title-input').fill('Alt titlu');
    await page.getByTestId('pf-chart-insert-btn').click();
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toHaveLength(0);
    expect(await xmlPart(file, 'xl/charts/chart1.xml')).toContain('Alt titlu');
    expect(await partsOf(file, ['xl/media/image1.png'])).toEqual(image);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('130. Tabel: formulele pe care Excel le-ar refuza rămân text; `#` și LET ajung în fișier în forma Excel', async () => {
  const { app, page, tmpDir, file } = await openRichXlsx();
  try {
    await typeInCell(page, 0, 3, '=(1;2)');
    await typeInCell(page, 1, 3, '=XLOOKUP(1)');
    await page.keyboard.press('Control+s');
    await expect(page.getByTestId('pf-toast')).toContainText('Formulele din D1 și D2 sunt greșite și au rămas ca text.');
    let xml = await sheetXmlOf(file);
    expect(xml).not.toContain('<f>(1,2)</f>');
    expect(xml).not.toContain('XLOOKUP(1)</f>');

    const rebuilt = path.join(tmpDir, 'operatori.xlsx');
    await mockSaveDialog(app, [rebuilt]);
    await answerDialogs(app, [0]); // Continuă
    await typeInCell(page, 2, 3, '=LET(x;B2;x*2)');
    await typeInCell(page, 3, 3, '=SUM(B2#)');
    await page.getByTestId('pf-sheet-saveas-menu-btn').click();
    await page.getByTestId('pf-sheet-saveas-rebuild').click();
    await expect(page.getByText('• Nesalvat')).toHaveCount(0);
    xml = await sheetXmlOf(rebuilt);
    expect(xml).toContain('<f>_xlfn.LET(_xlpm.x,B2,_xlpm.x*2)</f>');
    expect(xml).toContain('SUM(_xlfn.ANCHORARRAY(B2))</f>');

    // Redeschis: cum a fost tastat, iar salvarea nu schimbă niciun octet.
    await recordDialogs(app, rebuilt);
    await page.getByTestId('pf-sheet-open-btn').click();
    await expect(page.getByTestId('pf-sheet-cell-0-3')).toHaveText('=(1;2)');
    await page.getByTestId('pf-sheet-cell-2-3').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=LET(x,B2,x*2)');
    await page.getByTestId('pf-sheet-cell-3-3').click();
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('=SUM(B2#)');
    const saved = fs.readFileSync(rebuilt);
    await page.keyboard.press('Control+s');
    await expectSaved(page, rebuilt);
    expect(fs.readFileSync(rebuilt)).toEqual(saved);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel G1: imaginile, casetele, formatarea condiționată și stilurile de tabel se văd, fără să schimbe fișierul', async () => {
  const { app, page, tmpDir } = await launchApp();
  const file = path.join(tmpDir, 'vizual.xlsx');
  try {
    fs.writeFileSync(file, await sheetExtrasXlsx());
    const before = await JSZip.loadAsync(fs.readFileSync(file));
    await recordDialogs(app, file);
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const image = page.getByTestId('pf-sheet-image');
    await expect(image).toBeVisible();
    await expect(page.getByText('Notă din fișier')).toBeVisible();
    await expect(cell(2, 0)).toHaveCSS('background-color', 'rgb(255, 199, 206)'); // 60 > 50
    await expect(cell(1, 0)).toHaveCSS('background-color', 'rgb(0, 255, 0)'); // rândul 2 e par
    await expect(cell(1, 1).getByTestId('pf-cf-bar')).toBeVisible();
    await expect(cell(1, 2).getByTestId('pf-cf-icon')).toHaveAttribute('data-icon', '3Arrows:0');
    await expect(cell(0, 4)).toHaveCSS('background-color', 'rgb(79, 129, 189)'); // antet de tabel
    const banner = page.getByTestId('pf-sheet-import-warnings');
    if (await banner.count()) await expect(banner).not.toContainText('formatarea condiționată');

    // Regulile se recalculează după editare.
    await typeInCell(page, 2, 0, '5');
    await expect(cell(2, 0)).not.toHaveCSS('background-color', 'rgb(255, 199, 206)');

    // Imaginea stă peste grilă, dar clicul ajunge la celula de sub ea.
    const box = (await image.boundingBox())!;
    await page.mouse.click(box.x + 20, box.y + 10);
    await expect(page.getByTestId('pf-formula-input')).toHaveValue('');

    // Un rând inserat deasupra mută imaginea, iar Anulează o pune la loc.
    await cell(0, 0).click({ button: 'right' });
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await expect.poll(async () => (await image.boundingBox())!.y).toBeGreaterThan(box.y + 10);
    await page.keyboard.press('Control+z');
    await expect.poll(async () => Math.abs((await image.boundingBox())!.y - box.y)).toBeLessThan(2);

    // Salvarea cu o celulă schimbată: desenele, stilurile și tabelul rămân octet cu octet.
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    const after = await JSZip.loadAsync(fs.readFileSync(file));
    const parts = (zip: JSZip) => Object.keys(zip.files).filter((n) => !zip.files[n].dir).sort();
    expect(parts(after)).toEqual(parts(before));
    for (const name of parts(before).filter((n) => !/worksheets\/sheet1\.xml$|sharedStrings|calcChain|workbook\.xml$/.test(n))) {
      expect(await after.file(name)!.async('base64'), name).toBe(await before.file(name)!.async('base64'));
    }
    const sheetXml = await after.file('xl/worksheets/sheet1.xml')!.async('string');
    const sheetBefore = await before.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheetXml.slice(sheetXml.indexOf('</sheetData>'))).toBe(sheetBefore.slice(sheetBefore.indexOf('</sheetData>')));
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Șabloane G2 — Scriitor: galeria din bara modulului, Esc și întrebarea de salvare ca la „Nou”', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    const modal = page.getByTestId('pf-template-modal');
    await page.getByTestId('pf-open-templates-btn').click();
    await page.getByTestId('pf-tpl-search').fill('sedinta de lectie');
    await expect(modal.getByText('Niciun șablon nu se potrivește căutării.')).toBeVisible();
    await page.getByTestId('pf-tpl-search').fill('cerere');
    await page.getByTestId('pf-tpl-cerere').click();
    await page.getByTestId('pf-tpl-create-btn').click();
    const editor = page.locator('.pf-doc-editor');
    await expect(editor).toContainText('CERERE');
    await expect.poll(() =>
      app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]?.getTitle()),
    ).toBe('• Cerere.docx — PatruFoi Scriitor');

    await page.getByTestId('pf-docs-templates-btn').click();
    await expect(page.getByTestId('pf-tpl-search')).toBeFocused();
    await expect(page.getByTestId('pf-tpl-cat-docs')).toHaveAttribute('aria-pressed', 'true');
    await page.keyboard.press('Escape');
    await expect(modal).toHaveCount(0);

    const answer = (response: number) =>
      app.evaluate(({ dialog }, value) => {
        dialog.showMessageBox = (async () => ({ response: value })) as unknown as typeof dialog.showMessageBox;
      }, response);
    const openInvitation = async () => {
      await page.getByTestId('pf-docs-templates-btn').click();
      await page.getByTestId('pf-tpl-invitatie').click();
      await page.getByTestId('pf-tpl-create-btn').click();
    };
    await answer(2); // Anulează
    await openInvitation();
    await expect(modal).toHaveCount(0);
    await expect(editor).toContainText('CERERE');
    await answer(1); // Nu salva
    await openInvitation();
    await expect(editor).toContainText('INVITAȚIE');
    await expect(editor).not.toContainText('CERERE');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Șabloane G2 — Tabel: bugetul are formule și grafic, iar fișierul salvat le păstrează', async () => {
  const { app, page, tmpDir } = await launchApp();
  const target = path.join(tmpDir, 'buget-sablon.xlsx');
  try {
    await page.getByTestId('pf-open-templates-btn').click();
    await page.getByTestId('pf-tpl-cat-buget').click();
    await expect(page.getByTestId('pf-tpl-inventar')).toHaveCount(0);
    await page.getByTestId('pf-tpl-buget-familie').click();
    await page.getByTestId('pf-tpl-create-btn').click();
    await expect(page.getByTestId('pf-sheet-chart')).toHaveCount(1);
    await expect(page.getByText('Total cheltuieli', { exact: true })).toBeVisible();
    await expect(page.getByText('10.070,00 lei', { exact: true })).toBeVisible();

    await mockSaveDialog(app, [target]);
    await page.getByTestId('pf-sheet-save-btn').click();
    await expect.poll(() => fs.existsSync(target)).toBe(true);
    const zip = await JSZip.loadAsync(fs.readFileSync(target));
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheetXml).toContain('<f>SUM(B5:B8)</f>');
    expect(zip.file('xl/charts/chart1.xml')).not.toBeNull();

    await page.getByTestId('pf-sheet-templates-btn').click();
    await expect(page.getByTestId('pf-tpl-cat-sheets')).toHaveAttribute('aria-pressed', 'true');
    await page.getByTestId('pf-tpl-orar').dblclick();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toContainText('Orarul săptămânii');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Șabloane G2 — Prezentări: tema aleasă în galerie, textele încap și .pptx are toate slide-urile', async () => {
  const { app, page, tmpDir } = await launchApp();
  const target = path.join(tmpDir, 'sablon.pptx');
  try {
    await page.getByTestId('pf-open-templates-btn').click();
    await page.getByTestId('pf-tpl-cat-slides').click();
    await page.getByTestId('pf-tpl-proiect-scolar').click();
    await page.getByTestId('pf-tpl-theme').selectOption('slate-dark');
    await page.getByTestId('pf-tpl-create-btn').click();
    await expect(page.getByText('Slide-uri (7)')).toBeVisible();
    await expect(page.getByTestId('pf-slide-theme-select')).toHaveValue('slate-dark');
    await expect(page.getByTestId('pf-slide-templates-btn')).toBeVisible();

    const thumbs = page.locator('aside [draggable="true"]');
    for (let i = 0; i < 7; i++) {
      await thumbs.nth(i).click();
      await expect(thumbs).toHaveCount(7);
      const tooTall = await page.getByTestId('pf-slide-box').evaluateAll((boxes) =>
        boxes.flatMap((box) => {
          const text = box.querySelector<HTMLElement>('.pf-slide-tiptap');
          if (!text) return [];
          const wrap = text.parentElement!.parentElement!;
          const style = getComputedStyle(wrap);
          const room = wrap.clientHeight - parseFloat(style.paddingTop) - parseFloat(style.paddingBottom);
          return text.offsetHeight > room + 1 ? [text.innerText] : [];
        }),
      );
      expect(tooTall).toEqual([]);
    }

    await mockSaveDialog(app, [target]);
    await page.getByTestId('pf-slide-save-btn').click();
    await expect.poll(() => fs.existsSync(target)).toBe(true);
    const zip = await JSZip.loadAsync(fs.readFileSync(target));
    expect(Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))).toHaveLength(7);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Prezentări G3 — formele, degradeurile și fundalul din .pptx se desenează și rămân obiecte reale la salvare', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-g3-'));
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const rel = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
  const rels = (...items: string[]) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  const E = 9525;
  const sp = (id: number, x: number, y: number, w: number, h: number, geom: string, fill: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>${geom}${fill}</p:spPr></p:sp>`;
  const preset = (name: string) => `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`;
  const custom =
    '<a:custGeom><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:lnTo><a:pt x="50" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>';
  const gradient =
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>';
  const green = '<a:solidFill><a:srgbClr val="00AA00"/></a:solidFill>';
  const first = sp(2, 100, 100, 200, 160, preset('star5'), gradient) + sp(3, 400, 100, 200, 160, custom, green);
  // Peste 40 de casete: editoarele apar abia la prima atingere.
  const many = Array.from({ length: 45 }, (_, i) =>
    sp(10 + i, 40 + (i % 9) * 130, 40 + Math.floor(i / 9) * 130, 100, 90, preset('hexagon'), green),
  ).join('');
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml'), rel('rId2', 'slide', 'slides/slide2.xml')));
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:bg><p:bgPr>${gradient}<a:effectLst/></p:bgPr></p:bg><p:spTree>${first}</p:spTree></p:cSld></p:sld>`);
  zip.file('ppt/slides/slide2.xml', `<p:sld ${ns}><p:cSld><p:spTree>${many}</p:spTree></p:cSld></p:sld>`);
  const pptxPath = path.join(workDir, 'forme.pptx');
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    const board = page.getByTestId('pf-slide-board');
    const art = board.getByTestId('pf-slide-art');
    await expect(art).toHaveCount(2);
    await expect(art.nth(0)).toHaveAttribute('data-geometry', 'star5');
    await expect(art.nth(0).locator('linearGradient')).toHaveCount(1);
    await expect(art.nth(1)).toHaveAttribute('data-geometry', 'custom');
    await expect(board.getByTestId('pf-slide-bg-fill')).toBeVisible();
    await expect(page.getByTestId('pf-slide-thumb').first().getByTestId('pf-slide-art')).toHaveCount(2);

    await page.getByTestId('pf-slide-present-btn').click();
    await expect(page.getByTestId('pf-slide-presenter').getByTestId('pf-slide-art')).toHaveCount(2);
    await page.keyboard.press('Escape');

    // Slide-ul cu multe forme: desenate toate, iar o formă atinsă se poate selecta și muta.
    await page.getByTestId('pf-slide-thumb').nth(1).click();
    await expect(art).toHaveCount(45);
    const box = board.getByTestId('pf-slide-box').first();
    await box.hover();
    await box.click();
    await expect(board.getByRole('button', { name: 'Șterge caseta' })).toBeVisible();
    const before = (await box.boundingBox())!;
    const grip = (await board.getByTitle('Trage pentru a muta caseta').boundingBox())!;
    await page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2);
    await page.mouse.down();
    await page.mouse.move(grip.x + grip.width / 2 + 30, grip.y + grip.height / 2 + 20, { steps: 4 });
    await page.mouse.up();
    expect((await box.boundingBox())!.x).toBeGreaterThan(before.x + 20);

    const mtime = fs.statSync(pptxPath).mtimeMs;
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.statSync(pptxPath).mtimeMs, { timeout: 15_000 }).not.toBe(mtime);
    const saved = await JSZip.loadAsync(fs.readFileSync(pptxPath));
    const slide1 = await saved.file('ppt/slides/slide1.xml')!.async('string');
    expect(slide1).toContain('prst="star5"');
    expect(slide1).toContain('<a:gradFill');
    expect(slide1).toContain('<a:custGeom>');
    expect(slide1).not.toContain('<p:pic>');
    const slide2 = await saved.file('ppt/slides/slide2.xml')!.async('string');
    expect(slide2.match(/prst="hexagon"/g)).toHaveLength(45);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

/** Foaia „Date” cu regiuni, produse și sume, scrisă de modulul nativ. */
function writePivotSource(tmpDir: string): string {
  const file = path.join(tmpDir, 'vanzari.xlsx');
  const model = path.join(tmpDir, 'model.json');
  const rows = [['Regiune', 'Produs', 'Suma'], ['Nord', 'Mere', '10'], ['Sud', 'Pere', '20'], ['Nord', 'Pere', '30'], ['Sud', 'Mere', '40']];
  const cells: Record<string, { raw: string }> = {};
  rows.forEach((row, r) => row.forEach((raw, c) => (cells[`${r},${c}`] = { raw })));
  fs.writeFileSync(model, JSON.stringify({ title: 'v', sheets: [{ id: 'a', name: 'Date', cells }] }));
  execFileSync(path.join(PROJECT_ROOT, 'native/patrufoi-core/dist/x64/patrufoi-core.exe'), ['xlsx', 'write', model, file]);
  return file;
}

const pivotParts = async (file: string) => {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const names = Object.keys(zip.files).filter((n) => /pivot/i.test(n) && !zip.files[n].dir).sort();
  return Object.fromEntries(await Promise.all(names.map(async (n) => [n, await zip.files[n].async('string')] as const)));
};

test('Tabel G4: tabelul pivot se creează, se modifică, se actualizează, se salvează și se redeschide', async ({}, testInfo) => {
  const { app, page, tmpDir } = await launchApp();
  const file = writePivotSource(tmpDir);
  let savedBytes = Buffer.alloc(0);
  try {
    await recordDialogs(app, file);
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const tab = (name: string) => page.getByRole('button', { name, exact: true }).click();
    await expect(cell(4, 2)).toHaveText('40');

    await page.getByTestId('pf-sheet-pivot-btn').click();
    await expect(page.getByTestId('pf-pivot-source')).toHaveValue('Date!A1:C5');
    await page.keyboard.press('Enter');
    const panel = page.getByTestId('pf-pivot-panel');
    await expect(panel).toBeVisible();
    await expect(cell(0, 0)).toContainText('alege câmpurile');

    await page.getByTestId('pf-pivot-field-0').check();
    await page.getByTestId('pf-pivot-field-2').check();
    await expect(cell(0, 1)).toHaveText('Sumă de Suma');
    await expect(cell(1, 0)).toHaveText('Nord');
    await expect(cell(3, 1)).toHaveText('100');

    // Produs la Coloane, din tastatură / listă; Anulează îl scoate.
    await page.getByTestId('pf-pivot-add-1').selectOption('cols');
    await expect(cell(1, 1)).toHaveText('Mere');
    await expect(cell(4, 3)).toHaveText('100');
    await page.screenshot({ path: testInfo.outputPath('pivot-luminos.png') });
    await page.getByTitle('Schimbă tema').click();
    await page.getByTestId('pf-pivot-chip-rows-0').getByRole('button', { name: 'Regiune', exact: true }).click();
    await page.screenshot({ path: testInfo.outputPath('pivot-intunecat.png') });
    await page.getByTitle('Schimbă tema').click();
    await cell(0, 0).click();
    await page.keyboard.press('Control+z');
    await expect(cell(0, 1)).toHaveText('Sumă de Suma');

    // Celulele nu se modifică direct; dublu clic pe o valoare arată rândurile din spate.
    await cell(1, 0).dblclick();
    await expect(page.getByText(/nu se pot modifica direct/)).toBeVisible();
    await cell(1, 0).click();
    await page.keyboard.press('Delete');
    await expect(cell(1, 0)).toHaveText('Nord');
    await cell(1, 1).dblclick();
    await expect(page.getByRole('button', { name: 'Detalii 1', exact: true })).toBeVisible();
    await expect(cell(2, 2)).toHaveText('30');
    await page.keyboard.press('Control+z');
    await expect(page.getByRole('button', { name: 'Detalii 1', exact: true })).toHaveCount(0);

    await tab('Date');
    await typeInCell(page, 1, 2, '15');
    await tab('Pivot 1');
    await expect(cell(1, 1)).toHaveText('40');
    await cell(1, 1).click();
    await page.getByTestId('pf-pivot-refresh').click();
    await expect(cell(1, 1)).toHaveText('45');

    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await boxesOf(app)).toEqual([]);
    const saved = await pivotParts(file);
    expect(Object.keys(saved)).toContain('xl/pivotTables/pivotTable1.xml');
    expect(saved['xl/pivotCache/pivotCacheDefinition1.xml']).toContain('sheet="Date"');

    // A doua salvare (după o editare în afara tabelului) lasă un singur tabel pivot.
    await tab('Date');
    await typeInCell(page, 7, 0, 'x');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(Object.keys(await pivotParts(file)).filter((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n))).toHaveLength(1);
    savedBytes = fs.readFileSync(file);
  } finally {
    await closeApp(app, tmpDir);
  }

  // Redeschis: tabelul e recunoscut, se modifică și se scrie peste original.
  const again = await launchApp();
  const copy = path.join(again.tmpDir, 'redeschis.xlsx');
  try {
    fs.writeFileSync(copy, savedBytes);
    await recordDialogs(again.app, copy);
    await again.page.getByRole('button', { name: /Deschide fișier/ }).click();
    const cell = (row: number, col: number) => again.page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    await again.page.getByRole('button', { name: 'Pivot 1', exact: true }).click();
    await expect(cell(1, 1)).toHaveText('45');
    const before = await pivotParts(copy);
    await cell(1, 1).click();
    await expect(again.page.getByTestId('pf-pivot-zone-rows')).toContainText('Regiune');
    await expect(again.page.getByTestId('pf-pivot-zone-values')).toContainText('Sumă de Suma');

    // Fără modificări la tabel, părțile lui trec neatinse prin salvare.
    await cell(9, 5).click();
    await again.page.getByTestId('pf-formula-input').fill('notă');
    await again.page.getByTestId('pf-formula-input').press('Enter');
    await again.page.keyboard.press('Control+s');
    await expectSaved(again.page, copy);
    expect(await pivotParts(copy)).toEqual(before);

    await cell(1, 1).click();
    await again.page.getByTestId('pf-pivot-chip-values-0').getByRole('button', { name: 'Sumă de Suma', exact: true }).click();
    await again.page.getByTestId('pf-pivot-agg').selectOption('average');
    await expect(cell(1, 1)).toHaveText('22,50');
    await again.page.keyboard.press('Control+s');
    await expectSaved(again.page, copy);
    const after = await pivotParts(copy);
    const tables = Object.keys(after).filter((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n));
    expect(tables).toHaveLength(1);
    expect(after[tables[0]]).toContain('subtotal="average"');
    expect(await boxesOf(again.app)).toEqual([]);
  } finally {
    await closeApp(again.app, again.tmpDir);
  }
});

test('Tabel G4: un pivot pe care nu îl înțelegem doar se afișează și rămâne identic la salvare', async () => {
  const { app, page, tmpDir } = await launchApp();
  const source = writePivotSource(tmpDir);
  const file = path.join(tmpDir, 'strain.xlsx');
  try {
    const job = path.join(tmpDir, 'job.json');
    const spec = {
      sheet: 'Date', name: 'Străin',
      location: { ref: 'E1:F4', firstHeaderRow: 1, firstDataRow: 1, firstDataCol: 1, pageCount: 0 },
      source: { sheet: 'Date', ref: 'A1:C5' },
      cacheFields: [
        { name: 'Regiune', numFmtId: 0, items: [['s', 'Nord'], ['s', 'Sud']] },
        { name: 'Produs', numFmtId: 0 },
        { name: 'Suma', numFmtId: 0 },
      ],
      records: [[0, ['s', 'Mere'], ['n', '10']]],
      pivotFields: [{ axis: 'row', items: [{ x: 0 }, { x: 1 }] }, {}, { data: true }],
      rowFields: [0], colFields: [], pageFields: [],
      dataFields: [{ name: 'Suma Suma', fld: 2 }],
      rowItems: [{ x: [0] }, { x: [1] }, { t: 'grand', x: [0] }], colItems: [{ x: [] }],
      rowGrand: true, colGrand: true,
    };
    fs.writeFileSync(job, JSON.stringify({ add: [spec], remove: [] }));
    execFileSync(path.join(PROJECT_ROOT, 'native/patrufoi-core/dist/x64/patrufoi-core.exe'), ['xlsx', 'pivot', source, job, file]);
    // Un filtru pe câmpuri: ceva ce PatruFoi nu reface.
    const zip = await JSZip.loadAsync(fs.readFileSync(file));
    const table = 'xl/pivotTables/pivotTable1.xml';
    zip.file(table, (await zip.file(table)!.async('string')).replace('<pivotTableStyleInfo', '<filters count="0"/><pivotTableStyleInfo'));
    fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
    const before = await pivotParts(file);

    await recordDialogs(app, file);
    await page.getByRole('button', { name: /Deschide fișier/ }).click();
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    await expect(cell(4, 2)).toHaveText('40');
    await cell(1, 4).click();
    await page.getByTestId('pf-sheet-pivot-btn').click();
    await expect(page.getByText(/doar afișat/)).toBeVisible();
    await expect(page.getByTestId('pf-pivot-panel')).toHaveCount(0);

    await typeInCell(page, 1, 2, '11');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    expect(await pivotParts(file)).toEqual(before);
    expect(await boxesOf(app)).toEqual([]);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel G4: într-un registru nou, tabelul pivot pe o celulă aleasă se salvează ca pivot adevărat', async () => {
  const { app, page, tmpDir } = await launchApp();
  const target = path.join(tmpDir, 'nou-pivot.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    await typeInCell(page, 0, 0, 'Oraș');
    await typeInCell(page, 0, 1, 'Data');
    await typeInCell(page, 1, 0, 'Iași');
    await typeInCell(page, 1, 1, '45300');
    await typeInCell(page, 2, 0, 'Cluj');
    await typeInCell(page, 2, 1, '45700');

    await cell(0, 0).click({ button: 'right' });
    await page.getByTestId('pf-sheet-ctx-pivot').click();
    await page.getByTestId('pf-pivot-where-cell').check();
    await page.getByTestId('pf-pivot-destination').fill('A2');
    await page.getByTestId('pf-pivot-create').click();
    await expect(page.getByTestId('pf-pivot-error')).toContainText('acoperi');
    await page.getByTestId('pf-pivot-destination').fill('E1');
    await page.getByTestId('pf-pivot-create').click();
    await page.getByTestId('pf-pivot-add-0').selectOption('rows');
    await page.getByTestId('pf-pivot-add-0').selectOption('values');
    await expect(cell(1, 4)).toHaveText('Cluj');
    await expect(cell(3, 5)).toHaveText('2');

    await mockSaveDialog(app, [target]);
    await page.getByTestId('pf-sheet-save-btn').click();
    await expectSaved(page, target);
    const parts = await pivotParts(target);
    expect(parts['xl/pivotTables/pivotTable1.xml']).toContain('<location ref="E1:F4"');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Prezentări G3 — bulinele, zona graficului și grupurile din .pptx se văd și rămân la salvare', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-g3b-'));
  const ns =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const c = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
  const rel = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
  const rels = (...items: string[]) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  const E = 9525;
  const xfrm = (x: number, y: number, w: number, h: number) =>
    `<a:xfrm><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`;
  const sp = (id: number, place: string, body = '') =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${place}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${body ? '' : '<a:solidFill><a:srgbClr val="00AA00"/></a:solidFill>'}</p:spPr>${body}</p:sp>`;
  const bullets =
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr marL="342900" indent="-342900"><a:buClr><a:srgbClr val="7030A0"/></a:buClr><a:buChar char="•"/></a:pPr><a:r><a:rPr sz="2000"/><a:t>Punct mov</a:t></a:r></a:p></p:txBody>';
  const group =
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Pereche"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
    `${sp(10, xfrm(40, 320, 120, 80))}${sp(11, xfrm(200, 320, 120, 80))}</p:grpSp>`;
  const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="12" name="G"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${500 * E}" y="${60 * E}"/><a:ext cx="${420 * E}" cy="${300 * E}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart ${c} r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame>`;
  const chart =
    `<c:chartSpace ${c} ${ns}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
    '<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>' +
    '<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart>' +
    '<c:spPr><a:solidFill><a:srgbClr val="EEEEFF"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="333333"/></a:solidFill></a:ln></c:spPr></c:chartSpace>';
  const zip = new JSZip();
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', rels(rel('rId1', 'slide', 'slides/slide1.xml')));
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree>${sp(2, xfrm(40, 60, 400, 200), bullets)}${group}${frame}</p:spTree></p:cSld></p:sld>`);
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels(rel('rId2', 'chart', '../charts/chart1.xml')));
  zip.file('ppt/charts/chart1.xml', chart);
  const pptxPath = path.join(workDir, 'runda2.pptx');
  fs.writeFileSync(pptxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([pptxPath]);
  try {
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    const board = page.getByTestId('pf-slide-board');
    const item = board.locator('li[data-bu] > p').first();
    await expect(item).toHaveText('Punct mov');
    const bullet = await item.evaluate((p) => {
      const before = getComputedStyle(p, '::before');
      return { content: before.content, color: before.color };
    });
    expect(bullet.content).toContain('•');
    expect(bullet.color).toBe('rgb(112, 48, 160)');
    await expect(board.getByTestId('pf-slide-chart-border')).toBeVisible();
    await expect(page.getByTestId('pf-slides-import-warnings')).not.toContainText('grup');

    const mtime = fs.statSync(pptxPath).mtimeMs;
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.statSync(pptxPath).mtimeMs, { timeout: 15_000 }).not.toBe(mtime);
    const saved = await JSZip.loadAsync(fs.readFileSync(pptxPath));
    const slide = await saved.file('ppt/slides/slide1.xml')!.async('string');
    expect(slide).toContain('<p:grpSp>');
    expect(slide).toContain('name="Pereche"');
    expect(slide).toContain('<a:buChar char="•"/>');
    expect(slide).toContain('<a:srgbClr val="7030A0"/>');
    const chartName = Object.keys(saved.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!;
    expect(await saved.file(chartName)!.async('string')).toContain('EEEEFF');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('S2 Scriitor — pe un document lung textul tastat repede iese întreg, iar paginile și numărătoarea se așază', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-s2-'));
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  const body = Array.from({ length: 500 }, (_, i) => p(`Paragraful ${i} are câteva cuvinte obișnuite de umplutură.`)).join('');
  zip.file('word/document.xml', `<w:document ${ns}><w:body>${body}</w:body></w:document>`);
  const docxPath = path.join(workDir, 'lung.docx');
  fs.writeFileSync(docxPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const { app, page, tmpDir } = await launchApp([docxPath]);
  try {
    const editor = page.locator('.pf-doc-editor');
    const pages = page.locator('.pf-page-break-widget');
    await expect(editor.locator('p').first()).toContainText('Paragraful 0');
    await expect.poll(() => pages.count()).toBeGreaterThan(5);
    const before = await pages.count();
    const words = async () => Number((await page.getByText(/^\d+ cuvinte$/).innerText()).split(' ')[0]);
    await expect.poll(words).toBe(4000);

    await editor.locator('p').first().click();
    // Deschiderea nu e o modificare: Anulează nu golește documentul.
    await page.keyboard.press('Control+z');
    await expect(editor.locator('p')).toHaveCount(500);

    await page.keyboard.press('Home');
    const typed = Array.from({ length: 60 }, (_, i) => `rapid${i}`).join(' ') + ' ';
    await page.keyboard.type(typed);
    for (let i = 0; i < 90; i++) await page.keyboard.press('Enter');
    await expect(editor.locator('p').first()).toHaveText(/^rapid0 rapid1 /);
    await expect.poll(async () => (await editor.locator('p').allInnerTexts()).join(' ')).toContain(typed.trim());
    await expect.poll(() => pages.count()).toBeGreaterThan(before);
    await expect.poll(words).toBe(4060);

    // Paginile de după pauză sunt cele pe care le dă o măsurare completă, cerută de altă mărime a foii și înapoi.
    const layout = () => editor.evaluate((el) => [...el.querySelectorAll('.pf-page-break-widget')].map((w) => (w as HTMLElement).offsetTop));
    await page.waitForTimeout(600);
    const settled = await layout();
    await page.keyboard.press('x');
    await page.keyboard.press('Backspace');
    await page.waitForTimeout(600);
    expect(await layout()).toEqual(settled);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Tabel S1: pe 20.000 de rânduri fereastra pivot se deschide imediat, iar Page Down, Ctrl+Home și coloanele din afara ferestrei merg', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-s1-'));
  const csvPath = path.join(workDir, 'mare.csv');
  const lines = ['Zona,Luna,Suma'];
  for (let i = 1; i <= 20_000; i++) lines.push(`Z${i % 7},L${i % 12},${i}`);
  fs.writeFileSync(csvPath, lines.join('\n'));
  const { app, page, tmpDir } = await launchApp([csvPath]);
  try {
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    await expect(cell(1, 0)).toHaveText('Z1');
    await cell(1, 0).click();

    // Înainte, căutarea zonei de date dura aproape un minut.
    await page.getByTestId('pf-sheet-pivot-btn').click();
    await expect(page.getByTestId('pf-pivot-source')).toHaveValue(/!A1:C20001$/, { timeout: 15_000 });
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('pf-pivot-dialog')).toHaveCount(0);

    // O pagină în jos urmată imediat de Ctrl+Home rămâne sus.
    await cell(1, 0).click();
    await page.keyboard.press('PageDown');
    await expect(cell(1, 0)).toHaveCount(0);
    await page.keyboard.press('PageUp');
    await expect(cell(1, 0)).toBeVisible();
    await page.keyboard.press('PageDown');
    await page.keyboard.press('Control+Home');
    await page.waitForTimeout(500);
    await expect(cell(0, 0)).toBeInViewport();
    await expect(cell(0, 0)).toHaveAttribute('data-selected', 'true');

    // Modificare, Anulează și Refă: valorile revin exact.
    await cell(1, 2).click();
    await page.keyboard.type('777');
    await page.keyboard.press('Enter');
    await expect(cell(1, 2)).toHaveText('777');
    await page.keyboard.press('Control+z');
    await expect(cell(1, 2)).toHaveText('1');
    await page.keyboard.press('Control+y');
    await expect(cell(1, 2)).toHaveText('777');

    // Coloanele din afara ferestrei nu se desenează, dar apar la derulare, la locul lor.
    await expect(cell(1, 51)).toHaveCount(0);
    await page.getByTestId('pf-sheet-col-header-51').scrollIntoViewIfNeeded();
    await expect(cell(1, 51)).toBeInViewport();
    const [head, last] = [await page.getByTestId('pf-sheet-col-header-51').boundingBox(), await cell(1, 51).boundingBox()];
    expect(Math.round(last!.x)).toBe(Math.round(head!.x));
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

async function openHidden(): Promise<{ app: ElectronApplication; page: Page; tmpDir: string; file: string }> {
  const launched = await launchApp();
  const file = path.join(launched.tmpDir, 'ascunse.xlsx');
  fs.writeFileSync(file, await sheetHiddenXlsx());
  await recordDialogs(launched.app, file);
  await launched.page.getByRole('button', { name: /Deschide fișier/ }).click();
  await expect(launched.page.getByTestId('pf-sheet-cell-1-1')).toHaveText('10');
  return { ...launched, file };
}

test('Tabel H1: rândurile și coloanele ascunse nu ocupă loc, tastele sar peste ele, iar SUBTOTAL, suma și graficul le ocolesc', async ({}, testInfo) => {
  const { app, page, tmpDir } = await openHidden();
  try {
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const rowHead = (row: number) => page.getByTestId(`pf-sheet-row-header-${row}`);
    const colHead = (col: number) => page.getByTestId(`pf-sheet-col-header-${col}`);
    const address = page.getByTestId('pf-cell-address');
    const status = (text: string) => expect(page.getByText(text, { exact: true })).toBeVisible();

    await expect(page.getByTestId('pf-sheet-import-warnings')).toContainText('gruparea rândurilor');
    await expect(page.getByTestId('pf-sheet-import-warnings')).not.toContainText('ascun');
    for (const r of [3, 4, 5, 8]) await expect(rowHead(r)).toHaveCount(0);
    await expect(colHead(2)).toHaveCount(0);
    await expect(cell(1, 2)).toHaveCount(0);
    const [three, seven] = [await rowHead(2).boundingBox(), await rowHead(6).boundingBox()];
    expect(Math.round(seven!.y - three!.y)).toBe(26);
    const [b, d, cellD] = [await colHead(1).boundingBox(), await colHead(3).boundingBox(), await cell(12, 3).boundingBox()];
    expect(Math.round(b!.x + b!.width)).toBe(Math.round(d!.x));
    expect(Math.round(cellD!.x)).toBe(Math.round(d!.x));
    await expect(page.getByTestId('pf-hidden-rows-6')).toHaveAttribute('title', /Rândurile 4–6: ascunse\./);
    await expect(page.getByTestId('pf-hidden-cols-3')).toHaveAttribute('title', /Coloana C: ascunsă\./);
    // Celula unită D9:E10 începe pe un rând ascuns: se vede din rândul 10.
    await expect(cell(8, 3)).toHaveText('Unită');
    expect(Math.round((await cell(8, 3).boundingBox())!.y)).toBe(Math.round((await rowHead(9).boundingBox())!.y));

    await cell(2, 1).click();
    await page.keyboard.press('ArrowDown');
    await expect(address).toHaveText('B7');
    await page.keyboard.press('ArrowRight');
    await expect(address).toHaveText('D7');
    await page.keyboard.press('Shift+Tab');
    await expect(address).toHaveText('B7');
    await page.keyboard.press('ArrowUp');
    await expect(address).toHaveText('B3');
    await page.keyboard.type('20');
    await page.keyboard.press('Enter');
    await expect(address).toHaveText('B7');
    await page.keyboard.press('Control+ArrowUp');
    await page.keyboard.press('Control+ArrowDown');
    await expect(address).toHaveText('B13');

    // Suma din bara de stare: B3, B7 și B8, fără rândurile 4–6.
    await cell(2, 1).click();
    await cell(7, 1).click({ modifiers: ['Shift'] });
    await status('Selectate: 3 celule · Sumă: 150');

    await expect(cell(12, 1)).toHaveText('660');
    await expect(cell(12, 3)).toHaveText('460');
    await expect(cell(12, 4)).toHaveText('460');
    const chart = page.getByTestId('pf-sheet-chart');
    await expect(chart).toContainText('L3');
    await expect(chart).not.toContainText('L4');
    const shrunk = (await chart.boundingBox())!.height;
    await page.screenshot({ path: testInfo.outputPath('ascunse-luminos.png') });
    await page.getByTitle('Schimbă tema').click();
    await cell(2, 1).hover();
    await page.screenshot({ path: testInfo.outputPath('ascunse-intunecat.png') });
    await page.getByTitle('Schimbă tema').click();

    // Dublu-clic pe linia dublă le afișează; Anulează și Refă merg.
    await page.getByTestId('pf-hidden-rows-6').dblclick();
    await expect(cell(4, 1)).toHaveText('40');
    await expect(cell(12, 1)).toHaveText('660');
    await expect(cell(12, 3)).toHaveText('580');
    await expect(cell(12, 4)).toHaveText('580');
    await expect(chart).toContainText('L4');
    expect((await chart.boundingBox())!.height).toBeCloseTo(shrunk + 3 * 28, 0);
    await page.keyboard.press('Control+z');
    await expect(cell(4, 1)).toHaveCount(0);
    await expect(cell(12, 3)).toHaveText('460');
    await page.keyboard.press('Control+y');
    await expect(cell(4, 1)).toHaveText('40');

    // Meniul din antet, pe rândul 1 și pe coloana A, și drumul înapoi.
    await rowHead(0).click({ button: 'right' });
    await page.getByRole('button', { name: /^Ascunde rândul/ }).click();
    await expect(rowHead(0)).toHaveCount(0);
    await page.keyboard.press('Control+Home');
    await expect(address).toHaveText('A2');
    await expect(page.getByTestId('pf-hidden-rows-1')).toBeVisible();
    await rowHead(1).click({ button: 'right' });
    await page.getByRole('button', { name: /^Afișează rândurile ascunse/ }).click();
    await expect(rowHead(0)).toBeVisible();
    await cell(1, 0).click();
    await page.keyboard.press('Control+0');
    await expect(colHead(0)).toHaveCount(0);
    await page.getByTestId('pf-sheet-select-all').click();
    await page.keyboard.press('Control+Shift+0');
    await expect(colHead(0)).toBeVisible();
    await expect(colHead(2)).toBeVisible();
    await page.keyboard.press('Control+Shift+9');
    await expect(rowHead(8)).toBeVisible();
    await expect(page.getByTestId(/^pf-hidden-(rows|cols)-/)).toHaveCount(0);

    // Nu se poate ascunde tot.
    await page.keyboard.press('Control+9');
    await expect(page.getByTestId('pf-sheet-structure-notice')).toHaveText('Cel puțin un rând trebuie să rămână vizibil.');
    await expect(rowHead(0)).toBeVisible();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel H1: sortarea, inserarea, copierea și filtrul țin cont de rândurile ascunse', async () => {
  const { app, page, tmpDir } = await openHidden();
  try {
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const rowHead = (row: number) => page.getByTestId(`pf-sheet-row-header-${row}`);
    const tab = (name: string) => page.getByRole('button', { name, exact: true }).click();

    // Un rând inserat deasupra împinge ascunsele cu unul mai jos.
    await rowHead(1).click({ button: 'right' });
    await page.getByTestId('pf-sheet-insert-row-above').click();
    await expect(rowHead(3)).toBeVisible();
    for (const r of [4, 5, 6, 9]) await expect(rowHead(r)).toHaveCount(0);
    await page.keyboard.press('Control+z');
    await expect(rowHead(3)).toHaveCount(0);

    // Sortate descrescător, rândurile ascunse 4–6 și 9 rămân pe locul lor.
    await cell(1, 1).click();
    await cell(11, 1).click({ modifiers: ['Shift'] });
    await page.getByTitle(/^Sortează descrescător/).click();
    await expect(cell(1, 1)).toHaveText('110');
    await expect(cell(2, 1)).toHaveText('100');
    await expect(cell(6, 1)).toHaveText('90');
    await expect(cell(11, 1)).toHaveText('10');
    await page.getByTestId('pf-hidden-rows-6').dblclick();
    for (const [r, v] of [[3, '30'], [4, '40'], [5, '50']] as const) await expect(cell(r, 1)).toHaveText(v);

    // Foaia filtrată în fișier: copierea și ștergerea ating doar ce se vede.
    await tab('Filtrat');
    await expect(rowHead(2)).toHaveCount(0);
    await expect(page.getByTestId('pf-hidden-rows-3')).toHaveAttribute('title', /de filtru/);
    await cell(1, 1).click();
    await cell(7, 1).click({ modifiers: ['Shift'] });
    await page.keyboard.press('Control+c');
    await cell(1, 5).click();
    await page.keyboard.press('Control+v');
    await expect(cell(1, 5)).toHaveText('2');
    await expect(cell(3, 5)).toHaveText('6');
    await cell(1, 1).click();
    await cell(7, 1).click({ modifiers: ['Shift'] });
    await page.keyboard.press('Delete');
    await expect(cell(1, 1)).toHaveText('');
    await expect(cell(10, 1)).toHaveText('0');
    await page.getByTestId('pf-sheet-select-all').click();
    await page.keyboard.press('Control+Shift+9');
    await expect(cell(2, 1)).toHaveText('3');
    // Filtrul rămâne în fișier, dar acum nu mai ascunde nimic: 3 + 5 + 7 + 9.
    await expect(cell(10, 1)).toHaveText('24');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel H1: în fișier se schimbă doar ce e ascuns, iar un .xlsx neatins rămâne la fel', async () => {
  const { app, page, tmpDir, file } = await openHidden();
  try {
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const parts = async () => {
      const zip = await JSZip.loadAsync(fs.readFileSync(file));
      const out: Record<string, string> = {};
      for (const name of Object.keys(zip.files)) if (!zip.files[name].dir) out[name] = await zip.file(name)!.async('string');
      return out;
    };
    const sheet = 'xl/worksheets/sheet1.xml';
    const before = await parts();

    // O celulă scrisă: atributele rândurilor și coloanelor rămân literă cu literă.
    await typeInCell(page, 1, 3, 'nou');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    const edited = await parts();
    const tags = (xml: string) => xml.match(/<(?:row|col)\b[^>]*>/g);
    expect(tags(edited[sheet])).toEqual(tags(before[sheet]));
    expect(edited['xl/worksheets/sheet2.xml']).toBe(before['xl/worksheets/sheet2.xml']);

    await page.getByTestId('pf-hidden-rows-6').dblclick();
    await page.getByTestId('pf-hidden-cols-3').dblclick();
    await page.getByTestId('pf-sheet-row-header-1').click();
    await page.keyboard.press('Control+9');
    await page.keyboard.press('Control+s');
    await expectSaved(page, file);
    const saved = (await parts())[sheet];
    expect(saved).toMatch(/<row r="2"[^>]* hidden="1"/);
    expect(saved).toMatch(/<row r="4" ht="21" customHeight="1" outlineLevel="1"[^>]*>/);
    expect(saved).toMatch(/<row r="9" ht="21" hidden="1" customHeight="1" outlineLevel="1"[^>]*>/);
    expect(saved).toMatch(/<col min="3" max="3" width="20.7109375" customWidth="1"\/>/);
    expect(saved).not.toMatch(/<col[^>]*hidden/);
    // SUBTOTAL(109) ajunge în fișier cu valoarea de acum: 660 − 10 − 80.
    expect(saved).toMatch(/SUBTOTAL\(109,B2:B12\)<\/f><v>570<\/v>/);
    expect(await boxesOf(app)).toEqual([]);

    // Export CSV: și rândurile ascunse.
    const csv = path.join(tmpDir, 'tot.csv');
    await mockSaveDialog(app, [csv]);
    await page.getByTestId('pf-sheet-export-csv-btn').click();
    await page.getByTestId('pf-csv-confirm-ok').click();
    await expect.poll(() => fs.existsSync(csv)).toBe(true);
    await expect.poll(() => fs.readFileSync(csv, 'utf8')).toContain('L9');
    expect(fs.readFileSync(csv, 'utf8')).toContain('L2');
    await expect(cell(1, 0)).toHaveCount(0);
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel H1: într-un registru nou, ascunsele merg cu filtrul propriu, cu pivotul, cu copia de recuperare și în fișier', async () => {
  test.setTimeout(90_000);
  const sharedDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-ascunse-'));
  const userDataDir = path.join(sharedDir, 'user-data');
  const target = path.join(sharedDir, 'nou-ascunse.xlsx');
  const launch = async () => {
    const app = await electron.launch({ args: ['.', `--user-data-dir=${userDataDir}`], cwd: PROJECT_ROOT });
    const page = await app.firstWindow();
    await page.waitForLoadState('domcontentloaded');
    return { app, page };
  };
  const crash = async (app: ElectronApplication) => {
    await app
      .evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows()) w.destroy();
      })
      .catch(() => {});
    await app.close();
  };
  const copies = () => {
    const dir = path.join(userDataDir, 'autosave');
    if (!fs.existsSync(dir)) return '';
    return fs.readdirSync(dir).filter((f) => f.endsWith('.json')).map((f) => fs.readFileSync(path.join(dir, f), 'utf8')).join('\n');
  };

  try {
    const first = await launch();
    try {
      const { page } = first;
      const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
      const rowHead = (row: number) => page.getByTestId(`pf-sheet-row-header-${row}`);
      await page.getByRole('button', { name: /Tabel/ }).click();
      const rows = [['Oraș', 'Bani'], ['Iași', '10'], ['Cluj', '20'], ['Iași', '30'], ['Cluj', '40'], ['Iași', '50']];
      for (const [r, row] of rows.entries()) for (const [c, value] of row.entries()) await typeInCell(page, r, c, value);
      await typeInCell(page, 0, 3, '=SUBTOTAL(9,B2:B6)');
      await typeInCell(page, 0, 4, '=SUBTOTAL(109,B2:B6)');

      await cell(3, 1).click();
      await page.keyboard.press('Control+9');
      await expect(rowHead(3)).toHaveCount(0);
      await expect(cell(0, 3)).toHaveText('150');
      await expect(cell(0, 4)).toHaveText('120');

      // Filtrul propriu ascunde în plus; scos, rândul ascuns de mână rămâne ascuns.
      await cell(1, 0).click();
      await page.getByTestId('pf-sheet-filter-btn').click();
      await page.getByTestId('pf-sheet-filter-input').fill('Iași');
      await page.getByTestId('pf-sheet-filter-apply-btn').click();
      await expect(rowHead(2)).toHaveCount(0);
      await expect(rowHead(3)).toHaveCount(0);
      await expect(rowHead(5)).toBeVisible();
      await page.getByTestId('pf-sheet-filter-clear-btn').click();
      await expect(rowHead(2)).toBeVisible();
      await expect(rowHead(3)).toHaveCount(0);

      // Pivotul ia și rândul ascuns, ca în Excel: Iași 10 + 30 + 50.
      await cell(0, 0).click({ button: 'right' });
      await page.getByTestId('pf-sheet-ctx-pivot').click();
      await page.getByTestId('pf-pivot-source').fill('A1:B6');
      await page.getByTestId('pf-pivot-where-cell').check();
      await page.getByTestId('pf-pivot-destination').fill('G1');
      await page.getByTestId('pf-pivot-create').click();
      await page.getByTestId('pf-pivot-add-0').selectOption('rows');
      await page.getByTestId('pf-pivot-add-1').selectOption('values');
      await expect(cell(2, 7)).toHaveText('90');
      await expect.poll(copies, { timeout: 30_000 }).toContain('hiddenRows\\":[[3,3]]');
    } finally {
      await crash(first.app);
    }

    const second = await launch();
    try {
      const { app, page } = second;
      await page.getByTestId('pf-recovered-docs').getByRole('button', { name: 'Restaurează' }).first().click();
      await expect(page.getByTestId('pf-sheet-cell-2-1')).toHaveText('20');
      await expect(page.getByTestId('pf-sheet-row-header-3')).toHaveCount(0);
      await expect(page.getByTestId('pf-sheet-cell-0-4')).toHaveText('120');
      await mockSaveDialog(app, [target]);
      await page.getByTestId('pf-sheet-save-btn').click();
      await expectSaved(page, target);
      const zip = await JSZip.loadAsync(fs.readFileSync(target));
      const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
      expect(xml.match(/<row\b[^>]*hidden="1"[^>]*>/g)).toHaveLength(1);
      expect(xml).toMatch(/<row r="4"[^>]*hidden="1"/);
    } finally {
      await crash(second.app);
    }
  } finally {
    fs.rmSync(sharedDir, { recursive: true, force: true });
  }
});

test('Tabel: alinierea sus, la mijloc și jos se vede în rândul înalt și rămâne după salvare', async () => {
  const { app, page, tmpDir } = await launchApp();
  const out = path.join(tmpDir, 'aliniere.xlsx');
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    const cell = (r: number, c: number) => page.getByTestId(`pf-sheet-cell-${r}-${c}`);
    const button = (v: string) => page.getByTestId(`pf-sheet-valign-${v}`);
    for (const [c, v] of ['a', 'b', 'c', 'd'].entries()) await typeInCell(page, 1, c, v);
    const grip = (await page.getByTestId('pf-row-resize-1').boundingBox())!;
    await page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2);
    await page.mouse.down();
    await page.mouse.move(grip.x + grip.width / 2, grip.y + 80, { steps: 5 });
    await page.mouse.up();

    /** Unde stă textul în celulă: distanța până sus și până jos. */
    const gaps = (c: number) =>
      cell(1, c).evaluate((el) => {
        const range = document.createRange();
        // Doar textul, fără pătrățelul de umplere al celulei active.
        range.selectNodeContents(document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!);
        const text = range.getBoundingClientRect();
        const box = el.getBoundingClientRect();
        return { top: text.top - box.top, bottom: box.bottom - text.bottom };
      });
    const checkAll = async () => {
      const [top, middle, bottom] = [await gaps(0), await gaps(1), await gaps(2)];
      expect(top.top).toBeLessThan(8);
      expect(top.bottom).toBeGreaterThan(50);
      expect(Math.abs(middle.top - middle.bottom)).toBeLessThan(4);
      expect(bottom.bottom).toBeLessThan(8);
      expect(bottom.top).toBeGreaterThan(50);
    };

    for (const [c, v] of ['top', 'center', 'bottom'].entries()) {
      await cell(1, c).click();
      await button(v).click();
      await expect(button(v)).toHaveAttribute('aria-pressed', 'true');
    }
    await checkAll();

    // Pe o selecție de mai multe celule, cu Anulează.
    await cell(1, 2).click();
    await cell(1, 3).click({ modifiers: ['Shift'] });
    await button('top').click();
    await expect.poll(async () => (await gaps(3)).top).toBeLessThan(8);
    expect((await gaps(2)).top).toBeLessThan(8);
    await page.getByTestId('pf-sheet-undo-btn').click();
    await expect.poll(async () => (await gaps(2)).bottom).toBeLessThan(8);
    await checkAll();

    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target });
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [target] });
    }, out);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(out)).toBe(true);
    await expectSaved(page, out);
    const zip = await JSZip.loadAsync(fs.readFileSync(out));
    const styles = await zip.file('xl/styles.xml')!.async('string');
    for (const v of ['top', 'center', 'bottom']) expect(styles).toContain(`vertical="${v}"`);

    // Redeschis și schimbat în fișierul existent.
    await reopenSheet(page);
    await cell(1, 0).click();
    await expect(button('top')).toHaveAttribute('aria-pressed', 'true');
    await checkAll();
    await button('bottom').click();
    await expect.poll(async () => (await gaps(0)).bottom).toBeLessThan(8);
    await page.keyboard.press('Control+s');
    await expectSaved(page, out);
    if (process.env.PF_KEEP) {
      fs.copyFileSync(out, `${process.env.PF_KEEP}.xlsx`);
      await page.screenshot({ path: `${process.env.PF_KEEP}.png` });
    }
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Fereastră mică: meniul de clic dreapta din Tabel rămâne întreg pe ecran', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await app.evaluate(({ BrowserWindow }) => {
      const win = BrowserWindow.getAllWindows()[0];
      win.setBounds({ ...win.getBounds(), width: 1024, height: 728 });
    });
    await expect.poll(() => page.evaluate(() => window.innerWidth)).toBeLessThanOrEqual(1024);
    await page.getByRole('button', { name: /Tabel/ }).click();
    const menu = page.getByTestId('pf-sheet-context-menu');
    for (const target of ['pf-sheet-cell-12-0', 'pf-sheet-cell-12-5', 'pf-sheet-row-header-12']) {
      await page.getByTestId(target).click({ button: 'right' });
      await expect(menu).toBeVisible();
      const inside = await menu.evaluate((el) => {
        const box = el.getBoundingClientRect();
        return box.top >= 0 && box.left >= 0 && box.bottom <= innerHeight && box.right <= innerWidth;
      });
      expect(inside, target).toBe(true);
      await page.keyboard.press('Escape');
      await expect(menu).toHaveCount(0);
    }
  } finally {
    await closeApp(app, tmpDir);
  }
});

/** Un calculator lent: cadrele și treburile amânate ale paginii vin cu `ms` mai târziu. */
async function slowDown(page: Page, ms: number): Promise<void> {
  await page.evaluate((delay) => {
    const raf = window.requestAnimationFrame.bind(window);
    window.requestAnimationFrame = (cb) => raf(() => setTimeout(() => cb(performance.now()), delay));
    const post = MessagePort.prototype.postMessage;
    MessagePort.prototype.postMessage = function (this: MessagePort, ...args: unknown[]) {
      setTimeout(() => Reflect.apply(post, this, args), delay);
    } as typeof post;
  }, ms);
}

test('Calculator lent: Enter în bara de formule nu golește celula abia selectată', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    const formula = page.getByTestId('pf-formula-input');
    await page.getByTestId('pf-sheet-cell-6-0').click();
    await formula.fill('păstrat');
    await formula.press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-6-0')).toHaveText('păstrat');
    await slowDown(page, 150);
    await page.getByTestId('pf-sheet-cell-6-0').click();
    await formula.press('Enter');
    await page.waitForTimeout(400);
    await expect(page.getByTestId('pf-sheet-cell-6-0')).toHaveText('păstrat');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Calculator lent: literele tastate imediat după un buton din bara Scriitorului nu se pierd', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-focus-'));
  const mdPath = path.join(workDir, 'lista.md');
  fs.writeFileSync(mdPath, 'început\n', 'utf8');
  const { app, page, tmpDir } = await launchApp([mdPath]);
  try {
    const editor = page.locator('.ProseMirror');
    await expect(editor).toContainText('început');
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Enter');
    await slowDown(page, 150);
    await page.locator('button[title="Listă cu marcatori"]').click();
    await page.keyboard.type('Primul item');
    await expect(editor.locator('li')).toHaveText('Primul item');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Calculator lent: schimbarea filei și „Anulează” nu iau cursorul din textul Scriitorului', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-focus-tab-'));
  const mdPath = path.join(workDir, 'lista.md');
  fs.writeFileSync(mdPath, 'început\n', 'utf8');
  const { app, page, tmpDir } = await launchApp([mdPath]);
  try {
    const editor = page.locator('.ProseMirror');
    await expect(editor).toContainText('început');
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Enter');
    await slowDown(page, 150);
    await page.getByRole('button', { name: 'Inserare', exact: true }).click();
    await page.getByRole('button', { name: 'Acasă', exact: true }).click();
    await page.locator('button[title="Listă cu marcatori"]').click();
    await page.keyboard.type('Primul item');
    await expect(editor.locator('li')).toHaveText('Primul item');

    await page.locator('button[title="Aldin (Ctrl+B)"]').click();
    await page.locator('button[title="Anulează (Ctrl+Z)"]').click();
    await expect(editor).toBeFocused({ timeout: 1 });
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Salvarea reușește și când lista de fișiere recente nu se poate scrie', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-recente-'));
  const mdPath = path.join(workDir, 'note.md');
  fs.writeFileSync(mdPath, 'text\n', 'utf8');
  const { app, page, tmpDir } = await launchApp([mdPath]);
  try {
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false });
    });
    const editor = page.locator('.ProseMirror');
    await expect(editor).toContainText('text');
    // Un folder cu numele fișierului de setări: orice scriere peste el dă greș.
    const store = path.join(tmpDir, 'user-data', 'patrufoi-store.json');
    await expect.poll(() => fs.existsSync(store)).toBe(true);
    fs.rmSync(store, { force: true });
    fs.mkdirSync(store);
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.type(' salvat');
    await page.keyboard.press('Control+s');
    await expect(page.locator('footer')).toContainText(/Salvat la \d{2}:\d{2}/);
    expect(fs.readFileSync(mdPath, 'utf8')).toContain('text salvat');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Scriitor .txt: se deschide ca text simplu și se salvează octet cu octet, fără formatare', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-txt-'));
  const txtPath = path.join(workDir, 'note.txt');
  const docxPath = path.join(workDir, 'note.docx');
  const original = '<b>Listă</b> șțăîâ\r\n\r\n  două  spații\tși tab\r\nultimul\r\n';
  fs.writeFileSync(txtPath, original, 'utf8');
  const { app, page, tmpDir } = await launchApp([txtPath]);
  try {

    await app.evaluate(({ dialog }) => {
      const g = globalThis as unknown as { pfAsked: number };
      g.pfAsked = 0;
      dialog.showMessageBox = (async () => {
        g.pfAsked += 1;
        return { response: 2, checkboxChecked: false };
      }) as typeof dialog.showMessageBox;
    });
    const editor = page.locator('.ProseMirror');
    await expect(editor).toContainText('<b>Listă</b> șțăîâ');
    await expect(editor.locator('p')).toHaveCount(5);
    await expect(page.getByTestId('pf-plain-text-hint')).toBeVisible();
    await expect(page.locator('button[title="Aldin (Ctrl+B)"]')).toHaveCount(0);
    await expect(page.getByRole('button', { name: 'Inserare', exact: true })).toHaveCount(0);

    // Ce ar deveni listă, titlu sau text aldin într-un document Word rămâne text.
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Control+b');
    await page.keyboard.type('- unu');
    await page.keyboard.press('Enter');
    await page.keyboard.type('# doi');
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.press('Tab');
    await page.keyboard.type('1. trei');
    await page.keyboard.press('Control+Enter');
    await expect(editor.locator('ul, ol, h1, strong, br:not(.ProseMirror-trailingBreak)')).toHaveCount(0);
    await page.keyboard.press('Control+s');
    await expect(page.locator('footer')).toContainText(/Salvat la \d{2}:\d{2}/);
    const edited = `${original}- unu\r\n# doi\r\n\t1. trei`;
    expect(fs.readFileSync(txtPath, 'utf8')).toBe(edited);

    // Lipirea aduce doar textul, iar anularea merge înapoi.
    await app.evaluate(({ clipboard }) => clipboard.write({ text: 'x\r\ny', html: '<h1>x</h1><p><b>y</b></p>' }));
    await page.keyboard.press('Control+v');
    await expect(editor.locator('p')).toHaveCount(8);
    await expect(editor.locator('h1, strong')).toHaveCount(0);
    await page.keyboard.press('Control+z');
    await expect(editor.locator('p')).toHaveCount(7);

    // Copierea nu dublează rândurile.
    await page.keyboard.press('Control+a');
    await page.keyboard.press('Control+c');
    await expect
      .poll(async () => (await app.evaluate(({ clipboard }) => clipboard.readText())).replace(/\r\n/g, '\n'))
      .toBe(edited.replace(/\r\n/g, '\n'));

    // „Salvează ca” Word: formatarea devine disponibilă, iar .txt-ul rămâne cum era.
    await mockSaveDialog(app, [docxPath]);
    await page.keyboard.press('Control+Shift+s');
    await expect(page.locator('button[title="Aldin (Ctrl+B)"]')).toBeVisible();
    expect(fs.existsSync(docxPath)).toBe(true);
    expect(fs.readFileSync(txtPath, 'utf8')).toBe(edited);
    const asked = await app.evaluate(() => (globalThis as unknown as { pfAsked: number }).pfAsked);
    expect(asked).toBe(0);
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Scriitor .txt: „Deschide” trece de la Word la text și înapoi, iar copia de recuperare păstrează spațiile', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-txt-open-'));
  const txtPath = path.join(workDir, 'coloane.txt');
  const mdPath = path.join(workDir, 'lista.md');
  fs.writeFileSync(txtPath, 'a    b\n  c\n', 'utf8');
  fs.writeFileSync(mdPath, '# Titlu\n\n- **unu**\n', 'utf8');
  const { app, page, tmpDir } = await launchApp([mdPath]);
  const openNext = (file: string) =>
    app.evaluate(({ dialog }, next) => {
      dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [next] })) as typeof dialog.showOpenDialog;
    }, file);
  try {
    const editor = page.locator('.ProseMirror');
    await expect(editor.locator('h1')).toHaveText('Titlu');
    await openNext(txtPath);
    await page.keyboard.press('Control+o');
    await expect(editor.locator('p')).toHaveCount(3);
    await expect(page.getByTestId('pf-plain-text-hint')).toBeVisible();
    await editor.click();
    await page.keyboard.press('Control+End');
    await page.keyboard.type('  d');

    const autosaves = path.join(tmpDir, 'user-data');
    await expect
      .poll(
        () =>
          fs
            .readdirSync(autosaves, { recursive: true, encoding: 'utf8' })
            .filter((f) => /autosave/i.test(f) && f.endsWith('.json'))
            .some((f) => fs.readFileSync(path.join(autosaves, f), 'utf8').includes('a    b')),
        { timeout: 45_000 },
      )
      .toBe(true);
    await page.keyboard.press('Control+s');
    await expect(page.locator('footer')).toContainText(/Salvat la \d{2}:\d{2}/);
    expect(fs.readFileSync(txtPath, 'utf8')).toBe('a    b\n  c\n  d');

    await openNext(mdPath);
    await page.keyboard.press('Control+o');
    await expect(editor.locator('h1')).toHaveText('Titlu');
    await expect(editor.locator('li strong')).toHaveText('unu');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Tabel: listă derulantă manuală și din interval, blocare valori și păstrare în .xlsx', async () => {
  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-sheet-dv-'));
  const xlsxPath = path.join(workDir, 'liste.xlsx');
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // Populăm F1:F2 pentru o listă din interval.
    await page.getByTestId('pf-sheet-cell-0-5').click();
    await page.keyboard.type('Roșu');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Verde');
    await page.keyboard.press('Enter');

    // Aplicăm listă manuală strictă pe A1.
    await page.getByTestId('pf-sheet-cell-0-0').click();
    await page.getByTestId('pf-sheet-validation-btn').click();
    await expect(page.getByTestId('pf-validation-modal')).toBeVisible();
    await page.getByTestId('pf-validation-list-input').fill('Da, Nu, În curs');
    await page.getByTestId('pf-validation-apply-btn').click();
    await expect(page.getByTestId('pf-validation-modal')).toBeHidden();

    // Deschidem dropdown-ul din celula A1 și alegem „În curs”.
    await expect(page.getByTestId('pf-cell-dropdown-btn')).toBeVisible();
    await page.getByTestId('pf-cell-dropdown-btn').click();
    await expect(page.getByTestId('pf-cell-dropdown-menu')).toBeVisible();
    await page.getByTestId('pf-cell-dropdown-option-2').click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toContainText('În curs');

    // Încercăm o valoare care nu e în listă -> trebuie respinsă.
    await page.getByTestId('pf-formula-input').fill('Altceva');
    await page.getByTestId('pf-formula-input').press('Enter');
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toContainText('În curs');

    // Aplicăm listă din interval ($F$1:$F$2) pe B1.
    await page.getByTestId('pf-sheet-cell-0-1').click();
    await page.getByTestId('pf-sheet-validation-btn').click();
    await page.getByTestId('pf-validation-kind-range').click();
    await page.getByTestId('pf-validation-range-input').fill('F1:F2');
    await page.getByTestId('pf-validation-apply-btn').click();
    await page.getByTestId('pf-cell-dropdown-btn').click();
    await page.getByTestId('pf-cell-dropdown-option-1').click();
    await expect(page.getByTestId('pf-sheet-cell-0-1')).toContainText('Verde');

    // Salvăm în .xlsx și redeschidem ca să verificăm persistența.
    await mockSaveDialog(app, [xlsxPath]);
    await page.keyboard.press('Control+s');
    await expect.poll(() => fs.existsSync(xlsxPath), { timeout: 15_000 }).toBe(true);

    const reopened = await launchApp([xlsxPath]);
    try {
      await expect(reopened.page.getByTestId('pf-sheets-workspace')).toBeVisible();
      await reopened.page.getByTestId('pf-sheet-cell-0-0').click();
      await expect(reopened.page.getByTestId('pf-cell-dropdown-btn')).toBeVisible();
      await reopened.page.getByTestId('pf-cell-dropdown-btn').click();
      await expect(reopened.page.getByTestId('pf-cell-dropdown-menu')).toContainText('În curs');

      await reopened.page.getByTestId('pf-sheet-cell-0-1').click();
      await expect(reopened.page.getByTestId('pf-cell-dropdown-btn')).toBeVisible();
      await reopened.page.getByTestId('pf-cell-dropdown-btn').click();
      await expect(reopened.page.getByTestId('pf-cell-dropdown-menu')).toContainText('Roșu');
    } finally {
      await closeApp(reopened.app, reopened.tmpDir);
    }
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});

test('Tabel: editarea și lipirea (inline și bara de formule) nu se pierd la clic pe altă celulă', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    await expect(page.getByTestId('pf-sheets-workspace')).toBeVisible();

    // 1. Editare inline (dublu-clic) + tastare + clic în altă celulă.
    await page.getByTestId('pf-sheet-cell-0-0').dblclick();
    await expect(page.getByTestId('pf-cell-inline-input')).toBeVisible();
    await page.keyboard.type('Scris inline');
    await page.getByTestId('pf-sheet-cell-0-1').click();
    await expect(page.getByTestId('pf-sheet-cell-0-0')).toHaveText('Scris inline');

    // 2. Editare inline (tastare directă fără dublu-clic) + clic în altă celulă.
    await page.getByTestId('pf-sheet-cell-1-0').click();
    await page.keyboard.type('Direct in celula');
    await page.getByTestId('pf-sheet-cell-1-1').click();
    await expect(page.getByTestId('pf-sheet-cell-1-0')).toHaveText('Direct in celula');

    // 3. Editare inline + copy-paste (Ctrl+V) + clic în altă celulă.
    await app.evaluate(({ clipboard }) => clipboard.writeText('Text lipit inline'));
    await page.getByTestId('pf-sheet-cell-2-0').dblclick();
    await expect(page.getByTestId('pf-cell-inline-input')).toBeVisible();
    await page.keyboard.press('Control+v');
    await page.getByTestId('pf-sheet-cell-2-1').click();
    await expect(page.getByTestId('pf-sheet-cell-2-0')).toHaveText('Text lipit inline');

    // 4. Text lipit cu Ctrl+V pe celulă, apoi editat inline (dublu-clic) + clic în altă celulă.
    await app.evaluate(({ clipboard }) => clipboard.writeText('Initial lipit'));
    await page.getByTestId('pf-sheet-cell-3-0').click();
    await page.keyboard.press('Control+v');
    await expect(page.getByTestId('pf-sheet-cell-3-0')).toHaveText('Initial lipit');
    await page.getByTestId('pf-sheet-cell-3-0').dblclick();
    await expect(page.getByTestId('pf-cell-inline-input')).toBeVisible();
    await page.keyboard.type(' + editat');
    await page.getByTestId('pf-sheet-cell-3-1').click();
    await expect(page.getByTestId('pf-sheet-cell-3-0')).toHaveText('Initial lipit + editat');

    // 5. Bara de formule + tastare + clic în altă celulă (A5 -> B5).
    await page.getByTestId('pf-sheet-cell-4-0').click();
    await page.getByTestId('pf-formula-input').click();
    await page.keyboard.type('Din bara de formule');
    await page.getByTestId('pf-sheet-cell-4-1').click();
    await expect(page.getByTestId('pf-sheet-cell-4-0')).toHaveText('Din bara de formule');
    await expect(page.getByTestId('pf-sheet-cell-4-1')).toHaveText('');

    // 6. Bara de formule + copy-paste (Ctrl+V) + clic în altă celulă (A6 -> B6).
    await app.evaluate(({ clipboard }) => clipboard.writeText('Lipit in bara de formule'));
    await page.getByTestId('pf-sheet-cell-5-0').click();
    await page.getByTestId('pf-formula-input').click();
    await page.keyboard.press('Control+v');
    await page.getByTestId('pf-sheet-cell-5-1').click();
    await expect(page.getByTestId('pf-sheet-cell-5-0')).toHaveText('Lipit in bara de formule');
    await expect(page.getByTestId('pf-sheet-cell-5-1')).toHaveText('');

    // 7. Text lipit cu Ctrl+V pe celulă, apoi editat în bara de formule + clic în altă celulă (A7 -> B7).
    await app.evaluate(({ clipboard }) => clipboard.writeText('Baza lipita'));
    await page.getByTestId('pf-sheet-cell-6-0').click();
    await page.keyboard.press('Control+v');
    await expect(page.getByTestId('pf-sheet-cell-6-0')).toHaveText('Baza lipita');
    await page.getByTestId('pf-formula-input').click();
    await page.keyboard.press('End');
    await page.keyboard.type(' modificat');
    await page.getByTestId('pf-sheet-cell-6-1').click();
    await expect(page.getByTestId('pf-sheet-cell-6-0')).toHaveText('Baza lipita modificat');
    await expect(page.getByTestId('pf-sheet-cell-6-1')).toHaveText('');

    // 8. Bara de formule + clic pe antet de coloană.
    await page.getByTestId('pf-sheet-cell-7-0').click();
    await page.getByTestId('pf-formula-input').click();
    await page.keyboard.type('Inainte de antet');
    await page.getByTestId('pf-sheet-col-header-2').click();
    await expect(page.getByTestId('pf-sheet-cell-7-0')).toHaveText('Inainte de antet');

    // 9. Bara de formule + clic pe altă foaie (tab nou).
    await page.getByTestId('pf-add-sheet-btn').click();
    await page.locator('button', { hasText: 'Foaia 1' }).click();
    await page.getByTestId('pf-sheet-cell-8-0').click();
    await page.getByTestId('pf-formula-input').click();
    await page.keyboard.type('Inainte de schimbare foaie');
    await page.locator('button', { hasText: 'Foaia 2' }).click();
    await page.locator('button', { hasText: 'Foaia 1' }).click();
    await expect(page.getByTestId('pf-sheet-cell-8-0')).toHaveText('Inainte de schimbare foaie');

    // 10. Un singur Ctrl+Z după editare inline + clic pe altă celulă anulează exact acea editare (nu de două ori).
    await page.getByTestId('pf-sheet-cell-9-0').dblclick();
    await page.keyboard.type('Pentru undo');
    await page.getByTestId('pf-sheet-cell-9-1').click();
    await expect(page.getByTestId('pf-sheet-cell-9-0')).toHaveText('Pentru undo');
    await page.keyboard.press('Control+z');
    await expect(page.getByTestId('pf-sheet-cell-9-0')).toHaveText('');
    await expect(page.getByTestId('pf-sheet-cell-8-0')).toHaveText('Inainte de schimbare foaie');
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel: ce scrii într-o celulă ascunsă se păstrează, și cu un singur caracter', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    await page.getByRole('button', { name: /Tabel/ }).click();
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const bar = page.getByTestId('pf-formula-input');

    for (const [text, leave] of [
      ['5', 'Enter'],
      ['6', 'clic'],
      ['78', 'Enter'],
    ] as const) {
      // Rândul se ascunde, dar selecția rămâne pe A1: se scrie în bara de formule.
      await cell(0, 0).click();
      await page.keyboard.press('Control+9');
      await expect(cell(0, 0)).toHaveCount(0);
      await page.keyboard.type(text);
      await expect(bar).toHaveValue(text);
      if (leave === 'Enter') await page.keyboard.press('Enter');
      else await cell(3, 3).click();
      await page.getByTestId('pf-sheet-select-all').click();
      await page.keyboard.press('Control+Shift+9');
      await expect(cell(0, 0)).toHaveText(text);
    }
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel: clic dreapta pe un cuvânt greșit, în celula editată și în bara de formule, oferă corectarea', async () => {
  const { app, page, tmpDir } = await launchApp();
  try {
    // Meniul nativ nu se afișează; îl reținem ca să-i citim și să-i apăsăm opțiunile.
    await app.evaluate(({ Menu }) => {
      Menu.prototype.popup = function () {
        (globalThis as unknown as { pfMenu: unknown }).pfMenu = this;
      };
    });
    await page.getByRole('button', { name: /Tabel/ }).click();
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const sheetMenu = page.getByTestId('pf-sheet-context-menu');

    const correct = async (input: ReturnType<typeof cell>) => {
      // Dicționarul verifică textul cu o mică întârziere: clicul se repetă până apar sugestiile.
      await expect(async () => {
        await input.click({ button: 'right', position: { x: 20, y: 12 } });
        await expect(sheetMenu).toHaveCount(0);
        const picked = await app.evaluate(() => {
          type Item = { label: string; click: () => void };
          const menu = (globalThis as unknown as { pfMenu?: { items: Item[] } }).pfMenu;
          const item = menu?.items.find((i) => i.label === 'școala');
          item?.click();
          return Boolean(item);
        });
        expect(picked).toBe(true);
      }).toPass({ timeout: 15_000 });
      await expect(input).toHaveValue(/^școala/);
    };

    await cell(0, 0).dblclick();
    await page.keyboard.type('scoala ');
    await correct(page.getByTestId('pf-cell-inline-input'));
    await cell(3, 3).click();
    await expect(cell(0, 0)).toHaveText(/^școala\s*$/);

    await app.evaluate(() => {
      (globalThis as unknown as { pfMenu: unknown }).pfMenu = undefined;
    });
    await cell(1, 0).click();
    await page.getByTestId('pf-formula-input').click();
    await page.keyboard.type('scoala ');
    await correct(page.getByTestId('pf-formula-input'));
    await cell(3, 3).click();
    await expect(cell(1, 0)).toHaveText(/^școala\s*$/);

    // Pe o celulă care nu e în editare rămâne meniul Tabelului.
    await cell(0, 0).click({ button: 'right' });
    await expect(sheetMenu).toBeVisible();
  } finally {
    await closeApp(app, tmpDir);
  }
});

test('Tabel: listele derulante făcute în Excel arată opțiunile, explică refuzul și își păstrează mesajele la salvare', async () => {
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pkg = 'http://schemas.openxmlformats.org/package/2006';
  const kind = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  const text = (ref: string, value: string) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
  const first =
    '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" error="Doar Da sau Nu" prompt="Alege din listă" sqref="A1:A5"><formula1>"Da,Nu"</formula1></dataValidation>';
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${kind}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${kind}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${kind}.worksheet+xml"/></Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Date" sheetId="1" r:id="rId1"/><sheet name="2026" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Orase">'2026'!$A$1:$A$2</definedName></definedNames></workbook>`);
  zip.file('xl/worksheets/sheet2.xml', `<worksheet xmlns="${main}"><sheetData><row r="1">${text('A1', 'Cluj')}</row><row r="2">${text('A2', 'Iași')}</row></sheetData></worksheet>`);
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${main}"><sheetData><row r="1">${text('A1', 'Da')}</row></sheetData><dataValidations count="4">${first}<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="B1:B5"><formula1>Orase</formula1></dataValidation><dataValidation type="list" allowBlank="1" sqref="D1:D5"><formula1>"Roșu,Verde"</formula1></dataValidation><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="E1:E5"><formula1>INDIRECT($H$1)</formula1></dataValidation></dataValidations><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>'2026'!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>C1:C5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>`);

  const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-liste-excel-'));
  const file = path.join(workDir, 'liste.xlsx');
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }));
  const { app, page, tmpDir } = await launchApp([file]);
  try {
    const cell = (row: number, col: number) => page.getByTestId(`pf-sheet-cell-${row}-${col}`);
    const notice = page.getByTestId('pf-sheet-structure-notice');
    const menu = page.getByTestId('pf-cell-dropdown-menu');
    await expect(cell(0, 0)).toHaveText('Da');

    // Numele definit și lista de pe altă foaie arată aceleași orașe.
    for (const col of [1, 2]) {
      await cell(0, col).click();
      await page.getByTestId('pf-cell-dropdown-btn').click();
      await expect(menu).toContainText('Cluj');
      await page.getByTestId('pf-cell-dropdown-option-1').click();
      await expect(cell(0, col)).toContainText('Iași');
    }

    // O valoare din afara listei e refuzată, iar mesajul rămâne pe ecran: cu Enter, cu clic și din bară.
    for (const how of ['Enter', 'clic', 'bară']) {
      await cell(1, 0).click();
      await expect(notice).toHaveCount(0);
      if (how === 'bară') await page.getByTestId('pf-formula-input').click();
      await page.keyboard.type('Poate');
      if (how === 'clic') await cell(6, 6).click();
      else await page.keyboard.press('Enter');
      await expect(notice).toContainText('Valoarea nu este în listă');
      await expect(cell(1, 0)).toHaveText('');
      await cell(7, 7).click();
      await expect(notice).toHaveCount(0);
    }

    // Alerta oprită în Excel și lista pe care nu o putem citi nu blochează.
    for (const col of [3, 4]) {
      await cell(0, col).click();
      await page.keyboard.type('Altceva');
      await page.keyboard.press('Enter');
      await expect(cell(0, col)).toHaveText('Altceva');
    }
    await cell(0, 4).click();
    await page.getByTestId('pf-cell-dropdown-btn').click();
    await expect(menu).toContainText('Poți scrie orice valoare');
    await page.keyboard.press('Escape');

    // O listă nouă lasă listele din Excel cum erau.
    await cell(0, 9).click();
    await page.getByTestId('pf-sheet-validation-btn').click();
    await page.getByTestId('pf-validation-list-input').fill('Mic, Mare');
    await page.getByTestId('pf-validation-apply-btn').click();
    await page.keyboard.press('Control+s');
    const sheet = async () =>
      (await JSZip.loadAsync(fs.readFileSync(file))).file('xl/worksheets/sheet1.xml')!.async('string');
    await expect.poll(async () => (await sheet().catch(() => '')).includes('"Mic,Mare"'), { timeout: 15_000 }).toBe(true);
    const saved = await sheet();
    expect(saved).toContain(first);
    expect(saved).toContain('<xm:sqref>C1:C5</xm:sqref>');
    expect(saved).toContain('<dataValidation type="list" allowBlank="1" sqref="D1:D5">');
  } finally {
    await closeApp(app, tmpDir);
    fs.rmSync(workDir, { recursive: true, force: true });
  }
});
