import { app } from 'electron';
import { execFile } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { BrokenFormulaRef, PdfInfo, PdfOpResult, SheetWorkbook } from '../shared/types';

function resolveCoreBinary(): string {
  const exe = process.platform === 'win32' ? 'patrufoi-core.exe' : 'patrufoi-core';
  const archDir = process.arch === 'ia32' ? 'ia32' : 'x64';
  const candidates = [
    path.join(process.resourcesPath, 'native', exe),
    path.join(app.getAppPath(), 'native', 'patrufoi-core', 'dist', archDir, exe),
    path.join(app.getAppPath(), 'native', 'patrufoi-core', 'target', 'release', exe),
    path.join(__dirname, '..', 'native', 'patrufoi-core', 'dist', archDir, exe),
    path.join(__dirname, '..', 'native', 'patrufoi-core', 'target', 'release', exe),
  ];
  for (const c of candidates) {
    if (fs.existsSync(c)) return c;
  }
  throw new Error(`Componenta de procesare PDF (${exe}) nu a fost găsită.`);
}

function runCore<T>(args: string[]): Promise<T> {
  const bin = resolveCoreBinary();
  return new Promise((resolve, reject) => {
    execFile(
      bin,
      args,
      { windowsHide: true, maxBuffer: 64 * 1024 * 1024, timeout: 120_000 },
      (error, stdout, stderr) => {
        if (error) {
          try {
            const parsed = JSON.parse(stderr.trim()) as { error?: string };
            reject(new Error(parsed.error || error.message));
          } catch {
            reject(new Error(stderr.trim() || error.message));
          }
          return;
        }
        try {
          resolve(JSON.parse(stdout.trim()) as T);
        } catch (parseErr) {
          reject(
            new Error(
              `Răspuns invalid de la patrufoi-core: ${parseErr instanceof Error ? parseErr.message : String(parseErr)}`,
            ),
          );
        }
      },
    );
  });
}

/**
 * Desenul PNG al unui EMF sau WMF (și .emz/.wmz), prin componenta nativă. `null` când nu se poate:
 * în locul imaginii rămâne chenarul.
 */
export async function rustRenderMetafile(data: Buffer, maxWidth = 2048): Promise<Buffer | null> {
  const dir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'patrufoi-meta-'));
  try {
    const input = path.join(dir, 'in.bin');
    const output = path.join(dir, 'out.png');
    await fs.promises.writeFile(input, data);
    await new Promise<void>((resolve, reject) => {
      execFile(resolveCoreBinary(), ['image', 'metafile', input, output, String(maxWidth)], { windowsHide: true, timeout: 20_000 }, (error) =>
        error ? reject(error) : resolve(),
      );
    });
    return await fs.promises.readFile(output);
  } catch {
    return null;
  } finally {
    await fs.promises.rm(dir, { recursive: true, force: true }).catch(() => {});
  }
}

export function rustPdfInfo(filePath: string): Promise<PdfInfo> {
  return runCore<PdfInfo>(['pdf', 'info', filePath]);
}

export function rustPdfRotate(
  inputPath: string,
  outputPath: string,
  pages: number | number[] | 'all',
  degrees: number,
): Promise<PdfOpResult> {
  const pageArg =
    pages === 'all' ? 'all' : Array.isArray(pages) ? pages.join(',') : String(pages);
  return runCore<PdfOpResult>(['pdf', 'rotate', inputPath, outputPath, pageArg, String(degrees)]);
}

export function rustPdfReorder(
  inputPath: string,
  outputPath: string,
  pageOrder: number[],
): Promise<PdfOpResult> {
  return runCore<PdfOpResult>(['pdf', 'reorder', inputPath, outputPath, pageOrder.join(',')]);
}

export function rustPdfInsertBlank(
  inputPath: string,
  outputPath: string,
  afterPage: number | 'end',
): Promise<PdfOpResult> {
  return runCore<PdfOpResult>(['pdf', 'insert-blank', inputPath, outputPath, String(afterPage)]);
}

export function rustPdfMerge(outputPath: string, inputPaths: string[]): Promise<PdfOpResult> {
  return runCore<PdfOpResult>(['pdf', 'merge', outputPath, ...inputPaths]);
}

export function rustPdfSetMeta(
  inputPath: string,
  title: string,
  producer = 'PatruFoi',
): Promise<PdfOpResult> {
  return runCore<PdfOpResult>(['pdf', 'set-meta', inputPath, title, producer]);
}

export function rustPdfExportMarkdown(
  inputPath: string,
  outputPath: string,
): Promise<{ output_path: string; page_count: number; chars_written: number }> {
  return runCore(['pdf', 'export-markdown', inputPath, outputPath]);
}

export function rustPdfExtractText(
  inputPath: string,
): Promise<{ page_count: number; pages: { page: number; text: string }[] }> {
  return runCore(['pdf', 'extract-text', inputPath]);
}

export async function rustPdfFromImages(
  outputPath: string,
  pageMode: 'a4' | 'auto',
  imagePaths: string[],
): Promise<PdfOpResult> {
  const tmpDir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'patrufoi-imgs-'));
  const jsonPath = path.join(tmpDir, 'images.json');
  try {
    await fs.promises.writeFile(jsonPath, JSON.stringify(imagePaths), 'utf8');
    return await runCore<PdfOpResult>(['pdf', 'from-images', outputPath, pageMode, '--json', jsonPath]);
  } finally {
    await fs.promises.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
}

export function rustXlsxRead(inputPath: string): Promise<SheetWorkbook> {
  return runCore<SheetWorkbook>(['xlsx', 'read', inputPath]);
}

interface BrokenFormulas {
  brokenFormulas?: BrokenFormulaRef[];
  brokenFormulaCount?: number;
}

export type XlsxPatchResult =
  | ({ status: 'patched'; output_path: string; sheet_count: number; cell_count: number } & BrokenFormulas)
  | { status: 'needs-rewrite'; reasons: string[] };

/** Scrie la `outputPath` originalul cu diferențele din model; la `needs-rewrite` nu scrie nimic. */
export async function rustXlsxPatch(
  originalPath: string,
  workbook: SheetWorkbook,
  outputPath: string,
): Promise<XlsxPatchResult> {
  const tmpDir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'patrufoi-xlsx-'));
  const jsonPath = path.join(tmpDir, 'workbook.json');
  try {
    await fs.promises.writeFile(jsonPath, JSON.stringify(workbook), 'utf8');
    const result = await runCore<XlsxPatchResult>(['xlsx', 'patch', originalPath, jsonPath, outputPath]);
    if (result.status !== 'patched' && result.status !== 'needs-rewrite') {
      throw new Error('Răspuns invalid de la patrufoi-core la salvare.');
    }
    return result;
  } finally {
    await fs.promises.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
}

export async function rustXlsxWrite(
  workbook: SheetWorkbook,
  outputPath: string,
): Promise<{ ok: boolean; output_path: string; sheet_count: number; cell_count: number } & BrokenFormulas> {
  const tmpDir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'patrufoi-xlsx-'));
  const jsonPath = path.join(tmpDir, 'workbook.json');
  try {
    await fs.promises.writeFile(jsonPath, JSON.stringify(workbook), 'utf8');
    return await runCore(['xlsx', 'write', jsonPath, outputPath]);
  } finally {
    await fs.promises.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
}

/** Scoate și scrie tabele pivot într-un .xlsx; `outputPath` poate fi chiar fișierul de intrare. */
export async function rustXlsxPivot(
  inputPath: string,
  job: { add: unknown[]; remove: string[] },
  outputPath: string,
): Promise<void> {
  const tmpDir = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'patrufoi-xlsx-'));
  const jsonPath = path.join(tmpDir, 'pivot.json');
  try {
    await fs.promises.writeFile(jsonPath, JSON.stringify(job), 'utf8');
    await runCore(['xlsx', 'pivot', inputPath, jsonPath, outputPath]);
  } finally {
    await fs.promises.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
}
