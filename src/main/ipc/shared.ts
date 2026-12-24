import { app } from 'electron';
import fs from 'node:fs/promises';
import path from 'node:path';
import type { DocxOpenResult, SheetWorkbook } from '../../shared/types';
import {
  resolveDialogDefaultPath,
  type DialogFolderCategory,
} from '../../shared/dialog-paths';
import { detectKindFromPath } from '../../shared/modules-registry';
import { decodeCsvBuffer, parseCsvToWorkbook } from '../csv-io';
import { importDocxToHtml } from '../docx-io';
import { keptDocxWarning, keptWarning, listFileLosses, lossWarning } from '../ooxml-losses';
import { importMarkdownToHtml, isMarkdownPath } from '../md-io';
import { importTextToHtml } from '../txt-io';
import { isPlainTextPath } from '../../shared/plain-text';
import { sniffPdf } from '../pdf-sniff';
import { unreadableLosses, unreadableWarnings } from '../../shared/sheet-transport';
import { importPptxToDeck } from '../pptx-io';
import { rustRenderMetafile } from '../rust-core';
import { rustPdfInfo, rustXlsxRead } from '../rust-core';
import { createOriginal } from '../sheet-originals';
import { getLastFolder, noteRecentFile } from '../store';

export async function buildDialogDefaultPath(
  suggestedName?: string,
  category: DialogFolderCategory = 'documents',
): Promise<string> {
  const lastFolder = await getLastFolder(category);
  let fallbackFolder: string;
  if (category === 'images') {
    try {
      fallbackFolder = app.getPath('pictures');
    } catch {
      fallbackFolder = app.getPath('documents');
    }
  } else {
    fallbackFolder = app.getPath('documents');
  }
  return resolveDialogDefaultPath({
    suggestedName,
    lastFolder,
    fallbackFolder,
  });
}

/** Fără original, salvarea reface fișierul: foile necitite se anunță și ca pierdere. */
function rewriteWarnings(workbook: SheetWorkbook, losses: string[]): string[] {
  return [
    ...unreadableWarnings(workbook.sheets),
    ...lossWarning([...losses, ...unreadableLosses(workbook.sheets)]),
  ];
}

/**
 * Un .xlsx se citește din copia lui din profil, din care va porni și salvarea. Dacă copia nu se poate
 * face sau citi, fișierul se deschide direct, cu salvarea care îl reface.
 */
async function openXlsx(filePath: string): Promise<DocxOpenResult> {
  const result = { kind: 'sheets' as const, filePath, fileName: path.basename(filePath) };
  try {
    const original = await createOriginal(filePath);
    const workbook = await rustXlsxRead(original.path);
    return {
      ...result,
      // Motorul pune ca titlu numele fișierului citit, adică al copiei.
      workbook: { ...workbook, title: path.basename(filePath, path.extname(filePath)) },
      originalId: original.originalId,
      targetHash: original.sha256,
      warnings: [
        ...unreadableWarnings(workbook.sheets),
        ...keptWarning(await listFileLosses(original.path)),
      ],
    };
  } catch {
    const workbook = await rustXlsxRead(filePath);
    return { ...result, workbook, warnings: rewriteWarnings(workbook, await listFileLosses(filePath)) };
  }
}

/** La fel ca tabelul: un .docx se citește din copia din care va porni și salvarea. */
async function openDocx(filePath: string): Promise<DocxOpenResult> {
  const result = { kind: 'docs' as const, filePath, fileName: path.basename(filePath) };
  try {
    const original = await createOriginal(filePath);
    const { html, warnings, pageSettings } = await importDocxToHtml(original.path, original.originalId.slice(0, 8), rustRenderMetafile);
    return {
      ...result,
      html,
      pageSettings,
      originalId: original.originalId,
      targetHash: original.sha256,
      warnings: [...warnings, ...keptDocxWarning(await listFileLosses(original.path))],
    };
  } catch {
    const { html, warnings, pageSettings } = await importDocxToHtml(filePath, undefined, rustRenderMetafile);
    return { ...result, html, pageSettings, warnings: [...warnings, ...lossWarning(await listFileLosses(filePath))] };
  }
}

const LEGACY_FORMAT_MESSAGES: Record<string, string> = {
  '.doc':
    'Formatul .doc (Word 97–2003) nu e suportat. Cere profesorului varianta .docx sau PDF.',
  '.xls':
    'Formatul .xls (Excel 97–2003) nu e suportat. Cere profesorului varianta .xlsx sau PDF.',
  '.ppt':
    'Formatul .ppt (PowerPoint 97–2003) nu e suportat. Cere profesorului varianta .pptx sau PDF.',
};

export async function openFileAtPath(filePath: string): Promise<DocxOpenResult> {
  try {
    const resolved = path.resolve(filePath);
    const ext = path.extname(resolved).toLowerCase();
    if (ext in LEGACY_FORMAT_MESSAGES) {
      return {
        filePath: resolved,
        fileName: path.basename(resolved),
        error: LEGACY_FORMAT_MESSAGES[ext],
      };
    }
    const kind = detectKindFromPath(resolved);
    if (kind === 'pdf') {
      const buf = await fs.readFile(resolved);
      const sniff = sniffPdf(buf);
      if (sniff !== 'ok') {
        return {
          filePath: resolved,
          fileName: path.basename(resolved),
          error:
            sniff === 'not-pdf'
              ? 'Fișierul nu este un PDF, deși numele se termină în .pdf. Poate a fost redenumit greșit.'
              : 'PDF-ul pare descărcat sau copiat doar pe jumătate. Descarcă-l sau copiază-l din nou.',
        };
      }
      const info = await rustPdfInfo(resolved).catch(() => undefined);
      noteRecentFile(resolved, 'pdf');
      return {
        kind: 'pdf',
        filePath: resolved,
        fileName: path.basename(resolved),
        pdfData: new Uint8Array(buf),
        pdfInfo: info,
      };
    }
    if (kind === 'slides') {
      const { deck, warnings } = await importPptxToDeck(resolved, { renderMetafile: rustRenderMetafile });
      noteRecentFile(resolved, 'slides');
      return {
        kind: 'slides',
        filePath: resolved,
        fileName: path.basename(resolved),
        deck,
        warnings: [...warnings, ...lossWarning(await listFileLosses(resolved))],
      };
    }
    if (kind === 'sheets' && ext === '.xlsx') {
      const opened = await openXlsx(resolved);
      noteRecentFile(resolved, 'sheets');
      return opened;
    }
    if (kind === 'sheets') {
      const workbook =
        ext === '.csv'
          ? parseCsvToWorkbook(
              decodeCsvBuffer(await fs.readFile(resolved)),
              path.basename(resolved, ext) || 'Tabel',
            )
          : await rustXlsxRead(resolved);
      noteRecentFile(resolved, 'sheets');
      return {
        kind: 'sheets',
        filePath: resolved,
        fileName: path.basename(resolved),
        workbook,
        warnings: rewriteWarnings(workbook, await listFileLosses(resolved)),
      };
    }
    if (kind !== 'docs') {
      return {
        kind,
        filePath: resolved,
        fileName: path.basename(resolved),
        error: `Fișierele ${path.extname(resolved)} vor fi acceptate într-o versiune următoare.`,
      };
    }
    if (isMarkdownPath(resolved)) {
      const { html, warnings, markdownFrontmatter } = await importMarkdownToHtml(resolved);
      noteRecentFile(resolved, 'docs');
      return {
        kind: 'docs',
        filePath: resolved,
        fileName: path.basename(resolved),
        html,
        markdownFrontmatter,
        warnings,
      };
    }
    if (isPlainTextPath(resolved)) {
      const html = await importTextToHtml(resolved);
      noteRecentFile(resolved, 'docs');
      return { kind: 'docs', filePath: resolved, fileName: path.basename(resolved), html };
    }
    const opened = await openDocx(resolved);
    noteRecentFile(resolved, 'docs');
    return opened;
  } catch (err) {
    return {
      error: formatOpenError(err),
    };
  }
}

export function formatOpenError(err: unknown): string {
  const code = (err as NodeJS.ErrnoException | null)?.code;
  if (code === 'ENOENT') {
    return 'Fișierul nu mai există în acel loc: a fost mutat, redenumit sau șters.';
  }
  if (code === 'EBUSY' || code === 'EPERM' || code === 'EACCES') {
    return 'Fișierul e deschis în alt program sau nu ai voie să-l citești. Închide-l acolo și încearcă din nou.';
  }
  const message = err instanceof Error ? err.message : '';
  if (/zip|central directory|end of data|EOCD/i.test(message)) {
    return 'Fișierul pare deteriorat sau nu este de tipul arătat de nume (.docx, .xlsx, .pptx). Cere-l din nou de la cine ți l-a trimis.';
  }
  return message || 'Nu s-a putut deschide fișierul.';
}

export function formatSaveError(err: unknown, fallback = 'Eroare la salvare.'): string {
  const code = (err as NodeJS.ErrnoException | null)?.code;
  const message = err instanceof Error ? err.message : '';
  // patrufoi-core trimite doar text; 5 = acces refuzat, 32/33 = fișier ținut deschis de alt program.
  const lockedInCore = /\(os error (5|32|33)\)/.test(message);
  if (code === 'EBUSY' || code === 'EPERM' || code === 'EACCES' || lockedInCore) {
    return 'Fișierul e deschis în alt program (de exemplu Word). Închide-l acolo sau folosește «Salvează ca».';
  }
  return message || fallback;
}
