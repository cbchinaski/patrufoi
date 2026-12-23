/**
 * Rezultatul verificării rapide a unui fișier PDF (fără parsare).
 *
 * - 'ok'        : fișierul are antetul `%PDF-` și marcajul de sfârșit `%%EOF`;
 * - 'not-pdf'   : șirul ASCII `%PDF-` nu apare în primii 1024 de octeți
 *                 (sau fișierul este gol);
 * - 'truncated' : există antet, dar `%%EOF` nu apare în ultimii 2048 de octeți
 *                 (sau în tot fișierul, dacă acesta este mai mic).
 */
export type PdfSniffResult = 'ok' | 'not-pdf' | 'truncated';

const PDF_HEADER = '%PDF-';
const PDF_EOF = '%%EOF';
const HEADER_SCAN_BYTES = 1024;
const EOF_SCAN_BYTES = 2048;

/**
 * Verificare rapidă, pe octeți, că datele reprezentează un PDF „complet”.
 *
 * Nu aruncă excepții și nu decodează textul: lucrează exclusiv pe octeți,
 * printr-o vedere peste bufferul subiacent, respectând `byteOffset` și
 * `byteLength` (deci acceptă și sub-secvențe obținute cu `subarray`).
 */
export function sniffPdf(data: Uint8Array): PdfSniffResult {
  const length = data.byteLength;

  if (length === 0) {
    return 'not-pdf';
  }

  // Vedere (fără copiere) peste memoria deja încărcată a apelantului.
  const view = Buffer.from(data.buffer, data.byteOffset, length);

  const headerWindow = view.subarray(0, Math.min(HEADER_SCAN_BYTES, length));
  if (headerWindow.indexOf(PDF_HEADER, 0, 'latin1') === -1) {
    return 'not-pdf';
  }

  const tailStart = Math.max(0, length - EOF_SCAN_BYTES);
  const tailWindow = view.subarray(tailStart, length);
  if (tailWindow.indexOf(PDF_EOF, 0, 'latin1') === -1) {
    return 'truncated';
  }

  return 'ok';
}
