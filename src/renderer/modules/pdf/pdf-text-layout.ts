/**
 * PDF → Scriitor layout reconstruction (100% local, deterministic, no AI).
 *
 * A PDF has no real "table" structure: only text fragments placed at x/y positions.
 * This module rebuilds lines from positioned fragments, detects blocks of consecutive
 * lines that share aligned columns (separated by clear horizontal gaps) and turns them
 * into HTML tables; everything else becomes paragraphs, with big-font lines as headings.
 */

import { fixCedillaDiacritics } from '@shared/diacritics';

export interface PdfTextItem {
  str: string;
  /** Left x in PDF user space (points). */
  x: number;
  /** Baseline y in PDF user space (points, grows upwards). */
  y: number;
  /** Advance width (points). */
  w: number;
  /** Font height (points). */
  h: number;
}

interface Segment {
  text: string;
  x1: number;
  x2: number;
  h: number;
}

interface Line {
  y: number;
  h: number;
  segs: Segment[];
}

type Block =
  | { kind: 'para'; lines: Line[] }
  | { kind: 'table'; lines: Line[] };

function median(values: number[]): number {
  if (values.length === 0) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function joinText(a: string, b: string): string {
  if (!a) return b;
  if (!b) return a;
  if (/\s$/.test(a) || /^\s/.test(b)) return a + b;
  return `${a} ${b}`;
}

/** Group fragments into visual lines (same baseline), then into segments split by big gaps. */
function buildLines(items: PdfTextItem[]): Line[] {
  const clean = items
    .filter((it) => it.str.trim().length > 0 && Number.isFinite(it.x) && Number.isFinite(it.y))
    .map((it) => ({ ...it, h: it.h > 0 ? it.h : 8 }))
    .sort((a, b) => b.y - a.y || a.x - b.x);

  const rawLines: { y: number; items: PdfTextItem[] }[] = [];
  for (const it of clean) {
    const last = rawLines[rawLines.length - 1];
    const tol = Math.max(2, it.h * 0.4);
    if (last && Math.abs(last.y - it.y) <= tol) {
      last.items.push(it);
    } else {
      rawLines.push({ y: it.y, items: [it] });
    }
  }

  return rawLines.map((raw) => {
    const sorted = raw.items.sort((a, b) => a.x - b.x);
    const lineH = Math.max(...sorted.map((it) => it.h));
    const gapThreshold = Math.max(6, median(sorted.map((it) => it.h)));
    const segs: Segment[] = [];
    for (const it of sorted) {
      const last = segs[segs.length - 1];
      const x2 = it.x + Math.max(0, it.w);
      if (last && it.x - last.x2 < gapThreshold) {
        const gap = it.x - last.x2;
        last.text = gap > it.h * 0.1 ? joinText(last.text, it.str) : last.text + it.str;
        last.x2 = Math.max(last.x2, x2);
        last.h = Math.max(last.h, it.h);
      } else {
        segs.push({ text: it.str, x1: it.x, x2, h: it.h });
      }
    }
    for (const s of segs) s.text = s.text.replace(/\s+/g, ' ').trim();
    return { y: raw.y, h: lineH, segs: segs.filter((s) => s.text.length > 0) };
  }).filter((l) => l.segs.length > 0);
}

/** Split lines into paragraph blocks and table blocks (≥ 2 multi-column lines close together). */
function buildBlocks(lines: Line[], bodyH: number): Block[] {
  const maxRowGap = Math.max(18, bodyH * 2.6);
  const isTabular = (l: Line) => l.segs.length >= 2;
  const blocks: Block[] = [];
  let i = 0;
  while (i < lines.length) {
    if (!isTabular(lines[i])) {
      const last = blocks[blocks.length - 1];
      if (last && last.kind === 'para') last.lines.push(lines[i]);
      else blocks.push({ kind: 'para', lines: [lines[i]] });
      i++;
      continue;
    }
    // Grow a candidate table: allow up to 5 non-tabular lines between tabular ones
    // (section titles, method notes, wrapped cells).
    let end = i;
    let j = i + 1;
    let pendingNonTab = 0;
    while (j < lines.length && lines[j - 1].y - lines[j].y <= maxRowGap) {
      if (isTabular(lines[j])) {
        end = j;
        pendingNonTab = 0;
      } else {
        pendingNonTab++;
        if (pendingNonTab > 5) break;
      }
      j++;
    }
    const tabularCount = lines.slice(i, end + 1).filter(isTabular).length;
    if (tabularCount >= 2) {
      // Keep trailing lines that clearly still belong to the table: wrapped cell text
      // (tighter than the usual row pitch) or text sitting inside a non-first column.
      const core = lines.slice(i, end + 1);
      const cols = detectColumns(core);
      const pitch = median(
        core.slice(1).map((l, k) => core[k].y - l.y),
      );
      while (end + 1 < lines.length) {
        const next = lines[end + 1];
        const gap = lines[end].y - next.y;
        if (gap > maxRowGap) break;
        const tight = pitch > 0 && gap < pitch * 0.8;
        const insideLaterColumn =
          next.segs.length === 1 &&
          cols.length >= 2 &&
          (() => {
            const idx = columnIndexFor(next.segs[0], cols);
            const c = cols[idx];
            return idx > 0 && next.segs[0].x1 >= c.x1 - 4 && next.segs[0].x2 <= c.x2 + 4;
          })();
        if (!tight && !insideLaterColumn) break;
        end++;
      }
    }
    const slice = lines.slice(i, end + 1);
    if (tabularCount >= 2) {
      blocks.push({ kind: 'table', lines: slice });
    } else {
      const last = blocks[blocks.length - 1];
      if (last && last.kind === 'para') last.lines.push(...slice);
      else blocks.push({ kind: 'para', lines: slice });
    }
    i = end + 1;
  }
  return blocks;
}

/** Column ranges = union of segment extents of multi-column lines; gaps between them separate columns. */
function detectColumns(lines: Line[]): { x1: number; x2: number }[] {
  const tabular = lines.filter((l) => l.segs.length >= 2);
  const minX = Math.min(...tabular.flatMap((l) => l.segs.map((s) => s.x1)));
  const maxX = Math.max(...tabular.flatMap((l) => l.segs.map((s) => s.x2)));
  const width = Math.max(1, maxX - minX);
  const intervals = tabular
    .flatMap((l) => l.segs)
    .filter((s) => s.x2 - s.x1 < width * 0.6)
    .map((s) => ({ x1: s.x1, x2: s.x2 }))
    .sort((a, b) => a.x1 - b.x1);
  const cols: { x1: number; x2: number }[] = [];
  for (const iv of intervals) {
    const last = cols[cols.length - 1];
    if (last && iv.x1 <= last.x2 + 2) last.x2 = Math.max(last.x2, iv.x2);
    else cols.push({ ...iv });
  }
  return cols;
}

function columnIndexFor(seg: Segment, cols: { x1: number; x2: number }[]): number {
  let best = 0;
  let bestScore = -Infinity;
  const center = (seg.x1 + seg.x2) / 2;
  cols.forEach((c, idx) => {
    const overlap = Math.min(seg.x2, c.x2) - Math.max(seg.x1, c.x1);
    const score = overlap > 0 ? overlap : -Math.min(Math.abs(center - c.x1), Math.abs(center - c.x2));
    if (score > bestScore) {
      bestScore = score;
      best = idx;
    }
  });
  return best;
}

interface TableRow {
  cells: string[];
  span?: string;
}

function renderTable(lines: Line[]): string {
  const cols = detectColumns(lines);
  if (cols.length < 2) return renderParagraphs(lines, 0);
  const n = cols.length;
  const gaps: number[] = [];
  for (let k = 1; k < lines.length; k++) gaps.push(lines[k - 1].y - lines[k].y);
  const pitch = median(gaps);

  const rows: TableRow[] = [];
  let prevY = Number.POSITIVE_INFINITY;
  for (const line of lines) {
    const isContinuation = rows.length > 0 && pitch > 0 && prevY - line.y < pitch * 0.8;
    prevY = line.y;
    const last = rows[rows.length - 1];
    if (isContinuation && last) {
      if (last.span !== undefined) {
        last.span = joinText(last.span, line.segs.map((s) => s.text).join(' '));
      } else {
        for (const seg of line.segs) {
          const idx = columnIndexFor(seg, cols);
          last.cells[idx] = joinText(last.cells[idx], seg.text);
        }
      }
      continue;
    }
    if (line.segs.length === 1) {
      const seg = line.segs[0];
      const idx = columnIndexFor(seg, cols);
      const fitsOneColumn = seg.x2 <= cols[idx].x2 + 4 && seg.x1 >= cols[idx].x1 - 4;
      if (!fitsOneColumn || idx === 0) {
        rows.push({ cells: [], span: seg.text });
        continue;
      }
    }
    const cells = new Array<string>(n).fill('');
    for (const seg of line.segs) {
      const idx = columnIndexFor(seg, cols);
      cells[idx] = joinText(cells[idx], seg.text);
    }
    rows.push({ cells });
  }

  const body = rows
    .map((row) => {
      if (row.span !== undefined) {
        return `<tr><td colspan="${n}"><p>${escapeHtml(row.span)}</p></td></tr>`;
      }
      return `<tr>${row.cells.map((c) => `<td><p>${escapeHtml(c)}</p></td>`).join('')}</tr>`;
    })
    .join('');
  return `<table><tbody>${body}</tbody></table>`;
}

function renderParagraphs(lines: Line[], bodyH: number): string {
  const parts: string[] = [];
  let current = '';
  let prev: Line | null = null;
  const flush = () => {
    if (current.trim()) parts.push(`<p>${escapeHtml(current.trim())}</p>`);
    current = '';
  };
  for (const line of lines) {
    const text = line.segs.map((s) => s.text).join(' ');
    const isHeading = bodyH > 0 && line.h >= bodyH * 1.35 && text.length <= 120;
    if (isHeading) {
      flush();
      parts.push(`<h3>${escapeHtml(text)}</h3>`);
      prev = null;
      continue;
    }
    const newPara =
      !prev ||
      prev.y - line.y > Math.max(prev.h, line.h) * 1.8 ||
      Math.abs(prev.segs[0].x1 - line.segs[0].x1) > Math.max(12, line.h * 2);
    if (newPara) flush();
    current = joinText(current, text);
    prev = line;
  }
  flush();
  return parts.join('');
}

/** Converts the positioned text of one PDF page into Scriitor HTML (paragraphs, headings, tables). */
export function pageItemsToHtml(items: PdfTextItem[]): string {
  const fixed = items.map((it) => ({ ...it, str: fixCedillaDiacritics(it.str) }));
  const lines = buildLines(fixed);
  if (lines.length === 0) return '';
  const bodyH = median(lines.flatMap((l) => l.segs.map((s) => s.h)));
  return buildBlocks(lines, bodyH)
    .map((b) => (b.kind === 'table' ? renderTable(b.lines) : renderParagraphs(b.lines, bodyH)))
    .join('');
}

/** Builds the full Scriitor document from per-page HTML (title + "Pagina N" headings when > 1 page). */
export function buildDocsHtmlFromLayoutPages(
  suggestedTitle: string,
  pages: { page: number; html: string }[],
): string {
  const titleStem = suggestedTitle.replace(/\.docx$/i, '');
  const parts: string[] = [`<h1>${escapeHtml(titleStem)}</h1>`];
  for (const p of pages) {
    if (pages.length > 1) parts.push(`<h2>Pagina ${p.page}</h2>`);
    parts.push(p.html || '<p><em>(Fără text selectabil pe această pagină)</em></p>');
  }
  return parts.join('');
}

/** Minimal structural type for the pdf.js document proxy used here (keeps the module testable). */
export interface PdfDocLike {
  numPages: number;
  getPage(n: number): Promise<{
    getTextContent(): Promise<{ items: unknown[] }>;
  }>;
}

export async function extractLayoutPages(
  doc: PdfDocLike,
): Promise<{ page: number; html: string }[]> {
  const out: { page: number; html: string }[] = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const content = await page.getTextContent();
    const items: PdfTextItem[] = [];
    for (const raw of content.items) {
      const it = raw as { str?: string; transform?: number[]; width?: number; height?: number };
      if (typeof it.str !== 'string' || !it.transform) continue;
      const [a, b, , , e, f] = it.transform;
      const fontH = it.height && it.height > 0 ? it.height : Math.hypot(a, b);
      items.push({ str: it.str, x: e, y: f, w: it.width ?? 0, h: fontH });
    }
    out.push({ page: p, html: pageItemsToHtml(items) });
  }
  return out;
}
