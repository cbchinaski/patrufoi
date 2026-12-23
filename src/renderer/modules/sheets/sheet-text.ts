/** Textul din celule: măsurare, rupere pe rânduri, revărsare peste vecine, clipboard cu rânduri multiple. */
import type { SheetCellData, SheetCellStyle, SheetMergeRange } from '@shared/types';
import { MAX_ROW_HEIGHT, ROW_HEIGHT } from './sheet-rows';

/** Rândul de text la mărimea obișnuită (11 pt = 12 px pe ecran). */
export const LINE_HEIGHT = 16;
export const DEFAULT_FONT_PT = 11;
/** Spațiul de sus și de jos al unei celule cu mai multe rânduri (cu linia de jos). */
export const ROW_PAD = 6;
/** Spațiul interior pe o latură, ca în Excel; a doua valoare e pentru numerele care altfel nu încap. */
export const CELL_PAD_X = 3;
export const CELL_PAD_X_TIGHT = 1;

export type MeasureText = (text: string, font: string) => number;

export function fontPx(style: SheetCellStyle | undefined): number {
  return (12 * (style?.fontSize ?? DEFAULT_FONT_PT)) / DEFAULT_FONT_PT;
}

export function lineHeight(style: SheetCellStyle | undefined): number {
  return Math.round((fontPx(style) * 4) / 3);
}

/** Fontul celulei în față, cu fontul aplicației ca rezervă. */
export function cellFontFamily(style: SheetCellStyle | undefined, family: string): string {
  return style?.fontName ? `"${style.fontName.replace(/["\\]/g, '')}", ${family}` : family;
}

export function cellFont(style: SheetCellStyle | undefined, family: string): string {
  return `${style?.italic ? 'italic ' : ''}${style?.bold ? 700 : 400} ${fontPx(style)}px ${cellFontFamily(style, family)}`;
}

/** Lățimea rămasă pentru text într-o celulă (fără spațiul interior și linia din dreapta). */
export function textSpace(cellWidth: number, pad = CELL_PAD_X): number {
  return cellWidth - 2 * pad - 1;
}

export function createTextMeasurer(): MeasureText {
  const cache = new Map<string, number>();
  let ctx: CanvasRenderingContext2D | null | undefined;
  return (text, font) => {
    const key = `${font}\n${text}`;
    const known = cache.get(key);
    if (known !== undefined) return known;
    if (ctx === undefined) ctx = document.createElement('canvas').getContext('2d');
    let width = text.length * 7;
    if (ctx) {
      ctx.font = font;
      width = ctx.measureText(text).width;
    }
    if (cache.size > 20000) cache.clear();
    cache.set(key, width);
    return width;
  };
}

/** Câte rânduri ocupă textul: rupere pe cuvinte, iar cuvintele mai lungi decât coloana se rup. */
export function countWrappedLines(
  text: string,
  maxWidth: number,
  font: string,
  measure: MeasureText,
): number {
  let lines = 0;
  for (const paragraph of text.split(/\r?\n/)) {
    lines += 1;
    if (measure(paragraph, font) <= maxWidth) continue;
    let current = '';
    for (const token of paragraph.match(/ +|[^ -]*-+|[^ -]+/g) ?? []) {
      // Spațiile de la capăt de rând nu trec pe rândul următor.
      if (token.startsWith(' ') || measure(current + token, font) <= maxWidth) {
        current += token;
        continue;
      }
      if (current !== '') {
        lines += 1;
        current = '';
      }
      if (measure(token, font) <= maxWidth) {
        current = token;
        continue;
      }
      for (const ch of token) {
        if (current !== '' && measure(current + ch, font) > maxWidth) {
          lines += 1;
          current = ch;
        } else {
          current += ch;
        }
      }
    }
  }
  return lines;
}

export function wrappedRowHeight(lines: number, line = LINE_HEIGHT): number {
  return Math.min(MAX_ROW_HEIGHT, Math.max(ROW_HEIGHT, lines * line + ROW_PAD));
}

/**
 * Înălțimile automate cerute de celulele cu încadrare sau cu text mare (doar rândurile mai înalte
 * decât cel obișnuit). Celulele unite nu influențează înălțimea, ca în Excel.
 * `textOf` întoarce `null` pentru ce nu se încadrează (numere).
 */
/** Doar celulele cu text pe mai multe rânduri sau cu font mare pot face rândul mai înalt. */
export function canGrowRow(cell: SheetCellData): boolean {
  return (
    Boolean(cell.style?.wrap) || ((cell.style?.fontSize ?? DEFAULT_FONT_PT) > DEFAULT_FONT_PT && cell.raw !== '')
  );
}

export function createAutoRowHeights(measure: MeasureText) {
  const lineCache = new Map<string, number>();
  return (
    cells: Record<string, SheetCellData>,
    merges: SheetMergeRange[] | undefined,
    colWidth: (col: number) => number,
    textOf: (key: string, cell: SheetCellData) => string | null,
    fontFamily: string,
    /** Celulele de verificat, dacă se știu deja (vezi `canGrowRow`). */
    candidates: Iterable<string> = Object.keys(cells),
  ): Map<number, number> => {
    const heights = new Map<number, number>();
    for (const key of candidates) {
      const cell = cells[key];
      if (!canGrowRow(cell)) continue;
      const wrap = Boolean(cell.style?.wrap);
      const [row, col] = key.split(',').map(Number);
      if (
        merges?.some(
          (m) => row >= m.startRow && row <= m.endRow && col >= m.startCol && col <= m.endCol,
        )
      ) {
        continue;
      }
      const text = wrap ? textOf(key, cell) : null;
      let lines = 1;
      if (text) {
        const width = textSpace(colWidth(col));
        const font = cellFont(cell.style, fontFamily);
        const cacheKey = `${font}\n${width}\n${text}`;
        const known = lineCache.get(cacheKey);
        lines = known ?? countWrappedLines(text, width, font, measure);
        if (known === undefined) {
          if (lineCache.size > 20000) lineCache.clear();
          lineCache.set(cacheKey, lines);
        }
      }
      const height = wrappedRowHeight(lines, lineHeight(cell.style));
      if (height > (heights.get(row) ?? ROW_HEIGHT)) heights.set(row, height);
    }
    return heights;
  };
}

/**
 * Cu câți pixeli iese un text din celula lui peste vecinele goale, pe fiecare parte.
 * `overflow` = cât îi lipsește din lățime; `isFree` spune dacă o vecină e goală și neunită.
 */
export function spillExtent(
  col: number,
  align: 'left' | 'center' | 'right',
  overflow: number,
  isFree: (col: number) => boolean,
  colWidth: (col: number) => number,
  colCount: number,
): { left: number; right: number } {
  const walk = (step: 1 | -1, need: number): number => {
    let extra = 0;
    for (let c = col + step; extra < need && c >= 0 && c < colCount && isFree(c); c += step) {
      extra += colWidth(c);
    }
    return extra;
  };
  if (overflow <= 0) return { left: 0, right: 0 };
  if (align === 'right') return { left: walk(-1, overflow), right: 0 };
  if (align === 'center') return { left: walk(-1, overflow / 2), right: walk(1, overflow / 2) };
  return { left: 0, right: walk(1, overflow) };
}

/**
 * Cum arată un număr într-o celulă de lățime dată: întreg, cu spațiul interior micșorat,
 * cu mai puține zecimale (doar formatul General) sau `####`.
 */
export function fitNumberText(
  display: string,
  value: number,
  general: boolean,
  cellWidth: number,
  font: string,
  measure: MeasureText,
): { text: string; tight: boolean } {
  const width = measure(display, font);
  if (width <= textSpace(cellWidth)) return { text: display, tight: false };
  const space = textSpace(cellWidth, CELL_PAD_X_TIGHT);
  if (width <= space) return { text: display, tight: true };
  const decimals = general ? /^-?\d+,(\d+)$/.exec(display)?.[1].length : undefined;
  for (let d = (decimals ?? 0) - 1; d >= 0; d--) {
    const shorter = value.toLocaleString('ro-RO', { useGrouping: false, maximumFractionDigits: d });
    // „0” în locul unui număr mic ar induce în eroare.
    if (Number(shorter.replace(',', '.')) === 0 && value !== 0) break;
    if (measure(shorter, font) <= space) return { text: shorter, tight: true };
  }
  return { text: '####', tight: true };
}

/** O valoare pentru clipboard: cele cu rând nou sau tab se pun între ghilimele, ca în Excel. */
export function quoteTsvField(value: string): string {
  return /[\n\t]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

export function normalizeNewlines(text: string): string {
  return text.replace(/\r\n?/g, '\n');
}

/** Desface textul din clipboard; ghilimelele contează doar în jurul unei valori pe mai multe rânduri. */
export function parseTsv(text: string): string[][] {
  const source = normalizeNewlines(text);
  const quoted = /"((?:[^"]|"")*)"(?=\t|\n|$)/y;
  const plain = /[^\t\n]*/y;
  const rows: string[][] = [[]];
  let pos = 0;
  for (;;) {
    quoted.lastIndex = pos;
    const q = quoted.exec(source);
    let value: string;
    if (q && /[\n\t]/.test(q[1])) {
      value = q[1].replace(/""/g, '"');
      pos = quoted.lastIndex;
    } else {
      plain.lastIndex = pos;
      value = plain.exec(source)![0];
      pos = plain.lastIndex;
    }
    rows[rows.length - 1].push(value);
    if (pos >= source.length) return rows;
    if (source[pos] === '\n') rows.push([]);
    pos += 1;
  }
}
