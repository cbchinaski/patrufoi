/** Aspectul celulelor: aplicarea stilului pe o zonă, chenare, „Formatează ca tabel” și culorile afișate. */
import type { SheetBorderStyle, SheetBorders, SheetCellData, SheetCellStyle } from '@shared/types';

export interface CellArea {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

type Cells = Record<string, SheetCellData>;

const key = (r: number, c: number) => `${r},${c}`;

/** Fără câmpuri implicite, ca fișierul de lucru să rămână mic. */
export function compactStyle(style: SheetCellStyle): SheetCellStyle | undefined {
  const next: SheetCellStyle = { ...style };
  for (const name of ['bold', 'wrap', 'italic', 'underline', 'strike', 'bg', 'color'] as const) {
    if (!next[name]) delete next[name];
  }
  if (!next.fontName || next.fontName === 'Calibri') delete next.fontName;
  if (!next.fontSize || next.fontSize === 11) delete next.fontSize;
  if (!next.borders || Object.values(next.borders).every((edge) => !edge)) delete next.borders;
  return Object.keys(next).length > 0 ? next : undefined;
}

/** Schimbă doar aspectul unei celule; valoarea din fișier și marcajul de text rămân. */
function restyle(cells: Cells, k: string, change: (style: SheetCellStyle) => SheetCellStyle): void {
  const current = cells[k];
  const style = compactStyle(change({ ...(current?.style ?? {}) }));
  if (style) {
    cells[k] = { ...current, raw: current?.raw ?? '', style };
  } else if (current) {
    if (current.raw === '') {
      delete cells[k];
    } else {
      const { style: _dropped, ...rest } = current;
      cells[k] = rest;
    }
  }
}

/**
 * La coloane sau rânduri întregi selectate, stilul se aplică doar până la ultima celulă folosită,
 * ca să nu apară mii de celule goale.
 */
export function clampToUsed(cells: Cells, area: CellArea, rowCount: number, colCount: number): CellArea {
  const fullCols = area.minRow === 0 && area.maxRow >= rowCount - 1;
  const fullRows = area.minCol === 0 && area.maxCol >= colCount - 1;
  if (!fullCols && !fullRows) return area;
  let lastRow = 0;
  let lastCol = 0;
  for (const k of Object.keys(cells)) {
    const [r, c] = k.split(',').map(Number);
    if (r > lastRow) lastRow = r;
    if (c > lastCol) lastCol = c;
  }
  return {
    ...area,
    maxRow: fullCols ? Math.max(area.minRow, Math.min(area.maxRow, lastRow)) : area.maxRow,
    maxCol: fullRows ? Math.max(area.minCol, Math.min(area.maxCol, lastCol)) : area.maxCol,
  };
}

/** Rândurile peste care nu trece formatarea: cu un filtru activ, cele ascunse. */
type SkipRow = (row: number) => boolean;

export function patchCellStyle(cells: Cells, area: CellArea, patch: Partial<SheetCellStyle>, skip?: SkipRow): Cells {
  const next = { ...cells };
  for (let r = area.minRow; r <= area.maxRow; r++) {
    if (skip?.(r)) continue;
    for (let c = area.minCol; c <= area.maxCol; c++) {
      restyle(next, key(r, c), (style) => {
        const merged = { ...style, ...patch };
        // Alt format ales din listă înlocuiește codul din fișier.
        if ('numFmt' in patch) delete merged.numFmtCode;
        return merged;
      });
    }
  }
  return next;
}

export type BorderChoice = 'none' | 'all' | 'outline' | 'bottom' | 'top' | 'thickBottom';

export const BORDER_CHOICES: { id: BorderChoice; label: string }[] = [
  { id: 'none', label: 'Fără chenar' },
  { id: 'all', label: 'Toate chenarele' },
  { id: 'outline', label: 'Contur' },
  { id: 'bottom', label: 'Chenar jos' },
  { id: 'top', label: 'Chenar sus' },
  { id: 'thickBottom', label: 'Chenar gros jos' },
];

export function applyBorders(cells: Cells, area: CellArea, choice: BorderChoice, skip?: SkipRow): Cells {
  const next = { ...cells };
  const thin = { style: 'thin' as const };
  for (let r = area.minRow; r <= area.maxRow; r++) {
    if (skip?.(r)) continue;
    for (let c = area.minCol; c <= area.maxCol; c++) {
      const add: SheetBorders = {};
      if (choice === 'all') Object.assign(add, { top: thin, right: thin, bottom: thin, left: thin });
      if ((choice === 'outline' || choice === 'top') && r === area.minRow) add.top = thin;
      if ((choice === 'outline' || choice === 'bottom') && r === area.maxRow) add.bottom = thin;
      if (choice === 'thickBottom' && r === area.maxRow) add.bottom = { style: 'thick' };
      if (choice === 'outline' && c === area.minCol) add.left = thin;
      if (choice === 'outline' && c === area.maxCol) add.right = thin;
      if (choice !== 'none' && Object.keys(add).length === 0) continue;
      restyle(next, key(r, c), (style) => ({
        ...style,
        borders: choice === 'none' ? undefined : { ...style.borders, ...add },
      }));
    }
  }
  return next;
}

export type TableStyleId = 'blue' | 'green' | 'gray' | 'orange' | 'header' | 'lines';

interface TableStyle {
  id: TableStyleId;
  label: string;
  headerBg?: string;
  headerText?: string;
  bandBg?: string;
  totalBg?: string;
  line?: string;
}

export const TABLE_STYLES: TableStyle[] = [
  { id: 'blue', label: 'Albastru', headerBg: '#1f4e79', headerText: '#ffffff', bandBg: '#ddebf7', totalBg: '#bdd7ee', line: '#9bc2e6' },
  { id: 'green', label: 'Verde', headerBg: '#375623', headerText: '#ffffff', bandBg: '#e2efda', totalBg: '#c6e0b4', line: '#a9d08e' },
  { id: 'gray', label: 'Gri', headerBg: '#404040', headerText: '#ffffff', bandBg: '#ededed', totalBg: '#d9d9d9', line: '#bfbfbf' },
  { id: 'orange', label: 'Portocaliu', headerBg: '#833c0c', headerText: '#ffffff', bandBg: '#fce4d6', totalBg: '#f8cbad', line: '#f4b084' },
  { id: 'header', label: 'Doar antet', headerBg: '#1f4e79', headerText: '#ffffff' },
  { id: 'lines', label: 'Doar linii', line: '#808080' },
];

export interface TableOptions {
  header: boolean;
  banded: boolean;
  firstColumn: boolean;
  totalRow: boolean;
}

/** Scrie doar stiluri (fundal, culoare text, aldin, chenare); valorile și formatele rămân. */
export function applyTableFormat(
  cells: Cells,
  area: CellArea,
  styleId: TableStyleId,
  options: TableOptions,
): Cells {
  const table = TABLE_STYLES.find((s) => s.id === styleId) ?? TABLE_STYLES[0];
  const next = { ...cells };
  const firstBodyRow = area.minRow + (options.header ? 1 : 0);
  const edge = table.line ? { style: 'thin' as SheetBorderStyle, color: table.line } : undefined;
  for (let r = area.minRow; r <= area.maxRow; r++) {
    const isHeader = options.header && r === area.minRow;
    const isTotal = options.totalRow && r === area.maxRow && !isHeader;
    const banded = options.banded && !isHeader && !isTotal && (r - firstBodyRow) % 2 === 0;
    for (let c = area.minCol; c <= area.maxCol; c++) {
      restyle(next, key(r, c), (style) => {
        const bold = isHeader || isTotal || (options.firstColumn && c === area.minCol);
        return {
          ...style,
          bold: bold || style.bold,
          bg: isHeader ? table.headerBg : isTotal ? table.totalBg : banded ? table.bandBg : undefined,
          color: isHeader ? table.headerText : undefined,
          borders: edge ? { top: edge, right: edge, bottom: edge, left: edge } : undefined,
        };
      });
    }
  }
  return next;
}

/** Blocul de date din jurul unei celule: crește cât timp pe margine (și în colțuri) mai e ceva. */
export function expandToDataBlock(cells: Cells, row: number, col: number): CellArea {
  const filled = (r: number, c: number) => (cells[key(r, c)]?.raw ?? '').trim() !== '';
  const area = { minRow: row, maxRow: row, minCol: col, maxCol: col };
  // Ce s-a găsit gol pe o margine nu se mai citește: când blocul crește se verifică doar capetele noi.
  const scanner = (isFilled: (line: number, at: number) => boolean) => {
    let line = -1;
    let from = 0;
    let to = -1;
    return (nextLine: number, first: number, last: number): boolean => {
      if (nextLine !== line) {
        line = nextLine;
        from = first;
        to = first - 1;
      }
      for (; from > first; from--) if (isFilled(line, from - 1)) return true;
      for (; to < last; to++) if (isFilled(line, to + 1)) return true;
      return false;
    };
  };
  const byRow = (r: number, c: number) => filled(r, c);
  const byCol = (c: number, r: number) => filled(r, c);
  const [above, below, before, after] = [scanner(byRow), scanner(byRow), scanner(byCol), scanner(byCol)];
  for (let grown = true; grown; ) {
    grown = false;
    if (area.minRow > 0 && above(area.minRow - 1, area.minCol - 1, area.maxCol + 1)) {
      area.minRow -= 1;
      grown = true;
    }
    if (below(area.maxRow + 1, area.minCol - 1, area.maxCol + 1)) {
      area.maxRow += 1;
      grown = true;
    }
    if (area.minCol > 0 && before(area.minCol - 1, area.minRow - 1, area.maxRow + 1)) {
      area.minCol -= 1;
      grown = true;
    }
    if (after(area.maxCol + 1, area.minRow - 1, area.maxRow + 1)) {
      area.maxCol += 1;
      grown = true;
    }
  }
  return area;
}

/** Luminozitatea percepută, 0 (negru) – 1 (alb). */
export function luminance(hex: string): number {
  const n = Number.parseInt(hex.slice(1), 16);
  return (0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255;
}

/**
 * Culoarea cu care se AFIȘEAZĂ textul (datele nu se schimbă): pe un fundal fără culoare de text
 * se alege închis sau deschis; o culoare închisă pe tema întunecată se deschide ca să se vadă.
 */
export function displayColor(
  color: string | undefined,
  bg: string | undefined,
  dark: boolean,
): string | undefined {
  if (bg) return color ?? (luminance(bg) > 0.55 ? '#1b1f24' : '#ffffff');
  if (!color || !dark || luminance(color) >= 0.45) return color;
  const n = Number.parseInt(color.slice(1), 16);
  const lift = (v: number) => Math.round(v + (255 - v) * 0.6);
  const out = (lift((n >> 16) & 255) << 16) | (lift((n >> 8) & 255) << 8) | lift(n & 255);
  return `#${out.toString(16).padStart(6, '0')}`;
}

/** Linia CSS cea mai apropiată de stilul din Excel. */
export function borderCss(
  style: SheetBorderStyle,
  color: string,
): string {
  const looks: Partial<Record<SheetBorderStyle, string>> = {
    thin: '1px solid',
    medium: '2px solid',
    thick: '3px solid',
    double: '3px double',
    dashed: '1px dashed',
    dotted: '1px dotted',
    hair: '1px dotted',
    dashDot: '1px dashed',
    dashDotDot: '1px dashed',
    mediumDashed: '2px dashed',
    mediumDashDot: '2px dashed',
    mediumDashDotDot: '2px dashed',
    slantDashDot: '2px dashed',
  };
  return `${looks[style] ?? '1px solid'} ${color}`;
}
