/** Construiește foile șabloanelor de Tabel: celule pe adrese „B4”, stiluri comune, grafice legate de date. */
import type {
  SheetBorders,
  SheetCellData,
  SheetCellRangeRef,
  SheetCellStyle,
  SheetChart,
  SheetMergeRange,
  SheetTabData,
  SheetWorkbook,
} from '@shared/types';
import { cellKey, evaluateWorkbookSheet, parseCellRef } from '../modules/sheets/sheets-engine';

export const LEI = '#,##0.00 "lei"';
export const DATE = 'dd.mm.yyyy';
export const PCT = '0%';

export interface Palette {
  accent: string;
  soft: string;
  dark: string;
}

export const PALETTES = {
  blue: { accent: '#1d4ed8', soft: '#dbeafe', dark: '#1e3a8a' },
  green: { accent: '#15803d', soft: '#dcfce7', dark: '#14532d' },
  amber: { accent: '#b45309', soft: '#fef3c7', dark: '#78350f' },
  slate: { accent: '#334155', soft: '#e2e8f0', dark: '#0f172a' },
} satisfies Record<string, Palette>;

const thin = { style: 'thin' as const, color: '#cbd5e1' };
const BOX: SheetBorders = { top: thin, right: thin, bottom: thin, left: thin };

export type CellValue = string | number | null;

export type ColumnKind = 'text' | 'lei' | 'date' | 'pct' | 'int' | 'center' | 'num';

const KIND_STYLE: Record<ColumnKind, SheetCellStyle> = {
  text: {},
  center: { align: 'center' },
  int: { align: 'center', numFmt: 'number', numFmtCode: '#,##0' },
  num: { numFmt: 'number', numFmtCode: '#,##0.00' },
  lei: { numFmt: 'currency', numFmtCode: LEI },
  date: { align: 'center', numFmt: 'date', numFmtCode: DATE },
  pct: { align: 'center', numFmt: 'percent', numFmtCode: PCT },
};

export class SheetBuilder {
  private cells: Record<string, SheetCellData> = {};
  private colWidths: Record<number, number> = {};
  private rowHeights: Record<number, number> = {};
  private merges: SheetMergeRange[] = [];
  private charts: SheetChart[] = [];

  constructor(
    readonly name: string,
    readonly palette: Palette,
    widths: number[],
  ) {
    widths.forEach((w, i) => (this.colWidths[i] = w));
  }

  set(address: string, value: CellValue, style?: SheetCellStyle): void {
    const at = parseCellRef(address);
    if (!at) throw new Error(`Adresă greșită: ${address}`);
    this.cells[cellKey(at.row, at.col)] = {
      raw: value === null ? '' : String(value),
      ...(style && Object.keys(style).length > 0 ? { style } : {}),
    };
  }

  private merge(from: string, to: string): void {
    const a = parseCellRef(from)!;
    const b = parseCellRef(to)!;
    this.merges.push({ startRow: a.row, startCol: a.col, endRow: b.row, endCol: b.col });
  }

  /** Titlul foii pe rândul 1 și explicația pe rândul 2, unite până la `lastCol`. */
  title(text: string, note: string, lastCol: string): void {
    this.set('A1', text, { bold: true, fontSize: 18, color: this.palette.dark });
    this.merge('A1', `${lastCol}1`);
    this.set('A2', note, { italic: true, color: '#475569' });
    this.merge('A2', `${lastCol}2`);
    this.rowHeights[0] = 36;
  }

  header(row: number, firstCol: string, labels: string[]): void {
    const start = parseCellRef(`${firstCol}1`)!.col;
    labels.forEach((label, i) => {
      this.cells[cellKey(row - 1, start + i)] = {
        raw: label,
        style: { bold: true, color: '#ffffff', bg: this.palette.accent, align: 'center', wrap: true, borders: BOX },
      };
    });
    this.rowHeights[row - 1] = 30;
  }

  /** Un rând de tabel: fiecare valoare ia formatul coloanei ei. */
  row(row: number, firstCol: string, kinds: ColumnKind[], values: CellValue[]): void {
    const start = parseCellRef(`${firstCol}1`)!.col;
    values.forEach((value, i) => {
      this.cells[cellKey(row - 1, start + i)] = {
        raw: value === null ? '' : String(value),
        style: { ...KIND_STYLE[kinds[i]!], borders: BOX },
      };
    });
  }

  total(row: number, firstCol: string, kinds: ColumnKind[], values: CellValue[]): void {
    const start = parseCellRef(`${firstCol}1`)!.col;
    values.forEach((value, i) => {
      this.cells[cellKey(row - 1, start + i)] = {
        raw: value === null ? '' : String(value),
        style: {
          ...KIND_STYLE[kinds[i]!],
          bold: true,
          bg: this.palette.soft,
          color: this.palette.dark,
          borders: { ...BOX, top: { style: 'medium', color: this.palette.accent } },
        },
      };
    });
  }

  /** Pereche „etichetă – valoare” pentru sumare și celulele de completat. */
  pair(row: number, labelCol: string, valueCol: string, label: string, value: CellValue, kind: ColumnKind): void {
    this.set(`${labelCol}${row}`, label, { bold: true, bg: this.palette.soft, color: this.palette.dark, borders: BOX });
    this.set(`${valueCol}${row}`, value, { ...KIND_STYLE[kind], bold: true, borders: BOX });
  }

  fill(address: string, patch: SheetCellStyle): void {
    const at = parseCellRef(address)!;
    const cell = this.cells[cellKey(at.row, at.col)];
    if (cell) cell.style = { ...cell.style, ...patch };
  }

  mergeRow(row: number, from: string, to: string): void {
    this.merge(`${from}${row}`, `${to}${row}`);
  }

  height(row: number, px: number): void {
    this.rowHeights[row - 1] = px;
  }

  private ref(range: string): SheetCellRangeRef {
    const [from, to = from] = range.split(':');
    const a = parseCellRef(from!)!;
    const b = parseCellRef(to!)!;
    return { sheet: this.name, minRow: a.row, maxRow: b.row, minCol: a.col, maxCol: b.col };
  }

  chart(spec: {
    kind: SheetChart['kind'];
    title: string;
    at: string;
    size: [number, number];
    categories: string;
    /** [celula cu numele, intervalul valorilor] */
    series: [string, string][];
    legend?: SheetChart['legend'];
    showValues?: boolean;
    barDir?: 'bar';
  }): void {
    const at = parseCellRef(spec.at)!;
    this.charts.push({
      id: `sablon-grafic-${this.charts.length + 1}`,
      kind: spec.kind,
      title: spec.title,
      anchor: { row: at.row, col: at.col },
      widthPx: spec.size[0],
      heightPx: spec.size[1],
      categoriesRef: this.ref(spec.categories),
      series: spec.series.map(([name, values]) => ({ nameRef: this.ref(name), valuesRef: this.ref(values) })),
      ...(spec.legend ? { legend: spec.legend } : {}),
      ...(spec.showValues !== undefined ? { showValues: spec.showValues } : {}),
      ...(spec.barDir ? { barDir: spec.barDir } : {}),
    });
  }

  build(): SheetTabData {
    return {
      id: 'sheet-1',
      name: this.name,
      cells: this.cells,
      colWidths: this.colWidths,
      rowHeights: this.rowHeights,
      ...(this.merges.length > 0 ? { merges: this.merges } : {}),
      ...(this.charts.length > 0 ? { charts: this.charts } : {}),
    };
  }
}

/** Registrul gata de deschis: formulele au deja valoarea calculată. */
export function toWorkbook(title: string, sheet: SheetBuilder): SheetWorkbook {
  const tab = sheet.build();
  const values = evaluateWorkbookSheet([tab], 0);
  for (const [key, cell] of Object.entries(tab.cells)) {
    if (cell.raw.startsWith('=')) cell.value = values[key] ?? null;
  }
  return { title, sheets: [tab] };
}
