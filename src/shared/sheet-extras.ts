/**
 * Ce se doar AFIȘEAZĂ peste grila Tabel, citit din .xlsx: imagini și forme, formatare condiționată,
 * stiluri de tabel. Nu intră în model, în Undo sau în salvare.
 */
import type { SheetBorders, SheetSpan } from './types';

export interface CellArea {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

/** Ce poate schimba o regulă sau un stil de tabel la aspectul unei celule. */
export interface CfStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  numFmtCode?: string;
  borders?: SheetBorders;
}

export interface CfValue {
  /** min, max, num, percent, percentile, formula, autoMin, autoMax */
  type: string;
  val?: string;
  /** Lipsă = „mai mare sau egal”. */
  gte?: boolean;
}

export interface CfDataBar {
  min: CfValue;
  max: CfValue;
  color: string;
  showValue: boolean;
  /** Lungimile limită, în procente din lățimea celulei. */
  minLength: number;
  maxLength: number;
  gradient: boolean;
  border?: string;
  negativeColor?: string;
  negativeBorder?: string;
  axisColor?: string;
  axisPosition: 'automatic' | 'middle' | 'none';
  rightToLeft?: boolean;
  /** Regulă Excel 2010 (x14): barele negative pornesc de la axă. */
  extended: boolean;
}

export interface CfIconSet {
  set: string;
  values: CfValue[];
  showValue: boolean;
  reverse: boolean;
  /** Pictograme alese una câte una (x14). */
  custom?: { set: string; index: number }[];
}

export interface CfRule {
  /** Zonele din `sqref`; prima celulă a cuprinsului lor este ancora formulelor. */
  ranges: CellArea[];
  type: string;
  priority: number;
  stopIfTrue?: boolean;
  operator?: string;
  text?: string;
  timePeriod?: string;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  equalAverage?: boolean;
  stdDev?: number;
  formulas: string[];
  style?: CfStyle;
  colorScale?: { values: CfValue[]; colors: string[] };
  dataBar?: CfDataBar;
  iconSet?: CfIconSet;
}

export interface SheetTableInfo {
  range: CellArea;
  headerRows: number;
  totalsRows: number;
  styleName?: string;
  firstColumn: boolean;
  lastColumn: boolean;
  rowStripes: boolean;
  columnStripes: boolean;
  /** Stil definit în fișier (nu unul încorporat): cheile sunt tipurile din `tableStyleElement`. */
  custom?: Record<string, CfStyle>;
}

export interface DrawingMarker {
  row: number;
  col: number;
  /** Decalaje în px la 96 dpi. */
  rowOff: number;
  colOff: number;
}

export interface DrawingAnchor {
  /** Cum se mișcă la redimensionare și inserări, ca în Excel. */
  editAs: 'twoCell' | 'oneCell' | 'absolute';
  from?: DrawingMarker;
  to?: DrawingMarker;
  /** La ancora absolută: poziția în px. */
  x?: number;
  y?: number;
  /** Mărimea din Excel, în px. */
  width: number;
  height: number;
  /** Mărimea fără nimic ascuns, când la deschidere ceva era ascuns sub ea. */
  full?: { width: number; height: number };
}

export interface ShapeTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  /** În puncte. */
  size?: number;
  font?: string;
}

export interface DrawingShape {
  geometry: 'rect' | 'ellipse' | 'roundRect';
  fill?: string;
  line?: string;
  lineWidth?: number;
  dashed?: boolean;
  textColor?: string;
  /** Margini interioare în px: stânga, sus, dreapta, jos. */
  inset: [number, number, number, number];
  noWrap?: boolean;
  anchor: 'top' | 'center' | 'bottom';
  paragraphs: { align: 'left' | 'center' | 'right' | 'justify'; runs: ShapeTextRun[] }[];
}

export interface DrawingPart {
  /** Fracțiuni din dreptunghiul ancorei (grupurile au mai multe părți). */
  x: number;
  y: number;
  w: number;
  h: number;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
  /** Cheia din `SheetExtras.media`; lipsă la forme. */
  image?: string;
  /** Decupare: fracțiuni din imagine tăiate pe fiecare latură. */
  crop?: { left: number; top: number; right: number; bottom: number };
  shape?: DrawingShape;
}

export interface SheetDrawing {
  id: string;
  anchor: DrawingAnchor;
  parts: DrawingPart[];
}

export interface SheetExtrasSheet {
  drawings: SheetDrawing[];
  rules: CfRule[];
  tables: SheetTableInfo[];
  /** Ce era ascuns la deschidere: acolo ancorele au lungime zero. */
  hiddenRows: SheetSpan[];
  hiddenCols: SheetSpan[];
  /** Lățimile (în caractere) și înălțimile fixate (px) de la deschidere. */
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
}

export interface SheetExtrasMedia {
  /** `null` = format pe care nu îl putem arăta: se desenează un chenar. */
  mime: string | null;
  data?: Uint8Array;
}

export interface SheetExtras {
  sheets: Record<string, SheetExtrasSheet>;
  media: Record<string, SheetExtrasMedia>;
  /** lt1, dk1, lt2, dk2, accent1–6, ca #rrggbb. */
  theme: string[];
}
