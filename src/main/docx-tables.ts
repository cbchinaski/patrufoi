/**
 * Aspectul tabelelor unui .docx: grilă, lățime, chenare, umpleri, margini și înălțimi, din stilul de tabel
 * (cu `tblStylePr`, după `tblLook`), din tabel, din rând și din celulă.
 */
import type { DocBorder, DocCellFormat, DocRowFormat, DocSide, DocTableFormat } from '../shared/doc-style';
import { attr, findAll, kid, readParaProps, readRunProps, type DocxStyleSheet, type Resolved, type XmlEl } from './docx-styles';

export interface TableCellInfo {
  format: DocCellFormat;
  row: DocRowFormat;
  table: DocTableFormat;
  /** Lățimile (px) ale coloanelor acoperite. */
  colwidth: number[];
  /** Ce adaugă `tblStylePr` textului din celulă. */
  conditions: Resolved[];
  styleId: string;
}

type EdgeName = DocSide | 'insideH' | 'insideV';
type Borders = Partial<Record<EdgeName, DocBorder>>;

const EDGE_TAGS: [EdgeName, string[]][] = [
  ['top', ['w:top']],
  ['bottom', ['w:bottom']],
  ['left', ['w:left', 'w:start']],
  ['right', ['w:right', 'w:end']],
  ['insideH', ['w:insideH']],
  ['insideV', ['w:insideV']],
];

const val = (node: XmlEl | undefined) => attr(node, 'w:val');
const first = (node: XmlEl | undefined, names: string[]) => names.map((n) => kid(node, n)).find(Boolean);
const numberOf = (raw: string | undefined) => {
  const v = Number(raw);
  return raw !== undefined && Number.isFinite(v) ? v : undefined;
};
const on = (node: XmlEl | undefined) => Boolean(node) && !['0', 'false', 'off'].includes((val(node) ?? '1').toLowerCase());

function readBorders(node: XmlEl | undefined): Borders {
  const out: Borders = {};
  for (const [edge, tags] of EDGE_TAGS) {
    const b = first(node, tags);
    if (!b) continue;
    const style = val(b) ?? 'single';
    if (style === 'nil' || style === 'none') {
      out[edge] = { style: 'nil', size: 0, color: 'auto' };
      continue;
    }
    const color = attr(b, 'w:color');
    out[edge] = {
      style,
      size: numberOf(attr(b, 'w:sz')) ?? 4,
      color: color && /^[0-9a-f]{6}$/i.test(color) ? `#${color.toLowerCase()}` : 'auto',
    };
  }
  return out;
}

type Margins = Partial<Record<DocSide, number>>;

function readMargins(node: XmlEl | undefined): Margins {
  const out: Margins = {};
  for (const [edge, tags] of EDGE_TAGS.slice(0, 4)) {
    const w = numberOf(attr(first(node, tags), 'w:w'));
    if (w !== undefined) out[edge as DocSide] = w;
  }
  return out;
}

/** `undefined` = nu spune nimic; `''` = fără umplere. */
function readFill(tcPr: XmlEl | undefined): string | undefined {
  const fill = attr(kid(tcPr, 'w:shd'), 'w:fill');
  if (fill === undefined) return undefined;
  return /^[0-9a-f]{6}$/i.test(fill) ? `#${fill.toLowerCase()}` : '';
}

interface Layer {
  tblBorders: Borders;
  tcBorders: Borders;
  margins: Margins;
  tcMargins: Margins;
  fill?: string;
  vAlign?: string;
  text: Resolved;
}

function readLayer(node: XmlEl, sheet: DocxStyleSheet): Layer {
  const tblPr = kid(node, 'w:tblPr');
  const tcPr = kid(node, 'w:tcPr');
  return {
    tblBorders: readBorders(kid(tblPr, 'w:tblBorders')),
    tcBorders: readBorders(kid(tcPr, 'w:tcBorders')),
    margins: readMargins(kid(tblPr, 'w:tblCellMar')),
    tcMargins: readMargins(kid(tcPr, 'w:tcMar')),
    fill: readFill(tcPr),
    vAlign: val(kid(tcPr, 'w:vAlign')),
    text: { p: readParaProps(kid(node, 'w:pPr')), r: readRunProps(kid(node, 'w:rPr'), sheet.theme) },
  };
}

interface Look {
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  hBand: boolean;
  vBand: boolean;
}

function readLook(node: XmlEl | undefined): Look {
  const bits = parseInt(val(node) ?? '04A0', 16) || 0;
  const flag = (name: string, bit: number) => {
    const raw = attr(node, name);
    return raw === undefined ? (bits & bit) !== 0 : raw === '1' || raw === 'true';
  };
  return {
    firstRow: flag('w:firstRow', 0x20),
    lastRow: flag('w:lastRow', 0x40),
    firstCol: flag('w:firstColumn', 0x80),
    lastCol: flag('w:lastColumn', 0x100),
    hBand: !flag('w:noHBand', 0x200),
    vBand: !flag('w:noVBand', 0x400),
  };
}

/**
 * Multe programe lasă în grilă coloane egale și scriu lățimile adevărate doar în celule; Word le ia pe
 * acelea. O grilă cu lățimi diferite, la un tabel automat, e calculată chiar de Word și rămâne.
 */
export function trueWidths(grid: number[], cells: { col: number; span: number; width: number }[], fixed: boolean): number[] {
  const equal = Math.max(...grid) - Math.min(...grid) <= 20;
  if (grid.length < 2 || (!fixed && !equal)) return grid;
  const widths = grid.map(() => 0);
  for (const cell of cells) {
    if (cell.span === 1 && cell.col < widths.length) widths[cell.col] = Math.max(widths[cell.col], cell.width);
  }
  if (widths.some((w) => w <= 0) || widths.every((w, i) => Math.abs(w - grid[i]) <= 40)) return grid;
  const sum = (list: number[]) => list.reduce((a, b) => a + b, 0);
  // Tabelul automat nu iese din pagină: coloanele se strâng în lățimea grilei.
  const scale = fixed ? 1 : Math.min(1, sum(grid) / sum(widths));
  return widths.map((w) => Math.round(w * scale));
}

const cellWidth = (cell: Cell): number => {
  const tcW = kid(kid(cell.node, 'w:tcPr'), 'w:tcW');
  return attr(tcW, 'w:type') === 'dxa' ? (numberOf(attr(tcW, 'w:w')) ?? 0) : 0;
};

interface Cell {
  node: XmlEl;
  row: number;
  col: number;
  span: number;
  merge?: 'restart' | 'continue';
  /** Ultimul rând acoperit de unirea verticală. */
  lastRow: number;
  lastNode: XmlEl;
}

/** Rândurile și celulele, și când sunt învelite în `w:sdt`. */
function childrenNamed(node: XmlEl, name: string): XmlEl[] {
  return node.children.flatMap((c) => {
    if (c.name === name) return [c];
    if (c.name === 'w:sdt') return childrenNamed(kid(c, 'w:sdtContent') ?? c, name);
    return c.name === 'w:customXml' || c.name === 'w:smartTag' ? childrenNamed(c, name) : [];
  });
}

/** Aspectul fiecărei celule a tabelului, după elementul ei `w:tc`. */
export function resolveTable(tbl: XmlEl, sheet: DocxStyleSheet, compatMode: number): Map<XmlEl, TableCellInfo> {
  const tblPr = kid(tbl, 'w:tblPr');
  const styleId = val(kid(tblPr, 'w:tblStyle')) ?? '';
  const chain = sheet.elementChain(styleId || sheet.defaultStyleId('table'));
  const styleLayers = chain.map((s) => readLayer(s, sheet));
  const conditionLayers = new Map<string, Layer[]>();
  for (const style of chain) {
    for (const part of style.children.filter((c) => c.name === 'w:tblStylePr')) {
      const type = attr(part, 'w:type') ?? '';
      conditionLayers.set(type, [...(conditionLayers.get(type) ?? []), readLayer(part, sheet)]);
    }
  }
  const styleTblPr = chain.map((s) => kid(s, 'w:tblPr'));
  const fromPr = (name: string) => kid(tblPr, name) ?? [...styleTblPr].reverse().map((p) => kid(p, name)).find(Boolean);
  const rowBand = numberOf(val(fromPr('w:tblStyleRowBandSize'))) || 1;
  const colBand = numberOf(val(fromPr('w:tblStyleColBandSize'))) || 1;

  const rows = childrenNamed(tbl, 'w:tr');
  const cells: Cell[] = [];
  const open = new Map<number, Cell>();
  let columns = 0;
  rows.forEach((tr, row) => {
    let col = numberOf(val(kid(kid(tr, 'w:trPr'), 'w:gridBefore'))) ?? 0;
    for (const node of childrenNamed(tr, 'w:tc')) {
      const tcPr = kid(node, 'w:tcPr');
      const span = numberOf(val(kid(tcPr, 'w:gridSpan'))) ?? 1;
      const vMerge = kid(tcPr, 'w:vMerge');
      const merge = vMerge ? (val(vMerge) === 'restart' ? 'restart' : 'continue') : undefined;
      const above = open.get(col);
      if (merge === 'continue' && above) {
        above.lastRow = row;
        above.lastNode = node;
      } else {
        const cell: Cell = { node, row, col, span, merge, lastRow: row, lastNode: node };
        cells.push(cell);
        if (merge === 'restart') open.set(col, cell);
        else open.delete(col);
      }
      col += span;
    }
    columns = Math.max(columns, col);
  });

  let grid = (kid(tbl, 'w:tblGrid')?.children ?? [])
    .filter((c) => c.name === 'w:gridCol')
    .map((c) => numberOf(attr(c, 'w:w')) ?? 0);
  if (grid.length < columns || grid.some((w) => w <= 0)) {
    // Fără grilă folosibilă: lățimile din celule, iar ce rămâne în părți egale.
    const widths = Array.from({ length: columns }, (_, i) => grid[i] ?? 0);
    for (const cell of cells) {
      const tcW = kid(kid(cell.node, 'w:tcPr'), 'w:tcW');
      const w = attr(tcW, 'w:type') === 'dxa' ? numberOf(attr(tcW, 'w:w')) : undefined;
      if (w && cell.span === 1 && !widths[cell.col]) widths[cell.col] = w;
    }
    const known = widths.reduce((a, b) => a + b, 0);
    const missing = widths.filter((w) => !w).length;
    const share = missing ? Math.max(720, Math.floor((9000 - known) / missing)) : 0;
    grid = widths.map((w) => w || share);
  }
  grid = trueWidths(grid, cells.map((c) => ({ col: c.col, span: c.span, width: cellWidth(c) })), attr(kid(tblPr, 'w:tblLayout'), 'w:type') === 'fixed');

  const tblW = kid(tblPr, 'w:tblW');
  const widthType = attr(tblW, 'w:type');
  const floating = kid(tblPr, 'w:tblpPr');
  const directMargins = readMargins(kid(tblPr, 'w:tblCellMar'));
  const baseMargins: Required<Margins> = { top: 0, right: 108, bottom: 0, left: 108 };
  for (const layer of styleLayers) Object.assign(baseMargins, layer.margins);
  Object.assign(baseMargins, directMargins);
  let indent = numberOf(attr(kid(tblPr, 'w:tblInd'), 'w:w')) ?? 0;
  // Până la Word 2010 retragerea se măsura până la text, nu până la chenar.
  if (compatMode < 15) indent -= baseMargins.left;
  if (floating && attr(floating, 'w:horzAnchor') !== 'page') {
    indent = numberOf(attr(floating, 'w:tblpX')) ?? indent;
  }
  const jc = val(kid(tblPr, 'w:jc'));
  const table: DocTableFormat = { grid };
  // Fără `tblW` și cu `auto` e același lucru.
  if (widthType === 'dxa' || widthType === 'pct') table.widthType = widthType;
  const width = parseFloat(attr(tblW, 'w:w') ?? '');
  if (Number.isFinite(width) && width > 0 && table.widthType) {
    // „100%” și „5000” (cincizecimi de procent) înseamnă același lucru.
    table.width = attr(tblW, 'w:w')!.endsWith('%') ? width * 50 : width;
  }
  if (indent) table.indent = indent;
  if (jc === 'center') table.jc = 'center';
  else if (jc === 'right' || jc === 'end') table.jc = 'right';
  if (attr(kid(tblPr, 'w:tblLayout'), 'w:type') === 'fixed') table.fixed = true;

  const look = readLook(fromPr('w:tblLook'));
  const styleBorders: Borders = Object.assign({}, ...styleLayers.map((l) => l.tblBorders)) as Borders;
  const directBorders = readBorders(kid(tblPr, 'w:tblBorders'));
  const rowFormats: DocRowFormat[] = rows.map((tr) => {
    const trPr = kid(tr, 'w:trPr');
    const height = kid(trPr, 'w:trHeight');
    const out: DocRowFormat = {};
    const h = numberOf(val(height));
    if (h) {
      out.height = h;
      if (attr(height, 'w:hRule') === 'exact') out.exact = true;
    }
    if (on(kid(trPr, 'w:tblHeader'))) out.header = true;
    if (on(kid(trPr, 'w:cantSplit'))) out.cantSplit = true;
    return out;
  });

  const result = new Map<XmlEl, TableCellInfo>();
  for (const cell of cells) {
    const { row, col, span, lastRow } = cell;
    const lastCol = col + span - 1;
    const applies: { type: string; top: number; bottom: number; left: number; right: number }[] = [];
    const add = (type: string, top: number, bottom: number, left: number, right: number) =>
      applies.push({ type, top, bottom, left, right });
    const isFirstRow = look.firstRow && row === 0;
    const isLastRow = look.lastRow && lastRow === rows.length - 1 && !isFirstRow;
    const isFirstCol = look.firstCol && col === 0;
    const isLastCol = look.lastCol && lastCol === columns - 1 && !isFirstCol;
    const allCols = [0, columns - 1] as const;
    const allRows = [0, rows.length - 1] as const;
    add('wholeTable', ...allRows, ...allCols);
    if (look.vBand && !isFirstCol && !isLastCol) {
      const band = Math.floor((col - (look.firstCol ? 1 : 0)) / colBand);
      add(band % 2 === 0 ? 'band1Vert' : 'band2Vert', ...allRows, col, lastCol);
    }
    if (look.hBand && !isFirstRow && !isLastRow) {
      const band = Math.floor((row - (look.firstRow ? 1 : 0)) / rowBand);
      add(band % 2 === 0 ? 'band1Horz' : 'band2Horz', row, lastRow, ...allCols);
    }
    if (isFirstCol) add('firstCol', ...allRows, col, lastCol);
    if (isLastCol) add('lastCol', ...allRows, col, lastCol);
    if (isFirstRow) add('firstRow', row, lastRow, ...allCols);
    if (isLastRow) add('lastRow', row, lastRow, ...allCols);
    const corner = (isFirstRow ? 'n' : isLastRow ? 's' : '') + (isFirstCol ? 'w' : isLastCol ? 'e' : '');
    if (corner.length === 2) add(`${corner}Cell`, row, lastRow, col, lastCol);

    const borders: Partial<Record<DocSide, DocBorder>> = {};
    const apply = (source: Borders, region: { top: number; bottom: number; left: number; right: number }) => {
      const pick: [DocSide, EdgeName][] = [
        ['top', row <= region.top ? 'top' : 'insideH'],
        ['bottom', lastRow >= region.bottom ? 'bottom' : 'insideH'],
        ['left', col <= region.left ? 'left' : 'insideV'],
        ['right', lastCol >= region.right ? 'right' : 'insideV'],
      ];
      for (const [side, edge] of pick) {
        const b = source[edge];
        if (b) borders[side] = b;
      }
    };
    const whole = { top: 0, bottom: rows.length - 1, left: 0, right: columns - 1 };
    const rowEx = kid(rows[row], 'w:tblPrEx');
    apply(styleBorders, whole);
    const margins: Required<Margins> = { ...baseMargins };
    let fill: string | undefined;
    let vAlign: string | undefined;
    const conditions: Resolved[] = [];
    const styleCell = (layer: Layer, region: typeof whole) => {
      apply(layer.tcBorders, region);
      Object.assign(margins, layer.margins, layer.tcMargins);
      fill = layer.fill ?? fill;
      vAlign = layer.vAlign ?? vAlign;
    };
    for (const layer of styleLayers) styleCell(layer, whole);
    for (const part of applies) {
      for (const layer of conditionLayers.get(part.type) ?? []) {
        apply(layer.tblBorders, part);
        styleCell(layer, part);
        conditions.push(layer.text);
      }
    }
    apply(directBorders, whole);
    apply(readBorders(kid(rowEx, 'w:tblBorders')), whole);
    Object.assign(margins, directMargins, readMargins(kid(rowEx, 'w:tblCellMar')));

    const tcPr = kid(cell.node, 'w:tcPr');
    const own = readBorders(kid(tcPr, 'w:tcBorders'));
    const ownBottom = readBorders(kid(kid(cell.lastNode, 'w:tcPr'), 'w:tcBorders')).bottom;
    for (const side of ['top', 'left', 'right'] as const) if (own[side]) borders[side] = own[side];
    if (ownBottom ?? own.bottom) borders.bottom = ownBottom ?? own.bottom;
    Object.assign(margins, readMargins(kid(tcPr, 'w:tcMar')));
    fill = readFill(tcPr) ?? fill;
    vAlign = val(kid(tcPr, 'w:vAlign')) ?? vAlign;
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      if (borders[side]?.style === 'nil') delete borders[side];
    }

    const format: DocCellFormat = {
      borders,
      margins: [margins.top, margins.right, margins.bottom, margins.left],
    };
    if (fill) format.fill = fill;
    if (vAlign === 'center' || vAlign === 'bottom') format.vAlign = vAlign;
    const colwidth = Array.from({ length: span }, (_, i) => Math.round((grid[col + i] ?? 720) / 15));
    result.set(cell.node, { format, row: rowFormats[row], table, colwidth, conditions, styleId });
  }
  return result;
}

/** Modul de compatibilitate din `settings.xml`; lipsă = Word de dinainte de 2013. */
export function compatibilityMode(settingsTree: XmlEl): number {
  const entry = findAll(settingsTree, 'w:compatSetting').find((s) => attr(s, 'w:name') === 'compatibilityMode');
  return numberOf(attr(entry, 'w:val')) ?? 12;
}
