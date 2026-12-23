/** Stilurile de tabel încorporate din Excel (Light / Medium / Dark), calculate din culorile temei. */
import type { CfStyle, SheetTableInfo } from '@shared/sheet-extras';
import type { SheetBorderEdge, SheetBorders } from '@shared/types';

const mix = (hex: string, target: number, amount: number) =>
  `#${[1, 3, 5]
    .map((i) => {
      const v = parseInt(hex.slice(i, i + 2), 16);
      return Math.round(v + (target - v) * amount).toString(16).padStart(2, '0');
    })
    .join('')}`;
/** Spre alb / spre negru, ca nuanțele din Excel. */
const light = (hex: string, amount: number) => mix(hex, 255, amount);
const shade = (hex: string, amount: number) => mix(hex, 0, amount);

interface TableLook {
  whole?: CfStyle;
  header?: CfStyle;
  total?: CfStyle;
  band?: CfStyle;
  colBand?: CfStyle;
  firstColumn?: CfStyle;
  lastColumn?: CfStyle;
  /** Chenarele: conturul tabelului, între rânduri, între coloane, sub antet, deasupra totalului. */
  outline?: SheetBorderEdge;
  innerRow?: SheetBorderEdge;
  innerCol?: SheetBorderEdge;
  headerLine?: SheetBorderEdge;
  totalLine?: SheetBorderEdge;
}

const thin = (color: string): SheetBorderEdge => ({ style: 'thin', color });
const medium = (color: string): SheetBorderEdge => ({ style: 'medium', color });
const double = (color: string): SheetBorderEdge => ({ style: 'double', color });

/** `theme` în ordinea lt1, dk1, lt2, dk2, accent1–6. */
export function builtInLook(styleName: string, theme: string[]): TableLook | null {
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(styleName);
  if (!m) return null;
  const family = m[1];
  const n = Number(m[2]);
  const white = theme[0] ?? '#ffffff';
  const black = theme[1] ?? '#000000';
  const slot = (n - 1) % 7;
  const neutral = slot === 0;
  const accent = neutral ? black : (theme[3 + slot] ?? black);
  const boldAll: CfStyle = { bold: true };

  if (family === 'Light') {
    if (n > 21) return null;
    const bandFill = neutral ? shade(white, 0.15) : light(accent, 0.8);
    const emphasis = { header: boldAll, total: boldAll, firstColumn: boldAll, lastColumn: boldAll };
    if (n <= 7) {
      const ink = neutral ? black : shade(accent, 0.25);
      return {
        ...emphasis,
        whole: { color: ink },
        band: { fill: bandFill },
        colBand: { fill: bandFill },
        outline: { ...thin(accent) },
        headerLine: thin(accent),
        totalLine: thin(accent),
      };
    }
    if (n <= 14) {
      return {
        ...emphasis,
        header: { bold: true, fill: accent, color: white },
        outline: thin(accent),
        innerRow: thin(accent),
        totalLine: double(accent),
      };
    }
    return {
      ...emphasis,
      band: { fill: bandFill },
      colBand: { fill: bandFill },
      outline: thin(accent),
      innerRow: thin(accent),
      innerCol: thin(accent),
      headerLine: medium(accent),
      totalLine: double(accent),
    };
  }

  if (family === 'Medium') {
    if (n > 28) return null;
    const soft = neutral ? shade(white, 0.15) : light(accent, 0.8);
    const stronger = neutral ? shade(white, 0.35) : light(accent, 0.6);
    const head: CfStyle = { bold: true, fill: accent, color: white };
    if (n <= 7) {
      const line = neutral ? black : light(accent, 0.4);
      return {
        header: head,
        total: boldAll,
        firstColumn: boldAll,
        lastColumn: boldAll,
        band: { fill: soft },
        colBand: { fill: soft },
        outline: thin(line),
        innerRow: thin(line),
        totalLine: double(accent),
      };
    }
    if (n <= 14) {
      const side: CfStyle = { bold: true, fill: accent, color: white };
      return {
        whole: { fill: soft },
        header: head,
        total: head,
        firstColumn: side,
        lastColumn: side,
        band: { fill: stronger },
        colBand: { fill: stronger },
        innerRow: thin(white),
        innerCol: thin(white),
        headerLine: { style: 'thick', color: white },
        totalLine: { style: 'thick', color: white },
      };
    }
    if (n <= 21) {
      const gray = shade(white, 0.15);
      return {
        header: head,
        total: boldAll,
        firstColumn: head,
        lastColumn: head,
        band: { fill: gray },
        colBand: { fill: gray },
        outline: medium(black),
        headerLine: medium(black),
        totalLine: double(black),
        ...(n === 15 ? { innerRow: thin(black), innerCol: thin(black) } : {}),
      };
    }
    const line = neutral ? shade(white, 0.35) : light(accent, 0.4);
    return {
      whole: { fill: soft },
      header: boldAll,
      total: boldAll,
      firstColumn: boldAll,
      lastColumn: boldAll,
      band: { fill: stronger },
      colBand: { fill: stronger },
      outline: thin(line),
      innerRow: thin(line),
      innerCol: thin(line),
      headerLine: medium(accent),
      totalLine: medium(accent),
    };
  }

  if (n > 11) return null;
  const darkHead: CfStyle = { bold: true, fill: black, color: white };
  if (n <= 7) {
    const body = neutral ? light(black, 0.45) : accent;
    const stripe = neutral ? light(black, 0.25) : shade(accent, 0.25);
    const side: CfStyle = { bold: true, fill: stripe, color: white };
    return {
      whole: { fill: body, color: white },
      header: darkHead,
      total: { bold: true, fill: neutral ? black : shade(accent, 0.5), color: white },
      firstColumn: side,
      lastColumn: side,
      band: { fill: stripe },
      colBand: { fill: stripe },
      headerLine: medium(white),
      totalLine: medium(white),
    };
  }
  const pair: [string, string] =
    n === 8 ? [black, black] : n === 9 ? [theme[4], theme[5]] : n === 10 ? [theme[6], theme[7]] : [theme[8], theme[9]];
  const [bodyColor, headColor] = pair;
  const body = n === 8 ? shade(white, 0.15) : light(bodyColor, 0.8);
  const stripe = n === 8 ? shade(white, 0.35) : light(bodyColor, 0.6);
  return {
    whole: { fill: body },
    header: { bold: true, fill: headColor, color: white },
    total: { bold: true, fill: body },
    firstColumn: boldAll,
    lastColumn: boldAll,
    band: { fill: stripe },
    colBand: { fill: stripe },
    totalLine: double(black),
  };
}

function customLook(custom: Record<string, CfStyle>): TableLook {
  return {
    whole: custom.wholeTable,
    header: custom.headerRow,
    total: custom.totalRow,
    band: custom.firstRowStripe,
    colBand: custom.firstColumnStripe,
    firstColumn: custom.firstColumn,
    lastColumn: custom.lastColumn,
  };
}

/** Aspectul dat de tabel unei celule din el; formatul propriu al celulei se pune peste. */
export function tableCellStyle(
  table: SheetTableInfo,
  look: TableLook,
  row: number,
  col: number,
): CfStyle {
  const { range } = table;
  const isHeader = row < range.minRow + table.headerRows;
  const isTotal = row > range.maxRow - table.totalsRows;
  const bodyRow = row - range.minRow - table.headerRows;
  const out: CfStyle = {};
  const put = (part: CfStyle | undefined) => {
    if (!part) return;
    const { borders, ...rest } = part;
    Object.assign(out, rest);
    if (borders) out.borders = { ...out.borders, ...borders };
  };
  put(look.whole);
  if (!isHeader && !isTotal) {
    if (table.columnStripes && (col - range.minCol) % 2 === 0) put(look.colBand);
    if (table.rowStripes && bodyRow % 2 === 0) put(look.band);
  }
  if (table.firstColumn && col === range.minCol) put(look.firstColumn);
  if (table.lastColumn && col === range.maxCol) put(look.lastColumn);
  if (isHeader) put(look.header);
  if (isTotal) put(look.total);

  const borders: SheetBorders = { ...out.borders };
  if (look.innerRow && row < range.maxRow) borders.bottom = look.innerRow;
  if (look.innerCol && col < range.maxCol) borders.right = look.innerCol;
  if (look.headerLine && table.headerRows && row === range.minRow + table.headerRows - 1) borders.bottom = look.headerLine;
  if (look.totalLine && table.totalsRows && isTotal && row === range.maxRow - table.totalsRows + 1) borders.top = look.totalLine;
  if (look.outline) {
    if (row === range.minRow) borders.top = look.outline;
    if (row === range.maxRow) borders.bottom = look.outline;
    if (col === range.minCol && (look.innerCol || look.innerRow || look.outline.style !== 'thin' || !look.headerLine)) borders.left = look.outline;
    if (col === range.maxCol && (look.innerCol || look.innerRow || look.outline.style !== 'thin' || !look.headerLine)) borders.right = look.outline;
  }
  if (Object.keys(borders).length) out.borders = borders;
  return out;
}

export function tableLook(table: SheetTableInfo, theme: string[]): TableLook | null {
  if (table.custom) return customLook(table.custom);
  return table.styleName ? builtInLook(table.styleName, theme) : null;
}
