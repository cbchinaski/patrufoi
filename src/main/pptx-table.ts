/**
 * Tabelele din .pptx (`a:tbl`): citire (cu stilul de tabel trecut pe fiecare celulă) și scriere ca tabel
 * PowerPoint adevărat.
 */
import type PptxGenJS from 'pptxgenjs';
import type { SlideTableBorder, SlideTableBox, SlideTableCell } from '../shared/types';
import { resolveColor, type PptxParaStyle, type PptxStyleContext } from './pptx-style';
import { childElements, innerXml } from './pptx-tree';
import { readFillElement } from './pptx-art';

const attrOf = (tag: string | undefined, name: string): string | undefined =>
  tag?.match(new RegExp(`(?:^|\\s)${name}\\s*=\\s*"([^"]*)"`))?.[1];

/** Primul element `a:{name}` din fragment, cu tot cu taguri. */
const element = (xml: string, name: string): string | undefined =>
  xml.match(new RegExp(`<a:${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</a:${name}>)`))?.[0];

const SIDES = ['top', 'right', 'bottom', 'left'] as const;
type Side = (typeof SIDES)[number];
const CELL_LINES: Record<Side, string> = { top: 'lnT', right: 'lnR', bottom: 'lnB', left: 'lnL' };

// ---- stilul de tabel ----

const solid = (scheme: string, tint?: number) =>
  `<a:solidFill><a:schemeClr val="${scheme}">${tint ? `<a:tint val="${tint}"/>` : ''}</a:schemeClr></a:solidFill>`;
const line = (w: number, scheme: string) => `<a:ln w="${w}">${solid(scheme)}</a:ln>`;
const borders = (w: number, scheme: string, sides: string[]) =>
  `<a:tcBdr>${sides.map((s) => `<a:${s}>${line(w, scheme)}</a:${s}>`).join('')}</a:tcBdr>`;
const textStyle = (scheme: string, bold?: boolean) =>
  `<a:tcTxStyle${bold ? ' b="on"' : ''}><a:schemeClr val="${scheme}"/></a:tcTxStyle>`;
const ALL_LINES = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'];

/** „Medium Style 2”, stilul implicit din PowerPoint; fișierele nu îi scriu mereu definiția. */
function mediumStyle2(accent: string): string {
  const part = (name: string, inner: string) => `<a:${name}>${inner}</a:${name}>`;
  const fill = (color: string, tint?: number) => `<a:fill>${solid(color, tint)}</a:fill>`;
  const strong = textStyle('lt1', true);
  return (
    part('wholeTbl', `${textStyle('dk1')}<a:tcStyle>${borders(12700, 'lt1', ALL_LINES)}${fill(accent, 20000)}</a:tcStyle>`) +
    part('band1H', `<a:tcStyle>${fill(accent, 40000)}</a:tcStyle>`) +
    part('band1V', `<a:tcStyle>${fill(accent, 40000)}</a:tcStyle>`) +
    part('lastCol', `${strong}<a:tcStyle>${fill(accent)}</a:tcStyle>`) +
    part('firstCol', `${strong}<a:tcStyle>${fill(accent)}</a:tcStyle>`) +
    part('lastRow', `${strong}<a:tcStyle>${borders(38100, 'lt1', ['top'])}${fill(accent)}</a:tcStyle>`) +
    part('firstRow', `${strong}<a:tcStyle>${borders(38100, 'lt1', ['bottom'])}${fill(accent)}</a:tcStyle>`)
  );
}

const BUILT_IN: Record<string, string> = {
  '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}': mediumStyle2('dk1'),
  '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}': mediumStyle2('accent1'),
  '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}': mediumStyle2('accent2'),
  '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}': mediumStyle2('accent3'),
  '{00A15C55-8517-42AA-B614-E9B94910E393}': mediumStyle2('accent4'),
  '{7DF18680-E054-41AD-8BC1-D1AEF772440D}': mediumStyle2('accent5'),
  '{93296810-A885-4BE3-A3E7-6D5998CE1CD3}': mediumStyle2('accent6'),
  // „No Style, Table Grid”
  '{5940675A-B579-460E-94D1-54222C63F5DA}': `<a:wholeTbl><a:tcStyle>${borders(12700, 'tx1', ALL_LINES)}</a:tcStyle></a:wholeTbl>`,
};

/** Definiția stilului: din `ppt/tableStyles.xml`, altfel cea cunoscută de noi. */
export function tableStyleXml(tableStyles: string | undefined, id: string | undefined): string {
  if (!id) return '';
  for (const m of (tableStyles ?? '').matchAll(/<a:tblStyle\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:tblStyle>)/g)) {
    if (attrOf(m[1], 'styleId') === id) return m[2] ?? '';
  }
  return BUILT_IN[id] ?? '';
}

// ---- culori și linii ----

/** `tint` din stilurile de tabel se calculează în lumină liniară, ca în PowerPoint. */
function tintLinear(hex: string, tint: number): string {
  return [0, 2, 4]
    .map((i) => {
      const s = parseInt(hex.slice(i, i + 2), 16) / 255;
      const lin = s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
      const mixed = lin * tint + (1 - tint);
      const out = mixed <= 0.0031308 ? mixed * 12.92 : 1.055 * mixed ** (1 / 2.4) - 0.055;
      return Math.round(Math.max(0, Math.min(1, out)) * 255)
        .toString(16)
        .padStart(2, '0');
    })
    .join('');
}

function colorOf(fragment: string, ctx: PptxStyleContext): string | undefined {
  const tint = Number(fragment.match(/<a:tint\b[^>]*\bval="(\d+)"/)?.[1]);
  const hex = resolveColor(tint ? fragment.replace(/<a:tint\b[^>]*\/>/g, '') : fragment, ctx);
  if (!hex) return undefined;
  const out = tint ? tintLinear(hex, tint / 100000) : hex;
  const alpha = Number(fragment.match(/<a:alpha\b[^>]*\bval="(\d+)"/)?.[1] ?? 100000);
  return `#${out}${alpha < 100000 ? Math.round((alpha / 100000) * 255).toString(16).padStart(2, '0') : ''}`;
}

/** Umplerea: culoare, null = „fără”, undefined = nu spune nimic. */
function fillOf(xml: string, ctx: PptxStyleContext): string | null | undefined {
  for (const child of childElements(xml)) {
    if (child.name === 'a:noFill') return null;
    if (child.name === 'a:solidFill') return colorOf(child.xml, ctx) ?? null;
    if (child.name === 'a:gradFill') {
      // Nu desenăm degradeuri: media opririlor.
      const stops = [...child.xml.matchAll(/<a:gs\b[^>]*>([\s\S]*?)<\/a:gs>/g)]
        .map((m) => colorOf(m[1], ctx))
        .filter((c): c is string => Boolean(c));
      if (stops.length === 0) return null;
      const avg = [1, 3, 5].map((i) => Math.round(stops.reduce((s, c) => s + parseInt(c.slice(i, i + 2), 16), 0) / stops.length));
      return `#${avg.map((v) => v.toString(16).padStart(2, '0')).join('')}`;
    }
    if (child.name === 'a:blipFill' || child.name === 'a:pattFill') return null;
  }
  return undefined;
}

/** Degradeul propriu al celulei: cum se desenează și XML-ul care se scrie la loc. */
function cellGradient(tcPrInner: string, ctx: PptxStyleContext, fill: string): SlideTableCell['gradient'] {
  const xml = childElements(tcPrInner).find((c) => c.name === 'a:gradFill')?.xml;
  const read = xml ? readFillElement(xml, { style: ctx, scale: 1 }) : undefined;
  if (read?.paint?.type !== 'gradient') return undefined;
  const { kind, angle, stops } = read.paint;
  const list = stops.map((s) => `${s.color} ${Math.round(s.pos * 100)}%`).join(', ');
  return {
    css: kind === 'linear' ? `linear-gradient(${angle + 90}deg, ${list})` : `radial-gradient(circle, ${list})`,
    xml: read.xml,
    was: fill,
  };
}

/** `<a:ln>` / `<a:lnL>`: linia, null = fără. */
function borderOf(xml: string, ctx: PptxStyleContext, pxPerEmu: number): SlideTableBorder | null {
  const inner = innerXml(xml);
  if (/<a:noFill\b/.test(inner)) return null;
  const fill = fillOf(inner, ctx);
  const w = Number(attrOf(xml.slice(0, xml.indexOf('>') + 1), 'w') ?? 12700);
  if (!fill || w <= 0) return null;
  return { color: fill, width: Math.max(0.5, Math.round(w * pxPerEmu * 100) / 100) };
}

// ---- citirea ----

export interface TableReadOptions {
  ctx: PptxStyleContext;
  /** `ppt/tableStyles.xml`. */
  tableStyles: string | undefined;
  pxPerEmu: number;
  /** HTML-ul textului unei celule; `style` = ce cere stilul de tabel. */
  text: (cellSp: string, style: PptxParaStyle) => string;
}

interface Flags {
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  bandRow: boolean;
  bandCol: boolean;
}

interface Region {
  name: string;
  /** Marginile zonei pe care stă celula: pentru ele se ia linia de contur, altfel cea dintre celule. */
  edge: Record<Side, boolean>;
}

/** Zonele stilului care ating celula, de la cea mai generală la cea mai precisă. */
function regionsOf(f: Flags, row: number, col: number, rows: number, cols: number): Region[] {
  const isFirstRow = f.firstRow && row === 0;
  const isLastRow = f.lastRow && row === rows - 1;
  const isFirstCol = f.firstCol && col === 0;
  const isLastCol = f.lastCol && col === cols - 1;
  const wholeEdge = { top: row === 0, bottom: row === rows - 1, left: col === 0, right: col === cols - 1 };
  const out: Region[] = [{ name: 'wholeTbl', edge: wholeEdge }];
  if (f.bandCol && !isFirstCol && !isLastCol) {
    const n = col - (f.firstCol ? 1 : 0);
    out.push({ name: n % 2 === 0 ? 'band1V' : 'band2V', edge: { ...wholeEdge, left: true, right: true } });
  }
  if (f.bandRow && !isFirstRow && !isLastRow) {
    const n = row - (f.firstRow ? 1 : 0);
    out.push({ name: n % 2 === 0 ? 'band1H' : 'band2H', edge: { ...wholeEdge, top: true, bottom: true } });
  }
  const column = { ...wholeEdge, left: true, right: true };
  const across = { ...wholeEdge, top: true, bottom: true };
  if (isLastCol) out.push({ name: 'lastCol', edge: column });
  if (isFirstCol) out.push({ name: 'firstCol', edge: column });
  if (isLastRow) out.push({ name: 'lastRow', edge: across });
  if (isFirstRow) out.push({ name: 'firstRow', edge: across });
  return out;
}

export function readTable(tbl: string, opts: TableReadOptions): Pick<SlideTableBox, 'cols' | 'rows'> | null {
  const { ctx, pxPerEmu } = opts;
  const px = (emu: number) => Math.round(emu * pxPerEmu * 100) / 100;
  const cols = [...tbl.matchAll(/<a:gridCol\b([^>]*?)\/?>/g)].map((m) => px(Number(attrOf(m[1], 'w') ?? 0)));
  const trs = childElements(innerXml(tbl)).filter((c) => c.name === 'a:tr');
  if (cols.length === 0 || trs.length === 0) return null;

  const tblPr = tbl.match(/<a:tblPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:tblPr>)/);
  const on = (name: string) => ['1', 'true'].includes(attrOf(tblPr?.[1], name) ?? '');
  const flags: Flags = {
    firstRow: on('firstRow'),
    lastRow: on('lastRow'),
    firstCol: on('firstCol'),
    lastCol: on('lastCol'),
    bandRow: on('bandRow'),
    bandCol: on('bandCol'),
  };
  const style = tableStyleXml(opts.tableStyles, tblPr?.[2]?.match(/<a:tableStyleId>([^<]+)</)?.[1]?.trim());

  const rows = trs.map((tr, r) => {
    const tcs = childElements(innerXml(tr.xml)).filter((c) => c.name === 'a:tc');
    const cells: SlideTableCell[] = [];
    for (let c = 0; c < cols.length; c++) {
      const tc = tcs[c]?.xml ?? '';
      const head = tc.slice(0, tc.indexOf('>') + 1);
      if (['1', 'true'].includes(attrOf(head, 'hMerge') ?? '') || ['1', 'true'].includes(attrOf(head, 'vMerge') ?? '')) {
        cells.push({ html: '', covered: true });
        continue;
      }
      const colSpan = Math.max(1, Math.min(cols.length - c, Number(attrOf(head, 'gridSpan') ?? 1) || 1));
      const rowSpan = Math.max(1, Math.min(trs.length - r, Number(attrOf(head, 'rowSpan') ?? 1) || 1));

      // Stilul de tabel: fiecare zonă mai precisă trece peste cele generale.
      let fill: string | null | undefined;
      const text: PptxParaStyle = {};
      const lines: (SlideTableBorder | null)[] = [null, null, null, null];
      for (const region of regionsOf(flags, r, c, trs.length, cols.length)) {
        const xml = element(style, region.name);
        if (!xml) continue;
        const tx = xml.match(/<a:tcTxStyle\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:tcTxStyle>)/);
        if (tx) {
          if (attrOf(tx[1], 'b') === 'on') text.bold = true;
          if (attrOf(tx[1], 'i') === 'on') text.italic = true;
          const color = colorOf((tx[2] ?? '').replace(/<a:fontRef\b[^>]*?(?:\/>|>[\s\S]*?<\/a:fontRef>)/g, ''), ctx);
          if (color) text.color = color.slice(1, 7);
        }
        const tcStyle = element(xml, 'tcStyle') ?? '';
        const own = element(tcStyle, 'fill');
        if (own) fill = fillOf(innerXml(own), ctx);
        const bdr = element(tcStyle, 'tcBdr') ?? '';
        SIDES.forEach((side, i) => {
          const horizontal = side === 'top' || side === 'bottom';
          const name = region.edge[side] ? side : horizontal ? 'insideH' : 'insideV';
          const ln = element(element(bdr, name) ?? '', 'ln');
          if (ln) lines[i] = borderOf(ln, ctx, pxPerEmu);
        });
      }

      // Ce spune celula însăși trece peste stil.
      const tcPr = tc.match(/<a:tcPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:tcPr>)/);
      const tcPrInner = tcPr?.[2] ?? '';
      const ownFill = fillOf(tcPrInner, ctx);
      if (ownFill !== undefined) fill = ownFill;
      SIDES.forEach((side, i) => {
        const ln = element(tcPrInner, CELL_LINES[side]);
        if (ln) lines[i] = borderOf(ln, ctx, pxPerEmu);
      });
      const gradient = fill ? cellGradient(tcPrInner, ctx, fill) : undefined;
      const inset = (name: string, fallback: number) => px(Number(attrOf(tcPr?.[1], name) ?? fallback));
      const anchor = attrOf(tcPr?.[1], 'anchor');

      const body = tc.match(/<a:txBody\b[^>]*>([\s\S]*?)<\/a:txBody>/)?.[1];
      cells.push({
        html: body ? opts.text(`<p:sp><p:txBody>${body}</p:txBody></p:sp>`, text) : '',
        ...(fill ? { fill } : {}),
        ...(gradient ? { gradient } : {}),
        ...(text.color ? { color: `#${text.color}` } : {}),
        ...(lines.some(Boolean) ? { borders: lines } : {}),
        insets: [inset('marT', 45720), inset('marR', 91440), inset('marB', 45720), inset('marL', 91440)],
        ...(anchor === 'ctr' ? { valign: 'middle' as const } : anchor === 'b' ? { valign: 'bottom' as const } : {}),
        ...(colSpan > 1 ? { colSpan } : {}),
        ...(rowSpan > 1 ? { rowSpan } : {}),
      });
    }
    return { h: px(Number(attrOf(tr.xml.slice(0, tr.xml.indexOf('>') + 1), 'h') ?? 0)), cells };
  });

  return { cols, rows };
}

// ---- scrierea ----

const hex6 = (c: string) => c.slice(1, 7).toUpperCase();
const transparency = (c: string) =>
  c.length === 9 ? Math.round((1 - parseInt(c.slice(7, 9), 16) / 255) * 1000) / 10 : 0;

/** Lățimile coloanelor și înălțimile rândurilor la mărimea actuală a casetei, în px. */
export function tableSizes(box: SlideTableBox): { cols: number[]; rows: number[] } {
  const sum = (a: number[]) => a.reduce((s, v) => s + v, 0) || 1;
  const kx = box.w / sum(box.cols);
  const ky = box.h / sum(box.rows.map((r) => r.h));
  return { cols: box.cols.map((c) => c * kx), rows: box.rows.map((r) => r.h * ky) };
}

export function addTableToSlide(
  slide: PptxGenJS.Slide,
  box: SlideTableBox,
  ppi: number,
  /** Bucățile de text ale unei celule, în termenii pptxgenjs. */
  textOf: (cell: SlideTableCell) => PptxGenJS.TextProps[],
): void {
  const sizes = tableSizes(box);
  const rows = box.rows.map((row) =>
    row.cells
      .filter((cell) => !cell.covered)
      .map((cell) => {
        const text = textOf(cell);
        const insets = cell.insets ?? [5, 10, 5, 10];
        const options: PptxGenJS.TableCellProps = {
          margin: insets.map((v) => v / ppi) as [number, number, number, number],
          valign: cell.valign ?? 'top',
          border: [0, 1, 2, 3].map((i) => {
            const b = cell.borders?.[i];
            return b
              ? { type: 'solid' as const, color: hex6(b.color), pt: Math.round(((b.width * 72) / ppi) * 100) / 100 }
              : { type: 'none' as const };
          }) as PptxGenJS.TableCellProps['border'],
          ...(cell.fill
            ? {
                fill: {
                  color: hex6(cell.fill),
                  ...(transparency(cell.fill) > 0 ? { transparency: transparency(cell.fill) } : {}),
                },
              }
            : {}),
          ...(cell.colSpan ? { colspan: cell.colSpan } : {}),
          ...(cell.rowSpan ? { rowspan: cell.rowSpan } : {}),
        };
        return { text: text.length > 0 ? text : '', options } as PptxGenJS.TableCell;
      }),
  );
  slide.addTable(rows, {
    x: box.x / ppi,
    y: box.y / ppi,
    w: box.w / ppi,
    colW: sizes.cols.map((c) => c / ppi),
    rowH: sizes.rows.map((r) => r / ppi),
    autoPage: false,
  });
}
