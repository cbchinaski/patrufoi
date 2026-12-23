/**
 * Citește din .xlsx ce Tabelul doar afișează: imagini și forme, formatare condiționată, stiluri de tabel.
 * Nu scrie nimic; foile au aceleași id-uri ca la `xlsx_read` (`sheet-N`, în ordinea din registru).
 */
import fs from 'node:fs/promises';
import pathLib from 'node:path';
import JSZip from 'jszip';
import type { SheetExtras, SheetExtrasSheet, SheetTableInfo } from '../shared/sheet-extras';
import type { SheetSpan } from '../shared/types';
import { els, parseXml, type XEl } from './xml-tree';
import { attr, child, children, DEFAULT_THEME, local, makePalette, readTheme, truthy } from './sheet-extras-color';
import { parseRanges, readCustomTableStyles, readDxf, readRules } from './sheet-extras-rules';
import { readDrawing, type SheetMetrics } from './sheet-extras-drawing';

/** Transformă un WMF/EMF în PNG; `null` dacă nu poate. */
export type MetafileConverter = (data: Uint8Array) => Promise<Uint8Array | null>;

const LAST_ROW = 1_048_575;
const MAX_MEDIA_BYTES = 40 * 1024 * 1024;

const MIME: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.bmp': 'image/bmp',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
};

interface Rel {
  type: string;
  target: string;
}

async function readRels(zip: JSZip, part: string): Promise<Map<string, Rel>> {
  const dir = pathLib.posix.dirname(part);
  const xml = await zip.file(`${dir}/_rels/${pathLib.posix.basename(part)}.rels`)?.async('string');
  const out = new Map<string, Rel>();
  if (!xml) return out;
  for (const rel of children(els(parseXml(xml)).find((e) => local(e.name) === 'Relationships'), 'Relationship')) {
    const target = attr(rel, 'Target') ?? '';
    if (attr(rel, 'TargetMode') === 'External') continue;
    out.set(attr(rel, 'Id') ?? '', {
      type: attr(rel, 'Type') ?? '',
      target: target.startsWith('/') ? target.slice(1) : pathLib.posix.join(dir, target),
    });
  }
  return out;
}

async function readPart(zip: JSZip, part: string): Promise<XEl | undefined> {
  const xml = await zip.file(part)?.async('string');
  if (!xml) return undefined;
  return els(parseXml(xml)).find((e) => !e.name.startsWith('?'));
}

interface SheetRows {
  heights: Record<number, number>;
  fixed: Record<number, number>;
  /** Rândurile scrise în foaie: cele ascunse și cele vizibile. */
  hidden: Set<number>;
  shown: Set<number>;
}

/** Foaia fără celule (care pot fi sute de mii), plus rândurile din ele. */
function splitSheet(xml: string): { rest: string; rows: SheetRows } {
  const rows: SheetRows = { heights: {}, fixed: {}, hidden: new Set(), shown: new Set() };
  const data = /<((?:\w+:)?sheetData)\b[^>]*?(?:\/>|>[\s\S]*?<\/\1>)/.exec(xml);
  if (!data) return { rest: xml, rows };
  for (const tag of data[0].matchAll(/<(?:\w+:)?row\b([^>]*)>/g)) {
    const r = /\sr="(\d+)"/.exec(tag[1]);
    if (!r) continue;
    const at = Number(r[1]) - 1;
    const ht = /\sht="([\d.]+)"/.exec(tag[1]);
    const custom = /\scustomHeight="(?:1|true)"/.test(tag[1]);
    const none = Boolean(ht && custom && Number(ht[1]) === 0);
    (none || /\shidden="(?:1|true)"/.test(tag[1]) ? rows.hidden : rows.shown).add(at);
    if (!ht || none) continue;
    const px = Math.round((Number(ht[1]) * 4) / 3);
    rows.heights[at] = px;
    if (custom) rows.fixed[at] = px;
  }
  return { rest: xml.slice(0, data.index) + xml.slice(data.index + data[0].length), rows };
}

function toSpans(sorted: Iterable<number>): SheetSpan[] {
  const out: SheetSpan[] = [];
  for (const at of sorted) {
    const last = out[out.length - 1];
    if (last && last[1] === at - 1) last[1] = at;
    else out.push([at, at]);
  }
  return out;
}

/** Tot ce nu e în `shown`: foaia cu `zeroHeight` ascunde rândurile nescrise. */
function gapsOf(shown: Set<number>): SheetSpan[] {
  const out: SheetSpan[] = [];
  let next = 0;
  for (const [a, b] of [...toSpans([...shown].sort((x, y) => x - y)), [LAST_ROW + 1, LAST_ROW + 1]]) {
    if (a > next) out.push([next, a - 1]);
    next = b + 1;
  }
  return out;
}

function metricsOf(
  root: XEl,
  rows: SheetRows,
): { metrics: SheetMetrics } & Pick<SheetExtrasSheet, 'colWidths' | 'hiddenRows' | 'hiddenCols'> {
  const format = child(root, 'sheetFormatPr');
  const baseWidth = Number(attr(format, 'defaultColWidth') ?? 0) ||
    // Ca Excel: lățimea de bază plus marginile, rotunjită la un multiplu de 8 pixeli.
    (Math.ceil((Number(attr(format, 'baseColWidth') ?? 8) * 7 + 5) / 8) * 8) / 7;
  const defaultRow = Math.round((Number(attr(format, 'defaultRowHeight') ?? 15) * 4) / 3) || 20;
  const zeroHeight = truthy(attr(format, 'zeroHeight'), false);
  const widths: Record<number, number> = {};
  const colWidths: Record<number, number> = {};
  const hiddenCols = new Set<number>();
  for (const col of children(child(root, 'cols'), 'col')) {
    // O coloană fără lățime sau cu lățimea zero e ascunsă; afișată, o ia pe cea a foii.
    const width = Number(attr(col, 'width') ?? 0);
    const min = Number(attr(col, 'min'));
    const max = Math.min(Number(attr(col, 'max')), min + 256);
    if (!Number.isFinite(width)) continue;
    const hidden = width === 0 || truthy(attr(col, 'hidden'), false);
    for (let c = min; c <= max; c++) {
      if (hidden) hiddenCols.add(c - 1);
      if (width === 0) continue;
      widths[c - 1] = width;
      // Aceeași regulă ca la citirea foii: lățimea implicită nu ajunge în model.
      if (truthy(attr(col, 'customWidth'), false) || Math.abs(width - 8.43) > 0.05) colWidths[c - 1] = width;
    }
  }
  return {
    metrics: {
      colWidth: (c, full) => (!full && hiddenCols.has(c) ? 0 : Math.round((widths[c] ?? baseWidth) * 7)),
      rowHeight: (r, full) =>
        !full && (zeroHeight ? !rows.shown.has(r) : rows.hidden.has(r)) ? 0 : (rows.heights[r] ?? defaultRow),
    },
    colWidths,
    hiddenRows: zeroHeight ? gapsOf(rows.shown) : toSpans([...rows.hidden].sort((a, b) => a - b)),
    hiddenCols: toSpans([...hiddenCols].sort((a, b) => a - b)),
  };
}

function readTable(root: XEl, custom: Map<string, Record<string, ReturnType<typeof readDxf>>>): SheetTableInfo | null {
  const [range] = parseRanges(attr(root, 'ref') ?? '');
  if (!range) return null;
  const info = child(root, 'tableStyleInfo');
  const styleName = attr(info, 'name');
  const flag = (name: string) => truthy(attr(info, name), false);
  return {
    range,
    headerRows: Number(attr(root, 'headerRowCount') ?? 1),
    totalsRows: Number(attr(root, 'totalsRowCount') ?? 0),
    ...(styleName ? { styleName } : {}),
    ...(styleName && custom.has(styleName) ? { custom: custom.get(styleName) } : {}),
    firstColumn: flag('showFirstColumn'),
    lastColumn: flag('showLastColumn'),
    rowStripes: flag('showRowStripes'),
    columnStripes: flag('showColumnStripes'),
  };
}

export async function readSheetExtras(filePath: string, convert?: MetafileConverter): Promise<SheetExtras> {
  const zip = await JSZip.loadAsync(await fs.readFile(filePath));
  const extras: SheetExtras = { sheets: {}, media: {}, theme: DEFAULT_THEME.slice(0, 10) };

  const rootRels = await readRels(zip, '');
  const bookPart =
    [...rootRels.values()].find((r) => r.type.endsWith('/officeDocument'))?.target ?? 'xl/workbook.xml';
  const book = await readPart(zip, bookPart);
  const bookRels = await readRels(zip, bookPart);
  const relTarget = (suffix: string, fallback: string) =>
    [...bookRels.values()].find((r) => r.type.endsWith(suffix))?.target ?? fallback;
  const theme = readTheme(
    await readPart(zip, relTarget('/theme', 'xl/theme/theme1.xml')).then((e) => (e ? { name: '', attrs: '', kids: [e], empty: false } : undefined)),
  );
  extras.theme = theme.slice(0, 10);
  const styles = await readPart(zip, relTarget('/styles', 'xl/styles.xml'));
  const palette = makePalette(theme, styles);
  const dxfs = children(child(styles, 'dxfs'), 'dxf').map((d) => readDxf(d, palette));
  const customStyles = readCustomTableStyles(styles, dxfs);

  const addMedia = async (part: string): Promise<string | undefined> => {
    if (extras.media[part]) return part;
    const file = zip.file(part);
    if (!file) return undefined;
    let data: Uint8Array = await file.async('uint8array');
    let mime: string | null = MIME[pathLib.posix.extname(part).toLowerCase()] ?? null;
    if (/\.(wmf|emf)$/i.test(part) && convert) {
      const png = await convert(data).catch(() => null);
      if (png) {
        data = png;
        mime = 'image/png';
      }
    }
    extras.media[part] = mime && data.length <= MAX_MEDIA_BYTES ? { mime, data } : { mime: null };
    return part;
  };

  const sheets = children(child(book, 'sheets'), 'sheet');
  for (const [index, sheet] of sheets.entries()) {
    const rel = bookRels.get(attr(sheet, 'r:id') ?? '');
    if (!rel || !rel.type.endsWith('/worksheet')) continue;
    // O foaie care nu se poate citi nu le strică pe celelalte.
    try {
      const xml = await zip.file(rel.target)?.async('string');
      if (!xml) continue;
      const { rest, rows } = splitSheet(xml);
      const root = els(parseXml(rest)).find((e) => local(e.name) === 'worksheet');
      if (!root) continue;
      const { metrics, ...grid } = metricsOf(root, rows);
      const rels = await readRels(zip, rel.target);
      const out: SheetExtrasSheet = {
        drawings: [],
        rules: readRules(root, dxfs, palette),
        tables: [],
        ...grid,
        rowHeights: rows.fixed,
      };

      for (const part of children(child(root, 'tableParts'), 'tablePart')) {
        const target = rels.get(attr(part, 'r:id') ?? '')?.target;
        const table = target ? await readPart(zip, target) : undefined;
        const info = table && readTable(table, customStyles);
        if (info) out.tables.push(info);
      }

      const drawingRel = rels.get(attr(child(root, 'drawing'), 'r:id') ?? '');
      const drawingXml = drawingRel && (await zip.file(drawingRel.target)?.async('string'));
      if (drawingRel && drawingXml) {
        const drawingRels = await readRels(zip, drawingRel.target);
        const used = new Map<string, string>();
        for (const [id, r] of drawingRels) {
          if (r.type.endsWith('/image') && drawingXml.includes(`"${id}"`)) {
            const key = await addMedia(r.target);
            if (key) used.set(id, key);
          }
        }
        out.drawings = readDrawing(parseXml(drawingXml), metrics, palette, (id) => used.get(id));
      }

      if (out.drawings.length || out.rules.length || out.tables.length) {
        extras.sheets[`sheet-${index + 1}`] = out;
      }
    } catch (err) {
      console.warn('Foaie fără afișare suplimentară:', rel.target, err);
    }
  }
  return extras;
}
