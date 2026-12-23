/**
 * Tabelele pivot dintr-un .xlsx, în forma din model. Cele pe care nu le înțelegem întreg vin cu
 * `foreign`: se afișează ca celule, sunt ferite de modificări și rămân neatinse în fișier.
 */
import fs from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import type { PivotAxisField, PivotDateGroup, PivotValueField, SheetPivot } from '../shared/types';
import { all, child, parseXml } from './ooxml-chart-losses';

type XmlNode = ReturnType<typeof parseXml>;

export interface SheetPivotRead {
  sheet: string;
  pivot: SheetPivot;
}

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const decode = (text: string) =>
  text.replace(/&(#x?[0-9a-f]+|amp|lt|gt|quot|apos);/gi, (_, e: string) =>
    e[0] !== '#'
      ? ENTITIES[e.toLowerCase()]
      : String.fromCodePoint(e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1))),
  );

function attr(node: XmlNode | undefined, name: string): string | undefined {
  const found = node?.attrs.match(new RegExp(`(?:^|\\s)${name}\\s*=\\s*(["'])([\\s\\S]*?)\\1`));
  return found ? decode(found[2]) : undefined;
}

const isTrue = (value: string | undefined) => value === '1' || value === 'true';

async function xmlOf(zip: JSZip, part: string): Promise<XmlNode | null> {
  const file = zip.file(part);
  return file ? parseXml(await file.async('string')) : null;
}

/** Relațiile unei părți: id, tip și calea din pachet. */
async function relsOf(zip: JSZip, part: string): Promise<{ id: string; type: string; target: string }[]> {
  const dir = path.posix.dirname(part);
  const doc = await xmlOf(zip, `${dir}/_rels/${path.posix.basename(part)}.rels`);
  if (!doc) return [];
  return all(doc, 'Relationship').map((r) => {
    const target = attr(r, 'Target') ?? '';
    return {
      id: attr(r, 'Id') ?? '',
      type: attr(r, 'Type') ?? '',
      target: target.startsWith('/') ? target.slice(1) : path.posix.join(dir, target),
    };
  });
}

function cellRef(text: string): { row: number; col: number } | null {
  const found = /^\$?([A-Z]+)\$?(\d+)$/i.exec(text);
  if (!found) return null;
  let col = 0;
  for (const letter of found[1].toUpperCase()) col = col * 26 + letter.charCodeAt(0) - 64;
  return { row: Number(found[2]) - 1, col: col - 1 };
}

function rangeRef(text: string) {
  const [first, last = first] = text.split(':').map(cellRef);
  return first && last ? { minRow: first.row, maxRow: last.row, minCol: first.col, maxCol: last.col } : null;
}

const GROUPS: Record<string, PivotDateGroup> = { months: 'month', quarters: 'quarter', years: 'year' };
const AGGS = new Set(['sum', 'count', 'countNums', 'average', 'min', 'max', 'product']);
const SHOW_AS: Record<string, PivotValueField['showAs']> = {
  normal: undefined,
  percentOfTotal: 'percentTotal',
  percentOfRow: 'percentRow',
  percentOfCol: 'percentCol',
};

interface CacheField {
  name: string;
  column: number;
  group?: PivotDateGroup;
  /** Cheile elementelor, în ordinea din cache (la grupări, din `groupItems`). */
  keys: (string | null)[];
}

function itemKeyOf(node: XmlNode): string {
  const value = attr(node, 'v') ?? '';
  switch (node.name) {
    case 's':
      return `s:${value.toLocaleLowerCase('ro')}`;
    case 'n':
      return `n:${Number(value)}`;
    case 'd':
      return `n:${Date.parse(`${value}Z`) / 86_400_000 + 25569}`;
    case 'b':
      return `b:${isTrue(value) ? 1 : 0}`;
    case 'e':
      return `e:${value}`;
    default:
      return 'm';
  }
}

/** `null` = cache-ul are ceva ce nu știm reface. */
function cacheFields(doc: XmlNode): CacheField[] | null {
  if (all(doc, 'calculatedItems').length || all(doc, 'calculatedMembers').length) return null;
  const list = child(child(doc, 'pivotCacheDefinition'), 'cacheFields');
  const out: CacheField[] = [];
  let columns = 0;
  for (const node of list?.children ?? []) {
    if (node.name !== 'cacheField') continue;
    if (attr(node, 'formula') !== undefined) return null;
    const name = attr(node, 'name') ?? '';
    const derived = attr(node, 'databaseField') === '0';
    const group = child(node, 'fieldGroup');
    const range = child(group, 'rangePr');
    if (child(group, 'discretePr')) return null;
    let column = derived ? Number(attr(group, 'base') ?? -1) : columns++;
    if (column < 0) return null;
    let by: PivotDateGroup | undefined;
    let keys: (string | null)[];
    if (range) {
      by = GROUPS[attr(range, 'groupBy') ?? ''];
      if (!by) return null;
      column = Number(attr(group, 'base') ?? column);
      const unit = by;
      keys = (child(group, 'groupItems')?.children ?? []).map((item, x, items) => {
        if (x === 0 || x === items.length - 1) return null;
        return unit === 'month' ? `mo:${x}` : unit === 'quarter' ? `q:${x}` : `y:${attr(item, 'v')}`;
      });
    } else {
      keys = (child(node, 'sharedItems')?.children ?? []).map(itemKeyOf);
    }
    out.push({ name, column, ...(by ? { group: by } : {}), keys });
  }
  return out;
}

function axisField(node: XmlNode, cache: CacheField, names: string[]): PivotAxisField | null {
  const items = (child(node, 'items')?.children ?? []).filter((i) => attr(i, 't') === undefined);
  const hidden = items
    .filter((i) => isTrue(attr(i, 'h')))
    .map((i) => cache.keys[Number(attr(i, 'x') ?? 0)])
    .filter((k): k is string => k != null);
  const sortType = attr(node, 'sortType');
  let sort: PivotAxisField['sort'];
  if (sortType === 'ascending' || sortType === 'descending') {
    const scope = child(node, 'autoSortScope');
    const by = scope ? attr(all(scope, 'x')[0], 'v') : undefined;
    sort = { by: scope ? Number(by ?? 0) : 'label', desc: sortType === 'descending' };
  }
  const name = names[cache.column];
  if (name === undefined) return null;
  return {
    field: name,
    ...(cache.group ? { group: cache.group } : {}),
    ...(hidden.length ? { hidden } : {}),
    ...(sort ? { sort } : {}),
  };
}

type Definition = Pick<
  SheetPivot,
  'source' | 'rows' | 'cols' | 'filters' | 'values' | 'rowGrand' | 'colGrand' | 'subtotals'
> & { sheetName: string };

/** `null` = tabel doar de afișat. */
function understand(table: XmlNode, cacheDoc: XmlNode | null): Definition | null {
  const root = child(table, 'pivotTableDefinition');
  const cacheRoot = child(cacheDoc ?? undefined, 'pivotCacheDefinition');
  const source = child(cacheRoot, 'cacheSource');
  const sheetSource = child(source, 'worksheetSource');
  if (!root || !cacheDoc || attr(source, 'type') !== 'worksheet') return null;
  const area = rangeRef(attr(sheetSource, 'ref') ?? '');
  const sheetName = attr(sheetSource, 'sheet');
  if (!area || !sheetName || attr(sheetSource, 'id') !== undefined) return null;
  if (isTrue(attr(root, 'dataOnRows')) || child(root, 'filters') || child(root, 'formats')?.children.length) return null;
  const cache = cacheFields(cacheDoc);
  if (!cache) return null;
  const names: string[] = [];
  for (const field of cache) if (names[field.column] === undefined) names[field.column] = field.name;
  const fields = (child(root, 'pivotFields')?.children ?? []).filter((f) => f.name === 'pivotField');
  if (fields.length !== cache.length) return null;

  const list = (tag: string) => (child(root, tag)?.children ?? []).map((f) => Number(attr(f, 'x') ?? attr(f, 'fld')));
  const axis = (indices: number[]) => {
    const out = indices.map((i) => (fields[i] && cache[i] ? axisField(fields[i], cache[i], names) : null));
    return out.every((f) => f !== null) ? (out as PivotAxisField[]) : null;
  };
  const colIndices = list('colFields');
  if (colIndices.includes(-2) && colIndices.indexOf(-2) !== colIndices.length - 1) return null;
  const rows = axis(list('rowFields'));
  const cols = axis(colIndices.filter((i) => i !== -2));
  const pages = child(root, 'pageFields')?.children ?? [];
  const filters = axis(pages.map((p) => Number(attr(p, 'fld'))));
  if (!rows || !cols || !filters) return null;
  for (let p = 0; p < pages.length; p++) {
    const chosen = attr(pages[p], 'item');
    if (chosen === undefined) continue;
    // O singură alegere în filtru: toate celelalte elemente sunt ascunse.
    const index = Number(attr(pages[p], 'fld'));
    const items = (child(fields[index], 'items')?.children ?? []).filter((i) => attr(i, 't') === undefined);
    filters[p].hidden = items
      .filter((_, i) => i !== Number(chosen))
      .map((i) => cache[index].keys[Number(attr(i, 'x') ?? 0)])
      .filter((k): k is string => k != null);
  }

  const values: PivotValueField[] = [];
  for (const data of child(root, 'dataFields')?.children ?? []) {
    const agg = attr(data, 'subtotal') ?? 'sum';
    const show = attr(data, 'showDataAs') ?? 'normal';
    const field = cache[Number(attr(data, 'fld'))];
    if (!AGGS.has(agg) || !(show in SHOW_AS) || !field || field.group) return null;
    const showAs = SHOW_AS[show];
    const name = attr(data, 'name');
    values.push({ field: field.name, agg: agg as PivotValueField['agg'], ...(showAs ? { showAs } : {}), ...(name ? { name } : {}) });
  }
  const outer = [...list('rowFields').slice(0, -1), ...colIndices.filter((i) => i !== -2).slice(0, -1)];
  return {
    sheetName,
    source: { sheet: sheetName, ...area },
    rows,
    cols,
    filters,
    values,
    rowGrand: attr(root, 'rowGrandTotals') !== '0',
    colGrand: attr(root, 'colGrandTotals') !== '0',
    subtotals: !outer.some((i) => attr(fields[i], 'defaultSubtotal') === '0'),
  };
}

export async function readSheetPivots(data: Buffer): Promise<SheetPivotRead[]> {
  const zip = await JSZip.loadAsync(data);
  const workbook = await xmlOf(zip, 'xl/workbook.xml');
  if (!workbook) return [];
  const bookRels = await relsOf(zip, 'xl/workbook.xml');
  const sliced = bookRels.some((r) => /\/(slicerCache|timelineCache)$/i.test(r.type));
  const out: SheetPivotRead[] = [];
  for (const sheet of all(workbook, 'sheet')) {
    const name = attr(sheet, 'name');
    const part = bookRels.find((r) => r.id === (attr(sheet, 'r:id') ?? attr(sheet, 'id')))?.target;
    if (!name || !part) continue;
    for (const rel of await relsOf(zip, part)) {
      if (!rel.type.endsWith('/pivotTable')) continue;
      const table = await xmlOf(zip, rel.target);
      const root = child(table ?? undefined, 'pivotTableDefinition');
      const location = child(root, 'location');
      const place = rangeRef(attr(location, 'ref') ?? '');
      if (!table || !root || !place) continue;
      const cachePart = (await relsOf(zip, rel.target)).find((r) => r.type.endsWith('/pivotCacheDefinition'));
      const definition = sliced
        ? null
        : understand(table, cachePart ? await xmlOf(zip, cachePart.target) : null);
      const pages = child(root, 'pageFields')?.children.length ?? 0;
      // Zona de filtre stă deasupra tabelului, despărțită de un rând gol.
      const above = pages > 0 && place.minRow > pages ? pages + 1 : 0;
      const anchor = { row: place.minRow - above, col: place.minCol };
      const size = { rows: place.maxRow - anchor.row + 1, cols: Math.max(place.maxCol - anchor.col + 1, pages ? 2 : 1) };
      const base = {
        id: `file-${out.length + 1}`,
        name: attr(root, 'name') ?? `Pivot ${out.length + 1}`,
        anchor,
        size,
        fromFile: { part: rel.target },
      };
      if (definition) {
        const { sheetName: _, ...rest } = definition;
        out.push({ sheet: name, pivot: { ...base, ...rest } });
      } else {
        out.push({
          sheet: name,
          pivot: {
            ...base,
            foreign: true,
            source: { sheet: '', minRow: 0, maxRow: 0, minCol: 0, maxCol: 0 },
            rows: [],
            cols: [],
            filters: [],
            values: [],
            rowGrand: true,
            colGrand: true,
            subtotals: true,
          },
        });
      }
    }
  }
  return out;
}

export async function readSheetPivotsFile(filePath: string): Promise<SheetPivotRead[]> {
  return readSheetPivots(await fs.readFile(filePath));
}
