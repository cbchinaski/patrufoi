/**
 * Tabel cu altă formă (coloane sau rânduri adăugate ori șterse, celule unite ori despărțite): se lucrează
 * pe grila din XML. Celula păstrată își ține `w:tc`, rândul își ține `w:tr`, iar `tblPr` rămâne cum era.
 */
import { TCPR_ORDER } from './docx-patch-check';
import { trueWidths } from './docx-tables';
import { allParas, stable, type Item, type ParaItem, type TableItem } from './docx-patch-model';
import { clone, el, els, findEls, getAttr, isEl, kidOf, named, setAttr, setChild, type XEl } from './xml-tree';

type Cell = TableItem['rows'][number]['cells'][number];

export interface TableHost {
  /** Celula din fișier a paragrafelor date, în tabelul acesta. */
  cellElement(items: Item[], tbl: XEl): XEl | undefined;
  /** Conținutul unei celule păstrate. */
  fill(tc: XEl, base: Item[], next: Item[]): void;
  /** Conținutul unei celule noi, după paragraful vecinului. */
  fillNew(tc: XEl, items: Item[], model: XEl | undefined, modelBase: ParaItem | undefined): void;
  /** Ce trebuie păstrat din paragrafele scoase (semne de domeniu, capete de câmp). */
  leftovers(removed: XEl[]): Map<XEl, XEl[]>;
  /** Lățimea dintre margini, în twips. */
  usable: number;
}

const RANGE = /^w:(bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|permStart|permEnd)$/;

export const TBLPR_ORDER = [
  'w:tblStyle', 'w:tblpPr', 'w:tblOverlap', 'w:bidiVisual', 'w:tblStyleRowBandSize', 'w:tblStyleColBandSize', 'w:tblW',
  'w:jc', 'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders', 'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook',
  'w:tblCaption', 'w:tblDescription', 'w:tblPrChange',
] as const;

const TRPR_DROP = /^w:(gridBefore|gridAfter|wBefore|wAfter|ins|del|trPrChange)$/;

const num = (node: XEl | undefined, attr = 'w:val') => Number(getAttr(node, attr)) || 0;

/** Elementele `name` de sub `node`, și cele învelite în `sdt`; fără tabelele din celule. */
const inside = (node: XEl, name: string) =>
  findEls(node, (e) => e.name === name, (e) => e.name !== name && (e.name === 'w:tbl' || e.name === 'w:tc' || e.name === 'w:p'));

export const rowsOf = (tbl: XEl) => inside(tbl, 'w:tr');

/** O celulă a fișierului: `w:tc` de început și continuările ei pe verticală. */
interface OldCell {
  row: number;
  col: number;
  span: number;
  tcs: Map<number, XEl>;
}

function oldGrid(rows: XEl[]) {
  const cells: OldCell[] = [];
  const open = new Map<number, OldCell>();
  const before: number[] = [];
  const after: number[] = [];
  const at: (OldCell | undefined)[][] = [];
  let width = 0;
  rows.forEach((tr, row) => {
    const trPr = kidOf(tr, 'w:trPr');
    let col = num(kidOf(trPr, 'w:gridBefore'));
    before.push(col);
    after.push(num(kidOf(trPr, 'w:gridAfter')));
    at.push([]);
    for (const tc of inside(tr, 'w:tc')) {
      const tcPr = kidOf(tc, 'w:tcPr');
      const span = num(kidOf(tcPr, 'w:gridSpan')) || 1;
      const merge = kidOf(tcPr, 'w:vMerge');
      let cell = merge && getAttr(merge, 'w:val') !== 'restart' ? open.get(col) : undefined;
      if (cell) cell.tcs.set(row, tc);
      else {
        cell = { row, col, span, tcs: new Map([[row, tc]]) };
        cells.push(cell);
        if (merge) open.set(col, cell);
        else open.delete(col);
      }
      for (let i = 0; i < span; i++) at[row][col + i] = cell;
      col += span;
    }
    width = Math.max(width, col + after[row]);
  });
  return { cells, before, after, at, width };
}

interface Placed {
  cell: Cell;
  r: number;
  c: number;
  cs: number;
  rs: number;
  old?: OldCell;
}

/** Așezarea celulelor din editor pe grilă, ca în `TableMap`. */
function layout(table: TableItem) {
  const at: Placed[][] = table.rows.map(() => []);
  const cells: Placed[] = [];
  table.rows.forEach((row, r) => {
    let c = 0;
    for (const cell of row.cells) {
      while (at[r][c]) c++;
      const cs = Math.max(1, Number(cell.node.attrs?.colspan) || 1);
      const rs = Math.min(table.rows.length - r, Math.max(1, Number(cell.node.attrs?.rowspan) || 1));
      const placed: Placed = { cell, r, c, cs, rs };
      cells.push(placed);
      for (let y = 0; y < rs; y++) for (let x = 0; x < cs; x++) at[r + y][c + x] = placed;
      c += cs;
    }
  });
  const width = Math.max(0, ...at.map((row) => row.length));
  return { at, cells, width };
}

/** Lățimea în pixeli a fiecărei coloane, cât o știe editorul. */
function pixels(grid: ReturnType<typeof layout>): number[] {
  const out: number[] = Array.from({ length: grid.width }, () => 0);
  for (const single of [true, false]) {
    for (const p of grid.cells) {
      if ((p.cs === 1) !== single) continue;
      const own = p.cell.node.attrs?.colwidth as number[] | null | undefined;
      for (let i = 0; i < p.cs; i++) out[p.c + i] ||= Number(own?.[i]) || 0;
    }
  }
  return out;
}

const fromsOf = (items: Item[]) => allParas(items).flatMap((p) => (p.from ? [p.from] : []));
const emptyCell = (cell: Cell) =>
  cell.items.every((i) => i.kind === 'para' && !i.from && i.tokens.length === 0);

/** Alinierea monotonă a coloanelor vechi cu cele noi: câte celule comune au. */
function alignColumns(oldWidth: number, newWidth: number, score: (o: number, n: number) => number): Map<number, number> {
  const best = Array.from({ length: oldWidth + 1 }, () => Array<number>(newWidth + 1).fill(0));
  const value = (o: number, n: number) => {
    const s = score(o, n);
    // La egalitate rămâne coloana din același loc.
    return s > 0 ? s + (o === n ? 0.001 : 0) : 0;
  };
  for (let o = oldWidth - 1; o >= 0; o--) {
    for (let n = newWidth - 1; n >= 0; n--) {
      const v = value(o, n);
      best[o][n] = Math.max(best[o + 1][n], best[o][n + 1], v > 0 ? v + best[o + 1][n + 1] : 0);
    }
  }
  const out = new Map<number, number>();
  for (let o = 0, n = 0; o < oldWidth && n < newWidth; ) {
    const v = value(o, n);
    if (v > 0 && best[o][n] === v + best[o + 1][n + 1]) out.set(n++, o++);
    else if (best[o + 1][n] >= best[o][n + 1]) o++;
    else n++;
  }
  return out;
}

const ensureTcPr = (tc: XEl): XEl => {
  let tcPr = kidOf(tc, 'w:tcPr');
  if (!tcPr) {
    tc.kids.unshift((tcPr = el('w:tcPr')));
    tc.empty = false;
  }
  return tcPr;
};

/** Numai ce s-a schimbat: o proprietate deja corectă nu se rescrie. */
function setShape(tc: XEl, span: number, merge: 'restart' | 'continue' | undefined): boolean {
  const tcPr = kidOf(tc, 'w:tcPr');
  const oldSpan = num(kidOf(tcPr, 'w:gridSpan')) || 1;
  const oldMerge = kidOf(tcPr, 'w:vMerge');
  const had = oldMerge ? (getAttr(oldMerge, 'w:val') === 'restart' ? 'restart' : 'continue') : undefined;
  if (kidOf(tcPr, 'w:hMerge')) setChild(tcPr!, 'w:hMerge', undefined, TCPR_ORDER);
  if (oldSpan !== span) setChild(ensureTcPr(tc), 'w:gridSpan', span > 1 ? el('w:gridSpan', { 'w:val': span }) : undefined, TCPR_ORDER);
  if (had !== merge) {
    const next = merge && el('w:vMerge', merge === 'restart' ? { 'w:val': 'restart' } : {});
    setChild(ensureTcPr(tc), 'w:vMerge', next, TCPR_ORDER);
  }
  return oldSpan !== span;
}

/** O celulă goală cu aspectul modelului: `tcPr` și `pPr` al paragrafului. */
function blankFrom(model: XEl | undefined): XEl {
  const tcPr = kidOf(model, 'w:tcPr');
  const copy = tcPr && clone(tcPr);
  if (copy) copy.kids = copy.kids.filter((k) => !isEl(k) || !/^w:(gridSpan|hMerge|vMerge|cellIns|cellDel|cellMerge|tcPrChange)$/.test(k.name));
  return el('w:tc', {}, [...(copy ? [copy] : []), emptyParagraph(model)]);
}

export function emptyParagraph(model: XEl | undefined): XEl {
  const first = model?.name === 'w:p' ? model : model && els(model).find((e) => e.name === 'w:p');
  const pPr = kidOf(first, 'w:pPr');
  if (!pPr) return el('w:p');
  const copy = clone(pPr);
  copy.kids = copy.kids.filter((k) => !isEl(k) || !/^w:(sectPr|pPrChange)$/.test(k.name));
  return el('w:p', {}, [copy]);
}

export function setGridWidths(tbl: XEl, widths: number[]): void {
  const grid = kidOf(tbl, 'w:tblGrid');
  const columns = grid ? els(grid).filter((e) => e.name === 'w:gridCol') : [];
  columns.forEach((col, i) => {
    if (widths[i] && num(col, 'w:w') !== widths[i]) setAttr(col, 'w:w', widths[i]);
  });
}

/** `tcW` al celulei după coloanele pe care le acoperă. */
function setCellWidth(tc: XEl, width: number): void {
  const tcPr = ensureTcPr(tc);
  const tcW = kidOf(tcPr, 'w:tcW');
  if (tcW && getAttr(tcW, 'w:type') === 'dxa' && num(tcW, 'w:w') === width) return;
  if (tcW) {
    setAttr(tcW, 'w:w', width);
    setAttr(tcW, 'w:type', 'dxa');
  } else setChild(tcPr, 'w:tcW', el('w:tcW', { 'w:w': width, 'w:type': 'dxa' }), TCPR_ORDER);
}

const sum = (list: number[]) => list.reduce((a, b) => a + b, 0);

/** Lățimile strânse proporțional în `max`. */
export function fitWidths(widths: number[], max: number): number[] {
  const total = sum(widths);
  if (total <= max || max <= 0) return widths;
  return widths.map((w) => Math.floor((w * max) / total));
}

/** Tabelul din fișier pus la retragerea `indent`, fără să iasă din foaie. */
export function indentTable(tbl: XEl, indent: number | undefined, usable: number): void {
  let tblPr = kidOf(tbl, 'w:tblPr');
  if (!tblPr) tbl.kids.unshift((tblPr = el('w:tblPr')));
  setChild(tblPr, 'w:tblInd', indent ? el('w:tblInd', { 'w:w': indent, 'w:type': 'dxa' }) : undefined, TBLPR_ORDER);
  if (!indent) return;
  const grid = kidOf(tbl, 'w:tblGrid');
  const widths = grid ? els(grid).filter((e) => e.name === 'w:gridCol').map((e) => num(e, 'w:w')) : [];
  const tblW = kidOf(tblPr, 'w:tblW');
  if (getAttr(tblW, 'w:type') === 'pct') {
    const share = Math.floor(((usable - indent) / usable) * 5000);
    const old = parseFloat(getAttr(tblW, 'w:w') ?? '') || 0;
    if ((getAttr(tblW, 'w:w') ?? '').endsWith('%') ? old * 50 > share : old > share) setAttr(tblW!, 'w:w', share);
  }
  const fitted = fitWidths(widths, usable - indent);
  if (fitted === widths) return;
  setGridWidths(tbl, fitted);
  if (getAttr(tblW, 'w:type') === 'dxa') setAttr(tblW!, 'w:w', sum(fitted));
  for (const tr of rowsOf(tbl)) {
    let col = num(kidOf(kidOf(tr, 'w:trPr'), 'w:gridBefore'));
    for (const tc of inside(tr, 'w:tc')) {
      const span = num(kidOf(kidOf(tc, 'w:tcPr'), 'w:gridSpan')) || 1;
      const tcW = kidOf(kidOf(tc, 'w:tcPr'), 'w:tcW');
      if (tcW && getAttr(tcW, 'w:type') === 'dxa') setAttr(tcW, 'w:w', sum(fitted.slice(col, col + span)));
      col += span;
    }
  }
}

/** Copilul direct al lui `parent` în care stă `node`. */
const carrier = (parent: XEl, node: XEl): XEl | undefined =>
  els(parent).find((k) => k === node || findEls(k, (e) => e === node).length > 0);

/** Scoate din `parent` elementele `name` nedorite; învelișul rămas fără ele pleacă și el. */
function prune(parent: XEl, name: string, wanted: Set<XEl>): void {
  parent.kids = parent.kids.filter((kid) => {
    if (!isEl(kid)) return true;
    if (kid.name === name) return wanted.has(kid);
    const own = inside(kid, name);
    if (own.length === 0) return true;
    if (!own.some((e) => wanted.has(e))) return false;
    const drop = (node: XEl) => {
      node.kids = node.kids.filter((k) => {
        if (!isEl(k)) return true;
        if (k.name === name) return wanted.has(k);
        drop(k);
        return true;
      });
    };
    drop(kid);
    return true;
  });
}

/** Aduce în `parent` elementele lipsă, după vecinul dinaintea lor. */
function place(parent: XEl, wanted: XEl[]): void {
  let previous: XEl | undefined;
  wanted.forEach((node, i) => {
    const own = carrier(parent, node);
    if (own) {
      previous = own;
      return;
    }
    let at: number;
    if (previous) at = parent.kids.indexOf(previous) + 1;
    else {
      const next = wanted.slice(i + 1).map((n) => carrier(parent, n)).find(Boolean);
      const first = next ?? els(parent).find((k) => k.name === node.name);
      at = first ? parent.kids.indexOf(first) : parent.kids.length;
    }
    parent.kids.splice(at, 0, node);
    parent.empty = false;
    previous = node;
  });
}

export function patchGrid(host: TableHost, tbl: XEl, base: TableItem, next: TableItem): boolean {
  if (stable(base.node.attrs?.docxTable ?? null) !== stable(next.node.attrs?.docxTable ?? null)) return false;
  const rows = rowsOf(tbl);
  if (rows.length !== base.rows.length || next.rows.length === 0) return false;
  const old = oldGrid(rows);
  const was = layout(base);
  const now = layout(next);

  // Celula din editor de la deschidere ↔ celula din fișier.
  const claimed = new Map<OldCell, Placed>();
  const byElement = new Map<XEl, OldCell>();
  for (const cell of old.cells) for (const tc of cell.tcs.values()) byElement.set(tc, cell);
  const unbound: Placed[] = [];
  for (const placed of was.cells) {
    const tc = host.cellElement(placed.cell.items, tbl);
    const own = tc && byElement.get(tc);
    if (own && !claimed.has(own)) claimed.set((placed.old = own), placed);
    else unbound.push(placed);
  }
  for (const placed of unbound) {
    const own = old.cells.find((c) => c.row === placed.r && !claimed.has(c));
    if (own) claimed.set((placed.old = own), placed);
    else {
      // Celulă de completare a editorului într-un rând mai scurt: în fișier nu există.
      if (fromsOf(placed.cell.items).length > 0) return false;
      for (const row of was.at) row.forEach((p, c) => p === placed && delete row[c]);
    }
  }

  // Celula de acum ↔ celula de la deschidere: după paragrafele din fișier.
  const origin = new Map<string, OldCell>();
  for (const placed of was.cells) for (const from of fromsOf(placed.cell.items)) if (placed.old) origin.set(from, placed.old);
  const taken = new Set<OldCell>();
  for (const placed of now.cells) {
    const own = fromsOf(placed.cell.items).map((f) => origin.get(f)).find((c) => c && !taken.has(c));
    if (own) taken.add((placed.old = own));
  }

  // Rândurile, după celulele care încep în ele.
  const starting = next.rows.map((_, r) => now.cells.filter((p) => p.r === r));
  const match = Array<number>(next.rows.length).fill(-1);
  let last = -1;
  starting.forEach((cells, r) => {
    const votes = new Map<number, number>();
    for (const p of cells) if (p.old && p.old.row > last) votes.set(p.old.row, (votes.get(p.old.row) ?? 0) + 1);
    const best = [...votes].sort((a, b) => b[1] - a[1] || a[0] - b[0])[0];
    if (best) match[r] = last = best[0];
  });
  // Rândurile fără celule proprii (acoperite de sus) sau cu celule fără text din fișier: după loc.
  for (let r = 0; r < match.length; r++) {
    if (match[r] >= 0) continue;
    const low = r > 0 ? Math.max(-1, ...match.slice(0, r)) : -1;
    const high = match.slice(r + 1).find((m) => m >= 0) ?? rows.length;
    const free = low + 1;
    const unnamed = (o: number) => base.rows[o].cells.every((c) => fromsOf(c.items).length === 0);
    if (free < high && (starting[r].length === 0 || (starting[r].every((p) => !p.old) && unnamed(free)))) match[r] = free;
  }

  // Celule fără text din fișier (numai blocuri): rămân cele din același rând.
  for (const placed of now.cells) {
    if (placed.old || match[placed.r] < 0) continue;
    const before = was.cells.find(
      (p) => p.r === match[placed.r] && p.c === placed.c && p.old && !taken.has(p.old) && fromsOf(p.cell.items).length === 0,
    );
    if (before) taken.add((placed.old = before.old!));
  }

  // Rândurile mai scurte din fișier sunt completate de editor: completarea nu se scrie.
  const phantom = new Set<Placed>();
  next.rows.forEach((_, r) => {
    const o = match[r];
    if (o < 0) return;
    let missing = was.width - was.at[o].filter(Boolean).length;
    for (let c = now.width - 1; c >= 0 && missing > 0; c--) {
      const p = now.at[r][c];
      if (!p) continue;
      if (p.old || p.r !== r || p.rs > 1 || !emptyCell(p.cell)) break;
      phantom.add(p);
      missing -= p.cs;
    }
  });
  const real = (r: number) => [...new Set(now.at[r])].filter((p) => p && !phantom.has(p));
  const offset = (r: number) => (match[r] >= 0 ? old.before[match[r]] : 0);
  const newWidth = Math.max(
    1,
    ...next.rows.map((_, r) => offset(r) + Math.max(0, ...real(r).map((p) => p.c + p.cs)) + (match[r] >= 0 ? old.after[match[r]] : 0)),
  );

  const columns = alignColumns(old.width, newWidth, (o, n) => {
    let score = 0;
    next.rows.forEach((_, r) => {
      if (match[r] < 0) return;
      const p = now.at[r][n - offset(r)];
      if (p?.old && old.at[match[r]][o] === p.old) score += 1 / p.cs;
      // Marginile nescrise ale rândului se potrivesc între ele.
      else if (o < old.before[match[r]] && n === o) score += 1;
    });
    return score;
  });

  // Lățimile: coloana neatinsă o ține pe a ei, cea nouă o ia de la editor.
  const gridXml = kidOf(tbl, 'w:tblGrid');
  const gridCols = gridXml ? els(gridXml).filter((e) => e.name === 'w:gridCol') : [];
  const inCells = old.cells.map((c) => {
    const tcW = kidOf(kidOf(c.tcs.values().next().value, 'w:tcPr'), 'w:tcW');
    return { col: c.col, span: c.span, width: getAttr(tcW, 'w:type') === 'dxa' ? num(tcW, 'w:w') : 0 };
  });
  const fixed = getAttr(kidOf(kidOf(tbl, 'w:tblPr'), 'w:tblLayout'), 'w:type') === 'fixed';
  const oldWidths = trueWidths(Array.from({ length: old.width }, (_, i) => num(gridCols[i], 'w:w')), inCells, fixed);
  const shift = old.before.length ? Math.min(...old.before) : 0;
  const basePx = pixels(was);
  const nowPx = pixels(now);
  let changed = newWidth !== old.width || columns.size !== old.width;
  const widths = Array.from({ length: newWidth }, (_, n) => {
    const o = columns.get(n);
    const px = nowPx[n - shift] || 0;
    if (o !== undefined && (!px || px === basePx[o - shift])) return oldWidths[o];
    if (px) {
      changed ||= true;
      return px * 15;
    }
    return oldWidths[n] || oldWidths[oldWidths.length - 1] || 1440;
  });
  if (changed) {
    const oldTotal = sum(oldWidths);
    const fitted = fitWidths(widths, Math.max(oldTotal, host.usable));
    widths.splice(0, widths.length, ...fitted);
    changed = widths.length !== oldWidths.length || widths.some((w, i) => w !== oldWidths[i]) || columns.size !== old.width;
  }

  // Modelele se copiază înainte de orice modificare.
  const snapshot = new Map<XEl, XEl>();
  for (const cell of old.cells) for (const tc of cell.tcs.values()) snapshot.set(tc, clone(tc));
  const trModels = rows.map((tr) => clone(tr));
  const oldTc = (row: number, col: number): XEl | undefined => old.at[row]?.[col]?.tcs.get(row) ?? old.at[row]?.[col]?.tcs.values().next().value;
  const modelFor = (p: Placed, r: number): { tc: XEl | undefined; base: ParaItem | undefined } => {
    const mapped = match[r];
    const nearRows = [mapped, ...match.slice(0, r).reverse(), ...match.slice(r + 1)].filter((m) => m >= 0);
    let tc: XEl | undefined;
    let cell: OldCell | undefined;
    const col = p.c + offset(r);
    for (const row of nearRows) {
      // Același loc (continuare despărțită), apoi vecinul din stânga, apoi cel din dreapta.
      const here = row === mapped ? old.at[row][col] : undefined;
      cell = here && here.row < row && here.tcs.has(row) ? here : undefined;
      for (let c = col - 1; !cell && c >= 0; c--) cell = old.at[row][c];
      for (let c = col; !cell && c < old.width; c++) cell = old.at[row][c];
      tc = cell && (cell.tcs.get(row) ?? oldTc(row, cell.col));
      if (tc) break;
    }
    const item = cell && claimed.get(cell)?.cell.items.find((i): i is ParaItem => i.kind === 'para');
    return { tc: tc && snapshot.get(tc), base: item };
  };

  // Celulele fiecărui rând de acum.
  const made = new Map<Placed, XEl>();
  const rowCells: XEl[][] = next.rows.map((_, r) =>
    real(r).map((p) => {
      const start = p.r === r;
      let tc = start ? p.old?.tcs.get(p.old.row) : p.old && match[r] > p.old.row ? p.old.tcs.get(match[r]) : undefined;
      if (start) {
        if (tc) host.fill(tc, claimed.get(p.old!)!.cell.items, p.cell.items);
        else {
          const model = modelFor(p, r);
          tc = blankFrom(model.tc);
          host.fillNew(tc, p.cell.items, model.tc && els(model.tc).find((e) => e.name === 'w:p'), model.base);
        }
        made.set(p, tc);
      } else tc ??= blankFrom(snapshot.get(made.get(p)!) ?? made.get(p)!);
      const span = setShape(tc, p.cs, p.rs > 1 ? (start ? 'restart' : 'continue') : undefined);
      const fresh = !p.old;
      if (changed || span || fresh) {
        const col = p.c + offset(r);
        const width = sum(widths.slice(col, col + p.cs));
        const tcW = kidOf(kidOf(tc, 'w:tcPr'), 'w:tcW');
        const same = !span && !fresh && sum(oldWidths.slice(p.old!.col, p.old!.col + p.old!.span)) === width;
        if (width && !same && (tcW || span)) setCellWidth(tc, width);
      }
      return tc;
    }),
  );

  // Ce rămâne din celulele și rândurile scoase.
  const kept = new Set(rowCells.flat());
  const present = new Set(next.rows.flatMap((row) => row.cells.flatMap((c) => fromsOf(c.items))));
  const orphans: { row: number; marks: XEl[] }[] = [];
  rows.forEach((tr, o) => {
    const gone = inside(tr, 'w:tc').filter((tc) => !kept.has(tc));
    const moved = new Set(
      [...present].filter((f) => origin.has(f)).flatMap((f) => {
        const cell = origin.get(f)!;
        const item = claimed.get(cell)!.cell.items;
        const tc = host.cellElement(item, tbl);
        return tc && gone.includes(tc) ? [tc] : [];
      }),
    );
    const paragraphs = gone.filter((tc) => !moved.has(tc)).flatMap((tc) => named(tc, 'w:p'));
    const marks = [...host.leftovers(paragraphs).values()].flat();
    if (!match.includes(o)) marks.push(...inside(tr, 'w:tr').concat(els(tr)).filter((e) => RANGE.test(e.name)));
    if (marks.length) orphans.push({ row: o, marks });
  });

  // Rândurile.
  const trs = next.rows.map((_, r) => {
    if (match[r] >= 0) return rows[match[r]];
    const near = [...match.slice(0, r)].reverse().find((m) => m >= 0) ?? match.find((m) => m >= 0) ?? 0;
    const model = trModels[near];
    const tr = el('w:tr');
    tr.attrs = model.attrs.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '');
    const headerAfter = match.slice(r + 1).find((m) => m >= 0);
    const header = headerAfter !== undefined && Boolean(kidOf(kidOf(rows[headerAfter], 'w:trPr'), 'w:tblHeader'));
    tr.kids = els(model).filter((e) => e.name === 'w:tblPrEx' || e.name === 'w:trPr');
    const trPr = kidOf(tr, 'w:trPr');
    if (trPr) {
      trPr.kids = trPr.kids.filter((k) => !isEl(k) || (!TRPR_DROP.test(k.name) && (header || k.name !== 'w:tblHeader')));
    }
    tr.empty = false;
    return tr;
  });
  trs.forEach((tr, r) => {
    prune(tr, 'w:tc', new Set(rowCells[r]));
    place(tr, rowCells[r]);
  });
  prune(tbl, 'w:tr', new Set(trs));
  place(tbl, trs);

  for (const { marks } of orphans) {
    const home = rowCells.flat().flatMap((tc) => els(tc).filter((e) => e.name === 'w:p'))[0];
    if (!home) return false;
    home.kids.push(...marks);
    home.empty = false;
  }

  if (changed) {
    let grid = gridXml;
    if (!grid) {
      grid = el('w:tblGrid');
      const tblPr = kidOf(tbl, 'w:tblPr');
      tbl.kids.splice(tblPr ? tbl.kids.indexOf(tblPr) + 1 : 0, 0, grid);
    }
    const others = els(grid).filter((e) => e.name !== 'w:gridCol');
    grid.kids = [
      ...widths.map((w, n) => {
        const o = columns.get(n);
        const col = o !== undefined && gridCols[o] ? gridCols[o] : el('w:gridCol', { 'w:w': w });
        if (w) setAttr(col, 'w:w', w);
        return col;
      }),
      ...others,
    ];
    grid.empty = false;
    const tblW = kidOf(kidOf(tbl, 'w:tblPr'), 'w:tblW');
    if (tblW && getAttr(tblW, 'w:type') === 'dxa' && num(tblW, 'w:w') > 0) setAttr(tblW, 'w:w', sum(widths));
  }
  return rowsOf(tbl).length > 0;
}
