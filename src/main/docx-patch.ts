/**
 * Salvarea unui .docx deschis din fișier: scheletul e pachetul original, iar în el se schimbă doar
 * paragrafele, rândurile, pagina și antetul pe care omul le-a modificat față de textul de la deschidere.
 */
import { fixCedillaDiacritics } from '../shared/diacritics';
import type { DocParaFormat } from '../shared/doc-style';
import { getMarginsTwips, getPageTwips } from '../shared/page-setup';
import type { AutosaveSettings, ProseMirrorNode } from '../shared/types';
import {
  allParas,
  commonPairs,
  paraSig,
  similarity,
  stable,
  toItems,
  tokenKey,
  type Item,
  type ParaItem,
  type TableItem,
  type Token,
} from './docx-patch-model';
import { applyParaProps, copyTemplate, objectsOf, patchRuns, PPR_ORDER, type PatchEnv } from './docx-patch-para';
import { declareNamespaces, problems } from './docx-patch-check';
import { emptyParagraph, indentTable, patchGrid, rowsOf, type TableHost } from './docx-patch-table';
import { Importer, Package, rootEl } from './docx-patch-import';
import {
  clone,
  decodeXml,
  el,
  els,
  findEls,
  getAttr,
  isEl,
  kidOf,
  named,
  parents,
  parseXml,
  serializeXml,
  setAttr,
  setChild,
  type XEl,
} from './xml-tree';

export interface PatchInput {
  original: Buffer;
  /** Documentul din editor imediat după deschidere și cel de acum. */
  base: ProseMirrorNode;
  current: ProseMirrorNode;
  /** Prefixul `docxFrom` al acestui original. */
  tag: string;
  baseSettings: AutosaveSettings | undefined;
  settings: AutosaveSettings;
  /** Omul a acceptat ca semnătura digitală, care oricum nu mai e valabilă după modificare, să fie scoasă. */
  unsign?: boolean;
  /** Exportul obișnuit, într-un pachet temporar. */
  generate(content: ProseMirrorNode[], settings: AutosaveSettings): Promise<Buffer>;
}

export type PatchResult =
  | { status: 'patched'; data: Buffer; changed: boolean; regenerated: number }
  | { status: 'impossible'; reason: string; signed?: boolean };

class Impossible extends Error {
  constructor(
    message: string,
    readonly signed = false,
  ) {
    super(message);
  }
}

const DOC = 'word/document.xml';
const NOTES = { fn: 'word/footnotes.xml', en: 'word/endnotes.xml' } as const;
const SEP = 'PFSEPARATOR';
const SECT_ORDER = [
  'w:headerReference', 'w:footerReference', 'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz', 'w:pgMar',
  'w:paperSrc', 'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote',
  'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings', 'w:sectPrChange',
] as const;
const UNSEEN = /^(w:drawing|w:pict|w:object|mc:AlternateContent|w:footnoteReference|w:endnoteReference|w:fldChar|w:commentReference)$/;
const RANGE = /^w:(bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|permStart|permEnd)$/;

function settingsKey(s: AutosaveSettings | undefined) {
  return {
    pageSize: s?.pageSize ?? 'A4',
    orientation: s?.orientation ?? 'portrait',
    margins: s?.margins ?? 'normal',
    headerText: (s?.headerText ?? '').trim(),
    footerText: (s?.footerText ?? '').trim(),
    showPageNumbers: s?.showPageNumbers ?? true,
    position: s?.pageNumberPosition ?? 'footer',
    format: s?.pageNumberFormat ?? 'page-n',
    align: s?.pageNumberAlign ?? 'center',
    hideFirst: s?.hideFirstPageNumber ?? false,
  };
}

/** Ce trebuie cerut exportului obișnuit: se adună într-o primă trecere, se folosește în a doua. */
class Requests {
  private chunks = new Map<string, ProseMirrorNode[]>();
  private keys = new WeakMap<object, string>();
  private results = new Map<string, XEl[]>();
  needed = false;
  source: Package | undefined;
  private n = 0;

  key(of: object | string): string {
    if (typeof of === 'string') return of;
    let key = this.keys.get(of);
    if (!key) this.keys.set(of, (key = `c${++this.n}`));
    return key;
  }

  want(of: object | string, nodes: () => ProseMirrorNode[]): XEl[] | undefined {
    const key = this.key(of);
    if (!this.chunks.has(key)) this.chunks.set(key, nodes());
    this.needed = true;
    const result = this.results.get(key);
    if (this.source && !result) throw new Impossible('conținutul nou nu a putut fi generat');
    return result;
  }

  async run(input: PatchInput): Promise<void> {
    const separator = (key: string): ProseMirrorNode => ({ type: 'paragraph', content: [{ type: 'text', text: `${SEP}${key}` }] });
    const keys = [...this.chunks.keys()];
    const content = keys.flatMap((key, i) => [separator(String(i)), ...this.chunks.get(key)!]);
    this.source = await Package.load(await input.generate(content, input.settings));
    await this.source.read(/^word\/[^/]+\.xml$/, /^word\/_rels\//);
    const body = kidOf(rootEl(this.source.part(DOC)!), 'w:body')!;
    let current: XEl[] | undefined;
    for (const child of els(body)) {
      const text = child.name === 'w:p' ? named(child, 'w:t').map((t) => t.kids.join('')).join('') : '';
      if (text.startsWith(SEP)) this.results.set(keys[Number(text.slice(SEP.length))], (current = []));
      else if (child.name !== 'w:sectPr') current?.push(child);
    }
  }
}

interface Session {
  input: PatchInput;
  pkg: Package;
  importer: Importer;
  requests: Requests;
  env: PatchEnv;
  objects: Map<string, XEl>;
  /** Paragraful din fișier pentru fiecare cheie. */
  from: Map<string, XEl>;
  up: Map<XEl, XEl>;
  base: Map<string, ParaItem>;
  /** Elementul păstrează paragraful; celelalte cu aceeași cheie sunt copii. */
  originals: Set<ParaItem>;
  regenerated: number;
}

const inTextbox = (s: Session, node: XEl) => {
  for (let n = s.up.get(node); n; n = s.up.get(n)) if (n.name === 'w:txbxContent') return true;
  return false;
};

/** Varianta din `mc:Choice` a unui paragraf de casetă citit din `mc:Fallback`. */
function twin(s: Session, p: XEl): XEl | undefined {
  let fallback: XEl | undefined = p;
  while (fallback && fallback.name !== 'mc:Fallback') fallback = s.up.get(fallback);
  const choice = fallback && kidOf(s.up.get(fallback), 'mc:Choice');
  if (!fallback || !choice) return undefined;
  const index = named(fallback, 'w:p').indexOf(p);
  const other = named(choice, 'w:p')[index];
  return other && named(other, 'w:t').map((t) => t.kids.join('')).join('') === named(p, 'w:t').map((t) => t.kids.join('')).join('')
    ? other
    : undefined;
}

interface Split extends ParaItem {
  parts?: ParaItem[];
}

/** Enter în mijlocul unui paragraf: bucățile vecine sunt același paragraf, rupt. */
function joinSplits(items: Item[], base: Map<string, ParaItem>): Item[] {
  const out: Item[] = [];
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    if (item.kind === 'table') {
      for (const row of item.rows) for (const cell of row.cells) cell.items = joinSplits(cell.items, base);
    }
    if (item.kind !== 'para' || !item.from) {
      out.push(item);
      continue;
    }
    const group = [item];
    while (items[i + 1]?.kind === 'para' && (items[i + 1] as ParaItem).from === item.from) group.push(items[++i] as ParaItem);
    const source = base.get(item.from);
    // Doar un paragraf rupt în bucăți mai are ceva de lipit; comparația de mai jos e scumpă.
    if (group.length < 2 || !source) {
      out.push(...group);
      continue;
    }
    const total = group.reduce((n, g) => n + g.tokens.length, 0);
    const text = (tokens: Token[]) => tokens.map(tokenKey).join('\u0001');
    const untouched = group.some((g) => text(g.tokens) === text(source.tokens));
    const par: Token = { k: 'par', marks: {} };
    const tokens = group.flatMap((g, k) => (k ? [par, ...g.tokens] : g.tokens));
    const shared = commonPairs(source.tokens.map(tokenKey), tokens.map(tokenKey)).length;
    if (untouched || total > source.tokens.length * 1.2 + 12 || shared * 2 < source.tokens.length) {
      out.push(...group);
      continue;
    }
    out.push({ ...item, tokens, parts: group, sig: 'split' } as Split);
  }
  return out;
}

function chooseOriginals(s: Session, items: ParaItem[]): void {
  const byFrom = new Map<string, ParaItem[]>();
  for (const item of items) {
    if (!item.from || !s.base.has(item.from)) continue;
    byFrom.set(item.from, [...(byFrom.get(item.from) ?? []), item]);
  }
  for (const [from, group] of byFrom) {
    const source = s.base.get(from)!;
    let best = group.find((g) => g.sig === source.sig);
    if (!best) {
      let score = -1;
      for (const g of group) {
        const own = similarity(source.tokens, g.tokens);
        if (own > score) [best, score] = [g, own];
      }
    }
    s.originals.add(best!);
  }
}

/** Nivelul dintr-o numerotare din fișier e cu semn sau cu număr, cum cere lista din editor? */
function sameKind(s: Session, numId: string, level: number, kind: string): boolean {
  const numbering = s.pkg.part('word/numbering.xml');
  if (!numbering) return true;
  const all = els(rootEl(numbering));
  const num = all.find((e) => e.name === 'w:num' && getAttr(e, 'w:numId') === numId);
  const id = getAttr(kidOf(num, 'w:abstractNumId'), 'w:val');
  const abstract = all.find((e) => e.name === 'w:abstractNum' && getAttr(e, 'w:abstractNumId') === id);
  const lvl = abstract && els(abstract).find((e) => e.name === 'w:lvl' && getAttr(e, 'w:ilvl') === String(level));
  const format = lvl && named(lvl, 'w:numFmt')[0];
  return !format || (getAttr(format, 'w:val') === 'bullet') === (kind === 'bullet');
}

/**
 * Numerotarea elementului vecin din aceeași listă care o are deja în fișier, doar dacă la nivelul cerut
 * arată la fel (o listă pe niveluri poate avea buline sus și numere dedesubt).
 */
function neighbourNum(s: Session, info: ParaItem['info']): string | undefined {
  const level = info.depth + (Number(info.para?.levelOffset) || 0);
  let other: string | undefined;
  for (const [from, item] of s.base) {
    if (item.info.list !== info.list || !item.info.marker) continue;
    const num = getAttr(kidOf(kidOf(kidOf(s.from.get(from), 'w:pPr'), 'w:numPr'), 'w:numId'), 'w:val');
    if (!num || num === '0' || !sameKind(s, num, level, info.list!)) continue;
    if (item.info.depth === info.depth) return num;
    other ??= num;
  }
  return other;
}

/** Nodurile pentru export: elementul de listă și citatul își păstrează învelișul. */
function exportNodes(items: ParaItem[]): ProseMirrorNode[] {
  const first = items[0];
  const nodes = items.flatMap((i) => i.nodes);
  if (first.info.list) {
    const type = first.info.list === 'bullet' ? 'bulletList' : 'orderedList';
    return [{ type, content: items.map((i) => ({ type: 'listItem', content: i.nodes })) }];
  }
  return first.info.quote ? [{ type: 'blockquote', content: nodes }] : nodes;
}

function generated(s: Session, items: ParaItem[]): XEl[] {
  const made = s.requests.want(items[0].nodes[0], () => exportNodes(items));
  if (!made) return items.map(() => el('w:p'));
  const adopted = s.importer.adopt(made);
  items.forEach((item, i) => {
    // O imagine sau un grafic din fișier, lipite într-un paragraf nou: se ia obiectul original, pe care
    // exportul nu îl poate reface din previzualizare.
    if (adopted[i] && item.tokens.some((t) => t.k === 'img' && s.objects.has(tokenKey(t)))) {
      const shell = { ...adopted[i], kids: els(adopted[i]).filter((k) => k.name === 'w:pPr') };
      adopted[i] = patchRuns(shell, [], item.tokens, s.env)?.[0] ?? adopted[i];
    }
    const p = adopted[i];
    if (!p || !item.info.list) return;
    const left = continuationLeft(s, item);
    if (left !== undefined) {
      applyParaProps(p, { ...item.info, marker: true }, item.info, s.env, left);
      return;
    }
    const numPr = kidOf(kidOf(p, 'w:pPr'), 'w:numPr');
    if (!numPr) return;
    const numId = neighbourNum(s, item.info);
    if (numId) setAttr(kidOf(numPr, 'w:numId')!, 'w:val', numId);
    setAttr(kidOf(numPr, 'w:ilvl')!, 'w:val', item.info.depth);
  });
  return adopted;
}

/** Elementele XML care iau locul unui paragraf din editor (mai multe după Enter). */
function paragraphXml(s: Session, item: Split, fallback?: { p: XEl; base: ParaItem }): XEl[] | undefined {
  const source = item.from ? s.from.get(item.from) : undefined;
  const base = item.from ? s.base.get(item.from) : undefined;
  let template: XEl;
  let basis: ParaItem;
  if (source && base) {
    const original = s.originals.has(item);
    if (original && item.sig === base.sig) return [source];
    template = original ? source : copyTemplate(source);
    basis = base;
  } else if (fallback) {
    template = copyTemplate(fallback.p);
    basis = fallback.base;
  } else return undefined;

  const info = (item.parts?.[0] ?? item).info;
  const restyle = (i: number) => {
    const next = item.parts?.[i]?.info ?? info;
    return basis.info.type !== next.type || basis.info.level !== next.level || basis.info.quote !== next.quote;
  };
  const made = patchRuns(template, basis.tokens, item.tokens, s.env, restyle);
  if (!made) {
    if (named(template, 'w:r').some((r) => els(r).some((c) => UNSEEN.test(c.name))) || named(template, 'm:oMath').length > 0) {
      throw new Impossible('textul unui paragraf cu obiecte nu se potrivește cu fișierul');
    }
    // Textul din editor nu se regăsește în XML: paragraful se generează.
    s.regenerated += 1;
    return generated(s, item.parts ?? [item]);
  }
  made.forEach((p, i) => {
    const own = item.parts?.[i] ?? item;
    applyParaProps(p, basis.info, own.info, s.env, continuationLeft(s, own));
  });
  return [...made, ...newCaptions(s, item, basis)];
}

const captionOf = (node: ProseMirrorNode) => (node.type === 'image' ? String(node.attrs?.caption ?? '').trim() : '');

/** Legenda pusă acum pe o imagine e un paragraf nou după al ei, ca la export. */
function newCaptions(s: Session, item: Split, base: ParaItem): XEl[] {
  const images = (i: ParaItem) => i.nodes.flatMap((n) => n.content ?? []).filter(captionOf);
  const had = new Set(images(base).map(captionOf));
  return images(item)
    .filter((image) => !had.has(captionOf(image)))
    .flatMap((image) => {
      const made = s.requests.want(image, () => [{ type: 'paragraph', content: [image] }]);
      return made?.[1] ? s.importer.adopt([made[1]]) : [];
    });
}

/** Paragrafele din casete se peticesc pe loc, în ambele variante. */
function patchTextboxes(s: Session, items: Split[]): void {
  const sources = new Map<string, XEl>();
  for (const item of items) {
    if (item.from && s.originals.has(item)) sources.set(item.from, s.from.get(item.from)!);
  }
  const targets = [...s.base].filter(([from]) => inTextbox(s, s.from.get(from)!));
  for (const [from, base] of targets) {
    const mine = items.filter((i) => i.from === from);
    const p = s.from.get(from)!;
    if (mine.length === 1 && s.originals.has(mine[0]) && mine[0].sig === base.sig) continue;
    for (const target of [p, twin(s, p)]) {
      if (!target) continue;
      const parent = s.up.get(target)!;
      const at = parent.kids.indexOf(target);
      if (at < 0) continue;
      const made = mine.flatMap((item) => {
        const template = s.originals.has(item) ? target : copyTemplate(target);
        const patched = patchRuns(template, base.tokens, item.tokens, s.env, () => base.info.type !== item.info.type || base.info.level !== item.info.level);
        if (!patched) throw new Impossible('textul unei casete nu se potrivește cu fișierul');
        patched.forEach((x, i) => applyParaProps(x, base.info, (item.parts?.[i] ?? item).info, s.env));
        return patched;
      });
      parent.kids.splice(at, 1, ...made);
      if (!parent.kids.some((k) => isEl(k) && k.name === 'w:p')) parent.kids.push(el('w:p'));
    }
  }
}

const fieldType = (run: XEl) => getAttr(kidOf(run, 'w:fldChar'), 'w:fldCharType');

/**
 * Din paragrafele scoase rămân semnele de domeniu și capetele de câmp fără pereche: fără ele documentul
 * s-ar strica.
 */
function leftovers(removed: XEl[]): Map<XEl, XEl[]> {
  const open: { p: XEl; run: XEl }[] = [];
  const lonely: { p: XEl; run: XEl }[] = [];
  for (const p of removed) {
    for (const run of named(p, 'w:r')) {
      const type = fieldType(run);
      if (type === 'begin') open.push({ p, run });
      else if (type === 'end' && !open.pop()) lonely.push({ p, run });
    }
  }
  lonely.push(...open);
  const keep = new Map<XEl, XEl[]>();
  for (const p of removed) {
    const own = lonely.filter((l) => l.p === p);
    const marks = findEls(p, (e) => RANGE.test(e.name) || (e.name === 'w:r' && named(e, 'w:commentReference').length > 0));
    if (own.length === 0 && marks.length === 0) continue;
    const runs = named(p, 'w:r');
    const field = own.flatMap(({ run }) => {
      if (fieldType(run) !== 'begin') return [run];
      // Începutul de câmp ia cu el instrucțiunea și separatorul.
      let end = runs.indexOf(run) + 1;
      while (end < runs.length && !fieldType(runs[end - 1])?.startsWith('separate')) end++;
      return runs.slice(runs.indexOf(run), end);
    });
    keep.set(p, [...marks, ...field]);
  }
  return keep;
}

const hasSection = (p: XEl) => Boolean(kidOf(kidOf(p, 'w:pPr'), 'w:sectPr'));

/** Scoate elementele; o celulă rămâne cu un paragraf, iar sfârșitul de secțiune rămâne. */
function detach(s: Session, elements: XEl[], deleted: Set<XEl>): void {
  const keep = leftovers(elements.filter((e) => deleted.has(e) && e.name === 'w:p'));
  for (const element of elements) {
    const parent = s.up.get(element);
    if (!parent) continue;
    const at = parent.kids.indexOf(element);
    if (at < 0) continue;
    const rest = keep.get(element) ?? [];
    const section = deleted.has(element) && element.name === 'w:p' && hasSection(element);
    if (rest.length === 0 && !section) {
      parent.kids.splice(at, 1);
      continue;
    }
    const neighbour = els(parent).filter((e) => e.name === 'w:p' && !elements.includes(e)).pop();
    if (neighbour && !section && rest.every((r) => r.name !== 'w:r' || named(r, 'w:fldChar').length === 0)) {
      neighbour.kids.push(...rest);
      neighbour.empty = false;
      parent.kids.splice(at, 1);
      continue;
    }
    const pPr = kidOf(element, 'w:pPr');
    parent.kids[at] = el('w:p', {}, [...(pPr ? [pPr] : []), ...rest]);
  }
}

/** Indicii care formează cel mai lung șir crescător. */
function increasing(values: number[]): Set<number> {
  const tails: number[] = [];
  const back: number[] = [];
  values.forEach((v, i) => {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (values[tails[mid]] < v) lo = mid + 1;
      else hi = mid;
    }
    back[i] = lo > 0 ? tails[lo - 1] : -1;
    tails[lo] = i;
  });
  const out = new Set<number>();
  for (let i = tails.length ? tails[tails.length - 1] : -1; i >= 0; i = back[i]) out.add(i);
  return out;
}

/** Tabelul cel mai din afară, sub `container`, care conține paragraful. */
function tableOf(s: Session, p: XEl, container: XEl): XEl | undefined {
  let found: XEl | undefined;
  for (let n = s.up.get(p); n && n !== container; n = s.up.get(n)) if (n.name === 'w:tbl') found = n;
  return found;
}

const fromsOf = (items: Item[]) => allParas(items).flatMap((p) => (p.from ? [p.from] : []));

function matchTables(base: TableItem[], current: TableItem[]): Map<TableItem, TableItem> {
  const out = new Map<TableItem, TableItem>();
  const free = new Set(base);
  for (const table of current) {
    const own = new Set(fromsOf([table]));
    let best: TableItem | undefined;
    let score = 0;
    for (const candidate of free) {
      const shared = fromsOf([candidate]).filter((f) => own.has(f)).length;
      if (shared > score) [best, score] = [candidate, shared];
    }
    if (best) {
      out.set(table, best);
      free.delete(best);
    }
  }
  return out;
}

const attrsWithout = (node: ProseMirrorNode) => stable([node.type, { ...(node.attrs ?? {}), colwidth: null }]);

function cellElement(s: Session, items: Item[], tbl: XEl): XEl | undefined {
  for (const from of fromsOf(items)) {
    for (let n = s.from.get(from); n && n !== tbl; n = s.up.get(n)) {
      if (n.name !== 'w:tc') continue;
      let outer = s.up.get(n);
      while (outer && outer.name !== 'w:tbl') outer = s.up.get(outer);
      if (outer === tbl) return n;
    }
  }
  return undefined;
}

function setWidths(tbl: XEl, base: TableItem, next: TableItem, cells: (XEl | undefined)[]): void {
  const widths = (t: TableItem) => t.rows.flatMap((r) => r.cells.map((c) => c.node.attrs?.colwidth as number[] | undefined));
  const before = widths(base);
  const after = widths(next);
  if (stable(before) === stable(after)) return;
  cells.forEach((tc, i) => {
    const own = after[i]?.reduce((a, b) => a + (b || 0), 0);
    const tcW = tc && kidOf(kidOf(tc, 'w:tcPr'), 'w:tcW');
    if (own && tcW && stable(before[i]) !== stable(after[i])) {
      setAttr(tcW, 'w:w', own * 15);
      setAttr(tcW, 'w:type', 'dxa');
    }
  });
  const columns = named(tbl, 'w:gridCol');
  let col = 0;
  for (const cell of next.rows[0]?.cells ?? []) {
    for (const px of (cell.node.attrs?.colwidth as number[] | null) ?? [0]) {
      if (px > 0 && columns[col] && Math.round(Number(getAttr(columns[col], 'w:w')) / 15) !== px) setAttr(columns[col], 'w:w', px * 15);
      col++;
    }
  }
}

/** Tabel cu aceeași formă: se peticesc paragrafele din celule. */
function patchSameShape(s: Session, tbl: XEl, base: TableItem, next: TableItem): boolean {
  if (base.rows.length !== next.rows.length || attrsWithout(base.node) !== attrsWithout(next.node)) return false;
  const pairs: [Item[], Item[]][] = [];
  for (let r = 0; r < base.rows.length; r++) {
    const a = base.rows[r];
    const b = next.rows[r];
    if (a.cells.length !== b.cells.length || attrsWithout(a.node) !== attrsWithout(b.node)) return false;
    for (let c = 0; c < a.cells.length; c++) {
      if (attrsWithout(a.cells[c].node) !== attrsWithout(b.cells[c].node)) return false;
      pairs.push([a.cells[c].items, b.cells[c].items]);
    }
  }
  const cells = pairs.map(([a]) => cellElement(s, a, tbl));
  if (cells.some((c) => !c)) return false;
  pairs.forEach(([a, b], i) => buildContainer(s, cells[i]!, a, b));
  setWidths(tbl, base, next, cells);
  return true;
}

/** Cealaltă formă: coloane, rânduri și celule unite, pe grila din fișier. */
const tableHost = (s: Session, tbl: XEl): TableHost => ({
  fill: (tc, base, next) => buildContainer(s, tc, base, next),
  fillNew(tc, items, model, modelBase) {
    const paras = items.filter((item): item is ParaItem => item.kind === 'para' && !item.info.list);
    if (paras.length !== items.length) {
      tc.kids = tc.kids.filter((k) => isEl(k) && k.name === 'w:tcPr');
      tc.empty = false;
      buildContainer(s, tc, [], items);
      return;
    }
    const made = paras.flatMap((item) => {
      if (item.from && s.base.has(item.from)) return paragraphXml(s, item)!.map(clone);
      if (item.tokens.length === 0) {
        const empty = emptyParagraph(model);
        // Alinierea, felul (titlu sau nu) și lista sunt cele din editor; restul rămâne al vecinului.
        if (modelBase) {
          const { textAlign, type, level, quote, list, marker, depth } = modelBase.info;
          applyParaProps(empty, { ...item.info, textAlign, type, level, quote, list, marker, depth }, item.info, s.env);
        }
        // Un stil de titlu rămas (vecinul e titlu numerotat, arătat ca element de listă) ar face din celulă titlu.
        const pPr = kidOf(empty, 'w:pPr');
        const style = s.env.listStyle(getAttr(kidOf(pPr, 'w:pStyle'), 'w:val')).name;
        if (pPr && item.info.type === 'paragraph' && /^(heading\d|title|subtitle)$/.test(style)) setChild(pPr, 'w:pStyle', undefined, PPR_ORDER);
        return [empty];
      }
      if (model && modelBase) return paragraphXml(s, { ...item, from: undefined }, { p: model, base: modelBase }) ?? [];
      return generated(s, [item]);
    });
    tc.kids = [...tc.kids.filter((k) => isEl(k) && k.name === 'w:tcPr'), ...(made.length ? made : [emptyParagraph(model)])];
    tc.empty = false;
  },
  leftovers,
  usable: usableWidth(s, tbl),
  cellElement: (items, table) => cellElement(s, items, table),
});

/** Lățimea dintre margini a secțiunii în care stă elementul (twips). */
function usableWidth(s: Session, node: XEl): number {
  const doc = s.pkg.part(DOC)!;
  const all = findEls(doc, (e) => e === node || e.name === 'w:sectPr');
  const sect = all.slice(all.indexOf(node) + 1).find((e) => e.name === 'w:sectPr') ?? all.filter((e) => e.name === 'w:sectPr').pop();
  const size = kidOf(sect, 'w:pgSz');
  const margins = kidOf(sect, 'w:pgMar');
  const value = (e: XEl | undefined, name: string, fallback: number) => Number(getAttr(e, name) ?? fallback) || 0;
  return value(size, 'w:w', 11906) - value(margins, 'w:left', 1440) - value(margins, 'w:right', 1440) - value(margins, 'w:gutter', 0);
}

/** Retragerea textului elementului de listă în care stă un paragraf sau un tabel (twips). */
function listTextLeft(s: Session, li: NonNullable<ParaItem['li']>): number {
  const para = (li.first.attrs?.docxPara ?? null) as DocParaFormat | null;
  if (para?.left !== undefined) return Math.round(para.left * 20);
  const level = li.depth + (para?.levelOffset ?? 0);
  const listed = para?.list ? s.input.settings.docStyle?.lists?.[para.list]?.[level] : undefined;
  if (listed) return Math.round(listed.left * 20);
  if (s.input.settings.docStyle) {
    const numId = neighbourNum(s, { type: 'paragraph', indent: 0, para: null, flow: null, list: li.list, depth: li.depth, marker: true, quote: false });
    const numbering = s.pkg.part('word/numbering.xml');
    if (numId && numbering) {
      const all = els(rootEl(numbering));
      const num = all.find((e) => e.name === 'w:num' && getAttr(e, 'w:numId') === numId);
      const id = getAttr(kidOf(num, 'w:abstractNumId'), 'w:val');
      const abstract = all.find((e) => e.name === 'w:abstractNum' && getAttr(e, 'w:abstractNumId') === id);
      const lvl = abstract && els(abstract).find((e) => e.name === 'w:lvl' && getAttr(e, 'w:ilvl') === String(level));
      const ind = kidOf(kidOf(lvl, 'w:pPr'), 'w:ind');
      const left = getAttr(ind, 'w:left') ?? getAttr(ind, 'w:start');
      if (left !== undefined) return Number(left);
    }
  }
  return 720 * (level + 1);
}

/** Al doilea paragraf al unui element de listă stă fără semn, la retragerea textului. */
const continuationLeft = (s: Session, item: ParaItem) =>
  item.li && !item.info.marker ? listTextLeft(s, item.li) : undefined;

/** Tabelul refăcut de export: grila și celulele sunt noi, conținutul lor se peticește din paragrafele originale. */
function regenerateTable(s: Session, next: TableItem, before?: TableItem): XEl[] {
  s.regenerated++;
  // Paragrafele puse de import fără sursă țin de vecinul lor (linia unui chenar): nu se adaugă încă o dată.
  const added = before ? allParas([before]).filter((i) => !i.from) : [];
  const made = s.requests.want(next.node, () => [next.node]);
  const adopted = made ? s.importer.adopt(made) : [el('w:tbl')];
  const tbl = adopted.find((e) => e.name === 'w:tbl');
  const rows = made && tbl ? rowsOf(tbl) : [];
  next.rows.forEach((row, r) => {
    // Continuarea unei celule unite pe verticală nu are pereche în editor.
    const cells = rows[r]
      ? els(rows[r]).filter((e) => {
          const merge = e.name === 'w:tc' && kidOf(kidOf(e, 'w:tcPr'), 'w:vMerge');
          return e.name === 'w:tc' && (!merge || getAttr(merge, 'w:val') === 'restart');
        })
      : [];
    if (made && cells.length !== row.cells.length) throw new Impossible('un tabel modificat nu poate fi refăcut fără pierderi');
    row.cells.forEach((cell, c) => {
      const tc = cells[c] ?? el('w:tc');
      tc.kids = tc.kids.filter((k) => isEl(k) && k.name === 'w:tcPr');
      tc.empty = false;
      buildContainer(s, tc, added, cell.items);
      for (const p of els(tc)) {
        const pPr = p.name === 'w:p' ? kidOf(p, 'w:pPr') : undefined;
        if (pPr) pPr.kids = pPr.kids.filter((k) => !isEl(k) || k.name !== 'w:sectPr');
      }
    });
  });
  return adopted;
}

const OBJECTS = /^(w:(drawing|pict|object|instrText|fldSimple|commentReference|footnoteReference|endnoteReference|sdt)|m:oMath)$/;

/** Plasa de siguranță pentru obiecte: ce stă într-un paragraf neatins trebuie să fie și în fișierul scris. */
function objectsKept(s: Session, items: ParaItem[]): () => void {
  const expected = new Map<string, number>();
  const seen = new Set<string>();
  for (const item of items) {
    if (!item.from || seen.has(item.from) || item.sig !== s.base.get(item.from)?.sig) continue;
    seen.add(item.from);
    for (const e of findEls(s.from.get(item.from)!, (x) => OBJECTS.test(x.name))) expected.set(e.name, (expected.get(e.name) ?? 0) + 1);
  }
  return () => {
    for (const [name, count] of expected) {
      const left = [DOC, NOTES.fn, NOTES.en].reduce((n, part) => n + (s.pkg.part(part) ? named(s.pkg.part(part)!, name).length : 0), 0);
      if (left < count) throw new Impossible('un obiect din document (imagine, formă, câmp sau comentariu) s-ar pierde la salvare');
    }
  };
}

interface Placed {
  item: Item;
  /** Elementul din fișier pe care îl continuă. */
  source?: XEl;
  nodes: XEl[];
}

/** Un tabel ajuns într-un element de listă (sau scos din el) își primește retragerea. */
function placeInList(s: Session, next: TableItem, before: TableItem | undefined, nodes: XEl[]): void {
  const tbl = nodes.find((n) => n.name === 'w:tbl');
  if (!tbl) return;
  if (next.li && (!before?.li || before.li.depth !== next.li.depth)) {
    indentTable(tbl, listTextLeft(s, next.li), usableWidth(s, tbl));
  } else if (!next.li && before?.li && !next.node.attrs?.docxTable) indentTable(tbl, undefined, 0);
}

/** Reface conținutul unui recipient (corp, celulă, notă) după ordinea din editor. */
function buildContainer(s: Session, container: XEl, base: Item[], next: Item[]): void {
  const inside = (p: XEl) => {
    for (let n = s.up.get(p); n; n = s.up.get(n)) if (n === container) return true;
    return false;
  };
  const flow = (from: string) => {
    const p = s.from.get(from)!;
    return inTextbox(s, p) ? undefined : p;
  };
  const baseTables = base.filter((i): i is TableItem => i.kind === 'table');
  const tableXml = new Map<TableItem, XEl>();
  for (const table of baseTables) {
    const from = fromsOf([table]).find((f) => flow(f) && inside(flow(f)!));
    const tbl = from ? tableOf(s, s.from.get(from)!, container) : undefined;
    if (tbl) tableXml.set(table, tbl);
  }
  const managed: XEl[] = [
    ...base.flatMap((i) => (i.kind === 'para' && i.from && flow(i.from) && inside(flow(i.from)!) ? [flow(i.from)!] : [])),
    ...tableXml.values(),
  ];
  // Un bloc netextual neschimbat nu se atinge; unul nou se generează.
  const keptBlocks = new Set(base.flatMap((i) => (i.kind === 'gen' ? [i.sig] : [])));
  const tables = matchTables(baseTables, next.filter((i): i is TableItem => i.kind === 'table'));
  // La fel pentru paragrafele puse de import fără sursă (de exemplu linia de sub un paragraf cu chenar).
  const added = base.flatMap((i) => (i.kind === 'para' && !i.from ? [i.sig] : []));

  const placed: Placed[] = [];
  for (let k = 0; k < next.length; k++) {
    const item = next[k];
    if (item.kind === 'gen') {
      if (keptBlocks.has(item.sig)) continue;
      const made = s.requests.want(item.node, () => [item.node]);
      placed.push({ item, nodes: made ? s.importer.adopt(made) : [] });
    } else if (item.kind === 'table') {
      const before = tables.get(item);
      const tbl = before && tableXml.get(before);
      if (before && tbl) {
        const unchanged = before.sig === item.sig && stable(fromsOf([before])) === stable(fromsOf([item]));
        if (unchanged || patchSameShape(s, tbl, before, item) || patchGrid(tableHost(s, tbl), tbl, before, item)) {
          placed.push({ item, source: tbl, nodes: [tbl] });
        } else placed.push({ item, source: tbl, nodes: regenerateTable(s, item, before) });
      } else placed.push({ item, nodes: regenerateTable(s, item) });
      placeInList(s, item, before, placed[placed.length - 1].nodes);
    } else {
      if (!item.from) {
        const same = added.indexOf(item.sig);
        if (same >= 0) {
          added.splice(same, 1);
          continue;
        }
      }
      const p = item.from && s.base.has(item.from) ? flow(item.from) : undefined;
      // Caseta de text se peticește pe loc, separat.
      if (item.from && s.base.has(item.from) && !p) continue;
      if (p) {
        // Venit din alt recipient (celule unite, mutare): se pune o copie, originalul pleacă de acolo.
        const nodes = paragraphXml(s, item)!.map((n) => (n === p && !inside(p) ? clone(p) : n));
        placed.push({ item, source: s.originals.has(item) ? p : undefined, nodes });
      } else {
        // Elementele noi ale aceleiași liste se generează împreună, ca să numere.
        const group = [item];
        while (item.info.list && next[k + 1]?.kind === 'para') {
          const other = next[k + 1] as ParaItem;
          if ((other.from && s.base.has(other.from)) || other.listRoot !== item.listRoot) break;
          group.push(other);
          k++;
        }
        placed.push({ item, nodes: generated(s, group) });
      }
    }
  }

  // Ordinea: ce e în cel mai lung șir crescător rămâne pe loc, restul se mută.
  const order = new Map<XEl, number>();
  findEls(container, () => true).forEach((e, i) => order.set(e, i));
  const originals = placed.filter((x) => x.source && order.has(x.source));
  const still = increasing(originals.map((x) => order.get(x.source!)!));
  const stayers = new Set(originals.filter((_, i) => still.has(i)));
  const used = new Set(placed.flatMap((x) => (x.source ? [x.source] : [])));

  for (const x of stayers) {
    const parent = s.up.get(x.source!)!;
    parent.kids.splice(parent.kids.indexOf(x.source!), 1, ...x.nodes);
    x.nodes.forEach((n) => s.up.set(n, parent));
  }
  const gone = managed.filter((m) => ![...stayers].some((x) => x.source === m));
  detach(s, gone, new Set(gone.filter((m) => !used.has(m))));

  let previous: XEl | undefined;
  placed.forEach((x, index) => {
    if (stayers.has(x)) {
      previous = x.nodes[x.nodes.length - 1] ?? previous;
      return;
    }
    if (x.nodes.length === 0) return;
    let parent = previous && s.up.get(previous);
    let at: number;
    if (parent && parent.kids.includes(previous!)) {
      at = parent.kids.indexOf(previous!) + 1;
      // Paragraful nou de la sfârșitul unei secțiuni o închide el.
      const section = previous!.name === 'w:p' ? kidOf(kidOf(previous!, 'w:pPr'), 'w:sectPr') : undefined;
      const last = x.nodes[x.nodes.length - 1];
      if (section && x.item.kind === 'para' && x.item.from && last.name === 'w:p') {
        const old = kidOf(previous!, 'w:pPr')!;
        old.kids = old.kids.filter((k) => k !== section);
        let pPr = kidOf(last, 'w:pPr');
        if (!pPr) last.kids.unshift((pPr = el('w:pPr')));
        setChild(pPr, 'w:sectPr', section, PPR_ORDER);
        last.empty = false;
      }
    } else {
      const after = placed.slice(index + 1).find((y) => stayers.has(y) && y.nodes.length > 0);
      const anchor = after?.nodes[0];
      parent = anchor ? s.up.get(anchor)! : container;
      const section = parent.kids.findIndex((k) => isEl(k) && k.name === 'w:sectPr');
      at = anchor ? parent.kids.indexOf(anchor) : section < 0 ? parent.kids.length : section;
    }
    parent.kids.splice(at, 0, ...x.nodes);
    parent.empty = false;
    x.nodes.forEach((n) => s.up.set(n, parent!));
    previous = x.nodes[x.nodes.length - 1];
  });
  if (container.name === 'w:tc' && !container.kids.some((k) => isEl(k) && k.name === 'w:p')) container.kids.push(el('w:p'));
}

const noteKind = (item: Item) => (item.kind === 'para' && item.from?.match(/^(fn|en)\./)?.[1]) as 'fn' | 'en' | undefined | false;

/** Scoate din corp paragrafele notelor (editorul le ține într-o listă la sfârșit). */
function takeNotes(items: Item[]): { body: Item[]; notes: ParaItem[] } {
  const body: Item[] = [];
  const notes: ParaItem[] = [];
  let kind: string | undefined;
  for (const item of items) {
    const own = noteKind(item);
    const continues = kind && item.kind === 'para' && !item.from && item.info.list;
    if (own || continues) {
      const p = item as ParaItem;
      kind = own || kind;
      // Lista notelor e a editorului, nu o numerotare din fișier.
      const info = { ...p.info, list: undefined, marker: false, depth: 0 };
      notes.push({ ...p, info, sig: paraSig(info, p.nodes) });
    } else {
      kind = undefined;
      body.push(item);
    }
  }
  return { body, notes };
}

function patchNotes(s: Session, base: ParaItem[], next: ParaItem[]): void {
  const noteOf = (from: string) => {
    let n = s.from.get(from);
    while (n && !/^w:(footnote|endnote)$/.test(n.name)) n = s.up.get(n);
    return n;
  };
  const owners: (XEl | undefined)[] = [];
  let current: XEl | undefined;
  for (const item of next) {
    if (item.from && s.base.has(item.from)) current = noteOf(item.from);
    owners.push(current);
  }
  for (const note of new Set(base.map((b) => noteOf(b.from!)))) {
    if (!note) continue;
    const mine = next.filter((_, i) => owners[i] === note);
    buildContainer(s, note, base.filter((b) => noteOf(b.from!) === note), mine);
    if (!note.kids.some((k) => isEl(k) && k.name === 'w:p')) note.kids.push(el('w:p'));
  }
}

/** Notele fără trimitere dispar; o trimitere dublată (lipire) rămâne o singură dată. */
function tidyNotes(s: Session, hadRefs: Map<string, Set<string>>): void {
  const doc = s.pkg.part(DOC)!;
  for (const [kind, part] of [['footnote', NOTES.fn], ['endnote', NOTES.en]] as const) {
    const seen = new Set<string>();
    const walk = (node: XEl) => {
      node.kids = node.kids.filter((child) => {
        if (!isEl(child)) return true;
        if (child.name === `w:${kind}Reference`) {
          const id = getAttr(child, 'w:id')!;
          if (seen.has(id)) return false;
          seen.add(id);
        }
        // Cele două variante ale unei casete au aceleași trimiteri.
        if (child.name !== 'mc:Fallback') walk(child);
        return true;
      });
    };
    walk(doc);
    const notes = s.pkg.part(part);
    if (!notes) continue;
    const root = rootEl(notes);
    root.kids = root.kids.filter((n) => !isEl(n) || !hadRefs.get(kind)!.has(getAttr(n, 'w:id') ?? '') || seen.has(getAttr(n, 'w:id')!));
  }
}

const sections = (pkg: Package) => named(pkg.part(DOC)!, 'w:sectPr').filter((e) => e.kids.length > 0);

function patchSettings(s: Session): void {
  const { baseSettings, settings } = s.input;
  const a = settingsKey(baseSettings);
  const b = settingsKey(settings);
  if (stable(a) === stable(b)) return;
  const list = sections(s.pkg);
  if (list.length === 0) throw new Impossible('documentul nu are setări de pagină în care să scrie');

  if (a.pageSize !== b.pageSize || a.orientation !== b.orientation) {
    const { width, height } = getPageTwips(b.pageSize, settings.page);
    const [w, h] = b.orientation === 'landscape' ? [height, width] : [width, height];
    for (const sect of list) {
      const size = kidOf(sect, 'w:pgSz') ?? el('w:pgSz');
      setAttr(size, 'w:w', w);
      setAttr(size, 'w:h', h);
      setAttr(size, 'w:orient', b.orientation === 'landscape' ? 'landscape' : undefined);
      setChild(sect, 'w:pgSz', size, SECT_ORDER);
    }
  }
  if (a.margins !== b.margins) {
    const margins = getMarginsTwips(b.margins, settings.page);
    for (const sect of list) {
      const mar = kidOf(sect, 'w:pgMar') ?? el('w:pgMar');
      for (const side of ['top', 'right', 'bottom', 'left'] as const) setAttr(mar, `w:${side}`, margins[side]);
      setChild(sect, 'w:pgMar', mar, SECT_ORDER);
    }
  }
  if (a.hideFirst !== b.hideFirst) {
    for (const sect of list) setChild(sect, 'w:titlePg', b.hideFirst ? el('w:titlePg') : undefined, SECT_ORDER);
  }

  const numbersIn = (k: ReturnType<typeof settingsKey>, kind: string) =>
    k.showPageNumbers && k.position === kind ? [k.format, k.align] : null;
  for (const kind of ['header', 'footer'] as const) {
    const text = kind === 'header' ? 'headerText' : 'footerText';
    const changed = a[text] !== b[text] || stable(numbersIn(a, kind)) !== stable(numbersIn(b, kind));
    if (changed) setBand(s, list, kind, 'default');
    if (b.hideFirst && !a.hideFirst) setBand(s, list, kind, 'first');
  }
}

/** O parte nouă de antet sau subsol și trimiterea ei; cele vechi rămân neatinse în pachet. */
function setBand(s: Session, list: XEl[], kind: 'header' | 'footer', type: 'default' | 'first'): void {
  const tag = kind === 'header' ? 'w:hdr' : 'w:ftr';
  const reference = `w:${kind}Reference`;
  const has = (sect: XEl) => els(sect).find((e) => e.name === reference && (getAttr(e, 'w:type') ?? 'default') === type);
  if (type === 'first' && list.some(has)) return;
  const wanted = s.requests.want('settings', () => []);
  if (!wanted) return;
  const source = s.requests.source!;
  let xml: string | undefined;
  if (type === 'default') {
    const sect = sections(source)[0];
    const ref = sect && els(sect).find((e) => e.name === reference && getAttr(e, 'w:type') === 'default');
    const target = ref && getAttr(source.relation(DOC, getAttr(ref, 'r:id')!), 'Target');
    const doc = target ? source.part(`word/${target}`) : undefined;
    if (doc) xml = serializeXml(doc);
  }
  xml ??= `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></${tag}>`;
  const name = s.pkg.freeName((n) => `word/${kind}PF${n}.xml`);
  s.pkg.create(name, xml, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
  const id = s.pkg.addRelation(DOC, kind, name.slice('word/'.length));
  const referencing = list.filter(has);
  for (const sect of referencing.length ? referencing : [list[0]]) {
    const ref = has(sect);
    if (ref) setAttr(ref, 'r:id', id);
    else {
      sect.kids.unshift(el(reference, { 'w:type': type, 'r:id': id }));
      sect.empty = false;
    }
  }
  const root = rootEl(s.pkg.part(DOC)!);
  if (!getAttr(root, 'xmlns:r')) setAttr(root, 'xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
}

/** Ultima verificare înainte de scriere: mai bine niciun fișier decât unul stricat. */
function verify(pkg: Package, changed: string[]): void {
  for (const name of changed) {
    const doc = pkg.part(name)!;
    const after = parseXml(serializeXml(doc));
    const before = pkg.before(name);
    const known = before ? problems(parseXml(before)) : [];
    // O ordine neobișnuită pe care Word o acceptă deja în original vine și cu celulele copiate din el.
    const usual = new Set(known.filter((k) => k.startsWith('ordine')));
    for (const problem of problems(after)) {
      if (usual.has(problem)) continue;
      const at = known.indexOf(problem);
      if (at < 0) throw new Impossible(`${name}: ${problem}`);
      known.splice(at, 1);
    }
    if (!/^word\/[^/]+\.xml$/.test(name)) continue;
    const nodes = findEls(doc, () => true);
    for (const node of nodes) {
      for (const attr of ['r:id', 'r:embed', 'r:link']) {
        const id = getAttr(node, attr);
        if (id && !pkg.relation(name, id)) throw new Impossible(`o trimitere din ${name} a rămas fără țintă`);
      }
    }
    const used = nodes.filter((n) => n.name === 'w:numId' && n.attrs && getAttr(n, 'w:val') !== '0');
    if (name !== 'word/numbering.xml' && used.length > 0) {
      const numbering = pkg.part('word/numbering.xml');
      const known = new Set(numbering ? named(numbering, 'w:num').map((n) => getAttr(n, 'w:numId')) : []);
      if (changed.includes('word/numbering.xml') && used.some((n) => !known.has(getAttr(n, 'w:val')))) {
        throw new Impossible('o listă a rămas fără numerotare');
      }
    }
  }
}

async function attempt(input: PatchInput, requests: Requests): Promise<PatchResult> {
  const pkg = await Package.load(input.original);
  await pkg.read(DOC, NOTES.fn, NOTES.en, 'word/styles.xml', 'word/numbering.xml', '[Content_Types].xml', /^word\/_rels\//);
  const doc = pkg.part(DOC);
  const body = doc && kidOf(rootEl(doc), 'w:body');
  if (!doc || !body) throw new Impossible('corpul documentului nu se poate citi');

  const from = new Map<string, XEl>();
  named(doc, 'w:p').forEach((p, i) => from.set(String(i), p));
  const up = parents(doc);
  for (const [kind, part] of Object.entries(NOTES)) {
    const notes = pkg.part(part);
    if (!notes) continue;
    named(notes, 'w:p').forEach((p, i) => from.set(`${kind}.${i}`, p));
    for (const [child, parent] of parents(notes)) up.set(child, parent);
  }

  const importer = new Importer(pkg, requests.source);
  const baseItems = takeNotes(toItems(input.base.content, input.tag));
  const nextItems = takeNotes(toItems(input.current.content, input.tag));
  const base = new Map<string, ParaItem>();
  for (const item of [...allParas(baseItems.body), ...baseItems.notes]) {
    if (!item.from) continue;
    if (!from.has(item.from)) throw new Impossible('legătura cu paragrafele din fișier s-a pierdut');
    const known = base.get(item.from);
    base.set(item.from, known ? { ...known, tokens: [...known.tokens, ...item.tokens] } : item);
  }
  if (base.size === 0 && allParas(baseItems.body).length > 0) throw new Impossible('legătura cu paragrafele din fișier s-a pierdut');
  const body_ = joinSplits(nextItems.body, base);
  const notes = joinSplits(nextItems.notes, base) as ParaItem[];

  // Obiectele pot fi mutate dintr-un paragraf în altul: se iau cele originale.
  const objects = new Map<string, XEl>();
  for (const [key, item] of base) {
    if (!item.tokens.some((t) => t.k === 'img' || t.k === 'note')) continue;
    for (const [object, node] of objectsOf(from.get(key)!, item.tokens)) objects.set(object, clone(node));
  }
  const env: PatchEnv = {
    style(name) {
      const found = importer.style(name);
      if (!found) requests.want('styles', () => []);
      return found;
    },
    link: (href) => pkg.addRelation(DOC, 'hyperlink', href, true),
    listStyle: (id) => importer.listStyle(id),
    object(token) {
      const known = objects.get(tokenKey(token));
      if (known) return clone(known);
      if (token.k !== 'img' || !token.node) return undefined;
      const node = token.node;
      const made = requests.want(`img:${token.key}:${token.width ?? ''}`, () => [{ type: 'paragraph', content: [node] }]);
      if (!made) return el('w:drawing');
      const drawing = named(importer.adopt(made)[0] ?? el('w:p'), 'w:drawing')[0];
      return drawing;
    },
    numId(kind, info) {
      const near = neighbourNum(session, { ...info, list: kind });
      if (near) return near;
      const type = kind === 'bullet' ? 'bulletList' : 'orderedList';
      const made = requests.want(`num:${kind}`, () => [
        { type, content: [{ type: 'listItem', content: [{ type: 'paragraph' }] }] },
      ]);
      if (!made) return '0';
      return getAttr(named(importer.adopt(made)[0] ?? el('w:p'), 'w:numId')[0], 'w:val');
    },
  };
  const session: Session = { input, pkg, importer, requests, env, objects, from, up, base, originals: new Set(), regenerated: 0 };
  chooseOriginals(session, [...allParas(body_), ...notes]);

  const hadRefs = new Map(
    ['footnote', 'endnote'].map((kind) => [kind, new Set(named(doc, `w:${kind}Reference`).map((r) => getAttr(r, 'w:id')!))]),
  );
  const checkObjects = objectsKept(session, [...allParas(body_), ...notes]);
  patchTextboxes(session, allParas(body_));
  buildContainer(session, body, baseItems.body, body_);
  patchNotes(session, [...base.values()].filter((b) => /^(fn|en)\./.test(b.from!)), notes);
  tidyNotes(session, hadRefs);
  patchSettings(session);

  await importer.uniqueDrawings();

  // Word cere ca o celulă să se încheie cu paragraf, și după un tabel pus în ea.
  for (const cell of named(doc, 'w:tc')) {
    const blocks = els(cell).filter((e) => e.name === 'w:p' || e.name === 'w:tbl');
    if (blocks[blocks.length - 1]?.name === 'w:tbl') cell.kids.push(el('w:p'));
  }
  // La prima trecere conținutul nou nu e încă adus.
  if (!requests.needed || requests.source) {
    checkTyped(input, pkg);
    checkObjects();
  }
  const changed = pkg.changed();
  if (changed.length === 0) return { status: 'patched', data: input.original, changed: false, regenerated: 0 };
  if (requests.needed && !requests.source) return { status: 'impossible', reason: 'generare' };
  if (pkg.zip.file(/^_xmlsignatures\//).length > 0) {
    if (!input.unsign) throw new Impossible('fișierul are semnătură digitală, care nu mai e valabilă după modificare', true);
    await pkg.unsign();
  }
  for (const name of changed) {
    const same = requests.source?.part(name);
    const main = requests.source?.part(DOC);
    declareNamespaces(rootEl(pkg.part(name)!), [same, main].flatMap((d) => (d ? [rootEl(d)] : [])));
  }
  verify(pkg, changed);
  return { status: 'patched', data: await pkg.build(), changed: true, regenerated: session.regenerated };
}

const words = (text: string) => text.match(/[\p{L}\p{N}]+/gu) ?? [];

function blockTexts(node: ProseMirrorNode, out: string[] = []): string[] {
  const kids = node.content ?? [];
  if (kids.some((k) => k.type === 'text')) {
    out.push(kids.map((k) => (k.type === 'text' ? k.text : ' ')).join(''));
  } else kids.forEach((k) => blockTexts(k, out));
  return out;
}

/** Plasa de siguranță: un cuvânt scris de om care nu ajunge în fișier oprește salvarea, nu dispare în tăcere. */
function checkTyped(input: PatchInput, pkg: Package): void {
  const count = new Map<string, number>();
  for (const word of blockTexts(input.base).flatMap(words)) count.set(word, (count.get(word) ?? 0) + 1);
  const added = blockTexts(input.current)
    .flatMap(words)
    .filter((word) => {
      const left = count.get(word) ?? 0;
      count.set(word, left - 1);
      return left <= 0;
    });
  if (added.length === 0) return;
  const written = ['word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml']
    .flatMap((name) => {
      const part = pkg.part(name);
      return part ? named(part, 'w:p') : [];
    })
    .map((p) =>
      findEls(p, (t) => /^w:(t|tab|br)$/.test(t.name))
        .map((t) => (t.name === 'w:t' ? decodeXml(t.kids.join('')) : ' '))
        .join(''),
    )
    .join('\n');
  // Textul neatins își păstrează sedilele, pe care editorul le arată ca virgule.
  const shown = fixCedillaDiacritics(written);
  if (added.some((word) => !shown.includes(word))) {
    throw new Impossible('o parte din textul scris nu poate fi așezată în fișierul original');
  }
}

export async function patchDocx(input: PatchInput): Promise<PatchResult> {
  try {
    // Deschis și salvat fără nicio editare: fișierul rămâne octet cu octet.
    if (stable(input.base) === stable(input.current) && stable(settingsKey(input.baseSettings)) === stable(settingsKey(input.settings))) {
      return { status: 'patched', data: input.original, changed: false, regenerated: 0 };
    }
    const requests = new Requests();
    let result = await attempt(input, requests);
    if (requests.needed) {
      await requests.run(input);
      result = await attempt(input, requests);
    }
    return result;
  } catch (err) {
    if (err instanceof Impossible) return { status: 'impossible', reason: err.message, ...(err.signed ? { signed: true } : {}) };
    console.error('docx-patch', err);
    return { status: 'impossible', reason: 'documentul are o structură pe care PatruFoi nu o poate modifica pe bucăți' };
  }
}
