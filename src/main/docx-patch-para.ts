/**
 * Un paragraf din fișier, modificat la nivel de literă: ce nu s-a schimbat rămâne XML-ul original, iar
 * ce nu se vede în editor (comentarii, bookmark-uri, coduri de câmp, `w:del`) stă la locul lui.
 */
import { fixCedillaDiacritics } from '../shared/diacritics';
import { replaceTextSymbols } from './docx-sym';
import { commonPairs, sameMarks, tokenKey, type Marks, type ParaInfo, type Token } from './docx-patch-model';
import {
  clone,
  decodeXml,
  el,
  els,
  escapeText,
  findEls,
  getAttr,
  isEl,
  kidOf,
  named,
  parents,
  serializeXml,
  setAttr,
  setChild,
  type XEl,
  type XNode,
} from './xml-tree';

export const RPR_ORDER = [
  'w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps', 'w:strike', 'w:dstrike',
  'w:outline', 'w:shadow', 'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden',
  'w:color', 'w:spacing', 'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect',
  'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout',
  'w:specVanish', 'w:oMath', 'w:rPrChange',
] as const;

export const PPR_ORDER = [
  'w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr',
  'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
  'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd',
  'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
  'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr',
  'w:sectPr', 'w:pPrChange',
] as const;

export interface PatchEnv {
  /** Id-ul stilului cu numele dat; îl adaugă în fișier dacă lipsește. */
  style(name: string): string | undefined;
  /** Relația pentru un link extern. */
  link(href: string): string;
  /** Conținutul unei secvențe pentru o imagine sau o notă pusă în paragraf (mutată ori nouă). */
  object(token: Token): XEl | undefined;
  /** Stilul cu id-ul dat: numele și dacă aduce el numerotarea. */
  listStyle(id: string | undefined): { name: string; numbered: boolean };
  /** `numId`-ul pentru un element de listă care nu era listă în fișier. */
  numId(kind: 'bullet' | 'ordered', info: ParaInfo): string | undefined;
}

interface Atom {
  k: Token['k'];
  ch?: string;
  /** Semnul din editor nu se poate deduce (font de pictograme). */
  wild?: boolean;
  run: XEl;
  child: XEl;
  /** La text: a câta literă din `w:t`. */
  offset: number;
}

const HIDDEN = new Set(['w:pPr', 'w:rPr', 'w:del', 'w:moveFrom', 'w:txbxContent', 'w:sdtPr', 'w:sdtEndPr']);
const OBJECTS = new Set(['w:drawing', 'w:pict', 'w:object', 'mc:AlternateContent']);

/** Câte imagini arată editorul pentru un obiect din fișier. */
export function imageCount(node: XEl): number {
  if (node.name === 'mc:AlternateContent') {
    const fallback = kidOf(node, 'mc:Fallback');
    const drawn = fallback ? findEls(fallback, (e) => e.name === 'w:pict' || e.name === 'w:drawing').reduce((n, d) => n + imageCount(d), 0) : 0;
    if (drawn > 0) return drawn;
    const choice = kidOf(node, 'mc:Choice');
    return choice && findEls(choice, (e) => /^(c|cx):chart$/.test(e.name)).length > 0 ? 1 : 0;
  }
  const inside = findEls(node, (e) => e.name === 'a:blip' || e.name === 'v:imagedata' || /^(c|cx):chart$/.test(e.name), (e) => e.name === 'w:txbxContent');
  const images = inside.filter((e) => e.name === 'a:blip' || e.name === 'v:imagedata').length;
  return images || (inside.length > 0 ? 1 : 0);
}

const textOf = (t: XEl) => decodeXml(t.kids.filter((k): k is string => !isEl(k)).join(''));

function symChar(sym: XEl): { ch?: string; wild?: boolean } {
  const plain = replaceTextSymbols(serializeXml(sym));
  const m = plain.match(/^<w:t[^>]*>([\s\S]*)<\/w:t>$/);
  return m ? { ch: decodeXml(m[1]) } : { wild: true };
}

function runAtoms(run: XEl): Atom[] {
  const out: Atom[] = [];
  const push = (k: Atom['k'], child: XEl, extra: Partial<Atom> = {}) => out.push({ k, run, child, offset: 0, ...extra });
  for (const child of els(run)) {
    switch (child.name) {
      case 'w:t':
        [...textOf(child)].forEach((ch, offset) => push('c', child, { ch, offset }));
        break;
      case 'w:tab': push('c', child, { ch: '\t' }); break;
      case 'w:noBreakHyphen': push('c', child, { ch: '\u2011' }); break;
      case 'w:softHyphen': push('c', child, { ch: '\u00AD' }); break;
      case 'w:sym': push('c', child, symChar(child)); break;
      case 'w:cr': push('br', child); break;
      case 'w:br': {
        const type = getAttr(child, 'w:type') ?? 'textWrapping';
        if (type === 'page') push('pb', child);
        else if (type === 'textWrapping') push('br', child);
        break;
      }
      case 'w:footnoteReference':
      case 'w:endnoteReference':
        push('note', child);
        break;
      case 'w:fldChar': {
        const box = named(child, 'w:checkBox')[0];
        if (!box) break;
        const flag = kidOf(box, 'w:checked') ?? kidOf(box, 'w:default');
        const on = flag && !['0', 'false', 'off'].includes(getAttr(flag, 'w:val') ?? '1');
        push('c', child, { ch: on ? '☒' : '☐', wild: true });
        break;
      }
      default:
        if (OBJECTS.has(child.name)) {
          for (let i = imageCount(child); i > 0; i--) push('img', child);
        }
    }
  }
  return out;
}

export function paragraphRuns(p: XEl): XEl[] {
  const runs: XEl[] = [];
  const walk = (node: XEl) => {
    for (const child of els(node)) {
      if (HIDDEN.has(child.name)) continue;
      if (child.name === 'w:r') runs.push(child);
      else if (child.name === 'mc:AlternateContent') {
        const branch = kidOf(child, 'mc:Fallback') ?? kidOf(child, 'mc:Choice');
        if (branch) walk(branch);
      } else walk(child);
    }
  };
  walk(p);
  return runs;
}

const atomsOf = (p: XEl) => paragraphRuns(p).flatMap(runAtoms);

/** Imaginile și trimiterile din paragraf, pe cheia lor din editor, ca o mutare să ducă obiectul original. */
export function objectsOf(p: XEl, base: Token[]): [string, XEl][] {
  const atoms = atomsOf(p);
  const at = align(base, atoms);
  if (!at) return [];
  return base.flatMap((token, i): [string, XEl][] =>
    token.k === 'img' || token.k === 'note' ? [[tokenKey(token), atoms[at[i]].child]] : [],
  );
}

/** Leagă fiecare semn al editorului de locul lui din XML; `null` dacă textele nu se potrivesc. */
function align(base: Token[], atoms: Atom[]): number[] | null {
  const out: number[] = [];
  let j = 0;
  for (const token of base) {
    while (j < atoms.length) {
      const a = atoms[j];
      if (a.k === token.k && (a.k !== 'c' || a.wild || fixCedillaDiacritics(a.ch!) === token.ch)) break;
      j++;
    }
    if (j === atoms.length) return null;
    out.push(j++);
  }
  return out;
}

const hex = (color: string): string => {
  const rgb = color.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgb) return rgb.slice(1, 4).map((n) => Number(n).toString(16).padStart(2, '0')).join('').toUpperCase();
  const h = color.replace('#', '');
  return (h.length === 3 ? [...h].map((c) => c + c).join('') : h).toUpperCase();
};

const halfPoints = (size: string) => {
  const n = parseFloat(size);
  return Math.round((/px\s*$/i.test(size) ? n * 0.75 : n) * 2);
};

/** Schimbă în `rPr` doar proprietățile în care `to` diferă de `from`. */
export function applyMarks(rPr: XEl, from: Marks, to: Marks): XEl {
  const set = (name: string, attrs: Record<string, string | number> | undefined) =>
    setChild(rPr, name, attrs && el(name, attrs), RPR_ORDER);
  const toggle = (on: boolean | undefined, ...names: string[]) => {
    for (const name of names) set(name, on ? {} : { 'w:val': '0' });
  };
  if (Boolean(from.b) !== Boolean(to.b)) toggle(to.b, 'w:b', 'w:bCs');
  if (Boolean(from.i) !== Boolean(to.i)) toggle(to.i, 'w:i', 'w:iCs');
  if (Boolean(from.s) !== Boolean(to.s)) toggle(to.s, 'w:strike');
  if (Boolean(from.u) !== Boolean(to.u)) set('w:u', { 'w:val': to.u ? 'single' : 'none' });
  if (Boolean(from.sub) !== Boolean(to.sub) || Boolean(from.sup) !== Boolean(to.sup)) {
    set('w:vertAlign', { 'w:val': to.sub ? 'subscript' : to.sup ? 'superscript' : 'baseline' });
  }
  if (from.color !== to.color) set('w:color', { 'w:val': to.color ? hex(to.color) : 'auto' });
  const font = (m: Marks) => (m.code ? 'Consolas' : m.font?.split(',')[0].replace(/['"]/g, '').trim());
  if (font(from) !== font(to)) {
    const name = font(to);
    set('w:rFonts', name ? { 'w:ascii': name, 'w:hAnsi': name, 'w:eastAsia': name, 'w:cs': name } : undefined);
  }
  if (from.size !== to.size) {
    for (const name of ['w:sz', 'w:szCs']) set(name, to.size ? { 'w:val': halfPoints(to.size) } : undefined);
  }
  const fill = (m: Marks) => m.hl ?? (m.code ? '#F1F5F9' : undefined);
  if (fill(from) !== fill(to)) {
    const color = fill(to);
    set('w:highlight', undefined);
    set('w:shd', color ? { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': hex(color) } : undefined);
  }
  return rPr;
}

interface Piece {
  /** Literă de pus într-un `w:t`. */
  ch?: string;
  node?: XEl;
  rPr: XEl | undefined;
  /** Linkul cerut când diferă de cel din fișier; `''` = fără link. */
  link?: string;
  split?: boolean;
}

const SPLIT = 'pf:split';

function buildRuns(pieces: Piece[], attrs: string, links: Map<XEl, string>): XNode[] {
  const out: XNode[] = [];
  let current: { run: XEl; key: string; text?: XEl } | undefined;
  for (const piece of pieces) {
    if (piece.split) {
      out.push(el(SPLIT));
      current = undefined;
      continue;
    }
    const key = `${piece.rPr ? serializeXml(piece.rPr) : ''}|${piece.link ?? '-'}`;
    if (!current || current.key !== key) {
      const run: XEl = { name: 'w:r', attrs, kids: piece.rPr ? [clone(piece.rPr)] : [], empty: false };
      current = { run, key };
      if (piece.link !== undefined) links.set(run, piece.link);
      out.push(run);
    }
    if (piece.ch !== undefined && piece.ch !== '\t') {
      if (!current.text) {
        current.text = { name: 'w:t', attrs: ' xml:space="preserve"', kids: [''], empty: false };
        current.run.kids.push(current.text);
      }
      current.text.kids[0] = `${current.text.kids[0]}${escapeText(piece.ch)}`;
    } else {
      current.text = undefined;
      current.run.kids.push(piece.ch === '\t' ? el('w:tab') : piece.node!);
    }
  }
  return out;
}

interface Field {
  runs: XEl[];
  result: XEl[];
}

function complexFields(runs: XEl[]): Field[] {
  const out: Field[] = [];
  const open: (Field & { separated: boolean })[] = [];
  for (const run of runs) {
    const type = getAttr(kidOf(run, 'w:fldChar'), 'w:fldCharType');
    if (type === 'begin') open.push({ runs: [], result: [], separated: false });
    for (const field of open) field.runs.push(run);
    const top = open[open.length - 1];
    if (type === 'separate' && top) top.separated = true;
    else if (type === 'end' && top) out.push(open.pop()!);
    else if (!type) for (const field of open) if (field.separated) field.result.push(run);
  }
  return out;
}

const runProps = (run: XEl | undefined) => kidOf(run, 'w:rPr');

/** Proprietățile semnului de paragraf, ca punct de plecare când nu există nicio secvență. */
function markProps(p: XEl): XEl | undefined {
  const rPr = kidOf(kidOf(p, 'w:pPr'), 'w:rPr');
  if (!rPr) return undefined;
  const copy = clone(rPr);
  copy.kids = copy.kids.filter((k) => !isEl(k) || !/^w:(ins|del|moveFrom|moveTo|rPrChange)$/.test(k.name));
  return copy;
}

function setImageWidth(object: XEl, width: number): XEl {
  const copy = clone(object);
  let ratio: number | undefined;
  for (const extent of findEls(copy, (e) => e.name === 'wp:extent' || e.name === 'a:ext')) {
    const cx = Number(getAttr(extent, 'cx'));
    const cy = Number(getAttr(extent, 'cy'));
    if (!cx || !cy) continue;
    ratio ??= (width * 9525) / cx;
    setAttr(extent, 'cx', Math.round(cx * ratio));
    setAttr(extent, 'cy', Math.round(cy * ratio));
  }
  for (const shape of findEls(copy, (e) => e.name.startsWith('v:'))) {
    const style = getAttr(shape, 'style');
    const current = style?.match(/(?:^|;)\s*width\s*:\s*([\d.]+)pt/i);
    if (!style || !current) continue;
    const by = (width * 0.75) / Number(current[1]);
    setAttr(shape, 'style', style.replace(/((?:^|;)\s*(?:width|height)\s*:\s*)([\d.]+)pt/gi, (_, head: string, v: string) => `${head}${Math.round(Number(v) * by * 100) / 100}pt`));
  }
  return copy;
}

/** Paragraful rupt la semnele `pf:split`; containerele (link, sdt) se repetă de o parte și de alta. */
function splitAt(node: XEl): XEl[] {
  const parts: XEl[] = [{ ...node, kids: [] }];
  for (const kid of node.kids) {
    const last = parts[parts.length - 1];
    if (!isEl(kid)) last.kids.push(kid);
    else if (kid.name === SPLIT) parts.push({ ...node, kids: [] });
    else if (kid.name !== 'w:r' && named(kid, SPLIT).length > 0) {
      splitAt(kid).forEach((sub, i) => {
        if (i > 0) parts.push({ ...node, kids: [] });
        parts[parts.length - 1].kids.push(sub);
      });
    } else last.kids.push(kid);
  }
  return parts;
}

function splitParagraph(p: XEl): XEl[] {
  if (named(p, SPLIT).length === 0) return [p];
  const parts = splitAt(p);
  const pPr = kidOf(p, 'w:pPr');
  return parts.map((part, i) => {
    const kids = part.kids.filter((k) => !isEl(k) || k.name !== 'w:pPr');
    if (pPr) {
      const own = clone(pPr);
      if (i < parts.length - 1) own.kids = own.kids.filter((k) => !isEl(k) || k.name !== 'w:sectPr');
      kids.unshift(own);
    }
    let attrs = part.attrs;
    if (i > 0) {
      attrs = attrs.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '');
      for (const sdtPr of findEls({ ...part, kids }, (e) => e.name === 'w:sdtPr')) {
        sdtPr.kids = sdtPr.kids.filter((k) => !isEl(k) || k.name !== 'w:id');
      }
    }
    return { ...part, attrs, kids, empty: false };
  });
}

/** Copia pentru un paragraf nou „ca n”: fără ce nu are voie să apară de două ori. */
export function copyTemplate(p: XEl): XEl {
  const copy = clone(p);
  copy.attrs = copy.attrs.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '');
  const strip = (node: XEl) => {
    node.kids = node.kids.flatMap((kid): XNode[] => {
      if (!isEl(kid)) return [kid];
      if (/^w:(bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference|permStart|permEnd|proofErr|fldChar|instrText|delInstrText|sectPr|pPrChange|rPrChange|del|moveFrom|id|annotationRef)$/.test(kid.name)) return [];
      if (OBJECTS.has(kid.name) && imageCount(kid) === 0) return [];
      strip(kid);
      // Câmpul și marcajul de modificare rămân doar ca text.
      return /^w:(fldSimple|ins|moveTo)$/.test(kid.name) && node.name !== 'w:rPr' ? kid.kids : [kid];
    });
  };
  strip(copy);
  return copy;
}

/**
 * Aplică pe paragraf diferența dintre `base` (textul din editor la deschidere) și `next`.
 * `null` dacă textul din editor nu se regăsește în XML.
 */
export function patchRuns(source: XEl, base: Token[], next: Token[], env: PatchEnv, restyle: (part: number) => boolean = () => false): XEl[] | null {
  const p = clone(source);
  const atoms = atomsOf(p);
  const at = align(base, atoms);
  if (!at) return null;

  const pairs = commonPairs(base.map(tokenKey), next.map((t, i) => (t.k === 'par' ? `par${i}` : tokenKey(t))));
  const keptBase = new Map(pairs);
  const keptNext = new Map(pairs.map(([i, j]) => [j, i]));
  const deleted = new Set<Atom>();
  const restyled = new Map<Atom, Token>();
  const before = new Map<Atom, Piece[]>();
  const after = new Map<Atom, Piece[]>();
  const afterNode = new Map<XEl, Piece[]>();
  const atEnd: Piece[] = [];
  const baseOf = new Map<Atom, Token>(at.map((j, i) => [atoms[j], base[i]]));

  const up = parents(p);
  const runs = paragraphRuns(p);
  const fields = complexFields(runs);
  /** Elementul după care trebuie pus textul scris după `atom` (link, câmp, modificare urmărită). */
  const outside = (atom: Atom, token: Token): XEl | undefined => {
    let target: XEl | undefined;
    const lastIn = (node: XEl) => {
      const inside = atoms.filter((a) => {
        for (let n: XEl | undefined = a.run; n; n = up.get(n)) if (n === node) return true;
        return false;
      });
      return inside[inside.length - 1] === atom;
    };
    for (let n = up.get(atom.run); n && n !== p; n = up.get(n)) {
      const linkEnds = n.name === 'w:hyperlink' && token.marks.href !== baseOf.get(atom)?.marks.href;
      if ((linkEnds || n.name === 'w:fldSimple' || n.name === 'w:ins') && lastIn(n)) target = n;
    }
    for (const field of fields) {
      const result = atoms.filter((a) => field.result.includes(a.run));
      if (result[result.length - 1] === atom) target = field.runs[field.runs.length - 1];
    }
    return target;
  };

  const push = <K>(map: Map<K, Piece[]>, key: K, piece: Piece) => {
    const list = map.get(key);
    if (list) list.push(piece);
    else map.set(key, [piece]);
  };
  base.forEach((token, i) => {
    if (keptBase.has(i)) {
      const atom = atoms[at[i]];
      const now = next[keptBase.get(i)!];
      if (!sameMarks(token.marks, now.marks) || token.width !== now.width) restyled.set(atom, now);
    } else {
      deleted.add(atoms[at[i]]);
    }
  });

  const content = (token: Token): Partial<Piece> | undefined => {
    if (token.k === 'c') return { ch: token.ch };
    if (token.k === 'br') return { node: el('w:br') };
    if (token.k === 'pb') return { node: el('w:br', { 'w:type': 'page' }) };
    const node = env.object(token);
    if (node) return { node };
    return undefined;
  };

  let previous = -1;
  next.forEach((token, j) => {
    const i = keptNext.get(j);
    if (i !== undefined) {
      previous = i;
      return;
    }
    // Cel dinainte în textul nou: păstrat, sau șters chiar aici.
    let anchor = previous;
    const limit = pairs.find(([, n]) => n > j)?.[0] ?? base.length;
    if (limit - 1 > anchor) anchor = limit - 1;
    const prevAtom = anchor >= 0 ? atoms[at[anchor]] : undefined;
    const nextAtom = anchor + 1 < base.length ? atoms[at[anchor + 1]] : undefined;
    let piece: Piece;
    if (token.k === 'par') piece = { split: true, rPr: undefined };
    else {
      const made = content(token);
      if (!made) return;
      // Un spațiu poate sta într-o secvență fără formatarea vecinelor (invizibil pe el): litera dinaintea
      // lui e un model mai bun.
      let solid = anchor;
      while (solid > 0 && base[solid].k === 'c' && /\s/.test((base[solid] as { ch: string }).ch)) solid--;
      const near = [solid >= 0 ? atoms[at[solid]] : undefined, prevAtom, nextAtom].filter((a): a is Atom => Boolean(a));
      const donor = near.find((a) => sameMarks(baseOf.get(a)!.marks, token.marks)) ?? near[0];
      const from = donor ? baseOf.get(donor)!.marks : {};
      const props = donor ? runProps(donor.run) : markProps(source);
      let rPr: XEl | undefined = props ? clone(props) : el('w:rPr');
      // Stilul de trimitere al unei note nu trece pe textul scris lângă ea.
      if (donor?.k === 'note') rPr.kids = rPr.kids.filter((k) => !isEl(k) || !/^w:(rStyle|vertAlign)$/.test(k.name));
      rPr = applyMarks(rPr, donor?.k === 'note' ? {} : from, token.k === 'note' ? (donor?.k === 'note' ? from : { sup: true }) : token.marks);
      if (rPr.kids.length === 0) rPr = undefined;
      piece = { ...made, rPr };
      const insideHref = prevAtom ? baseOf.get(prevAtom)?.marks.href : undefined;
      if (token.k !== 'note' && token.marks.href !== insideHref) piece.link = token.marks.href ?? '';
      else if (token.k !== 'note' && token.marks.href && !prevAtom) piece.link = token.marks.href;
    }
    if (prevAtom) {
      const node = token.k === 'par' ? undefined : outside(prevAtom, token);
      if (node) {
        if (piece.link === '') delete piece.link;
        push(afterNode, node, piece);
      } else push(after, prevAtom, piece);
    } else if (nextAtom) push(before, nextAtom, piece);
    else atEnd.push(piece);
  });

  const links = new Map<XEl, string>();
  const touched = new Set<XEl>([...deleted, ...restyled.keys(), ...before.keys(), ...after.keys()].map((a) => a.run));
  const byRun = new Map<XEl, Atom[]>();
  for (const atom of atoms) {
    const list = byRun.get(atom.run);
    if (list) list.push(atom);
    else byRun.set(atom.run, [atom]);
  }
  const replaced = new Map<XEl, XNode[]>();
  for (const run of touched) {
    const own = byRun.get(run) ?? [];
    const rPr = runProps(run);
    const pieces: Piece[] = [];
    const styled = (atom: Atom, piece: Partial<Piece>): Piece => {
      const now = restyled.get(atom);
      const was = baseOf.get(atom)?.marks;
      const changed = now && was && !sameMarks(was, now.marks);
      const props = changed ? applyMarks(rPr ? clone(rPr) : el('w:rPr'), was, now.marks) : rPr;
      return { ...piece, rPr: props, ...(changed && was.href !== now.marks.href ? { link: now.marks.href ?? '' } : {}) };
    };
    for (const child of els(run)) {
      if (child.name === 'w:rPr') continue;
      const mine = own.filter((a) => a.child === child);
      if (mine.length === 0) {
        if (child.name === 'w:t') continue;
        pieces.push({ node: child, rPr });
        continue;
      }
      if (child.name === 'w:t') {
        for (const atom of mine) {
          pieces.push(...(before.get(atom) ?? []));
          if (!deleted.has(atom)) pieces.push(styled(atom, { ch: atom.ch }));
          pieces.push(...(after.get(atom) ?? []));
        }
        continue;
      }
      for (const atom of mine) pieces.push(...(before.get(atom) ?? []));
      if (mine.some((a) => !deleted.has(a))) {
        const atom = mine.find((a) => restyled.has(a)) ?? mine[0];
        const now = restyled.get(atom);
        const node = now?.k === 'img' && now.width && now.width !== baseOf.get(atom)?.width ? setImageWidth(child, now.width) : child;
        pieces.push(styled(atom, { node }));
      }
      for (const atom of mine) pieces.push(...(after.get(atom) ?? []));
    }
    replaced.set(run, buildRuns(pieces, run.attrs, links));
  }

  // Câmpul al cărui rezultat a fost șters tot dispare întreg.
  const dropped = new Set<XEl>();
  for (const field of fields) {
    const result = atoms.filter((a) => field.result.includes(a.run));
    if (result.length > 0 && result.every((a) => deleted.has(a) && !after.get(a) && !before.get(a))) {
      field.runs.forEach((r) => dropped.add(r));
    }
  }

  const rebuild = (node: XEl) => {
    const out: XNode[] = [];
    for (const kid of node.kids) {
      if (!isEl(kid)) {
        out.push(kid);
        continue;
      }
      let nodes: XNode[];
      if (dropped.has(kid)) nodes = [];
      else if (replaced.has(kid)) nodes = replaced.get(kid)!;
      else {
        const had = kid.name !== 'w:r' && named(kid, 'w:r').length > 0;
        if (kid.name !== 'w:r') rebuild(kid);
        nodes = had && /^w:(hyperlink|fldSimple|smartTag|ins)$/.test(kid.name) && named(kid, 'w:r').length === 0 && named(kid, SPLIT).length === 0
          ? kid.kids.filter((k) => isEl(k) && k.name !== 'w:smartTagPr')
          : [kid];
      }
      out.push(...nodes);
      const extra = afterNode.get(kid);
      if (extra) out.push(...buildRuns(extra, '', links));
    }
    node.kids = out;
    if (out.length > 0) node.empty = false;
  };
  rebuild(p);
  if (atEnd.length > 0) {
    p.kids.push(...buildRuns(atEnd, '', links));
    p.empty = false;
  }
  applyLinks(p, links, env);
  const parts = splitParagraph(p);
  // Semnele fiecărei bucăți de după Enter.
  const pieces: Token[][] = [[]];
  for (const token of next) {
    if (token.k === 'par') pieces.push([]);
    else pieces[pieces.length - 1].push(token);
  }
  parts.forEach((part, i) => restyle(i) && dropOldLook(part, pieces[i] ?? []));
  return parts;
}

/**
 * La alt stil de paragraf, fontul, mărimea și culoarea rămân doar cât le arată editorul: ce venea din
 * vechiul aspect se scoate, ce se vede încă se scrie explicit.
 */
function dropOldLook(p: XEl, tokens: Token[]): void {
  const atoms = atomsOf(p);
  const at = align(tokens, atoms);
  if (!at) return;
  // Aspectul secvenței îl dă prima ei literă: editorul lasă spațiile de la margine fără marcaje.
  const look = new Map<XEl, Marks>();
  at.forEach((j, i) => {
    const token = tokens[i];
    if (token.k === 'c' && /\S/.test(token.ch ?? '')) look.has(atoms[j].run) || look.set(atoms[j].run, token.marks);
  });
  look.forEach((marks, run) => {
    let rPr = kidOf(run, 'w:rPr');
    if (!rPr) run.kids.unshift((rPr = el('w:rPr')));
    for (const name of ['w:rFonts', 'w:color', 'w:sz', 'w:szCs']) setChild(rPr, name, undefined, RPR_ORDER);
    const { font, size, color, code } = marks;
    applyMarks(rPr, {}, { font, size, color, code });
    if (rPr.kids.length === 0) run.kids = run.kids.filter((k) => k !== rPr);
    else rPr.empty = false;
  });
}

/** Linkuri puse, scoase ori schimbate: secvențele marcate ies din `w:hyperlink` sau intră în unul nou. */
function applyLinks(p: XEl, links: Map<XEl, string>, env: PatchEnv): void {
  if (links.size === 0) return;
  const wrapper = (href: string, kids: XNode[]) =>
    href.startsWith('#')
      ? el('w:hyperlink', { 'w:anchor': href.slice(1) }, kids)
      : el('w:hyperlink', { 'r:id': env.link(href) }, kids);
  const walk = (node: XEl) => {
    const out: XNode[] = [];
    let group: { href: string; kids: XNode[] } | undefined;
    for (const kid of node.kids) {
      if (isEl(kid) && kid.name === 'w:hyperlink' && els(kid).some((r) => links.has(r))) {
        // Din linkul vechi rămân doar secvențele nemarcate.
        let old: XEl | undefined;
        group = undefined as typeof group;
        for (const inner of kid.kids) {
          const href = isEl(inner) ? links.get(inner) : undefined;
          if (href === undefined) {
            if (!old) out.push((old = { ...kid, kids: [], empty: false }));
            old.kids.push(inner);
            group = undefined;
            continue;
          }
          old = undefined;
          if (!href) out.push(inner);
          else if (group?.href === href) group.kids.push(inner);
          else {
            group = { href, kids: [inner] };
            out.push(wrapper(href, group.kids));
          }
        }
        group = undefined;
        continue;
      }
      const href = isEl(kid) ? links.get(kid) : undefined;
      if (href) {
        const run = kid as XEl;
        const style = env.style('Hyperlink');
        if (style) {
          let rPr = kidOf(run, 'w:rPr');
          if (!rPr) run.kids.unshift((rPr = el('w:rPr')));
          setChild(rPr, 'w:rStyle', el('w:rStyle', { 'w:val': style }), RPR_ORDER);
        }
        if (group?.href === href) group.kids.push(run);
        else {
          group = { href, kids: [run] };
          out.push(wrapper(href, group.kids));
        }
        continue;
      }
      group = undefined;
      if (isEl(kid) && kid.name !== 'w:r') walk(kid);
      out.push(kid);
    }
    node.kids = out;
  };
  walk(p);
}

const listLevel = (info: ParaInfo) => info.depth + (Number(info.para?.levelOffset) || 0);

/** Atributele de paragraf: se schimbă în `pPr` numai cele pe care le-a modificat omul. */
export function applyParaProps(p: XEl, base: ParaInfo, next: ParaInfo, env: PatchEnv, textLeft?: number): void {
  let pPr = kidOf(p, 'w:pPr');
  const fresh = !pPr;
  pPr ??= el('w:pPr');
  const before = serializeXml(pPr);
  const set = (name: string, child: XEl | undefined) => setChild(pPr!, name, child, PPR_ORDER);
  const value = (name: string, v: string | number) => set(name, el(name, { 'w:val': v }));
  const attrs = (name: string, values: Record<string, string | number | undefined>) => {
    const node = kidOf(pPr, name) ? clone(kidOf(pPr, name)!) : el(name);
    for (const [k, v] of Object.entries(values)) setAttr(node, k, v);
    set(name, node.attrs.trim() || node.kids.length > 0 ? node : undefined);
  };
  const style = (name: string | undefined) => {
    const id = name ? env.style(name) : undefined;
    set('w:pStyle', id ? el('w:pStyle', { 'w:val': id }) : undefined);
  };

  if (base.type !== next.type || base.level !== next.level || base.quote !== next.quote) {
    style(
      next.type === 'heading'
        ? next.level === 5 ? 'Subtitle' : `heading ${next.level}`
        : next.type === 'codeBlock' ? 'Code' : next.quote ? 'Quote' : undefined,
    );
  }
  if (base.textAlign !== next.textAlign) {
    if (next.textAlign) value('w:jc', next.textAlign === 'justify' ? 'both' : next.textAlign);
    else set('w:jc', undefined);
  }

  const a = base.para ?? {};
  const b = next.para ?? {};
  const changed = (k: string) => a[k] !== b[k];
  const twips = (v: unknown) => (v === undefined ? undefined : Math.round(Number(v) * 20));
  for (const [key, attr, auto] of [['before', 'w:before', 'w:beforeAutospacing'], ['after', 'w:after', 'w:afterAutospacing']]) {
    if (changed(key)) attrs('w:spacing', { [attr]: twips(b[key]), [auto]: undefined });
  }
  if (base.lineHeight !== next.lineHeight || changed('line') || changed('lineRule')) {
    const rule = next.lineHeight ? 'auto' : String(b.lineRule ?? 'auto');
    const line = next.lineHeight ? Number(next.lineHeight) : b.line === undefined ? undefined : Number(b.line);
    attrs('w:spacing', {
      'w:line': line === undefined ? undefined : Math.round(line * (rule === 'auto' ? 240 : 20)),
      'w:lineRule': line === undefined ? undefined : rule,
    });
  }
  const ind = kidOf(pPr, 'w:ind');
  const leftName = getAttr(ind, 'w:start') !== undefined ? 'w:start' : 'w:left';
  if (changed('left') || base.indent !== next.indent) {
    const own = changed('left') ? twips(b.left) : Number(getAttr(ind, leftName) ?? twips(b.left) ?? 0);
    attrs('w:ind', { [leftName]: own === undefined && next.indent === base.indent ? undefined : (own ?? 0) + (next.indent - base.indent) * 540 });
  }
  if (changed('right')) attrs('w:ind', { [getAttr(ind, 'w:end') !== undefined ? 'w:end' : 'w:right']: twips(b.right) });
  if (changed('first')) {
    const first = twips(b.first);
    attrs('w:ind', {
      'w:firstLine': first !== undefined && first >= 0 ? first : undefined,
      'w:hanging': first !== undefined && first < 0 ? -first : undefined,
    });
  }
  if (changed('contextual')) set('w:contextualSpacing', b.contextual ? el('w:contextualSpacing') : undefined);
  for (const [key, name] of [['page', 'w:pageBreakBefore'], ['next', 'w:keepNext'], ['lines', 'w:keepLines']]) {
    if (Boolean(base.flow?.[key]) !== Boolean(next.flow?.[key])) value(name, next.flow?.[key] ? '1' : '0');
  }

  const listed = (i: ParaInfo) => (i.list && i.marker ? i.list : undefined);
  if (listed(base) !== listed(next) || (listed(next) && listLevel(base) !== listLevel(next))) {
    const kind = listed(next);
    const old = kidOf(kidOf(pPr, 'w:numPr'), 'w:numId');
    if (!kind) {
      const look = env.listStyle(getAttr(kidOf(pPr, 'w:pStyle'), 'w:val'));
      if (listed(base) && /^list(bullet|number)\d?$/.test(look.name)) {
        // „List Bullet” e listă și după nume (Word, PatruFoi): iese cu totul din stil.
        set('w:pStyle', undefined);
        set('w:numPr', undefined);
      } else {
        // `numId` 0 anulează și numerotarea venită din stil; retragerea ei se anulează odată cu ea.
        set('w:numPr', listed(base) ? el('w:numPr', {}, [el('w:numId', { 'w:val': 0 })]) : undefined);
        if (!next.list && listed(base) && look.numbered && !next.indent) attrs('w:ind', { 'w:left': 0, 'w:firstLine': 0, 'w:hanging': undefined, 'w:start': undefined });
      }
    } else {
      const numId = listed(base) === kind && old ? getAttr(old, 'w:val') : env.numId(kind, next);
      if (numId !== undefined) {
        set('w:numPr', el('w:numPr', {}, [el('w:ilvl', { 'w:val': listLevel(next) }), el('w:numId', { 'w:val': numId })]));
      }
      if (listed(base) !== kind) attrs('w:ind', { 'w:left': undefined, 'w:start': undefined, 'w:hanging': undefined, 'w:firstLine': undefined });
    }
  }

  // Al doilea paragraf al unui element de listă: fără semn, dar retras cât textul elementului.
  const continues = (i: ParaInfo) => Boolean(i.list) && !i.marker;
  if (textLeft !== undefined && continues(next) && (!continues(base) || base.depth !== next.depth)) {
    attrs('w:ind', { 'w:left': textLeft, 'w:start': undefined, 'w:firstLine': 0, 'w:hanging': undefined });
  } else if (continues(base) && !next.list && next.para?.left === undefined && !next.indent) {
    attrs('w:ind', { 'w:left': undefined, 'w:start': undefined, 'w:firstLine': undefined, 'w:hanging': undefined });
  }

  if (fresh && serializeXml(pPr) !== before) {
    p.kids.unshift(pPr);
    p.empty = false;
  }
}
