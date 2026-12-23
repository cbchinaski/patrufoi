/** Documentul din editor, văzut ca șir de paragrafe și tabele, cu textul lor ca semne cu marcaje. */
import type { ProseMirrorMark, ProseMirrorNode } from '../shared/types';

export interface Marks {
  b?: boolean;
  i?: boolean;
  u?: boolean;
  s?: boolean;
  sub?: boolean;
  sup?: boolean;
  code?: boolean;
  color?: string;
  font?: string;
  size?: string;
  hl?: string;
  href?: string;
}

export interface Token {
  /** `c` literă, `br` rând nou, `pb` pagină nouă, `img`, `note` trimitere, `par` paragraf nou (Enter). */
  k: 'c' | 'br' | 'pb' | 'img' | 'note' | 'par';
  ch?: string;
  marks: Marks;
  /** Imaginea ori nota: după ce o recunoaștem. */
  key?: string;
  width?: number;
  node?: ProseMirrorNode;
}

export interface ParaInfo {
  type: string;
  level?: number;
  textAlign?: string;
  lineHeight?: string;
  indent: number;
  para: Record<string, unknown> | null;
  flow: Record<string, unknown> | null;
  list?: 'bullet' | 'ordered';
  depth: number;
  /** Primul paragraf din element, cel cu semnul listei. */
  marker: boolean;
  quote: boolean;
}

export interface ParaItem {
  kind: 'para';
  /** Cheia paragrafului din fișier: `12`, `fn.3`, `en.1`. */
  from?: string;
  tokens: Token[];
  info: ParaInfo;
  /** Nodurile din care e făcut, în ordine (rupturile de pagină incluse). */
  nodes: ProseMirrorNode[];
  /** Lista de nivel zero în care stă, ca elementele noi să numere împreună. */
  listRoot?: ProseMirrorNode;
  /** Elementul de listă în care stă. */
  li?: ListPlace;
  sig: string;
}

/** Elementul de listă care ține un bloc: paragraful cu semnul, felul și adâncimea. */
export interface ListPlace {
  first: ProseMirrorNode;
  list: 'bullet' | 'ordered';
  depth: number;
}

export interface TableItem {
  kind: 'table';
  node: ProseMirrorNode;
  rows: { node: ProseMirrorNode; cells: { node: ProseMirrorNode; items: Item[] }[] }[];
  li?: ListPlace;
  sig: string;
}

export interface BlockItem {
  kind: 'gen';
  node: ProseMirrorNode;
  sig: string;
}

export type Item = ParaItem | TableItem | BlockItem;

/** Atribute care nu spun nimic despre ce a editat omul. */
const IGNORED = new Set(['docxFrom', 'naturalWidth', 'naturalHeight', 'lineFactor']);

export function stable(value: unknown): string {
  return JSON.stringify(value, (key, v: unknown) => {
    if (IGNORED.has(key)) return undefined;
    if (v && typeof v === 'object' && !Array.isArray(v)) {
      const o = v as Record<string, unknown>;
      const keys = Object.keys(o);
      // Obiectul deja în ordine și fără goluri se scrie ca atare: o copie pentru fiecare nod costă mult.
      if (keys.every((k, i) => o[k] !== null && o[k] !== undefined && (i === 0 || keys[i - 1] < k))) return o;
      return Object.fromEntries(
        keys
          .sort()
          .filter((k) => o[k] !== null && o[k] !== undefined)
          .map((k) => [k, o[k]]),
      );
    }
    return v;
  });
}

export function marksOf(marks: ProseMirrorMark[] | undefined): Marks {
  const out: Marks = {};
  for (const mark of marks ?? []) {
    const a = (mark.attrs ?? {}) as Record<string, unknown>;
    const str = (v: unknown) => (typeof v === 'string' && v ? v : undefined);
    switch (mark.type) {
      case 'bold': out.b = true; break;
      case 'italic': out.i = true; break;
      case 'underline': out.u = true; break;
      case 'strike': out.s = true; break;
      case 'subscript': out.sub = true; break;
      case 'superscript': out.sup = true; break;
      case 'code': out.code = true; break;
      case 'highlight': out.hl = str(a.color) ?? '#fef08a'; break;
      case 'link': if (str(a.href)) out.href = str(a.href); break;
      case 'textStyle':
        if (str(a.color)) out.color = str(a.color);
        if (str(a.fontFamily)) out.font = str(a.fontFamily);
        if (str(a.fontSize)) out.size = str(a.fontSize);
        break;
    }
  }
  return out;
}

export const sameMarks = (a: Marks, b: Marks) => stable(a) === stable(b);

const NOTE_REF = /^#(?:[\w-]*-)?(footnote|endnote)-(\d+)$/;
const NOTE_BACK = /^#(?:[\w-]*-)?(footnote|endnote)-ref-\d+$/;

export function inlineTokens(nodes: ProseMirrorNode[] | undefined): Token[] {
  const out: Token[] = [];
  for (const node of nodes ?? []) {
    const marks = marksOf(node.marks);
    if (node.type === 'text') {
      let text = node.text ?? '';
      const chars = (part: string, m: Marks) => {
        for (const ch of part) out.push({ k: 'c', ch, marks: m });
      };
      // Ce se scrie lipit de un trimitere sau de „↑” ia linkul lor, dar e text al omului: nu se pierde.
      const { href, ...plain } = marks;
      if (href && NOTE_BACK.test(href)) {
        if (text.includes('↑') && out[out.length - 1]?.ch === ' ') out.pop();
        chars(text.replace('↑', ''), plain);
        continue;
      }
      if (href && NOTE_REF.test(href)) {
        const ref = /\[\d+\]/.exec(text);
        if (ref) {
          chars(text.slice(0, ref.index), plain);
          text = text.slice(ref.index + ref[0].length);
        }
        const last = out[out.length - 1];
        if (ref || !(last?.k === 'note' && last.key === href)) out.push({ k: 'note', key: href, marks });
        if (ref) chars(text, plain);
        continue;
      }
      chars(text, marks);
    } else if (node.type === 'hardBreak') out.push({ k: 'br', marks });
    else if (node.type === 'image') {
      const a = node.attrs ?? {};
      const width = parseFloat(String(a.width ?? ''));
      // Altă încadrare înseamnă alt desen în fișier.
      out.push({ k: 'img', key: `${String(a.original ?? a.src ?? '')}${a.wrap && a.wrap !== 'inline' ? ` ${String(a.wrap)}` : ''}`, ...(width > 0 ? { width } : {}), marks, node });
    }
  }
  return out;
}

interface Ctx {
  list?: 'bullet' | 'ordered';
  depth: number;
  marker: boolean;
  quote: boolean;
  listRoot?: ProseMirrorNode;
  li?: ListPlace;
}

function paraInfo(node: ProseMirrorNode, ctx: Ctx): ParaInfo {
  const a = (node.attrs ?? {}) as Record<string, unknown>;
  return {
    type: String(node.type),
    level: node.type === 'heading' ? Number(a.level ?? 1) : undefined,
    textAlign: typeof a.textAlign === 'string' ? a.textAlign : undefined,
    lineHeight: a.lineHeight ? String(a.lineHeight) : undefined,
    indent: Number(a.indent) || 0,
    para: (a.docxPara as Record<string, unknown> | null) ?? null,
    flow: (a.docxFlow as Record<string, unknown> | null) ?? null,
    list: ctx.list,
    depth: ctx.depth,
    marker: ctx.marker,
    quote: ctx.quote,
  };
}

export function paraSig(info: ParaInfo, nodes: ProseMirrorNode[]): string {
  return stable([info.list, info.list ? info.depth : 0, info.list ? info.marker : false, info.quote, nodes]);
}

const fromOf = (node: ProseMirrorNode, tag: string): string | undefined => {
  const raw = node.attrs?.docxFrom;
  return typeof raw === 'string' && raw.startsWith(`${tag}-`) ? raw.slice(tag.length + 1) : undefined;
};

function paragraph(node: ProseMirrorNode, ctx: Ctx, tag: string): ParaItem {
  const info = paraInfo(node, ctx);
  const tokens =
    node.type === 'horizontalRule' ? [] : node.type === 'codeBlock'
      ? inlineTokens(node.content).map((t) => (t.ch === '\n' ? { k: 'br' as const, marks: t.marks } : t))
      : inlineTokens(node.content);
  return { kind: 'para', from: fromOf(node, tag), tokens, info, nodes: [node], listRoot: ctx.listRoot, li: ctx.li, sig: '' };
}

/** Aplatizează listele și citatele; rupturile de pagină din același paragraf Word rămân în el. */
export function toItems(content: ProseMirrorNode[] | undefined, tag: string): Item[] {
  const flat: (Item | ProseMirrorNode)[] = [];
  const walk = (nodes: ProseMirrorNode[] | undefined, ctx: Ctx) => {
    for (const node of nodes ?? []) {
      switch (node.type) {
        case 'paragraph':
        case 'heading':
        case 'codeBlock':
        case 'horizontalRule':
          flat.push(paragraph(node, ctx, tag));
          break;
        case 'pageBreak':
          flat.push(node);
          break;
        case 'bulletList':
        case 'orderedList': {
          const list = node.type === 'bulletList' ? 'bullet' : 'ordered';
          const depth = ctx.list ? ctx.depth + 1 : 0;
          for (const item of node.content ?? []) {
            const li = item.content?.[0] ? { first: item.content[0], list, depth } as const : undefined;
            (item.content ?? []).forEach((child, i) =>
              walk([child], { ...ctx, list, depth, li, marker: i === 0, listRoot: ctx.listRoot ?? node }),
            );
          }
          break;
        }
        case 'blockquote':
          walk(node.content, { ...ctx, quote: true });
          break;
        case 'table':
          flat.push({
            kind: 'table',
            li: ctx.li,
            node,
            sig: stable(node),
            rows: (node.content ?? []).map((row) => ({
              node: row,
              cells: (row.content ?? []).map((cell) => ({ node: cell, items: toItems(cell.content, tag) })),
            })),
          });
          break;
        default:
          flat.push({ kind: 'gen', node, sig: stable(node) });
      }
    }
  };
  walk(content, { depth: 0, marker: false, quote: false });

  const items: Item[] = [];
  let pending: ProseMirrorNode[] = [];
  const pbToken = (): Token => ({ k: 'pb', marks: {} });
  const alone = (node: ProseMirrorNode): ParaItem => ({
    ...paragraph({ type: 'paragraph' }, { depth: 0, marker: false, quote: false }, tag),
    from: fromOf(node, tag),
    tokens: [pbToken()],
    nodes: [node],
  });
  for (const entry of flat) {
    if (!('kind' in entry)) {
      const previous = items[items.length - 1];
      const join = entry.attrs?.join;
      if (join === 'previous' && previous?.kind === 'para') {
        previous.tokens.push(pbToken());
        previous.nodes.push(entry);
      } else if (join === 'next') pending.push(entry);
      else items.push(alone(entry));
      continue;
    }
    if (entry.kind !== 'para') {
      items.push(...pending.map(alone), entry);
      pending = [];
      continue;
    }
    if (pending.length > 0) {
      entry.tokens.unshift(...pending.map(pbToken));
      entry.nodes.unshift(...pending);
      pending = [];
    }
    // Textul de după o ruptură din același paragraf Word e tot el.
    const previous = items[items.length - 1];
    const last = previous?.kind === 'para' ? previous.nodes[previous.nodes.length - 1] : undefined;
    if (previous?.kind === 'para' && last?.type === 'pageBreak' && last.attrs?.join === 'previous' && previous.from && previous.from === entry.from) {
      previous.tokens.push(...entry.tokens);
      previous.nodes.push(...entry.nodes);
      continue;
    }
    items.push(entry);
  }
  items.push(...pending.map(alone));
  for (const item of items) if (item.kind === 'para') item.sig = paraSig(item.info, item.nodes);
  return items;
}

/** Toate paragrafele, și cele din celule, în ordinea documentului. */
export function allParas(items: Item[]): ParaItem[] {
  return items.flatMap((item) =>
    item.kind === 'para'
      ? [item]
      : item.kind === 'table'
        ? item.rows.flatMap((r) => r.cells.flatMap((c) => allParas(c.items)))
        : [],
  );
}

export const tokenKey = (t: Token): string =>
  t.k === 'c' ? `c${t.ch}` : t.k === 'img' || t.k === 'note' ? `${t.k}${t.key}` : t.k;

/** Cel mai lung subșir comun; întoarce perechile de indici. */
export function commonPairs(a: string[], b: string[]): [number, number][] {
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let endA = a.length;
  let endB = b.length;
  while (endA > start && endB > start && a[endA - 1] === b[endB - 1]) {
    endA--;
    endB--;
  }
  const pairs: [number, number][] = [];
  for (let i = 0; i < start; i++) pairs.push([i, i]);
  const n = endA - start;
  const m = endB - start;
  if (n > 0 && m > 0 && n * m <= 16_000_000) {
    const table = new Uint32Array((n + 1) * (m + 1));
    const at = (i: number, j: number) => i * (m + 1) + j;
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        table[at(i, j)] =
          a[start + i] === b[start + j] ? table[at(i + 1, j + 1)] + 1 : Math.max(table[at(i + 1, j)], table[at(i, j + 1)]);
      }
    }
    for (let i = 0, j = 0; i < n && j < m; ) {
      if (a[start + i] === b[start + j]) pairs.push([start + i++, start + j++]);
      else if (table[at(i + 1, j)] >= table[at(i, j + 1)]) i++;
      else j++;
    }
  }
  for (let i = 0; i < a.length - endA; i++) pairs.push([endA + i, endB + i]);
  return pairs;
}

export function similarity(a: Token[], b: Token[]): number {
  if (a.length === 0 && b.length === 0) return 1;
  return commonPairs(a.map(tokenKey), b.map(tokenKey)).length / Math.max(a.length, b.length);
}
