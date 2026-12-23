/**
 * Arbore XML fără pierderi: ce nu se modifică se scrie la loc caracter cu caracter (atribute, spații,
 * `<a/>` față de `<a></a>`, comentarii). Elementele sunt obiecte, restul rămâne șir.
 */
export interface XEl {
  /** Cu prefix: `w:p`. */
  name: string;
  /** Exact cum erau, cu spațiile dintre ele. */
  attrs: string;
  kids: XNode[];
  /** Scris `<a/>`. */
  empty: boolean;
}

export type XNode = XEl | string;

const TOKEN =
  /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<![^>]*>|<\/([^\s>]+)\s*>|<([^\s/>!?]+)((?:"[^"]*"|'[^']*'|[^>"'/]|\/(?!>))*)(\/?)>|[^<]+/g;

/** Rădăcina e un element fără nume; aruncă dacă etichetele nu se închid corect. */
export function parseXml(xml: string): XEl {
  const root: XEl = { name: '', attrs: '', kids: [], empty: false };
  const stack = [root];
  let consumed = 0;
  for (const m of xml.matchAll(TOKEN)) {
    if (m.index !== consumed) throw new Error('XML greșit');
    consumed += m[0].length;
    const top = stack[stack.length - 1];
    if (m[1] !== undefined) {
      if (stack.length === 1 || top.name !== m[1]) throw new Error(`XML greșit: </${m[1]}>`);
      stack.pop();
    } else if (m[2] !== undefined) {
      const node: XEl = { name: m[2], attrs: m[3], kids: [], empty: m[4] === '/' };
      top.kids.push(node);
      if (!node.empty) stack.push(node);
    } else top.kids.push(m[0]);
  }
  if (consumed !== xml.length || stack.length !== 1) throw new Error('XML neterminat');
  return root;
}

export function serializeXml(node: XNode): string {
  const out: string[] = [];
  const walk = (n: XNode) => {
    if (typeof n === 'string') {
      out.push(n);
      return;
    }
    if (!n.name) {
      n.kids.forEach(walk);
      return;
    }
    if (n.empty && n.kids.length === 0) {
      out.push(`<${n.name}${n.attrs}/>`);
      return;
    }
    out.push(`<${n.name}${n.attrs}>`);
    n.kids.forEach(walk);
    out.push(`</${n.name}>`);
  };
  walk(node);
  return out.join('');
}

export const isEl = (n: XNode | undefined): n is XEl => typeof n === 'object';
export const els = (n: XEl | undefined): XEl[] => (n ? n.kids.filter(isEl) : []);
export const kidOf = (n: XEl | undefined, name: string): XEl | undefined =>
  n?.kids.find((c): c is XEl => isEl(c) && c.name === name);

export function findEls(n: XEl, test: (e: XEl) => boolean, skip?: (e: XEl) => boolean): XEl[] {
  const out: XEl[] = [];
  const walk = (node: XEl) => {
    for (const c of node.kids) {
      if (!isEl(c) || skip?.(c)) continue;
      if (test(c)) out.push(c);
      walk(c);
    }
  };
  walk(n);
  return out;
}

export const named = (n: XEl, name: string): XEl[] => findEls(n, (e) => e.name === name);

export const escapeAttr = (s: string) =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const escapeText = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export function decodeXml(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e: string) => {
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1)));
    return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e]!;
  });
}

const attrRe = (name: string) => new RegExp(`(\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);

export function getAttr(n: XEl | undefined, name: string): string | undefined {
  const m = n?.attrs.match(attrRe(name));
  return m ? decodeXml(m[2] ?? m[3]) : undefined;
}

/** `undefined` scoate atributul; restul atributelor rămân cum erau. */
export function setAttr(n: XEl, name: string, value: string | number | undefined): void {
  const re = attrRe(name);
  const next = value === undefined ? '' : `${name}="${escapeAttr(String(value))}"`;
  if (re.test(n.attrs)) n.attrs = n.attrs.replace(re, (_, space: string) => (next ? `${space}${next}` : ''));
  else if (next) n.attrs = `${n.attrs.replace(/\s+$/, '')} ${next}`;
}

export function el(name: string, attrs: Record<string, string | number> = {}, kids: XNode[] = []): XEl {
  const text = Object.entries(attrs)
    .map(([k, v]) => ` ${k}="${escapeAttr(String(v))}"`)
    .join('');
  return { name, attrs: text, kids, empty: kids.length === 0 };
}

export function clone(n: XEl): XEl {
  return { name: n.name, attrs: n.attrs, empty: n.empty, kids: n.kids.map((k) => (isEl(k) ? clone(k) : k)) };
}

export function parents(root: XEl): Map<XEl, XEl> {
  const map = new Map<XEl, XEl>();
  const walk = (n: XEl) => {
    for (const c of n.kids) {
      if (!isEl(c)) continue;
      map.set(c, n);
      walk(c);
    }
  };
  walk(root);
  return map;
}

/** Pune copilul la locul cerut de schemă: `order` dă ordinea numelor în părinte. */
export function setChild(parent: XEl, name: string, child: XEl | undefined, order: readonly string[]): void {
  const at = parent.kids.findIndex((c) => isEl(c) && c.name === name);
  if (at >= 0) {
    if (child) parent.kids[at] = child;
    else parent.kids.splice(at, 1);
  } else if (child) {
    const rank = order.indexOf(name);
    const before = parent.kids.findIndex((c) => isEl(c) && order.indexOf(c.name) > rank);
    parent.kids.splice(before < 0 ? parent.kids.length : before, 0, child);
  }
  if (parent.kids.length > 0) parent.empty = false;
}
