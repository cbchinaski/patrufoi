/**
 * Rezolvarea stilurilor unui .docx: implicitele documentului, lanțul `basedOn`, stilul de tabel,
 * de paragraf, de caracter și formatarea directă, câmp cu câmp.
 */
import type { DocTabStop, LineRule } from '../shared/doc-style';

export interface XmlEl {
  /** Cu prefix: `w:p`. */
  name: string;
  attrs: string;
  text: string;
  children: XmlEl[];
}

export function parseXmlTree(xml: string): XmlEl {
  const root: XmlEl = { name: '', attrs: '', text: '', children: [] };
  const stack = [root];
  const tokens = /<!--[\s\S]*?-->|<[?!][^>]*>|<(\/?)([^\s/>]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>|([^<]+)/g;
  for (const [, closing, tag, attrs, selfClosing, text] of xml.matchAll(tokens)) {
    const top = stack[stack.length - 1];
    if (text !== undefined) top.text += text;
    else if (tag === undefined) continue;
    else if (closing) {
      if (stack.length > 1) stack.pop();
    } else {
      const node: XmlEl = { name: tag, attrs: attrs ?? '', text: '', children: [] };
      top.children.push(node);
      if (!selfClosing) stack.push(node);
    }
  }
  return root;
}

export const kid = (node: XmlEl | undefined, name: string): XmlEl | undefined =>
  node?.children.find((c) => c.name === name);

export function findAll(node: XmlEl, name: string): XmlEl[] {
  const out: XmlEl[] = [];
  const walk = (n: XmlEl) => {
    for (const c of n.children) {
      if (c.name === name) out.push(c);
      walk(c);
    }
  };
  walk(node);
  return out;
}

export function attr(node: XmlEl | undefined, name: string): string | undefined {
  const m = node?.attrs.match(new RegExp(`(?:^|\\s)${name}\\s*=\\s*("([^"]*)"|'([^']*)')`));
  return m ? (m[2] ?? m[3]) : undefined;
}

export interface RunProps {
  font?: string;
  sizePt?: number;
  /** `auto` sau `#rrggbb`. */
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** `''` = fără evidențiere. */
  highlight?: string;
}

export interface ParaProps {
  jc?: string;
  before?: number;
  after?: number;
  autoBefore?: boolean;
  autoAfter?: boolean;
  line?: number;
  lineRule?: LineRule;
  contextual?: boolean;
  /** Pagină nouă înainte, împreună cu următorul, rândurile împreună. */
  pageBefore?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  tabs?: DocTabStop[];
  left?: number;
  right?: number;
  first?: number;
  numId?: string;
  ilvl?: number;
}

export interface ThemeFonts {
  major?: string;
  minor?: string;
}

export function parseThemeFonts(xml: string | undefined): ThemeFonts {
  if (!xml) return {};
  const tree = parseXmlTree(xml);
  const latin = (name: string) => attr(kid(findAll(tree, name)[0], 'a:latin'), 'typeface') || undefined;
  return { major: latin('a:majorFont'), minor: latin('a:minorFont') };
}

const HIGHLIGHT_NAME_TO_HEX: Record<string, string> = {
  yellow: '#fef08a',
  green: '#bbf7d0',
  cyan: '#bae6fd',
  magenta: '#fbcfe8',
  blue: '#bfdbfe',
  red: '#fecaca',
  darkblue: '#1e3a8a',
  darkcyan: '#155e75',
  darkgreen: '#166534',
  darkmagenta: '#86198f',
  darkred: '#991b1b',
  darkyellow: '#ca8a04',
  darkgray: '#6b7280',
  lightgray: '#d1d5db',
  black: '#111827',
};

function hexColor(raw: string | undefined): string | undefined {
  const v = raw?.trim().replace(/^#/, '') ?? '';
  return /^[0-9a-f]{6}$/i.test(v) ? `#${v.toLowerCase()}` : undefined;
}

const onOff = (node: XmlEl | undefined): boolean | undefined => {
  if (!node) return undefined;
  const v = attr(node, 'w:val');
  return v === undefined || !['0', 'false', 'off', 'none'].includes(v.toLowerCase());
};

function num(node: XmlEl | undefined, name: string): number | undefined {
  const raw = attr(node, name);
  if (raw === undefined) return undefined;
  const v = Number(raw);
  return Number.isFinite(v) ? v : undefined;
}

function compact<T extends object>(o: T): T {
  for (const k of Object.keys(o) as (keyof T)[]) if (o[k] === undefined) delete o[k];
  return o;
}

export function readRunProps(rPr: XmlEl | undefined, theme: ThemeFonts): RunProps {
  if (!rPr) return {};
  const fonts = kid(rPr, 'w:rFonts');
  const themed = attr(fonts, 'w:asciiTheme') ?? attr(fonts, 'w:hAnsiTheme');
  const themeFont = themed ? (themed.startsWith('major') ? theme.major : theme.minor) : undefined;
  const sz = num(kid(rPr, 'w:sz'), 'w:val');
  const colorRaw = attr(kid(rPr, 'w:color'), 'w:val');
  const hl = attr(kid(rPr, 'w:highlight'), 'w:val')?.toLowerCase();
  const fill = attr(kid(rPr, 'w:shd'), 'w:fill');
  let highlight: string | undefined;
  if (hl && hl !== 'none') highlight = HIGHLIGHT_NAME_TO_HEX[hl] ?? hexColor(hl);
  highlight ??= hexColor(fill);
  if (highlight === undefined && (hl === 'none' || fill?.toLowerCase() === 'auto')) highlight = '';
  const u = kid(rPr, 'w:u');
  return compact<RunProps>({
    font: themeFont ?? attr(fonts, 'w:ascii') ?? attr(fonts, 'w:hAnsi') ?? undefined,
    sizePt: sz !== undefined && sz > 0 ? sz / 2 : undefined,
    color: colorRaw?.toLowerCase() === 'auto' ? 'auto' : hexColor(colorRaw),
    bold: onOff(kid(rPr, 'w:b')),
    italic: onOff(kid(rPr, 'w:i')),
    underline: u ? (attr(u, 'w:val') ?? 'single') !== 'none' : undefined,
    highlight,
  });
}

const truthy = (v: string | undefined) => v !== undefined && !['0', 'false', 'off'].includes(v.toLowerCase());

/** `top` peste `under`; opritoarele de tab se adună, nu se înlocuiesc. */
export function overPara(under: ParaProps, top: ParaProps): ParaProps {
  const tabs = [...(under.tabs ?? []), ...(top.tabs ?? [])];
  return { ...under, ...top, ...(tabs.length > 0 ? { tabs } : {}) };
}

function readTabs(node: XmlEl | undefined): DocTabStop[] | undefined {
  if (!node) return undefined;
  return node.children
    .filter((c) => c.name === 'w:tab')
    .map((c) => {
      const leader = attr(c, 'w:leader');
      return {
        pos: num(c, 'w:pos') ?? 0,
        type: attr(c, 'w:val') ?? 'left',
        ...(leader && leader !== 'none' ? { leader } : {}),
      };
    });
}

/** Opritoarele unui nivel se adaugă la cele moștenite; `clear` scoate unul moștenit. */
export function mergeTabs(...lists: (DocTabStop[] | undefined)[]): DocTabStop[] {
  const out = new Map<number, DocTabStop>();
  for (const stop of lists.flatMap((l) => l ?? [])) {
    if (stop.type === 'clear') out.delete(stop.pos);
    else out.set(stop.pos, stop);
  }
  return [...out.values()].sort((a, b) => a.pos - b.pos);
}

export function readParaProps(pPr: XmlEl | undefined): ParaProps {
  if (!pPr) return {};
  const sp = kid(pPr, 'w:spacing');
  const ind = kid(pPr, 'w:ind');
  const numPr = kid(pPr, 'w:numPr');
  const pt = (node: XmlEl | undefined, name: string) => {
    const v = num(node, name);
    return v === undefined ? undefined : v / 20;
  };
  const line = num(sp, 'w:line');
  const rule = attr(sp, 'w:lineRule');
  const lineRule: LineRule = rule === 'exact' || rule === 'atLeast' ? rule : 'auto';
  const auto = (name: string) => (attr(sp, name) === undefined ? undefined : truthy(attr(sp, name)));
  const hanging = pt(ind, 'w:hanging');
  const jc = attr(kid(pPr, 'w:jc'), 'w:val')?.toLowerCase();
  return compact<ParaProps>({
    jc,
    before: pt(sp, 'w:before'),
    after: pt(sp, 'w:after'),
    autoBefore: auto('w:beforeAutospacing'),
    autoAfter: auto('w:afterAutospacing'),
    line: line === undefined ? undefined : lineRule === 'auto' ? line / 240 : line / 20,
    lineRule: line === undefined ? undefined : lineRule,
    contextual: onOff(kid(pPr, 'w:contextualSpacing')),
    pageBefore: onOff(kid(pPr, 'w:pageBreakBefore')),
    keepNext: onOff(kid(pPr, 'w:keepNext')),
    keepLines: onOff(kid(pPr, 'w:keepLines')),
    tabs: readTabs(kid(pPr, 'w:tabs')),
    left: pt(ind, 'w:left') ?? pt(ind, 'w:start'),
    right: pt(ind, 'w:right') ?? pt(ind, 'w:end'),
    first: hanging !== undefined ? -hanging : pt(ind, 'w:firstLine'),
    numId: attr(kid(numPr, 'w:numId'), 'w:val'),
    ilvl: num(kid(numPr, 'w:ilvl'), 'w:val'),
  });
}

interface StyleEntry {
  id: string;
  type: string;
  name: string;
  basedOn?: string;
  pPr: ParaProps;
  rPr: RunProps;
  el: XmlEl;
}

export interface Resolved {
  p: ParaProps;
  r: RunProps;
}

export class DocxStyleSheet {
  private readonly styles = new Map<string, StyleEntry>();
  private readonly defaults = new Map<string, string>();
  readonly docDefaults: Resolved = { p: {}, r: {} };

  constructor(
    stylesXml: string,
    readonly theme: ThemeFonts,
  ) {
    const root = kid(parseXmlTree(stylesXml), 'w:styles');
    const dd = kid(root, 'w:docDefaults');
    this.docDefaults = {
      r: readRunProps(kid(kid(dd, 'w:rPrDefault'), 'w:rPr'), theme),
      p: readParaProps(kid(kid(dd, 'w:pPrDefault'), 'w:pPr')),
    };
    for (const s of root?.children ?? []) {
      const id = attr(s, 'w:styleId');
      if (s.name !== 'w:style' || !id) continue;
      const type = attr(s, 'w:type') ?? 'paragraph';
      this.styles.set(id, {
        id,
        type,
        name: (attr(kid(s, 'w:name'), 'w:val') ?? id).toLowerCase(),
        basedOn: attr(kid(s, 'w:basedOn'), 'w:val'),
        pPr: readParaProps(kid(s, 'w:pPr')),
        rPr: readRunProps(kid(s, 'w:rPr'), theme),
        el: s,
      });
      if (truthy(attr(s, 'w:default'))) this.defaults.set(type, id);
    }
  }

  defaultStyleId(type: string): string | undefined {
    return this.defaults.get(type);
  }

  styleName(id: string | undefined): string {
    return (id && this.styles.get(id)?.name) || '';
  }

  findByName(name: string): string | undefined {
    for (const s of this.styles.values()) if (s.type === 'paragraph' && s.name === name) return s.id;
    return undefined;
  }

  private entries(id: string | undefined): StyleEntry[] {
    const list: StyleEntry[] = [];
    const seen = new Set<string>();
    let cur = id;
    while (cur && !seen.has(cur)) {
      seen.add(cur);
      const s = this.styles.get(cur);
      if (!s) break;
      list.unshift(s);
      cur = s.basedOn;
    }
    return list;
  }

  /** Elementele XML ale lanțului, de la rădăcină spre stil. */
  elementChain(id: string | undefined): XmlEl[] {
    return this.entries(id).map((s) => s.el);
  }

  /** Stilul cu tot lanțul `basedOn`, de la rădăcină spre el; ciclurile se opresc. */
  chain(id: string | undefined): Resolved {
    const list = this.entries(id);
    const out: Resolved = { p: {}, r: {} };
    for (const s of list) {
      out.p = overPara(out.p, s.pPr);
      Object.assign(out.r, s.rPr);
    }
    return out;
  }

  /**
   * Ordinea lui Word: implicitele documentului, stilul de tabel cu condițiile lui (la paragrafele din
   * tabel), stilul implicit de paragraf și stilul paragrafului; ce nu spune unul vine de la cel dinainte.
   * `tableStyle`: `null` = în afara tabelelor, `''` = tabel fără stil propriu.
   */
  paragraphStyle(styleId: string | undefined, tableStyle: string | null = null, conditions: Resolved[] = []): Resolved {
    const layers: Resolved[] = [this.docDefaults];
    if (tableStyle !== null) layers.push(this.chain(tableStyle || this.defaultStyleId('table')), ...conditions);
    layers.push(this.chain(this.defaultStyleId('paragraph')));
    if (styleId && styleId !== this.defaultStyleId('paragraph')) layers.push(this.chain(styleId));
    return {
      p: layers.reduce((p, l) => overPara(p, l.p), {} as ParaProps),
      r: Object.assign({}, ...layers.map((l) => l.r)) as RunProps,
    };
  }
}
