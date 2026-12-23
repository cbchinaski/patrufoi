/** Aspectul unui .docx străin în Scriitor: ce e implicit în fișier și ce diferă pe fiecare paragraf. */

export type LineRule = 'auto' | 'exact' | 'atLeast';

export interface DocSpacing {
  /** Spațiul dinainte și de după paragraf, în puncte. */
  before?: number;
  after?: number;
  autoBefore?: boolean;
  autoAfter?: boolean;
  /** La „auto” e multiplul din Word (1 = un rând); la „exact” și „atLeast” sunt puncte. */
  line?: number;
  lineRule?: LineRule;
}

export interface DocTextStyle extends DocSpacing {
  font?: string;
  sizePt?: number;
  /** `#rrggbb`; lipsă = negru. */
  color?: string;
  bold?: boolean;
  italic?: boolean;
}

export type DocHeadingLevel = '1' | '2' | '3' | '4' | '5';

export interface DocStyle {
  /** Stilul „Normal” rezolvat, cu implicitele documentului. */
  base: DocTextStyle;
  /** Titlurile 1–4 și Subtitlul (5). */
  headings: Partial<Record<DocHeadingLevel, DocTextStyle>>;
  /** Nivelurile listelor din fișier, după cheia din `DocParaFormat.list`. */
  lists?: Record<string, DocListLevel[]>;
}

/** Un nivel din `numbering.xml`; `left` și `first` în puncte. */
export interface DocListLevel {
  /** `w:numFmt`: bullet, decimal, lowerLetter, upperRoman… */
  fmt: string;
  /** `w:lvlText` („%1.%2”, „•”, un semn din Wingdings). */
  text: string;
  font?: string;
  sizePt?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  left: number;
  first: number;
  /** Numai la nivelurile 2+; nivelul 1 își ia începutul din `<ol start>`. */
  start?: number;
  suff?: 'space' | 'nothing';
}

/** Foaia din fișier, în twips; `short`/`long` sunt laturile, orientarea e separată. */
export interface DocPageSetup {
  shortTw: number;
  longTw: number;
  topTw: number;
  rightTw: number;
  bottomTw: number;
  leftTw: number;
  headerTw: number;
  footerTw: number;
  gutterTw: number;
}

export interface DocBorder {
  /** `w:val`; `nil` = fără chenar. */
  style: string;
  /** Optimi de punct. */
  size: number;
  /** `auto` sau `#rrggbb`. */
  color: string;
}

export type DocSide = 'top' | 'right' | 'bottom' | 'left';

export interface DocCellFormat {
  borders: Partial<Record<DocSide, DocBorder>>;
  fill?: string;
  /** Sus, dreapta, jos, stânga, în twips. */
  margins: [number, number, number, number];
  vAlign?: 'center' | 'bottom';
}

export interface DocRowFormat {
  /** Twips. */
  height?: number;
  exact?: boolean;
  header?: boolean;
  cantSplit?: boolean;
}

export interface DocTableFormat {
  /** `tblGrid`, twips. */
  grid: number[];
  widthType?: 'dxa' | 'pct';
  width?: number;
  /** Cât stă chenarul din stânga față de marginea textului, twips. */
  indent?: number;
  jc?: 'center' | 'right';
  fixed?: boolean;
}

const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v);

function parseJson(raw: unknown): Record<string, unknown> | null {
  if (typeof raw !== 'string' || !raw) return null;
  try {
    const parsed = JSON.parse(raw) as unknown;
    return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : null;
  } catch {
    return null;
  }
}

export function readCellFormat(raw: unknown): DocCellFormat | null {
  const p = parseJson(raw);
  if (!p || !Array.isArray(p.margins) || p.margins.length !== 4 || !p.margins.every(isNum) || !p.borders) return null;
  return p as unknown as DocCellFormat;
}

/** Culoarea și grosimea unei linii orizontale venite din fișier. */
export interface DocRuleLook {
  color?: string;
  pt: number;
}

export function readRuleLook(raw: unknown): DocRuleLook | null {
  const p = typeof raw === 'string' ? parseJson(raw) : raw;
  const look = p as Partial<DocRuleLook> | null | undefined;
  if (!look || typeof look.pt !== 'number' || !(look.pt > 0)) return null;
  const color = typeof look.color === 'string' && /^#[0-9a-f]{6}$/i.test(look.color) ? look.color : undefined;
  return color ? { color, pt: look.pt } : { pt: look.pt };
}

export function readRowFormat(raw: unknown): DocRowFormat | null {
  return parseJson(raw) as DocRowFormat | null;
}

export function readTableFormat(raw: unknown): DocTableFormat | null {
  const p = parseJson(raw);
  if (!p || !Array.isArray(p.grid) || !p.grid.every(isNum)) return null;
  return p as unknown as DocTableFormat;
}

const BORDER_CSS: Record<string, string> = {
  double: 'double',
  dotted: 'dotted',
  dashed: 'dashed',
  dashSmallGap: 'dashed',
  dotDash: 'dashed',
  dotDotDash: 'dotted',
};

export function borderCss(b: DocBorder): string {
  if (b.style === 'nil' || b.style === 'none') return 'none';
  const style = BORDER_CSS[b.style] ?? 'solid';
  // Chenarul dublu are trei linii: sub 2,25 pt Chromium nu le mai arată.
  const pt = Math.max(style === 'double' ? 2.25 : 0.5, b.size / 8);
  return `${pt}pt ${style} ${b.color === 'auto' ? '#000000' : b.color}`;
}

export function cellCss(cell: DocCellFormat): [string, string][] {
  const out: [string, string][] = [];
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const b = cell.borders[side];
    out.push([`border-${side}`, b ? borderCss(b) : 'none']);
  }
  out.push(['padding', cell.margins.map((m) => `${m / 20}pt`).join(' ')]);
  if (cell.fill) out.push(['background-color', cell.fill]);
  if (cell.vAlign) out.push(['vertical-align', cell.vAlign === 'center' ? 'middle' : 'bottom']);
  return out;
}

/** Semnele din Symbol și Wingdings (zona privată), convertite în litere Unicode. */
const SYMBOL_GLYPHS: Record<number, string> = { 0xb7: '•', 0xa8: '♦', 0xd8: '∅', 0xae: '→', 0x2d: '−', 0xb0: '°', 0x94: '☐' };
const WINGDINGS_GLYPHS: Record<number, string> = {
  0x6c: '●', 0x6e: '■', 0x6f: '□', 0x71: '❑', 0x72: '❒', 0x73: '⬧', 0x75: '◆', 0x76: '❖',
  0x9f: '•', 0xa1: '○', 0xa4: '◉', 0xa7: '▪', 0xa8: '☐', 0xab: '★', 0xd8: '➢', 0xe0: '→', 0xe8: '➔',
  0xf0: '⇨', 0xfb: '✗', 0xfc: '✓', 0xfd: '☒', 0xfe: '☑',
};

export function bulletGlyph(text: string, font: string | undefined): { glyph: string; font?: string } {
  const pictogram = /^(symbol|wingdings|webdings)/i.test(font ?? '');
  const code = (text.codePointAt(0) ?? 0) & 0xff;
  const isPrivate = /[\ue000-\uf8ff]/.test(text);
  if (!pictogram && !isPrivate) return { glyph: text, font };
  const table = /^wingdings$/i.test(font ?? '') ? WINGDINGS_GLYPHS : SYMBOL_GLYPHS;
  return { glyph: table[code] ?? '•' };
}

function roman(n: number): string {
  const parts: [number, string][] = [
    [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
    [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
  ];
  let out = '';
  for (const [value, letter] of parts) {
    while (n >= value) {
      out += letter;
      n -= value;
    }
  }
  return out;
}

export function formatListNumber(n: number, fmt: string): string {
  if (n < 1) return String(n);
  if (fmt === 'lowerLetter' || fmt === 'upperLetter') {
    // Word continuă cu aa, bb, cc după z.
    const letter = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.ceil(n / 26));
    return fmt === 'upperLetter' ? letter.toUpperCase() : letter;
  }
  if (fmt === 'lowerRoman') return roman(n);
  if (fmt === 'upperRoman') return roman(n).toUpperCase();
  if (fmt === 'decimalZero') return String(n).padStart(2, '0');
  if (fmt === 'none') return '';
  return String(n);
}

/** Textul semnului pentru elementul cu numerele `counters` (nivelul 1 întâi). */
export function listLabel(levels: DocListLevel[], level: number, counters: number[]): { glyph: string; font?: string } {
  const def = levels[Math.min(level, levels.length - 1)];
  if (def.fmt === 'bullet') return bulletGlyph(def.text, def.font);
  const glyph = def.text.replace(/%([1-9])/g, (_, d: string) => {
    const i = Number(d) - 1;
    return formatListNumber(counters[i] ?? 1, levels[i]?.fmt ?? 'decimal');
  });
  return bulletGlyph(glyph, def.font);
}

export interface DocBandStyle {
  align: 'left' | 'center' | 'right';
  font?: string;
  sizePt?: number;
  color?: string;
}

/** Ce are un paragraf în plus față de stilul documentului. */
export interface DocTabStop {
  /** Poziția în twips, tipul și umplutura, cu numele din Word. */
  pos: number;
  type: string;
  leader?: string;
}

/** Cum se așază paragraful pe pagini. */
export interface DocFlow {
  page?: boolean;
  next?: boolean;
  lines?: boolean;
}

export function readFlow(raw: string | null): DocFlow | null {
  const words = new Set((raw ?? '').split(' '));
  const out: DocFlow = {};
  for (const key of ['page', 'next', 'lines'] as const) if (words.has(key)) out[key] = true;
  return Object.keys(out).length > 0 ? out : null;
}

export const flowText = (flow: DocFlow): string => Object.keys(flow).join(' ');

const TAB_TYPES = ['left', 'center', 'right', 'decimal', 'bar', 'start', 'end', 'num'];
const TAB_LEADERS = ['dot', 'hyphen', 'underscore', 'middleDot', 'heavy'];

function readTabStops(raw: unknown): DocTabStop[] {
  if (!Array.isArray(raw)) return [];
  return raw.filter(
    (t): t is DocTabStop =>
      Boolean(t) &&
      Number.isFinite(t.pos) &&
      TAB_TYPES.includes(t.type) &&
      (t.leader === undefined || TAB_LEADERS.includes(t.leader)),
  );
}

export interface DocParaFormat extends DocSpacing {
  contextual?: boolean;
  tabs?: DocTabStop[];
  /** Retrageri în puncte; `first` negativ = prima linie atârnată. */
  left?: number;
  right?: number;
  first?: number;
  /** Mărimea și fontul semnului de paragraf: dau înălțimea rândului, mai ales când e gol. */
  markSize?: number;
  markFont?: string;
  /** Titlu (sau stil aldin, cursiv) în care textul anulează aspectul stilului (`w:b w:val="0"`). */
  noBold?: boolean;
  noItalic?: boolean;
  /** Element de listă din fișier: cheia din `DocStyle.lists`. `left`/`first` = doar ce diferă de nivel. */
  list?: string;
  /** Cu cât e nivelul listei din fișier peste adâncimea din editor (element fără părinte). */
  levelOffset?: number;
}

/** Cât ocupă un rând „1,0” din Word față de mărimea fontului. */
const LINE_FACTORS: Record<string, number> = {
  calibri: 1.22,
  'calibri light': 1.22,
  cambria: 1.17,
  'times new roman': 1.15,
  arial: 1.15,
  'liberation serif': 1.15,
  georgia: 1.14,
  verdana: 1.215,
  tahoma: 1.21,
  'segoe ui': 1.33,
  'courier new': 1.13,
  consolas: 1.17,
  aptos: 1.28,
};

export function lineFactor(font: string | undefined): number {
  return LINE_FACTORS[(font ?? '').toLowerCase()] ?? 1.17;
}

const SERIF = /times|cambria|georgia|garamond|book|serif|palatino|constantia|century|roman|minion|charter/i;
const MONO = /consolas|courier|mono|lucida console/i;

export function fontCss(name: string): string {
  const clean = name.replace(/["\\;<>]/g, '').trim();
  const fallback = MONO.test(clean)
    ? 'monospace'
    : SERIF.test(clean) && !/sans/i.test(clean)
      ? 'serif'
      : 'sans-serif';
  return `"${clean}", ${fallback}`;
}

/** Primul nume dintr-o listă CSS de fonturi. */
export function firstFontName(css: string): string {
  return css.split(',')[0]?.replace(/["']/g, '').trim() ?? '';
}

const AUTO_SPACE_PT = 14;

function cssLineHeight(line: number, rule: LineRule, factor: string): string {
  if (rule === 'exact') return `${line}pt`;
  if (rule === 'atLeast') return `max(${line}pt, calc(1em * ${factor}))`;
  return `calc(${line} * ${factor})`;
}

/** Variabilele după care secvențele cu alt font își calculează singure înălțimea rândului. */
export function lineVars(line: number, rule: LineRule): [string, string][] {
  if (rule === 'exact') return [['--pf-exact', `${line}pt`]];
  const min = rule === 'atLeast' ? `${line}pt` : '0pt';
  return [['--pf-exact', 'initial'], ['--pf-lm', rule === 'auto' ? String(line) : '1'], ['--pf-min', min]];
}

/** Declarațiile CSS ale unui paragraf; `levelPx` = retragerea pusă cu butoanele. */
export function paraCssDeclarations(para: DocParaFormat, levelPx = 0): [string, string][] {
  const out: [string, string][] = [];
  if (para.autoBefore) out.push(['margin-top', `${AUTO_SPACE_PT}pt`]);
  else if (para.before !== undefined) out.push(['margin-top', `${para.before}pt`]);
  if (para.autoAfter) out.push(['margin-bottom', `${AUTO_SPACE_PT}pt`]);
  else if (para.after !== undefined) out.push(['margin-bottom', `${para.after}pt`]);
  if (para.markFont) {
    out.push(['font-family', fontCss(para.markFont).replace(/"/g, "'")]);
    out.push(['--pf-line-factor', String(lineFactor(para.markFont))]);
  }
  if (para.noBold) out.push(['font-weight', '400']);
  if (para.noItalic) out.push(['font-style', 'normal']);
  if (para.markSize) out.push(['font-size', `${para.markSize}pt`]);
  if (para.line !== undefined) {
    out.push(['line-height', cssLineHeight(para.line, para.lineRule ?? 'auto', 'var(--pf-line-factor, 1.2)')]);
    out.push(...lineVars(para.line, para.lineRule ?? 'auto'));
  }
  if (para.left !== undefined || (levelPx > 0 && Object.keys(para).length > 0)) {
    const left = `${para.left ?? 0}pt`;
    out.push(['margin-left', levelPx > 0 ? `calc(${left} + ${levelPx}px)` : left]);
  }
  if (para.right !== undefined) out.push(['margin-right', `${para.right}pt`]);
  if (para.first !== undefined) out.push(['text-indent', `${para.first}pt`]);
  return out;
}

export function declarationsToCss(list: [string, string][]): string {
  return list.map(([k, v]) => `${k}: ${v}`).join('; ');
}

export function readParaFormat(raw: unknown): DocParaFormat | null {
  if (typeof raw !== 'string' || !raw) return null;
  try {
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    if (!parsed || typeof parsed !== 'object') return null;
    const out: Record<string, unknown> = {};
    for (const key of ['before', 'after', 'line', 'left', 'right', 'first', 'markSize', 'levelOffset'] as const) {
      const v = parsed[key];
      if (typeof v === 'number' && Number.isFinite(v)) out[key] = v;
    }
    for (const key of ['autoBefore', 'autoAfter', 'contextual', 'noBold', 'noItalic'] as const) {
      if (parsed[key] === true) out[key] = true;
    }
    if (parsed.lineRule === 'exact' || parsed.lineRule === 'atLeast' || parsed.lineRule === 'auto') {
      out.lineRule = parsed.lineRule;
    }
    const tabs = readTabStops(parsed.tabs);
    if (tabs.length > 0) out.tabs = tabs;
    if (typeof parsed.markFont === 'string') out.markFont = parsed.markFont;
    if (typeof parsed.list === 'string') out.list = parsed.list;
    return Object.keys(out).length > 0 ? (out as DocParaFormat) : null;
  } catch {
    return null;
  }
}

/** Variabilele CSS prin care editorul ia aspectul documentului (regulile sunt în globals.css). */
export function docStyleCssVars(style: DocStyle): Record<string, string> {
  const vars: Record<string, string> = {};
  const put = (prefix: string, s: DocTextStyle) => {
    const font = s.font ?? style.base.font ?? 'Times New Roman';
    const factor = lineFactor(font);
    vars[`${prefix}font`] = fontCss(font);
    vars[`${prefix}factor`] = String(factor);
    vars[`${prefix}size`] = `${s.sizePt ?? 10}pt`;
    vars[`${prefix}color`] = s.color ?? '#000000';
    vars[`${prefix}weight`] = s.bold ? '700' : '400';
    vars[`${prefix}style`] = s.italic ? 'italic' : 'normal';
    vars[`${prefix}before`] = `${s.autoBefore ? AUTO_SPACE_PT : (s.before ?? 0)}pt`;
    vars[`${prefix}after`] = `${s.autoAfter ? AUTO_SPACE_PT : (s.after ?? 0)}pt`;
    vars[`${prefix}line`] = cssLineHeight(s.line ?? 1, s.lineRule ?? 'auto', String(factor));
    for (const [name, value] of lineVars(s.line ?? 1, s.lineRule ?? 'auto')) {
      if (value !== 'initial') vars[`${prefix}${name.slice(5)}`] = value;
    }
  };
  put('--pf-doc-', style.base);
  for (const level of ['1', '2', '3', '4', '5'] as const) {
    put(`--pf-h${level}-`, style.headings[level] ?? style.base);
  }
  return vars;
}
