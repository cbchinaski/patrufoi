/**
 * Uneltele comune ale graficelor din Scriitor: SVG, lățimea textului, scara axelor ca în Word,
 * formatul numerelor și culorile din tema documentului.
 */
import { parseClrMap, parseTheme, resolveColor, type PptxStyleContext } from './pptx-style';
import { decodeXml, els, findEls, getAttr, isEl, serializeXml, type XEl } from './xml-tree';

export interface ChartStyle {
  ctx: PptxStyleContext;
  font: string;
  /** Semnele zecimale și de mii, ca în Office pe acest calculator. */
  decimal: string;
  group: string;
  locale: string;
}

export function chartStyle(themeXml: string | undefined, locale?: string): ChartStyle {
  const theme = parseTheme(themeXml);
  const format = new Intl.NumberFormat(locale);
  const parts = format.formatToParts(1234567.5);
  return {
    ctx: { theme, clrMap: parseClrMap(undefined) },
    font: theme.minorFont ?? 'Calibri',
    decimal: parts.find((p) => p.type === 'decimal')?.value ?? '.',
    group: parts.find((p) => p.type === 'group')?.value ?? ',',
    locale: format.resolvedOptions().locale,
  };
}

/* ---------- XML, după numele fără prefix ---------- */

const local = (name: string) => name.slice(name.indexOf(':') + 1);
export const kids = (n: XEl | undefined, name?: string): XEl[] =>
  name ? els(n).filter((e) => local(e.name) === name) : els(n);
export const kid = (n: XEl | undefined, name: string): XEl | undefined => kids(n, name)[0];
export const path = (n: XEl | undefined, ...names: string[]): XEl | undefined => names.reduce(kid, n);
export const deep = (n: XEl | undefined, name: string): XEl[] => (n ? findEls(n, (e) => local(e.name) === name) : []);
export const nameOf = (n: XEl) => local(n.name);
export const val = (n: XEl | undefined, name?: string): string | undefined => getAttr(name ? kid(n, name) : n, 'val');
export const num = (n: XEl | undefined, name?: string): number | undefined => {
  const raw = val(n, name);
  const v = Number(raw);
  return raw !== undefined && raw !== '' && Number.isFinite(v) ? v : undefined;
};
/** Element boolean: prezent fără `val` înseamnă „da”. */
export const flag = (n: XEl | undefined, name: string): boolean | undefined => {
  const e = kid(n, name);
  return e ? !['0', 'false'].includes(getAttr(e, 'val') ?? '1') : undefined;
};
export const textOf = (n: XEl | undefined): string =>
  n ? decodeXml(n.kids.filter((k): k is string => !isEl(k)).join('')) : '';

/** Textul unui bloc `rich`: paragrafele legate prin spațiu. */
export const richText = (n: XEl | undefined): string =>
  deep(n, 'p')
    .map((p) => deep(p, 't').map(textOf).join(''))
    .join(' ')
    .trim();

/* ---------- Culori și forme ---------- */

export interface Look {
  /** `null` = fără umplere; lipsă = automat. */
  fill?: string | null;
  line?: string | null;
  /** Pixeli. */
  lineW?: number;
  dash?: string;
  alpha?: number;
}

export const colorIn = (n: XEl | undefined, style: ChartStyle): string | undefined => {
  if (!n) return undefined;
  const hex = resolveColor(serializeXml(n), style.ctx);
  return hex ? `#${hex}` : undefined;
};

export const scheme = (name: string, style: ChartStyle, mods: [string, number][] = []): string => {
  const inner = mods.map(([m, v]) => `<a:${m} val="${v}"/>`).join('');
  return `#${resolveColor(`<a:schemeClr val="${name}">${inner}</a:schemeClr>`, style.ctx) ?? '808080'}`;
};

/** Culoarea automată a seriei `i`: cele șase accente, apoi nuanțele lor. */
export function accent(i: number, style: ChartStyle): string {
  const round = Math.floor(i / 6) % 3;
  const mods: [string, number][] = round === 1 ? [['lumMod', 60000]] : round === 2 ? [['lumMod', 80000], ['lumOff', 20000]] : [];
  return scheme(`accent${(i % 6) + 1}`, style, mods);
}

function fillOf(n: XEl, style: ChartStyle): string | null | undefined {
  if (kid(n, 'noFill')) return null;
  const solid = kid(n, 'solidFill');
  if (solid) return colorIn(solid, style);
  const gradient = kid(n, 'gradFill');
  if (gradient) return colorIn(deep(gradient, 'gs')[0], style);
  const pattern = kid(n, 'pattFill');
  return pattern ? colorIn(kid(pattern, 'fgClr'), style) : undefined;
}

const DASHES: Record<string, number[]> = {
  dash: [4, 3], sysDash: [3, 1], dot: [1, 3], sysDot: [1, 1], lgDash: [8, 3],
  dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3],
};

export function look(spPr: XEl | undefined, style: ChartStyle): Look {
  const out: Look = {};
  if (!spPr) return out;
  const fill = fillOf(spPr, style);
  if (fill !== undefined) out.fill = fill;
  const alpha = deep(kid(spPr, 'solidFill'), 'alpha')[0];
  if (alpha) out.alpha = Number(getAttr(alpha, 'val') ?? 100000) / 100000;
  const ln = kid(spPr, 'ln');
  if (ln) {
    const line = fillOf(ln, style);
    if (line !== undefined) out.line = line;
    const w = Number(getAttr(ln, 'w'));
    if (w > 0) out.lineW = w / 9525;
    const dash = DASHES[val(ln, 'prstDash') ?? ''];
    if (dash) out.dash = dash.map((d) => d * Math.max(1, out.lineW ?? 1)).join(' ');
  }
  return out;
}

export interface TextLook {
  /** Pixeli. */
  size: number;
  color: string;
  bold: boolean;
}

/** Aspectul textului dintr-un `txPr` sau `rich`, peste cel moștenit. */
export function textLook(n: XEl | undefined, base: TextLook, style: ChartStyle): TextLook {
  const run = n ? (deep(n, 'defRPr')[0] ?? deep(n, 'rPr')[0]) : undefined;
  if (!run) return base;
  const sz = Number(getAttr(run, 'sz'));
  const b = getAttr(run, 'b');
  return {
    size: sz > 0 ? (sz / 100) * (4 / 3) : base.size,
    color: colorIn(kid(run, 'solidFill'), style) ?? base.color,
    bold: b === undefined ? base.bold : b === '1' || b === 'true',
  };
}

/* ---------- SVG ---------- */

export const esc = (s: string) =>
  s
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

export const r2 = (v: number) => Math.round(v * 100) / 100;

export function tag(name: string, attrs: Record<string, string | number | undefined | null>, inner?: string): string {
  const list = Object.entries(attrs)
    .filter(([, v]) => v !== undefined && v !== null && v !== '')
    .map(([k, v]) => ` ${k}="${typeof v === 'number' ? r2(v) : esc(String(v))}"`)
    .join('');
  return inner === undefined ? `<${name}${list}/>` : `<${name}${list}>${inner}</${name}>`;
}

export function text(
  x: number,
  y: number,
  value: string,
  t: TextLook,
  extra: Record<string, string | number | undefined> = {},
): string {
  return tag(
    'text',
    { x, y, 'font-size': t.size, fill: t.color, 'font-weight': t.bold ? 700 : undefined, 'text-anchor': 'middle', ...extra },
    esc(value),
  );
}

/** Lățimea aproximativă a textului în Calibri. */
export function textWidth(value: string, t: { size: number; bold?: boolean }): number {
  let units = 0;
  for (const c of value) {
    if (/[ .,:;'|!ijlI()[\]/]/.test(c)) units += 0.25;
    else if (/[ftr-]/.test(c)) units += 0.33;
    else if (/[mwMW@]/.test(c)) units += 0.82;
    else if (/[A-ZĂÂÎȘȚ%]/.test(c)) units += 0.6;
    else units += 0.5;
  }
  return units * t.size * (t.bold ? 1.06 : 1);
}

export function clip(value: string, t: TextLook, width: number): string {
  if (textWidth(value, t) <= width) return value;
  let out = value;
  while (out.length > 1 && textWidth(`${out}…`, t) > width) out = out.slice(0, -1);
  return `${out.trimEnd()}…`;
}

/** Cuvintele pe rânduri de lățimea dată; `null` dacă un cuvânt nu încape. */
export function wrapWords(value: string, t: TextLook, width: number, maxLines = 3): string[] | null {
  const lines: string[] = [];
  for (const word of value.split(/\s+/).filter(Boolean)) {
    if (textWidth(word, t) > width) return null;
    const last = lines[lines.length - 1];
    if (last !== undefined && textWidth(`${last} ${word}`, t) <= width) lines[lines.length - 1] = `${last} ${word}`;
    else lines.push(word);
  }
  return lines.length <= maxLines ? lines : null;
}

export function svgDataUrl(width: number, height: number, style: ChartStyle, body: string): string {
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" ` +
    `font-family="${esc(style.font)}, Carlito, 'Segoe UI', sans-serif">${body}</svg>`;
  return `data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}`;
}

/* ---------- Scara unei axe ---------- */

export interface Scale {
  min: number;
  max: number;
  unit: number;
  ticks: number[];
}

export interface ScaleOptions {
  /** Barele și ariile pornesc de la zero. */
  zero?: boolean;
  min?: number;
  max?: number;
  unit?: number;
  /** Lungimea axei în pixeli și locul cerut de o diviziune. */
  length: number;
  step?: number;
  /** Locul lăsat peste valoarea extremă; radarul nu lasă. */
  headroom?: number;
}

const clean = (v: number) => Number(v.toPrecision(12));

/** Scara automată, după regulile din Excel/Word. */
export function axisScale(values: number[], o: ScaleOptions): Scale {
  let low = values.length ? Math.min(...values) : 0;
  let high = values.length ? Math.max(...values) : 1;
  if (o.zero) {
    low = Math.min(0, low);
    high = Math.max(0, high);
  }
  // Fără zero cerut, axa pornește totuși de la zero când valorile nu sunt strânse departe de el.
  if (low > 0 && low < (high * 5) / 6) low = 0;
  else if (high < 0 && high > (low * 5) / 6) high = 0;
  else if (low > 0) low = Math.max(0, low - (high - low) / 2);
  else if (high < 0) high = Math.min(0, high + (high - low) / 2);
  if (low === high) {
    if (high === 0) high = 1;
    else if (high > 0) low = 0;
    else high = 0;
  }
  const span = high - low;
  const room = (o.headroom ?? 0.05) * span;
  let top = o.max ?? (high === 0 ? 0 : high + room);
  let bottom = o.min ?? (low === 0 ? 0 : low - room);
  if (top <= bottom) {
    if (o.max === undefined) top = bottom + 1;
    else bottom = top - 1;
  }
  const most = Math.max(2, Math.min(10, Math.floor(o.length / (o.step ?? 22))));
  let unit = o.unit && o.unit > 0 ? o.unit : 0;
  if (!unit) {
    const rough = (top - bottom) / most;
    const magnitude = 10 ** Math.floor(Math.log10(rough));
    unit = clean([1, 2, 5, 10].find((m) => m * magnitude >= rough * 0.999999)! * magnitude);
  }
  const min = o.min ?? clean(Math.floor(bottom / unit + 1e-9) * unit);
  const max = o.max ?? clean(Math.ceil(top / unit - 1e-9) * unit);
  const ticks: number[] = [];
  for (let i = 0; i < 200; i++) {
    const t = clean(min + i * unit);
    if (t > max + unit * 1e-6) break;
    ticks.push(t);
  }
  return { min, max, unit, ticks };
}

/* ---------- Formatul numerelor ---------- */

function plain(v: number, style: ChartStyle): string {
  if (!Number.isFinite(v)) return '';
  const rounded = Number(v.toPrecision(10));
  return String(rounded).replace('.', style.decimal);
}

function dateText(serial: number, code: string, style: ChartStyle): string {
  const d = new Date(Math.round((serial - 25569) * 86400000));
  const month = (length: 'short' | 'long') => new Intl.DateTimeFormat(style.locale, { month: length, timeZone: 'UTC' }).format(d);
  const pad = (n: number) => String(n).padStart(2, '0');
  let hours = false;
  return code.replace(/"([^"]*)"|\\(.)|y+|m+|d+|h+|s+|./gi, (part, quoted: string | undefined, escaped: string | undefined) => {
    if (quoted !== undefined) return quoted;
    if (escaped !== undefined) return escaped;
    const p = part.toLowerCase();
    switch (p[0]) {
      case 'y': return p.length > 2 ? String(d.getUTCFullYear()) : pad(d.getUTCFullYear() % 100);
      case 'm':
        if (hours) return p.length > 1 ? pad(d.getUTCMinutes()) : String(d.getUTCMinutes());
        return p.length >= 4 ? month('long') : p.length === 3 ? month('short') : p.length === 2 ? pad(d.getUTCMonth() + 1) : String(d.getUTCMonth() + 1);
      case 'd':
        if (p.length >= 3) return new Intl.DateTimeFormat(style.locale, { weekday: p.length === 3 ? 'short' : 'long', timeZone: 'UTC' }).format(d);
        return p.length === 2 ? pad(d.getUTCDate()) : String(d.getUTCDate());
      case 'h': hours = true; return p.length > 1 ? pad(d.getUTCHours()) : String(d.getUTCHours());
      case 's': return p.length > 1 ? pad(d.getUTCSeconds()) : String(d.getUTCSeconds());
      default: return part;
    }
  });
}

export const isDateFormat = (code: string | undefined) =>
  Boolean(code && /[dy]|mmm/i.test(code.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '')) && !/[0#]/.test(code.replace(/"[^"]*"|\[[^\]]*\]/g, '')));

/** O valoare scrisă cu formatul din fișier (`0%`, `#,##0.00`, `"$"#,##0`, date…). */
export function formatValue(v: number, code: string | undefined, style: ChartStyle): string {
  if (!code || /^general$/i.test(code) || code === '@') return plain(v, style);
  if (isDateFormat(code)) return dateText(v, code.split(';')[0].replace(/\[[^\]]*\]/g, ''), style);
  const sections = code.match(/(?:"[^"]*"|\\.|\[[^\]]*\]|[^;])+|(?<=;)(?=;)/g) ?? [code];
  let section = sections[0];
  let value = v;
  let minus = v < 0;
  if (v < 0 && sections.length > 1) {
    section = sections[1];
    value = -v;
    minus = false;
  } else if (v === 0 && sections.length > 2) section = sections[2];
  section = section
    .replace(/\[\$([^\]-]*)(?:-[^\]]*)?\]/g, (_, symbol: string) => (symbol ? `"${symbol}"` : ''))
    .replace(/\[[^\]]*\]/g, '')
    .replace(/_./g, ' ')
    .replace(/\*./g, '');
  // Textul fix se scoate, ca să nu fie luat drept cifre.
  const literals: string[] = [];
  const bare = section.replace(/"([^"]*)"|\\(.)/g, (_, quoted: string | undefined, escaped: string | undefined) => {
    literals.push(quoted ?? escaped ?? '');
    return `\u0001${literals.length - 1}\u0001`;
  });
  const restore = (s: string) => s.replace(/\u0001(\d+)\u0001/g, (_, i: string) => literals[Number(i)]);
  if (/^general$/i.test(bare.trim())) return plain(v, style);
  const digits = bare.match(/(?<!\u0001)[#0?][#0?,.]*(?:E[+-]0+)?/i);
  if (!digits) return restore(bare).trim();
  const body = digits[0];
  const before = bare.slice(0, digits.index);
  const after = bare.slice(digits.index! + body.length);
  const percents = (before + after).split('%').length - 1;
  const scientific = body.match(/E[+-](0+)$/i);
  const mantissa = body.replace(/E[+-]0+$/i, '');
  const trailing = mantissa.match(/,+$/)?.[0].length ?? 0;
  const [whole, fraction = ''] = mantissa.replace(/,+$/, '').split('.');
  let n = (Math.abs(value) * 100 ** percents) / 1000 ** trailing;
  let exponent = 0;
  if (scientific && n !== 0) {
    exponent = Math.floor(Math.log10(n));
    n /= 10 ** exponent;
  }
  const fixed = n.toFixed(Math.min(10, fraction.length));
  let [int, dec = ''] = fixed.split('.');
  const required = fraction.replace(/[^0]+$/, '').length;
  while (dec.length > required && dec.endsWith('0')) dec = dec.slice(0, -1);
  int = int.padStart((whole.match(/0/g) ?? []).length, '0');
  if ((whole.match(/0/g) ?? []).length === 0 && int === '0') int = '';
  if (whole.includes(',')) int = int.replace(/\B(?=(\d{3})+(?!\d))/g, style.group);
  const exp = scientific ? `E${exponent < 0 ? '-' : '+'}${String(Math.abs(exponent)).padStart(scientific[1].length, '0')}` : '';
  const zero = Number(fixed) === 0;
  return `${minus && !zero ? '-' : ''}${restore(before)}${int}${dec ? `${style.decimal}${dec}` : ''}${exp}${restore(after)}`.trim();
}
