/**
 * Stilurile moștenite ale textului din .pptx: temă (fonturi, culori), harta de culori a modelului,
 * stilurile de listă (lstStyle / titleStyle / bodyStyle / otherStyle / defaultTextStyle).
 * Funcții pure pe XML, fără acces la fișiere.
 */

import { childElements } from './pptx-tree';

export interface PptxTheme {
  majorFont?: string;
  minorFont?: string;
  /** dk1, lt1, dk2, lt2, accent1–6, hlink, folHlink → hex fără „#”, litere mici. */
  colors: Record<string, string>;
  /** Listele din `a:fmtScheme`, pentru `fillRef`, `lnRef`, `effectRef` și `bgRef`. */
  fills?: string[];
  bgFills?: string[];
  lines?: string[];
  effects?: string[];
  /** Imaginile folosite de umplerile temei (`theme:rIdN`). */
  media?: Map<string, import('./pptx-art').PptxMedia>;
}

export interface PptxStyleContext {
  theme: PptxTheme;
  /** bg1/tx1/bg2/tx2/… → dk1/lt1/… (din <p:clrMap> al modelului). */
  clrMap: Record<string, string>;
}

export interface PptxRunStyle {
  /** Mărimea în sutimi de punct (ca în XML: 3600 = 36 pt). */
  sz?: number;
  bold?: boolean;
  italic?: boolean;
  /** Hex fără „#”, litere mici. */
  color?: string;
  /** Numele fontului, deja rezolvat din temă (fără +mj-lt / +mn-lt). */
  font?: string;
  /** Atributul `cap`: „none” anulează majusculele moștenite. */
  cap?: 'none' | 'all' | 'small';
  /** Spațierea dintre litere (`spc`), în puncte. */
  spc?: number;
  /** Conturul literelor (WordArt): `#rrggbb` și grosimea în puncte. */
  outline?: { color: string; pt: number };
}

export interface PptxParaStyle extends PptxRunStyle {
  algn?: 'l' | 'ctr' | 'r' | 'just' | 'dist';
  bullet?: 'none' | 'char' | 'number';
  /** `startAt` al numerotării automate. */
  startAt?: number;
  /** Interlinia în procente din rând (0,9 = 90%). */
  lnSpc?: number;
  /** Interlinia fixă, în puncte. */
  lnPts?: number;
  /** `spcBef` / `spcAft`: fracțiune din rând sau puncte. */
  spcBef?: PptxSpacing;
  spcAft?: PptxSpacing;
  /** `marL` și `indent`, în EMU. */
  marL?: number;
  indent?: number;
  /** Ce se desenează ca bulină: caracter, tip de numerotare sau imagine. */
  buKind?: 'c' | 'n' | 'i';
  buValue?: string;
  /** „” = ca textul (`buFontTx`, `buClrTx`). */
  buFont?: string;
  buColor?: string;
  buSize?: { pct?: number; pts?: number };
}

export interface PptxSpacing {
  pct?: number;
  pts?: number;
}

/** Retragerile, spațierea și înfățișarea bulinei dintr-un <a:pPr> / <a:lvlNpPr>: atributele și interiorul lui. */
export function readParaLayout(attrs: string, inner: string, ctx: PptxStyleContext): PptxParaStyle {
  const out: PptxParaStyle = {};
  const emu = (name: string): number | undefined => {
    const raw = attr(attrs, name);
    return raw !== undefined && Number.isFinite(Number(raw)) ? Number(raw) : undefined;
  };
  const marL = emu('marL');
  const indent = emu('indent');
  if (marL !== undefined) out.marL = marL;
  if (indent !== undefined) out.indent = indent;
  for (const key of ['spcBef', 'spcAft'] as const) {
    const body = inner.match(new RegExp(`<a:${key}>([\\s\\S]*?)</a:${key}>`))?.[1];
    if (body === undefined) continue;
    const pct = body.match(/<a:spcPct\b[^>]*\bval="(\d+)"/)?.[1];
    const pts = body.match(/<a:spcPts\b[^>]*\bval="(\d+)"/)?.[1];
    out[key] = pct !== undefined ? { pct: Number(pct) / 100000 } : { pts: Number(pts ?? 0) / 100 };
  }
  const exact = Number(inner.match(/<a:lnSpc>\s*<a:spcPts\b[^>]*\bval="(\d+)"/)?.[1]);
  if (exact > 0) out.lnPts = exact / 100;

  const tag = (name: string) => inner.match(new RegExp(`<a:${name}\\b[^>]*>`))?.[0];
  const char = tag('buChar');
  const auto = tag('buAutoNum');
  const blip = inner.match(/<a:buBlip>[\s\S]*?<\/a:buBlip>/)?.[0];
  if (char) {
    out.buKind = 'c';
    out.buValue = decodeXml(attr(char, 'char') ?? '•');
  } else if (auto) {
    out.buKind = 'n';
    out.buValue = attr(auto, 'type') ?? 'arabicPeriod';
  } else if (blip) {
    out.buKind = 'i';
    out.buValue = attr(blip.match(/<a:blip\b[^>]*>/)?.[0] ?? '', 'r:embed') ?? '';
  }
  if (tag('buFontTx')) out.buFont = '';
  else if (tag('buFont')) out.buFont = resolveFont(attr(tag('buFont')!, 'typeface'), ctx.theme) ?? '';
  const color = inner.match(/<a:buClr>([\s\S]*?)<\/a:buClr>/)?.[1];
  if (tag('buClrTx')) out.buColor = '';
  else if (color) {
    const hex = resolveColor(color, ctx);
    if (hex) out.buColor = `#${hex}`;
  }
  if (tag('buSzTx')) out.buSize = {};
  else if (tag('buSzPct')) out.buSize = { pct: parseInt(attr(tag('buSzPct')!, 'val') ?? '100000', 10) / 100000 };
  else if (tag('buSzPts')) out.buSize = { pts: Number(attr(tag('buSzPts')!, 'val') ?? 0) / 100 };
  return out;
}

const decodeXml = (s: string): string =>
  s.replace(/&(#x?[0-9a-f]+|amp|lt|gt|quot|apos);/gi, (_m, e: string) =>
    e[0] === '#'
      ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : Number(e.slice(1)))
      : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" } as Record<string, string>)[e.toLowerCase()],
  );

/** `<a:lnSpc><a:spcPct>` dintr-un <a:pPr> / <a:lvlNpPr>. */
export function readLineSpacing(inner: string): Pick<PptxParaStyle, 'lnSpc'> {
  const val = Number(inner.match(/<a:lnSpc>\s*<a:spcPct\b[^>]*\bval="(\d+)"/)?.[1]);
  return val > 0 ? { lnSpc: val / 100000 } : {};
}

/** Ce spune un <a:pPr> / <a:lvlNpPr> (interiorul lui) despre bulină; fără nimic = moștenit. */
export function readBullet(inner: string): Pick<PptxParaStyle, 'bullet' | 'startAt'> {
  if (/<a:buNone\b/.test(inner)) return { bullet: 'none' };
  const auto = inner.match(/<a:buAutoNum\b[^>]*>/)?.[0];
  if (auto) return { bullet: 'number', startAt: Number(attr(auto, 'startAt') ?? 1) || 1 };
  if (/<a:bu(?:Char|Blip)\b/.test(inner)) return { bullet: 'char' };
  return {};
}

/** Stiluri pe niveluri: cheia e nivelul 1–9. */
export type PptxLevelStyles = Map<number, PptxParaStyle>;

function attr(tag: string, name: string): string | undefined {
  const m = tag.match(new RegExp(`\\b${name.replace(':', '\\:')}="([^"]*)"`));
  return m?.[1];
}

const themeEmbeds = (xml: string): string => xml.replace(/\br:embed="([^"]*)"/g, 'r:embed="theme:$1"');

export function parseTheme(xml: string | undefined): PptxTheme {
  const theme: PptxTheme = { colors: {} };
  if (!xml) return theme;
  theme.majorFont = attr(xml.match(/<a:majorFont>\s*<a:latin\b[^>]*>/)?.[0] ?? '', 'typeface') || undefined;
  theme.minorFont = attr(xml.match(/<a:minorFont>\s*<a:latin\b[^>]*>/)?.[0] ?? '', 'typeface') || undefined;
  const scheme = xml.match(/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/)?.[1] ?? '';
  for (const m of scheme.matchAll(/<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>([\s\S]*?)<\/a:\1>/g)) {
    const inner = m[2];
    const srgb = attr(inner.match(/<a:srgbClr\b[^>]*>/)?.[0] ?? '', 'val');
    const sys = attr(inner.match(/<a:sysClr\b[^>]*>/)?.[0] ?? '', 'lastClr');
    const hex = srgb ?? sys;
    if (hex && /^[0-9a-f]{6}$/i.test(hex)) theme.colors[m[1]] = hex.toLowerCase();
  }
  const list = (name: string): string[] | undefined => {
    const inner = xml.match(new RegExp(`<a:${name}\\b[^>]*>([\\s\\S]*?)</a:${name}>`))?.[1];
    return inner === undefined ? undefined : childElements(inner).map((c) => c.xml);
  };
  // `rId`-urile din temă se ciocnesc cu ale slide-urilor: le deosebim cu prefix.
  theme.fills = list('fillStyleLst')?.map(themeEmbeds);
  theme.bgFills = list('bgFillStyleLst')?.map(themeEmbeds);
  theme.lines = list('lnStyleLst');
  theme.effects = list('effectStyleLst');
  return theme;
}

export function parseClrMap(masterXml: string | undefined): Record<string, string> {
  const tag = masterXml?.match(/<p:clrMap\b[^>]*>/)?.[0];
  const map: Record<string, string> = {
    bg1: 'lt1',
    tx1: 'dk1',
    bg2: 'lt2',
    tx2: 'dk2',
  };
  if (!tag) return map;
  for (const m of tag.matchAll(/\b(\w+)="(\w+)"/g)) map[m[1]] = m[2];
  return map;
}

/** Harta de culori a unui aranjament sau slide care o înlocuiește pe a modelului (`a:overrideClrMapping`). */
export function overrideClrMap(xml: string | undefined, map: Record<string, string>): Record<string, string> {
  const tag = xml?.match(/<a:overrideClrMapping\b[^>]*>/)?.[0];
  if (!tag) return map;
  const out = { ...map };
  for (const m of tag.matchAll(/\b(\w+)="(\w+)"/g)) out[m[1]] = m[2];
  return out;
}

const PRESET_COLORS: Record<string, string> = {
  black: '000000',
  white: 'ffffff',
  red: 'ff0000',
  green: '008000',
  blue: '0000ff',
  yellow: 'ffff00',
  gray: '808080',
  grey: '808080',
  orange: 'ffa500',
};

function hexToRgb(hex: string): [number, number, number] {
  return [parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16)];
}

function rgbToHex([r, g, b]: [number, number, number]): string {
  return [r, g, b]
    .map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0'))
    .join('');
}

export const toLinear = (s: number) => (s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4);
export const toSrgb = (l: number) => (l <= 0.0031308 ? l * 12.92 : 1.055 * l ** (1 / 2.4) - 0.055);
const clampUnit = (v: number) => Math.max(0, Math.min(1, v));

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}

export function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue = (t: number) => {
    const x = ((t % 1) + 1) % 1;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  return [hue(h + 1 / 3), hue(h), hue(h - 1 / 3)];
}

/**
 * Modificatorii unei culori, în ordinea scrisă: tint și shade în lumină liniară, lum/sat/hue în HSL.
 * Saturația peste 100% nu se taie pe parcurs (PowerPoint taie doar canalele la final). Componente 0–1.
 */
export function modifyColor(base: string, mods: string): { r: number; g: number; b: number; a: number } {
  let [r, g, b] = [0, 2, 4].map((i) => parseInt(base.slice(i, i + 2), 16) / 255);
  let a = 1;
  for (const m of mods.matchAll(/<a:(\w+)\b([^>]*?)\/?>/g)) {
    const raw = attr(m[2], 'val');
    const v = raw === undefined ? 0 : Number(raw) / 100000;
    const hsl = (change: (h: number, s: number, l: number) => [number, number, number]) => {
      const [h, s, l] = change(...rgbToHsl(r, g, b));
      [r, g, b] = hslToRgb(h, Math.max(0, s), clampUnit(l)).map(clampUnit);
    };
    const linear = (change: (c: number) => number) => {
      [r, g, b] = [r, g, b].map((c) => toSrgb(clampUnit(change(toLinear(c)))));
    };
    switch (m[1]) {
      case 'tint': linear((c) => c * v + (1 - v)); break;
      case 'shade': linear((c) => c * v); break;
      case 'lumMod': hsl((h, s, l) => [h, s, l * v]); break;
      case 'lumOff': hsl((h, s, l) => [h, s, l + v]); break;
      case 'satMod': hsl((h, s, l) => [h, s * v, l]); break;
      case 'satOff': hsl((h, s, l) => [h, s + v, l]); break;
      case 'hueMod': hsl((h, s, l) => [h * v, s, l]); break;
      // Diagramele SmartArt dau fiecărei coloane altă nuanță: hueOff în 1/60000 de grad.
      case 'hueOff': hsl((h, s, l) => [h + (v * 100000) / 60000 / 360, s, l]); break;
      case 'alpha': a = v; break;
      case 'alphaMod': a *= v; break;
      case 'alphaOff': a += v; break;
      case 'gray': { const y = 0.299 * r + 0.587 * g + 0.114 * b; r = g = b = y; break; }
      case 'inv': [r, g, b] = [1 - r, 1 - g, 1 - b]; break;
    }
  }
  return { r, g, b, a: clampUnit(a) };
}

function applyColorModifiers(hex: string, inner: string): string {
  const { r, g, b } = modifyColor(hex, inner);
  return rgbToHex([r * 255, g * 255, b * 255]);
}

/**
 * Culoarea dintr-un fragment care conține un element de culoare (srgbClr, schemeClr, sysClr, prstClr),
 * de obicei interiorul lui <a:solidFill>. Întoarce hex fără „#”, litere mici.
 */
export function resolveColor(fragment: string, ctx: PptxStyleContext): string | undefined {
  const m = fragment.match(/<a:(srgbClr|schemeClr|sysClr|prstClr)\b([^>]*?)(\/>|>([\s\S]*?)<\/a:\1>)/);
  if (!m) return undefined;
  const [, kind, attrs, , inner = ''] = m;
  let base: string | undefined;
  if (kind === 'srgbClr') base = attr(attrs, 'val');
  else if (kind === 'sysClr') base = attr(attrs, 'lastClr');
  else if (kind === 'prstClr') base = PRESET_COLORS[attr(attrs, 'val') ?? ''];
  else {
    const name = attr(attrs, 'val') ?? '';
    const mapped = ctx.clrMap[name] ?? name;
    base = ctx.theme.colors[mapped];
  }
  if (!base || !/^[0-9a-f]{6}$/i.test(base)) return undefined;
  return applyColorModifiers(base.toLowerCase(), inner);
}

export function resolveFont(typeface: string | undefined, theme: PptxTheme): string | undefined {
  if (!typeface) return undefined;
  if (typeface.startsWith('+mj')) return theme.majorFont;
  if (typeface.startsWith('+mn')) return theme.minorFont;
  return typeface;
}

/** Citește un <a:rPr …> sau <a:defRPr …> (tagul de deschidere și, dacă există, interiorul). */
export function readRunProps(rPrXml: string | undefined, ctx: PptxStyleContext): PptxRunStyle {
  const style: PptxRunStyle = {};
  if (!rPrXml) return style;
  const open = rPrXml.match(/^<a:(?:rPr|defRPr|endParaRPr)\b[^>]*>/)?.[0] ?? '';
  const sz = attr(open, 'sz');
  if (sz !== undefined && Number.isFinite(Number(sz)) && Number(sz) > 0) style.sz = Number(sz);
  const cap = attr(open, 'cap');
  if (cap === 'none' || cap === 'all' || cap === 'small') style.cap = cap;
  const spc = attr(open, 'spc');
  if (spc !== undefined && Number.isFinite(Number(spc))) style.spc = Number(spc) / 100;
  const b = attr(open, 'b');
  if (b !== undefined) style.bold = b === '1' || b === 'true';
  const i = attr(open, 'i');
  if (i !== undefined) style.italic = i === '1' || i === 'true';
  if (open.endsWith('/>')) return style;
  const inner = rPrXml.slice(open.length);
  const ln = inner.match(/<a:ln\b([^>]*?)(?<!\/)>([\s\S]*?)<\/a:ln>/);
  const lnFill = ln?.[2].match(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/)?.[1];
  const lnColor = lnFill ? resolveColor(lnFill, ctx) : undefined;
  if (lnColor) style.outline = { color: `#${lnColor}`, pt: Number(attr(ln![1], 'w') ?? 9525) / 12700 };
  // Culoarea textului e în <a:solidFill> direct sub rPr (nu în <a:ln> sau <a:highlight>).
  const withoutNested = inner.replace(/<a:(ln|highlight|effectLst|uFill)\b[\s\S]*?<\/a:\1>/g, '');
  const fill = withoutNested.match(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/)?.[1];
  if (fill) {
    const color = resolveColor(fill, ctx);
    if (color) style.color = color;
  } else {
    // Textul cu degradeu se desenează în culoarea lui medie.
    const grad = withoutNested.match(/<a:gradFill\b[^>]*>([\s\S]*?)<\/a:gradFill>/)?.[1];
    const stops = [...(grad ?? '').matchAll(/<a:gs\b[^>]*>([\s\S]*?)<\/a:gs>/g)]
      .map((m) => resolveColor(m[1], ctx))
      .filter((c): c is string => Boolean(c));
    if (stops.length > 0) {
      style.color = rgbToHex([0, 1, 2].map((k) => stops.reduce((sum, c) => sum + hexToRgb(c)[k], 0) / stops.length) as [number, number, number]);
    }
  }
  const latin = attr(withoutNested.match(/<a:latin\b[^>]*>/)?.[0] ?? '', 'typeface');
  const font = resolveFont(latin, ctx.theme);
  if (font) style.font = font;
  return style;
}

/** Extrage tagul complet <a:{name} …/> sau <a:{name} …>…</a:{name}>, primul găsit. */
function extractElement(xml: string, name: string): string | undefined {
  const re = new RegExp(`<a:${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</a:${name}>)`);
  return xml.match(re)?.[0];
}

/**
 * Stilurile pe niveluri dintr-un container care are <a:lvl1pPr>…<a:lvl9pPr>
 * (lstStyle, titleStyle, bodyStyle, otherStyle, defaultTextStyle).
 */
export function parseLevelStyles(containerXml: string | undefined, ctx: PptxStyleContext): PptxLevelStyles {
  const levels: PptxLevelStyles = new Map();
  if (!containerXml) return levels;
  for (const m of containerXml.matchAll(/<a:lvl([1-9])pPr\b([^>]*?)(\/>|>([\s\S]*?)<\/a:lvl\1pPr>)/g)) {
    const level = Number(m[1]);
    const inner = m[4] ?? '';
    const algnRaw = attr(m[2], 'algn');
    const defRPr = extractElement(inner, 'defRPr');
    const style: PptxParaStyle = {
      ...readRunProps(defRPr, ctx),
      ...readBullet(inner),
      ...readLineSpacing(inner),
      ...readParaLayout(m[2], inner, ctx),
    };
    if (algnRaw === 'l' || algnRaw === 'ctr' || algnRaw === 'r' || algnRaw === 'just' || algnRaw === 'dist') style.algn = algnRaw;
    levels.set(level, style);
  }
  return levels;
}

/** Primul stil care are proprietatea, de la cel mai specific la cel mai general. */
export function mergeStyles(chain: (PptxParaStyle | undefined)[]): PptxParaStyle {
  const out: PptxParaStyle = {};
  const keys: (keyof PptxParaStyle)[] = [
    'sz', 'bold', 'italic', 'color', 'font', 'cap', 'spc', 'outline', 'algn', 'bullet', 'startAt', 'lnSpc', 'lnPts', 'spcBef', 'spcAft',
    'marL', 'indent', 'buKind', 'buValue', 'buFont', 'buColor', 'buSize',
  ];
  for (const key of keys) {
    for (const s of chain) {
      if (s && s[key] !== undefined) {
        (out as Record<string, unknown>)[key] = s[key];
        break;
      }
    }
  }
  return out;
}
