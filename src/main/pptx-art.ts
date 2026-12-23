/**
 * Aspectul formelor din .pptx: geometrie (predefinită sau desenată liber), umpleri, contur și umbră.
 * La citire întoarce ce se desenează și fragmentele XML cu culorile temei înlocuite; la salvare le pune
 * în locul celor scrise de pptxgenjs. Funcții fără acces la fișiere (în afară de arhiva primită).
 */
import type JSZip from 'jszip';
import type {
  SlideArrowEnd,
  SlideArt,
  SlideBackgroundFill,
  SlideChartShape,
  SlideGeomDef,
  SlideImageBox,
  SlidePaint,
  SlidePathFill,
  SlideShadow,
  SlideStroke,
} from '../shared/types';
import { modifyColor, toSrgb, hslToRgb, type PptxStyleContext } from './pptx-style';
import { childElements, innerXml } from './pptx-tree';

/** O imagine din fișier: ce se desenează și, la EMF/WMF, fișierul original. */
export interface PptxMedia {
  src: string;
  original?: string;
}

export interface ArtContext {
  style: PptxStyleContext;
  /** Px PatruFoi într-un EMU. */
  scale: number;
  /** Imaginile părții, după `r:embed`. */
  media?: Map<string, PptxMedia>;
}

const attr = (tag: string | undefined, name: string): string | undefined =>
  tag?.match(new RegExp(`(?:^|\\s)${name}\\s*=\\s*"([^"]*)"`))?.[1];

const openTag = (xml: string): string => xml.slice(0, xml.indexOf('>') + 1);

const childOf = (xml: string, name: RegExp): string | undefined => childElements(innerXml(xml)).find((c) => name.test(c.name))?.xml;

// ---- culori ----

/** Culoarea de bază și modificatorii ei (copiii elementului), în ordinea din fișier. */
interface Color {
  base: string;
  mods: string;
}

const COLOR_TAG = /^a:(?:srgbClr|schemeClr|sysClr|prstClr|scrgbClr|hslClr)$/;

const PRESET: Record<string, string> = {
  black: '000000', white: 'ffffff', red: 'ff0000', green: '008000', blue: '0000ff', yellow: 'ffff00', gray: '808080',
  grey: '808080', orange: 'ffa500', ltGray: 'd3d3d3', dkGray: 'a9a9a9', cyan: '00ffff', magenta: 'ff00ff', purple: '800080',
};

const clamp01 = (v: number) => Math.max(0, Math.min(1, v));
const hex2 = (v: number) => Math.round(clamp01(v) * 255).toString(16).padStart(2, '0');


function colorValue({ base, mods }: Color): string {
  const { r, g, b, a } = modifyColor(base, mods);
  return `#${hex2(r)}${hex2(g)}${hex2(b)}${a < 0.999 ? hex2(a) : ''}`;
}

/** Primul element de culoare din fragment. `ph` = culoarea cerută de referința în temă. */
function readColor(fragment: string, ctx: PptxStyleContext, ph?: Color): Color | undefined {
  const m = fragment.match(/<a:(srgbClr|schemeClr|sysClr|prstClr|scrgbClr|hslClr)\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:\1>)/);
  if (!m) return undefined;
  const [, kind, attrs, inner = ''] = m;
  const val = attr(attrs, 'val') ?? '';
  let base: string | undefined;
  if (kind === 'srgbClr') base = val;
  else if (kind === 'sysClr') base = attr(attrs, 'lastClr') ?? (val === 'window' ? 'ffffff' : '000000');
  else if (kind === 'prstClr') base = PRESET[val];
  else if (kind === 'scrgbClr') base = ['r', 'g', 'b'].map((k) => hex2(toSrgb(Number(attr(attrs, k) ?? 0) / 100000))).join('');
  else if (kind === 'hslClr') {
    base = hslToRgb(Number(attr(attrs, 'hue') ?? 0) / 21600000, Number(attr(attrs, 'sat') ?? 0) / 100000, Number(attr(attrs, 'lum') ?? 0) / 100000)
      .map(hex2)
      .join('');
  } else if (val === 'phClr') return ph ? { base: ph.base, mods: ph.mods + inner } : undefined;
  else base = ctx.theme.colors[ctx.clrMap[val] ?? val];
  if (!base || !/^[0-9a-f]{6}$/i.test(base)) return undefined;
  return { base: base.toLowerCase(), mods: inner };
}

const writeColor = (c: Color) => `<a:srgbClr val="${c.base.toUpperCase()}"${c.mods ? `>${c.mods}</a:srgbClr>` : '/>'}`;

/** Fragmentul cu culorile temei scrise ca valori, ca fișierul salvat (cu altă temă) să arate la fel. */
export function concreteColors(xml: string, ctx: PptxStyleContext, ph?: Color): string {
  return xml.replace(/<a:(schemeClr)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/g, (whole) => {
    const color = readColor(whole, ctx, ph);
    return color ? writeColor(color) : whole;
  });
}

// ---- umpleri ----

export interface Fill {
  /** `null` = fără umplere. */
  paint: SlidePaint | null;
  xml: string;
  media?: string[];
}

export const FILL_TAG = /^a:(?:noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;

/** Un element de umplere (`a:solidFill`, `a:gradFill`…); undefined dacă nu poate fi citit. */
export function readFillElement(xml: string, ctx: ArtContext, ph?: Color): Fill | undefined {
  const name = xml.match(/^<a:(\w+)/)?.[1];
  if (name === 'noFill' || name === 'grpFill') return { paint: null, xml: '<a:noFill/>' };
  if (name === 'solidFill') {
    const color = readColor(xml, ctx.style, ph);
    return color ? { paint: { type: 'solid', color: colorValue(color) }, xml: `<a:solidFill>${writeColor(color)}</a:solidFill>` } : undefined;
  }
  if (name === 'gradFill') {
    const stops = [...xml.matchAll(/<a:gs\b([^>]*)>([\s\S]*?)<\/a:gs>/g)]
      .map((m) => {
        const color = readColor(m[2], ctx.style, ph);
        return color ? { pos: Number(attr(m[1], 'pos') ?? 0) / 100000, color: colorValue(color) } : null;
      })
      .filter((s): s is { pos: number; color: string } => s !== null)
      .sort((a, b) => a.pos - b.pos);
    if (stops.length === 0) return undefined;
    const lin = xml.match(/<a:lin\b[^>]*>/)?.[0];
    const path = xml.match(/<a:path\b[^>]*>/)?.[0];
    const to = xml.match(/<a:fillToRect\b([^>]*?)\/?>/)?.[1] ?? '';
    const focus = ['l', 't', 'r', 'b'].map((k) => Number(attr(to, k) ?? 0) / 100000) as [number, number, number, number];
    return {
      paint: {
        type: 'gradient',
        kind: !path ? 'linear' : /\bpath="rect"/.test(path) ? 'rect' : 'radial',
        angle: lin ? Number(attr(lin, 'ang') ?? 0) / 60000 : 90,
        scaled: ['1', 'true'].includes(attr(lin, 'scaled') ?? ''),
        rotate: attr(openTag(xml), 'rotWithShape') !== '0',
        ...(path ? { focus } : {}),
        stops,
      },
      xml: concreteColors(xml, ctx.style, ph),
    };
  }
  if (name === 'pattFill') {
    const side = (tag: string, fallback: string) => {
      const color = readColor(childOf(xml, new RegExp(`^a:${tag}$`)) ?? '', ctx.style, ph);
      return color ? colorValue(color) : fallback;
    };
    return {
      paint: { type: 'pattern', preset: attr(openTag(xml), 'prst') ?? 'pct50', fg: side('fgClr', '#000000'), bg: side('bgClr', '#ffffff') },
      xml: concreteColors(xml, ctx.style, ph),
    };
  }
  if (name === 'blipFill') {
    const rId = xml.match(/<a:blip\b[^>]*\br:embed="([^"]*)"/)?.[1];
    // Textura din temă: imaginea e în relațiile temei, nu ale slide-ului.
    const media = rId ? (ctx.media?.get(rId) ?? ctx.style.theme.media?.get(rId)) : undefined;
    if (!media) return undefined;
    const tones = [...(xml.match(/<a:duotone>([\s\S]*?)<\/a:duotone>/)?.[1] ?? '').matchAll(/<a:(srgbClr|schemeClr|sysClr|prstClr|scrgbClr|hslClr)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/g)]
      .map((m) => readColor(m[0], ctx.style, ph))
      .filter((c): c is Color => Boolean(c))
      .map((c) => colorValue(c).slice(0, 7));
    const tile = xml.match(/<a:tile\b([^>]*?)\/?>/)?.[1];
    const rect = xml.match(/<a:srcRect\b([^>]*?)\/?>/)?.[1];
    const fit = xml.match(/<a:fillRect\b([^>]*?)\/?>/)?.[1];
    const sides = (tag: string) => ['l', 't', 'r', 'b'].map((k) => Number(attr(tag, k) ?? 0) / 100000) as [number, number, number, number];
    const opacity = attr(xml.match(/<a:alphaModFix\b[^>]*>/)?.[0], 'amt');
    // `fillRect` pozitiv = imaginea e retrasă; o trecem ca decupare negativă, același desen.
    const out = fit ? sides(fit) : null;
    const crop = rect
      ? sides(rect)
      : out && out.some((v) => Math.abs(v) > 0.001)
        ? ([-out[0] / (1 - out[0] - out[2]), -out[1] / (1 - out[1] - out[3]), -out[2] / (1 - out[0] - out[2]), -out[3] / (1 - out[1] - out[3])] as [number, number, number, number])
        : undefined;
    return {
      paint: {
        type: 'image',
        src: media.src,
        ...(tile
          ? {
              tile: {
                sx: Number(attr(tile, 'sx') ?? 100000) / 100000,
                sy: Number(attr(tile, 'sy') ?? 100000) / 100000,
                tx: Number(attr(tile, 'tx') ?? 0) * ctx.scale,
                ty: Number(attr(tile, 'ty') ?? 0) * ctx.scale,
              },
            }
          : {}),
        ...(crop ? { crop } : {}),
        ...(opacity !== undefined ? { opacity: Number(opacity) / 100000 } : {}),
        ...(tones.length === 2 ? { duotone: [tones[0], tones[1]] as [string, string] } : {}),
      },
      xml: concreteColors(xml, ctx.style, ph)
        .replace(/<a:blip\b[^>]*?(?:\/>|>[\s\S]*?<\/a:blip>)/, (blip) =>
          blip.replace(/\br:embed="[^"]*"/, 'r:embed="PFMEDIA0"').replace(/\s*\br:link="[^"]*"/, '').replace(/<a:extLst>[\s\S]*<\/a:extLst>/, ''),
        ),
      media: [media.original ?? media.src],
    };
  }
  return undefined;
}

/** Culoarea medie a unei umpleri, pentru controale și pentru ce nu desenează degradeuri. */
export function averageColor(paint: SlidePaint | null | undefined): string | undefined {
  if (!paint) return undefined;
  if (paint.type === 'solid') return paint.color;
  const colors =
    paint.type === 'gradient' ? paint.stops.map((s) => s.color) : paint.type === 'pattern' ? [paint.fg, paint.bg] : (paint.duotone ?? []);
  if (colors.length === 0) return undefined;
  const channel = (c: string, i: number) => (c.length > i ? parseInt(c.slice(i, i + 2), 16) : 255);
  const avg = [1, 3, 5, 7].map((i) => colors.reduce((sum, c) => sum + channel(c, i), 0) / colors.length / 255);
  return `#${avg.slice(0, 3).map(hex2).join('')}${avg[3] < 0.999 ? hex2(avg[3]) : ''}`;
}

interface StyleRef {
  idx: number;
  color?: Color;
}

function styleRef(sp: string, name: string, ctx: PptxStyleContext): StyleRef | undefined {
  const style = sp.match(/<p:style\b[^>]*>([\s\S]*?)<\/p:style>/)?.[1];
  const m = style?.match(new RegExp(`<a:${name}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</a:${name}>)`));
  return m ? { idx: Number(attr(m[1], 'idx') ?? 0), color: readColor(m[2] ?? '', ctx) } : undefined;
}

/** `p:bg` care nu e doar o culoare sau o imagine întinsă. */
export function readBackground(bg: string, ctx: ArtContext): { fill: Fill; color?: string } | undefined {
  const ref = bg.match(/<p:bgRef\b([^>]*)>([\s\S]*?)<\/p:bgRef>/);
  let element: string | undefined;
  let ph: Color | undefined;
  if (ref) {
    const idx = Number(attr(ref[1], 'idx') ?? 0);
    ph = readColor(ref[2], ctx.style);
    element = idx >= 1001 ? ctx.style.theme.bgFills?.[idx - 1001] : ctx.style.theme.fills?.[idx - 1];
  } else {
    const pr = bg.match(/<p:bgPr\b[^>]*>[\s\S]*<\/p:bgPr>/)?.[0];
    element = pr ? childOf(pr, FILL_TAG) : undefined;
  }
  const fill = element ? readFillElement(element, ctx, ph) : undefined;
  return fill ? { fill, color: averageColor(fill.paint) } : undefined;
}

/** Fundalul care trebuie păstrat ca atare: degradeu, model sau imagine în dale ori transparentă. */
export function backgroundFillOf(fill: Fill, color: string): SlideBackgroundFill | undefined {
  const paint = fill.paint;
  if (!paint || paint.type === 'solid') return undefined;
  if (paint.type === 'image' && !paint.tile && paint.opacity === undefined && !paint.crop && !paint.duotone) return undefined;
  return { paint, xml: fill.xml, ...(fill.media ? { media: fill.media } : {}), was: color };
}

// ---- geometrie ----

/** `a:custGeom` în forma folosită la desen. */
export function readCustomGeometry(xml: string): SlideGeomDef {
  const guides: [string, string][] = [];
  for (const list of ['avLst', 'gdLst']) {
    const inner = xml.match(new RegExp(`<a:${list}\\b[^>]*>([\\s\\S]*?)</a:${list}>`))?.[1] ?? '';
    for (const m of inner.matchAll(/<a:gd\b([^>]*?)\/?>/g)) guides.push([attr(m[1], 'name') ?? '', attr(m[1], 'fmla') ?? 'val 0']);
  }
  const paths = [...xml.matchAll(/<a:path\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:path>)/g)].map((m) => {
    const cmds: string[] = [];
    for (const c of childElements(m[2] ?? '')) {
      const points = () => [...c.xml.matchAll(/<a:pt\b([^>]*?)\/?>/g)].map((p) => `${attr(p[1], 'x') ?? 0} ${attr(p[1], 'y') ?? 0}`).join(' ');
      if (c.name === 'a:moveTo') cmds.push(`M ${points()}`);
      else if (c.name === 'a:lnTo') cmds.push(`L ${points()}`);
      else if (c.name === 'a:cubicBezTo') cmds.push(`C ${points()}`);
      else if (c.name === 'a:quadBezTo') cmds.push(`Q ${points()}`);
      else if (c.name === 'a:close') cmds.push('Z');
      else if (c.name === 'a:arcTo') {
        const tag = openTag(c.xml);
        cmds.push(`A ${attr(tag, 'wR') ?? 0} ${attr(tag, 'hR') ?? 0} ${attr(tag, 'stAng') ?? 0} ${attr(tag, 'swAng') ?? 0}`);
      }
    }
    const w = Number(attr(m[1], 'w') ?? 0);
    const h = Number(attr(m[1], 'h') ?? 0);
    const fill = attr(m[1], 'fill') as SlidePathFill | undefined;
    return {
      cmds: cmds.join(' '),
      ...(w > 0 ? { w } : {}),
      ...(h > 0 ? { h } : {}),
      ...(fill && fill !== 'norm' ? { fill } : {}),
      ...(['0', 'false'].includes(attr(m[1], 'stroke') ?? '') ? { stroke: false } : {}),
    };
  });
  const rect = xml.match(/<a:rect\b([^>]*?)\/?>/)?.[1];
  const text = rect ? (['l', 't', 'r', 'b'].map((k) => attr(rect, k) ?? k) as [string, string, string, string]) : undefined;
  return { guides, paths, ...(text ? { text } : {}) };
}

interface Geom {
  prst?: string;
  av?: Record<string, string>;
  custom?: SlideGeomDef;
  xml: string;
}

function readGeom(spPr: string): Geom | undefined {
  const child = childOf(spPr, /^a:(?:prstGeom|custGeom)$/);
  if (!child) return undefined;
  if (child.startsWith('<a:custGeom')) return { custom: readCustomGeometry(child), xml: child };
  const av: Record<string, string> = {};
  for (const m of child.matchAll(/<a:gd\b([^>]*?)\/?>/g)) av[attr(m[1], 'name') ?? ''] = attr(m[1], 'fmla') ?? '';
  return { prst: attr(openTag(child), 'prst') ?? 'rect', ...(Object.keys(av).length > 0 ? { av } : {}), xml: child };
}

// ---- contur și efecte ----

const END_SIZES = ['sm', 'med', 'lg'];

function readEnd(xml: string | undefined): SlideArrowEnd | undefined {
  const type = attr(xml, 'type');
  if (!type || type === 'none') return undefined;
  const size = (name: string) => (END_SIZES.includes(attr(xml, name) ?? '') ? (attr(xml, name) as 'sm') : 'med');
  return { type: type as SlideArrowEnd['type'], w: size('w'), len: size('len') };
}

/** Conturul formei, completat din linia temei cerută de `lnRef`. */
function readLine(chain: string[], spPrs: string[], ctx: ArtContext): { line?: SlideStroke; xml: string } {
  let ref: StyleRef | undefined;
  let levels = spPrs.length;
  for (let i = 0; i < chain.length && !ref; i++) {
    ref = styleRef(chain[i], 'lnRef', ctx.style);
    // Stilul formei trece înaintea conturului moștenit din aranjament și model.
    if (ref) levels = i + 1;
  }
  const own = spPrs.slice(0, levels).map((spPr) => childOf(spPr, /^a:ln$/)).filter((x): x is string => Boolean(x));
  const themed = ref && ref.idx > 0 ? ctx.style.theme.lines?.[ref.idx - 1] : undefined;
  const sources = [...own, ...(themed ? [themed] : [])];
  const pick = (name: RegExp): { xml: string; themed: boolean } | undefined => {
    for (const source of sources) {
      const found = childOf(source, name);
      if (found) return { xml: found, themed: source === themed };
    }
    return undefined;
  };
  const pickAttr = (name: string): string | undefined => {
    for (const source of sources) {
      const value = attr(openTag(source), name);
      if (value !== undefined) return value;
    }
    return undefined;
  };

  let fill = pick(FILL_TAG);
  // O linie din temă fără umplere proprie ia culoarea referinței.
  const refFill = ref && ref.idx > 0 && ref.color ? `<a:solidFill>${writeColor(ref.color)}</a:solidFill>` : undefined;
  if ((!fill || (fill.themed && !/phClr|<a:noFill/.test(fill.xml))) && refFill) fill = { xml: refFill, themed: true };
  if (!fill || (ref?.idx === 0 && own.length === 0)) return { xml: '<a:ln><a:noFill/></a:ln>' };
  if (fill.xml.startsWith('<a:noFill')) return { xml: '<a:ln><a:noFill/></a:ln>' };
  const paint = readFillElement(fill.xml, ctx, ref?.color);
  const width = Number(pickAttr('w') ?? (ref ? [6350, 12700, 19050][Math.min(2, Math.max(0, ref.idx - 1))] : 9525));
  const dash = pick(/^a:(?:prstDash|custDash)$/)?.xml;
  const join = pick(/^a:(?:round|bevel|miter)$/)?.xml;
  const head = pick(/^a:headEnd$/)?.xml;
  const tail = pick(/^a:tailEnd$/)?.xml;
  const cap = pickAttr('cap');
  const attrs = ['w', 'cap', 'cmpd', 'algn']
    .map((name) => (name === 'w' ? ` w="${width}"` : pickAttr(name) !== undefined ? ` ${name}="${pickAttr(name)}"` : ''))
    .join('');
  const xml = `<a:ln${attrs}>${paint?.xml ?? '<a:noFill/>'}${dash ?? ''}${join ?? ''}${head ?? ''}${tail ?? ''}</a:ln>`;
  const color = averageColor(paint?.paint);
  if (!color) return { xml };
  const preset = attr(dash, 'val');
  return {
    xml,
    line: {
      color,
      width: Math.max(0.6, Math.round(width * ctx.scale * 100) / 100),
      ...(preset && preset !== 'solid' ? { dash: preset } : {}),
      ...(cap === 'rnd' ? { cap: 'round' as const } : cap === 'sq' ? { cap: 'square' as const } : {}),
      ...(join?.startsWith('<a:bevel') ? { join: 'bevel' as const } : join?.startsWith('<a:miter') ? { join: 'miter' as const } : {}),
      ...(readEnd(head) ? { head: readEnd(head) } : {}),
      ...(readEnd(tail) ? { tail: readEnd(tail) } : {}),
    },
  };
}

function readEffects(chain: string[], spPrs: string[], ctx: ArtContext): { shadow?: SlideShadow; xml: string } {
  let list = spPrs.map((spPr) => childOf(spPr, /^a:(?:effectLst|effectDag)$/)).find(Boolean);
  let ph: Color | undefined;
  if (list === undefined) {
    let ref: StyleRef | undefined;
    for (const sp of chain) ref ??= styleRef(sp, 'effectRef', ctx.style);
    if (ref && ref.idx > 0) {
      list = ctx.style.theme.effects?.[ref.idx - 1]?.match(/<a:effectLst\b[^>]*?(?:\/>|>[\s\S]*?<\/a:effectLst>)/)?.[0];
      ph = ref.color;
    }
  }
  const extra = spPrs[0] ? childElements(innerXml(spPrs[0])).filter((c) => /^a:(?:scene3d|sp3d)$/.test(c.name)).map((c) => c.xml).join('') : '';
  if (!list || !/<a:/.test(innerXml(list))) return { xml: extra };
  const xml = concreteColors(list, ctx.style, ph) + extra;
  const outer = list.match(/<a:outerShdw\b([^>]*)>([\s\S]*?)<\/a:outerShdw>/);
  const color = outer ? readColor(outer[2], ctx.style, ph) : undefined;
  if (!outer || !color) return { xml };
  const dist = Number(attr(outer[1], 'dist') ?? 0) * ctx.scale;
  const dir = (Number(attr(outer[1], 'dir') ?? 0) / 60000) * (Math.PI / 180);
  const r = (v: number) => Math.round(v * 100) / 100;
  return {
    xml,
    shadow: { dx: r(dist * Math.cos(dir)), dy: r(dist * Math.sin(dir)), blur: r(Number(attr(outer[1], 'blurRad') ?? 0) * ctx.scale), color: colorValue(color) },
  };
}

// ---- forma întreagă ----

export interface ArtResult {
  art: SlideArt;
  /** Forma are ceva ce dreptunghiul, elipsa și linia simplă nu pot arăta. */
  rich: boolean;
  painted: boolean;
  fill?: string;
  stroke?: string;
}

const SIMPLE_GEOMETRY = /^(rect|ellipse|roundRect|line|straightConnector1|flowChartProcess|flowChartConnector)$/;

export const spPrOf = (sp: string): string => sp.match(/<p:spPr\b[^>]*?(?:\/>|>[\s\S]*?<\/p:spPr>)/)?.[0] ?? '<p:spPr/>';

/** `chain` = forma, apoi cele de la care moștenește (aranjament, model). */
export function readArt(chain: string[], ctx: ArtContext): ArtResult {
  const sp = chain[0];
  const spPrs = chain.map(spPrOf);
  const geom = spPrs.map(readGeom).find(Boolean) ?? { prst: 'rect', xml: '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' };

  let fill: Fill | undefined;
  for (let i = 0; i < chain.length && !fill; i++) {
    const own = childOf(spPrs[i], FILL_TAG);
    if (own) {
      fill = readFillElement(own, ctx) ?? { paint: null, xml: '<a:noFill/>' };
      continue;
    }
    const ref = styleRef(chain[i], 'fillRef', ctx.style);
    if (!ref) continue;
    if (ref.idx === 0) fill = { paint: null, xml: '<a:noFill/>' };
    else {
      const themed = ref.idx >= 1001 ? ctx.style.theme.bgFills?.[ref.idx - 1001] : ctx.style.theme.fills?.[ref.idx - 1];
      fill = readFillElement(themed ?? '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>', ctx, ref.color);
    }
  }
  fill ??= { paint: null, xml: '<a:noFill/>' };

  const { line, xml: lineXml } = readLine(chain, spPrs, ctx);
  const effects = readEffects(chain, spPrs, ctx);
  const xfrm = sp.match(/<(?:a|p):xfrm\b([^>]*)>/)?.[1];
  const flag = (name: string) => ['1', 'true'].includes(attr(xfrm, name) ?? '');
  const name = attr(sp.match(/<p:cNvPr\b[^>]*>/)?.[0], 'name');
  const paint = fill.paint;
  const art: SlideArt = {
    ...(name ? { name } : {}),
    ...(geom.custom ? { custom: geom.custom } : { prst: geom.prst, ...(geom.av ? { av: geom.av } : {}) }),
    ...(paint ? { fill: paint } : {}),
    ...(line ? { line } : {}),
    ...(effects.shadow ? { shadow: effects.shadow } : {}),
    ...(flag('flipH') ? { flipH: true } : {}),
    ...(flag('flipV') ? { flipV: true } : {}),
    xml: { geom: geom.xml, fill: fill.xml, line: lineXml, effect: effects.xml },
    ...(fill.media ? { media: fill.media } : {}),
    was: {},
  };
  const isLine = /^(line|straightConnector1)$/.test(geom.prst ?? '');
  const specialEnd = (end: SlideArrowEnd | undefined) => Boolean(end) && (!isLine || end!.type !== 'triangle' || end!.w !== 'med' || end!.len !== 'med');
  const rich =
    Boolean(geom.custom) ||
    !SIMPLE_GEOMETRY.test(geom.prst ?? '') ||
    Boolean(paint && paint.type !== 'solid') ||
    Boolean(effects.shadow) ||
    Boolean(line && (line.dash || line.width > 8.5 || specialEnd(line.head) || specialEnd(line.tail)));
  return {
    art,
    rich,
    painted: Boolean(paint || line),
    ...(averageColor(paint) ? { fill: averageColor(paint) } : {}),
    ...(line ? { stroke: line.color.slice(0, 7) } : {}),
  };
}

// ---- salvare ----

export interface ArtMark {
  art?: SlideArt;
  /** Umplerea și conturul alese de om în locul celor din fișier. */
  fillXml?: string;
  lineXml?: string;
  rot?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** Imagine: fișierul original și decuparea. */
  original?: string;
  crop?: SlideImageBox['crop'];
}

export const artMarkName = (index: number) => `PFArt ${index}`;

/** Extensia care spune, la redeschidere, că aspectul formei vine din fișier și se citește iar exact. */
export const PF_ART_EXT = '{8C3B7A52-5D1E-4F0B-9C6A-2E7D4B1F9A33}';
const artExt = `<p:extLst><p:ext uri="${PF_ART_EXT}"/></p:extLst>`;

const solidXml = (color: string) => {
  const alpha = color.length === 9 ? parseInt(color.slice(7), 16) / 255 : 1;
  return `<a:solidFill><a:srgbClr val="${color.slice(1, 7).toUpperCase()}"${alpha < 1 ? `><a:alpha val="${Math.round(alpha * 100000)}"/></a:srgbClr>` : '/>'}</a:solidFill>`;
};

/** Ce s-a schimbat față de import: culoarea umplerii și conturul. */
export function artOverrides(
  box: { fillColor?: string; strokeColor?: string; strokeWidth?: number; art?: SlideArt },
  ppi: number,
): Pick<ArtMark, 'fillXml' | 'lineXml'> {
  const art = box.art!;
  const visible = (c: string | undefined): c is string => Boolean(c) && c!.startsWith('#');
  const fillXml = box.fillColor === art.was.fill ? undefined : visible(box.fillColor) ? solidXml(box.fillColor) : '<a:noFill/>';
  let lineXml: string | undefined;
  if (box.strokeColor !== art.was.stroke || box.strokeWidth !== art.was.strokeWidth) {
    if (!visible(box.strokeColor)) lineXml = '<a:ln><a:noFill/></a:ln>';
    else {
      // Grosimea din bară e în puncte; liniuțele și vârfurile rămân cele din fișier.
      const width = box.strokeWidth !== art.was.strokeWidth ? (box.strokeWidth ?? 1) * 12700 : Math.round(((art.line?.width ?? 1) / ppi) * 914400);
      const rest = childElements(innerXml(art.xml.line)).filter((c) => !FILL_TAG.test(c.name)).map((c) => c.xml).join('');
      lineXml = `<a:ln w="${Math.round(width)}">${solidXml(box.strokeColor)}${rest}</a:ln>`;
    }
  }
  return { ...(fillXml ? { fillXml } : {}), ...(lineXml ? { lineXml } : {}) };
}

const MIME_EXT: Record<string, string> = {
  'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/tiff': 'tiff', 'image/svg+xml': 'svg',
  'image/x-emf': 'emf', 'image/emf': 'emf', 'image/x-wmf': 'wmf', 'image/wmf': 'wmf', 'image/x-emz': 'emz', 'image/x-wmz': 'wmz', 'image/webp': 'webp',
};

/** Pune în arhivă imaginile cerute de o parte și întoarce id-urile relațiilor. */
export function mediaWriter(zip: JSZip) {
  const files = new Map<string, string>();
  return async (partPath: string, dataUrl: string): Promise<string | null> => {
    const m = dataUrl.match(/^data:([^;,]+);base64,(.*)$/);
    const ext = m ? MIME_EXT[m[1].toLowerCase()] : undefined;
    if (!m || !ext) return null;
    let file = files.get(dataUrl);
    if (!file) {
      file = `pfart${files.size + 1}.${ext}`;
      files.set(dataUrl, file);
      zip.file(`ppt/media/${file}`, m[2], { base64: true });
      const types = await zip.file('[Content_Types].xml')!.async('string');
      if (!types.includes(`Extension="${ext}"`)) {
        const type = /^(emf|wmf|emz|wmz)$/.test(ext) ? `image/x-${ext}` : m[1];
        zip.file('[Content_Types].xml', types.replace('<Default ', `<Default Extension="${ext}" ContentType="${type}"/><Default `));
      }
    }
    const relsPath = partPath.replace(/([^/]+)$/, '_rels/$1.rels');
    const rels = await zip.file(relsPath)!.async('string');
    const existing = rels.match(new RegExp(`<Relationship Id="(rIdPf\\d+)"[^>]*Target="\\.\\./media/${file.replace('.', '\\.')}"`))?.[1];
    if (existing) return existing;
    const id = `rIdPf${(rels.match(/Id="rIdPf\d+"/g)?.length ?? 0) + 1}`;
    zip.file(
      relsPath,
      rels.replace('</Relationships>', `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${file}"/></Relationships>`),
    );
    return id;
  };
}

const escapeAttr = (s: string) => s.replace(/&(?!(?:amp|lt|gt|quot|apos|#\d+);)/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

function withTurn(xfrm: string, mark: ArtMark): string {
  const attrs = `${mark.rot ? ` rot="${Math.round(mark.rot * 60000)}"` : ''}${mark.flipH ? ' flipH="1"' : ''}${mark.flipV ? ' flipV="1"' : ''}`;
  return xfrm.replace(/^<a:xfrm\b[^>]*>/, `<a:xfrm${attrs}>`);
}

/** Fundalul din fișier al unui slide sau model (`name` = modelul creat de pptxgenjs). */
export interface BackgroundMark {
  fill: SlideBackgroundFill;
  layoutName?: string;
  slide?: number;
}

async function replaceAsync(text: string, re: RegExp, fn: (m: RegExpMatchArray) => Promise<string>): Promise<string> {
  const parts: string[] = [];
  let at = 0;
  for (const m of text.matchAll(re)) {
    parts.push(text.slice(at, m.index), await fn(m));
    at = m.index! + m[0].length;
  }
  parts.push(text.slice(at));
  return parts.join('');
}

/** Înlocuiește, în slide-urile și modelele scrise de pptxgenjs, formele marcate și fundalurile. */
export async function applyArtToPackage(zip: JSZip, marks: ArtMark[], backgrounds: BackgroundMark[]): Promise<void> {
  if (marks.length === 0 && backgrounds.length === 0) return;
  const addMedia = mediaWriter(zip);
  const withMedia = async (partPath: string, xml: string, media: string[] | undefined): Promise<string> => {
    let out = xml;
    for (let i = 0; i < (media?.length ?? 0); i++) {
      const id = await addMedia(partPath, media![i]);
      out = id ? out.replace(`r:embed="PFMEDIA${i}"`, `r:embed="${id}"`) : '<a:noFill/>';
    }
    return out;
  };

  const parts = Object.keys(zip.files).filter((n) => /^ppt\/(slides\/slide|slideLayouts\/slideLayout|slideMasters\/slideMaster)\d+\.xml$/.test(n));
  for (const partPath of parts) {
    const source = await zip.file(partPath)!.async('string');
    let xml = source;

    for (const bg of backgrounds) {
      const here =
        bg.layoutName !== undefined
          ? xml.includes(`<p:cSld name="${bg.layoutName}">`) && partPath.includes('slideLayout')
          : partPath === `ppt/slides/slide${bg.slide}.xml`;
      if (!here) continue;
      const fill = await withMedia(partPath, bg.fill.xml, bg.fill.media);
      const node = `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`;
      xml = /<p:bg>[\s\S]*?<\/p:bg>/.test(xml) ? xml.replace(/<p:bg>[\s\S]*?<\/p:bg>/, () => node) : xml.replace(/<p:cSld\b[^>]*>/, (tag) => `${tag}${node}`);
    }

    xml = await replaceAsync(xml, /<p:(sp|pic)>[\s\S]*?<\/p:\1>/g, async (found) => {
      let shape = found[0];
      const tag = shape.match(/name="PFArt (\d+)"/);
      const mark = tag ? marks[Number(tag[1])] : undefined;
      if (!tag || !mark) return shape;
      const art = mark.art;
      shape = shape.replace(tag[0], () => `name="${escapeAttr(art?.name ?? (found[1] === 'pic' ? 'Imagine' : 'Formă'))}"`);
      if (mark.original) {
        const id = await addMedia(partPath, mark.original);
        if (id) shape = shape.replace(/(<a:blip\b[^>]*\br:embed=")[^"]*"/, (_m, head: string) => `${head}${id}"`);
      }
      if (mark.crop) {
        const { l, t, r, b } = mark.crop;
        const src = [l, t, r, b].map((v) => Math.round(v * 100000));
        shape = shape.replace(/<a:srcRect\b[^>]*\/>/g, '').replace('<a:stretch', `<a:srcRect l="${src[0]}" t="${src[1]}" r="${src[2]}" b="${src[3]}"/><a:stretch`);
      }
      if (!art) return shape;
      shape = shape.replace(/<p:nvPr\s*\/>|<p:nvPr><\/p:nvPr>/, `<p:nvPr>${artExt}</p:nvPr>`);
      const xfrm = shape.match(/<a:xfrm\b[\s\S]*?<\/a:xfrm>/)?.[0];
      if (!xfrm) return shape;
      const fill = found[1] === 'pic' ? '' : mark.fillXml ?? (await withMedia(partPath, art.xml.fill, art.media));
      const spPr = `<p:spPr>${withTurn(xfrm, mark)}${art.xml.geom}${fill}${mark.lineXml ?? art.xml.line}${art.xml.effect}</p:spPr>`;
      shape = shape.replace(/<p:spPr\b[^>]*?(?:\/>|>[\s\S]*?<\/p:spPr>)/, () => spPr);
      // Conectorii (și linia dreaptă cu vârfuri sau contur din fișier) rămân conectori.
      if ((art.connector || art.prst === 'straightConnector1') && found[1] === 'sp' && !/<a:t>/.test(shape)) {
        shape = shape
          .replace(/<p:txBody>[\s\S]*?<\/p:txBody>/, '')
          .replace(/<p:nvSpPr>([\s\S]*?)<p:cNvSpPr\b[^>]*?(?:\/>|>[\s\S]*?<\/p:cNvSpPr>)/, '<p:nvCxnSpPr>$1<p:cNvCxnSpPr/>')
          .replace('</p:nvSpPr>', '</p:nvCxnSpPr>')
          .replace(/^<p:sp>/, '<p:cxnSp>')
          .replace(/<\/p:sp>$/, '</p:cxnSp>');
      }
      return shape;
    });
    if (xml !== source) zip.file(partPath, xml);
  }
}

/** `c:spPr` dintr-un grafic: umplerea, conturul și umbra lui, plus XML-ul de scris la loc (culori concrete). */
export function readChartShape(spPr: string, ctx: ArtContext): SlideChartShape {
  const element = childOf(spPr, FILL_TAG);
  const fill = element ? readFillElement(element, ctx) : undefined;
  const ln = childOf(spPr, /^a:ln$/);
  const lineFill = ln ? childOf(ln, FILL_TAG) : undefined;
  const lineColor = lineFill && !lineFill.startsWith('<a:noFill') ? averageColor(readFillElement(lineFill, ctx)?.paint) : undefined;
  const width = Number(attr(ln?.match(/^<a:ln\b[^>]*>/)?.[0], 'w') ?? 9525);
  const effects = readEffects([''], [spPr], ctx);
  let xml = concreteColors(spPr, ctx.style);
  // Imaginea își schimbă relația la salvare.
  if (fill?.media) xml = xml.replace(element!.startsWith('<a:blipFill') ? /<a:blipFill\b[\s\S]*?<\/a:blipFill>/ : /(?!)/, () => fill.xml);
  return {
    ...(fill?.paint ? { paint: fill.paint } : {}),
    ...(element?.startsWith('<a:noFill') ? { noFill: true } : {}),
    ...(lineColor ? { line: { color: lineColor, width: Math.max(0.75, Math.round(width * ctx.scale * 100) / 100) } } : {}),
    ...(ln?.includes('<a:noFill') ? { noLine: true } : {}),
    ...(effects.shadow ? { shadow: effects.shadow } : {}),
    xml,
    ...(fill?.media ? { media: fill.media } : {}),
  };
}
