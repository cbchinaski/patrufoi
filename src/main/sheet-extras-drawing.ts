/** Imaginile și formele simple dintr-un `xl/drawings/drawingN.xml`. */
import type {
  DrawingAnchor,
  DrawingMarker,
  DrawingPart,
  DrawingShape,
  SheetDrawing,
  ShapeTextRun,
} from '../shared/sheet-extras';
import { els, type XEl } from './xml-tree';
import { attr, child, children, drawingColor, local, path, truthy, type SheetPalette } from './sheet-extras-color';

const EMU_PER_PX = 9525;
const px = (emu: string | number | undefined) => Number(emu ?? 0) / EMU_PER_PX;

export interface SheetMetrics {
  /** Px în Excel; zero la ce e ascuns, dacă nu se cere mărimea de afișat (`full`). */
  colWidth: (col: number, full?: boolean) => number;
  rowHeight: (row: number, full?: boolean) => number;
}

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

const textOf = (n: XEl | undefined): string => (n ? n.kids.map((k) => (typeof k === 'string' ? k : textOf(k))).join('') : '');

function marker(n: XEl | undefined): DrawingMarker {
  const num = (name: string) => Number(textOf(child(n, name)) || 0);
  return { col: num('col'), row: num('row'), colOff: num('colOff') / EMU_PER_PX, rowOff: num('rowOff') / EMU_PER_PX };
}

function span(size: (i: number) => number, from: number, fromOff: number, to: number, toOff: number): number {
  let total = Math.min(toOff, size(to)) - Math.min(fromOff, size(from));
  for (let i = from; i < to && i - from < 20000; i++) total += size(i);
  return Math.max(0, total);
}

function readAnchor(n: XEl, metrics: SheetMetrics): DrawingAnchor | null {
  const kind = local(n.name);
  const ext = child(n, 'ext');
  if (kind === 'absoluteAnchor') {
    const pos = child(n, 'pos');
    return { editAs: 'absolute', x: px(attr(pos, 'x')), y: px(attr(pos, 'y')), width: px(attr(ext, 'cx')), height: px(attr(ext, 'cy')) };
  }
  const from = marker(child(n, 'from'));
  if (kind === 'oneCellAnchor') {
    return { editAs: 'oneCell', from, width: px(attr(ext, 'cx')), height: px(attr(ext, 'cy')) };
  }
  if (kind !== 'twoCellAnchor') return null;
  const to = marker(child(n, 'to'));
  const editAs = (attr(n, 'editAs') as DrawingAnchor['editAs']) ?? 'twoCell';
  const size = (full?: boolean) => ({
    width: span((c) => metrics.colWidth(c, full), from.col, from.colOff, to.col, to.colOff),
    height: span((r) => metrics.rowHeight(r, full), from.row, from.rowOff, to.row, to.rowOff),
  });
  const seen = size();
  const full = size(true);
  return {
    editAs,
    from,
    to,
    ...seen,
    ...(full.width !== seen.width || full.height !== seen.height ? { full } : {}),
  };
}

function xfrmOf(node: XEl): { box: Box; chBox: Box; rotation: number; flipH: boolean; flipV: boolean } | null {
  const xfrm = path(node, 'spPr', 'xfrm') ?? path(node, 'grpSpPr', 'xfrm');
  if (!xfrm) return null;
  const read = (off: string, ext: string): Box => ({
    x: Number(attr(child(xfrm, off), 'x') ?? 0),
    y: Number(attr(child(xfrm, off), 'y') ?? 0),
    w: Number(attr(child(xfrm, ext), 'cx') ?? 0),
    h: Number(attr(child(xfrm, ext), 'cy') ?? 0),
  });
  return {
    box: read('off', 'ext'),
    chBox: read('chOff', 'chExt'),
    rotation: Number(attr(xfrm, 'rot') ?? 0) / 60000,
    flipH: truthy(attr(xfrm, 'flipH'), false),
    flipV: truthy(attr(xfrm, 'flipV'), false),
  };
}

const ALIGN: Record<string, DrawingShape['paragraphs'][number]['align']> = { l: 'left', ctr: 'center', r: 'right', just: 'justify' };

function readShape(sp: XEl, palette: SheetPalette): DrawingShape | null {
  const spPr = child(sp, 'spPr');
  const preset = attr(child(spPr, 'prstGeom'), 'prst');
  const textBox = truthy(attr(path(sp, 'nvSpPr', 'cNvSpPr'), 'txBox'), false);
  if (preset !== 'rect' && preset !== 'ellipse' && preset !== 'roundRect' && !(textBox && !preset)) return null;

  const style = child(sp, 'style');
  const styleColor = (ref: string) => {
    const node = child(style, ref);
    if (!node || attr(node, 'idx') === '0') return undefined;
    return drawingColor(els(node)[0], palette);
  };
  const solid = (n: XEl | undefined, placeholder?: string) =>
    drawingColor(els(child(n, 'solidFill'))[0], palette, placeholder);

  const fillRef = styleColor('fillRef');
  const gradient = child(path(spPr, 'gradFill', 'gsLst'), 'gs');
  const fill = child(spPr, 'noFill')
    ? undefined
    : (solid(spPr, fillRef) ?? (gradient ? drawingColor(els(gradient)[0], palette, fillRef) : fillRef));
  const ln = child(spPr, 'ln');
  const lineRef = styleColor('lnRef');
  const line = child(ln, 'noFill') ? undefined : (solid(ln, lineRef) ?? lineRef);
  const txBody = child(sp, 'txBody');
  const bodyPr = child(txBody, 'bodyPr');
  const vertical = attr(bodyPr, 'anchor');

  const paragraphs = children(txBody, 'p').map((p) => ({
    align: ALIGN[attr(child(p, 'pPr'), 'algn') ?? 'l'] ?? 'left',
    runs: els(p)
      .filter((r) => ['r', 'fld', 'br'].includes(local(r.name)))
      .map((r): ShapeTextRun => {
        if (local(r.name) === 'br') return { text: '\n' };
        const rPr = child(r, 'rPr');
        const size = Number(attr(rPr, 'sz') ?? 0) / 100;
        const run: ShapeTextRun = { text: decode(textOf(child(r, 't'))) };
        if (truthy(attr(rPr, 'b'), false)) run.bold = true;
        if (truthy(attr(rPr, 'i'), false)) run.italic = true;
        if ((attr(rPr, 'u') ?? 'none') !== 'none') run.underline = true;
        const color = solid(rPr);
        if (color) run.color = color;
        if (size) run.size = size;
        const font = attr(child(rPr, 'latin'), 'typeface');
        if (font && !font.startsWith('+')) run.font = font;
        return run;
      }),
  }));

  return {
    geometry: preset === 'ellipse' || preset === 'roundRect' ? preset : 'rect',
    ...(fill ? { fill } : {}),
    ...(line ? { line, lineWidth: Math.max(1, px(attr(ln, 'w') ?? 9525)) } : {}),
    ...(line && attr(child(ln, 'prstDash'), 'val') && attr(child(ln, 'prstDash'), 'val') !== 'solid' ? { dashed: true } : {}),
    textColor: styleColor('fontRef'),
    inset: [
      px(attr(bodyPr, 'lIns') ?? 91440),
      px(attr(bodyPr, 'tIns') ?? 45720),
      px(attr(bodyPr, 'rIns') ?? 91440),
      px(attr(bodyPr, 'bIns') ?? 45720),
    ],
    ...(attr(bodyPr, 'wrap') === 'none' ? { noWrap: true } : {}),
    anchor: vertical === 'ctr' ? 'center' : vertical === 'b' ? 'bottom' : 'top',
    paragraphs,
  };
}

const decode = (s: string) =>
  s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e: string) =>
    e[0] === '#'
      ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1)))
      : { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e]!,
  );

/**
 * `imageFor` dă cheia media pentru un `r:embed` (sau `undefined` dacă legătura lipsește).
 * Graficele (`graphicFrame`) le desenează deja Tabelul.
 */
export function readDrawing(
  root: XEl,
  metrics: SheetMetrics,
  palette: SheetPalette,
  imageFor: (rId: string) => string | undefined,
): SheetDrawing[] {
  const out: SheetDrawing[] = [];
  const wsDr = els(root).find((e) => local(e.name) === 'wsDr');
  // `mc:AlternateContent` în jurul unei ancore: se ia varianta de rezervă, dacă are ceva.
  const anchors = els(wsDr).flatMap((n) => {
    if (local(n.name) !== 'AlternateContent') return [n];
    const fallback = els(child(n, 'Fallback'));
    return fallback.length ? fallback : els(child(n, 'Choice'));
  });

  anchors.forEach((node, index) => {
    const anchor = readAnchor(node, metrics);
    if (!anchor) return;
    const parts: DrawingPart[] = [];

    const visit = (el: XEl, box: Box, inGroup: boolean): void => {
      const kind = local(el.name);
      if (kind === 'AlternateContent') {
        const choice = els(child(el, 'Choice'));
        const usable = choice.some((c) => local(c.name) === 'pic') ? choice : els(child(el, 'Fallback'));
        for (const inner of usable) visit(inner, box, inGroup);
        return;
      }
      if (kind !== 'pic' && kind !== 'sp' && kind !== 'grpSp' && kind !== 'cxnSp') return;
      const nv = child(el, `nv${kind === 'pic' ? 'Pic' : kind === 'sp' ? 'Sp' : kind === 'grpSp' ? 'GrpSp' : 'CxnSp'}Pr`);
      if (truthy(attr(child(nv, 'cNvPr'), 'hidden'), false)) return;
      const xfrm = xfrmOf(el);
      // La primul nivel, locul e dat de ancoră; în grup, de coordonatele copilului.
      const own = box;
      if (kind === 'grpSp') {
        if (!xfrm) return;
        const ch = xfrm.chBox;
        for (const inner of els(el)) {
          const t = xfrmOf(inner);
          const childBox =
            t && ch.w && ch.h
              ? {
                  x: own.x + ((t.box.x - ch.x) / ch.w) * own.w,
                  y: own.y + ((t.box.y - ch.y) / ch.h) * own.h,
                  w: (t.box.w / ch.w) * own.w,
                  h: (t.box.h / ch.h) * own.h,
                }
              : own;
          visit(inner, childBox, true);
        }
        return;
      }
      const rotation = ((xfrm?.rotation ?? 0) % 360 + 360) % 360;
      // Rotită aproape pe verticală, imaginea are lățimea și înălțimea inversate față de locul ocupat.
      const turned = (rotation >= 45 && rotation < 135) || (rotation >= 225 && rotation < 315);
      let { x, y, w, h } = own;
      if (turned && !inGroup && anchor.width && anchor.height) {
        const wPx = w * anchor.width;
        const hPx = h * anchor.height;
        x += (wPx - hPx) / 2 / anchor.width;
        y += (hPx - wPx) / 2 / anchor.height;
        w = hPx / anchor.width;
        h = wPx / anchor.height;
      }
      const base = { x, y, w, h, rotation, flipH: xfrm?.flipH ?? false, flipV: xfrm?.flipV ?? false };

      if (kind === 'pic') {
        const fill = child(el, 'blipFill');
        const blip = child(fill, 'blip');
        const rId = blip && (attr(blip, 'r:embed') ?? attr(blip, 'embed') ?? attr(blip, 'r:link'));
        const image = rId ? imageFor(rId) : undefined;
        if (!image) return;
        const src = child(fill, 'srcRect');
        const side = (name: string) => Number(attr(src, name) ?? 0) / 100000;
        const crop = { left: side('l'), top: side('t'), right: side('r'), bottom: side('b') };
        parts.push({ ...base, image, ...(Object.values(crop).some(Boolean) ? { crop } : {}) });
        return;
      }
      if (kind === 'sp') {
        const shape = readShape(el, palette);
        if (shape && (shape.fill || shape.line || shape.paragraphs.some((p) => p.runs.some((r) => r.text.trim())))) {
          parts.push({ ...base, shape });
        }
      }
    };

    for (const el of els(node)) visit(el, { x: 0, y: 0, w: 1, h: 1 }, false);
    if (parts.length) out.push({ id: `d${index}`, anchor, parts });
  });
  return out;
}
