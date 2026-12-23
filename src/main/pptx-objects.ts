/**
 * Geometria liniilor și a conectorilor, decuparea și rotirea imaginilor. Funcții pure.
 */
import type { SlideImageBox, SlideShapeBox } from '../shared/types';
import type { Xfrm } from './pptx-tree';

/** Cum se trece din EMU în pixelii planșei. */
export interface EmuFrame {
  scale: number;
  offsetX: number;
  offsetY: number;
}

/** Cea mai mică latură a casetei unei linii, ca să poată fi prinsă cu mouse-ul. */
const LINE_BOX_MIN = 16;

const r3 = (v: number) => Math.round(v * 1000) / 1000;

/**
 * Caseta și capetele unei linii oblice, verticale sau întoarse; null pentru linia orizontală obișnuită,
 * de la stânga la dreapta, care rămâne cum o știa aplicația.
 */
export function lineGeometry(
  f: Xfrm,
  frame: EmuFrame,
): Pick<SlideShapeBox, 'x' | 'y' | 'w' | 'h' | 'lineEnds'> | null {
  const a = (f.rot * Math.PI) / 180;
  const hx = (f.flipH ? 1 : -1) * (f.cx / 2);
  const hy = (f.flipV ? 1 : -1) * (f.cy / 2);
  const dx = (hx * Math.cos(a) - hy * Math.sin(a)) * frame.scale;
  const dy = (hx * Math.sin(a) + hy * Math.cos(a)) * frame.scale;
  const midX = frame.offsetX + (f.x + f.cx / 2) * frame.scale;
  const midY = frame.offsetY + (f.y + f.cy / 2) * frame.scale;
  const [x1, y1, x2, y2] = [midX + dx, midY + dy, midX - dx, midY - dy];
  if (Math.abs(y2 - y1) < 1.5 && x2 > x1) return null;
  const w = Math.max(LINE_BOX_MIN, Math.abs(x2 - x1));
  const h = Math.max(LINE_BOX_MIN, Math.abs(y2 - y1));
  const x = midX - w / 2;
  const y = midY - h / 2;
  return {
    x: Math.round(x),
    y: Math.round(y),
    w: Math.round(w),
    h: Math.round(h),
    lineEnds: [r3((x1 - x) / w), r3((y1 - y) / h), r3((x2 - x) / w), r3((y2 - y) / h)],
  };
}

/** Geometriile pe care le putem desena: dreptunghi (și rude apropiate), dreptunghi rotunjit, elipsă. */
export function drawableGeometry(prst: string | undefined): 'rect' | 'roundRect' | 'ellipse' | undefined {
  if (prst === 'ellipse' || prst === 'flowChartConnector') return 'ellipse';
  if (!prst) return undefined;
  if (/^(roundRect|round\w+Rect|flowChartAlternateProcess|wedgeRoundRectCallout)$/.test(prst)) return 'roundRect';
  if (/^(rect|flowChartProcess|snip\w*Rect|wedgeRectCallout|frame|plaque|bevel|foldedCorner)$/.test(prst)) return 'rect';
  return undefined;
}

/** Are elementul (`a:headEnd` / `a:tailEnd`) un vârf? */
export function hasLineEnd(xml: string, end: 'headEnd' | 'tailEnd'): boolean {
  const type = xml.match(new RegExp(`<a:${end}\\b[^>]*\\btype="([^"]*)"`))?.[1];
  return Boolean(type) && type !== 'none';
}

/** `srcRect` din umplerea unei imagini; lipsă sau zero = fără decupare. */
export function readCrop(picXml: string): Pick<SlideImageBox, 'crop'> {
  const tag = picXml.match(/<a:srcRect\b([^>]*?)\/?>/)?.[1];
  if (tag === undefined) return {};
  const side = (name: string) => Number(tag.match(new RegExp(`(?:^|\\s)${name}="(-?\\d+)"`))?.[1] ?? 0) / 100000;
  const crop = { l: side('l'), t: side('t'), r: side('r'), b: side('b') };
  // Sub 0,1% e rotunjire, nu decupare.
  if (Object.values(crop).every((v) => Math.abs(v) < 0.001)) return {};
  if (crop.l + crop.r >= 1 || crop.t + crop.b >= 1) return {};
  return { crop };
}

/** Numele pus imaginilor decupate, ca `srcRect` să poată fi scris după pptxgenjs. */
export function cropMarkName(crop: NonNullable<SlideImageBox['crop']>): string {
  return `PFCrop ${[crop.l, crop.t, crop.r, crop.b].map((v) => Math.round(v * 100000)).join(' ')}`;
}

export function applyCropMarks(xml: string): string {
  return xml.replace(/<p:pic>[\s\S]*?<\/p:pic>/g, (pic) => {
    const mark = pic.match(/name="PFCrop (-?\d+) (-?\d+) (-?\d+) (-?\d+)"/);
    if (!mark) return pic;
    const [, l, t, r, b] = mark;
    return pic
      .replace(mark[0], 'name="Imagine"')
      .replace(/<a:srcRect\b[^>]*\/>/g, '')
      .replace('<a:stretch', `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/><a:stretch`);
  });
}

/** pptxgenjs numerotează tabelele separat de restul: id-urile dintr-un slide trebuie să fie diferite. */
export function renumberShapeIds(xml: string): string {
  let next = 1;
  return xml.replace(/(<p:cNvPr\b[^>]*?\sid=")\d+(")/g, (_m, before: string, after: string) => `${before}${next++}${after}`);
}
