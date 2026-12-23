import type {
  SlideBox,
  SlideDeck,
  SlideImageBox,
  SlideItem,
  SlideLayoutKind,
  SlideTextBox,
  SlideThemeId,
} from '@shared/types';

export const SLIDE_WIDTH = 1280;
export const SLIDE_HEIGHT = 720;

export interface SlideThemeSpec {
  id: SlideThemeId;
  name: string;
  bg: string;
  surface: string;
  titleColor: string;
  textColor: string;
  accentColor: string;
  fontFamily: string;
}

export const SLIDE_THEMES: Record<SlideThemeId, SlideThemeSpec> = {
  'classic-blue': {
    id: 'classic-blue',
    name: 'Albastru clasic',
    bg: '#f8fafc',
    surface: '#ffffff',
    titleColor: '#1e3a8a',
    textColor: '#1e293b',
    accentColor: '#2563eb',
    fontFamily: "'Calibri', 'Segoe UI', Arial, sans-serif",
  },
  'forest-green': {
    id: 'forest-green',
    name: 'Verde natură',
    bg: '#f0fdf4',
    surface: '#ffffff',
    titleColor: '#14532d',
    textColor: '#1e293b',
    accentColor: '#16a34a',
    fontFamily: "'Calibri', 'Segoe UI', Arial, sans-serif",
  },
  'warm-amber': {
    id: 'warm-amber',
    name: 'Chihlimbar cald',
    bg: '#fffbeb',
    surface: '#ffffff',
    titleColor: '#78350f',
    textColor: '#292524',
    accentColor: '#d97706',
    fontFamily: "'Georgia', 'Times New Roman', serif",
  },
  'slate-dark': {
    id: 'slate-dark',
    name: 'Noapte ardezie',
    bg: '#0f172a',
    surface: '#1e293b',
    titleColor: '#f8fafc',
    textColor: '#e2e8f0',
    accentColor: '#38bdf8',
    fontFamily: "'Segoe UI', Arial, sans-serif",
  },
  'clean-white': {
    id: 'clean-white',
    name: 'Alb minimalist',
    bg: '#ffffff',
    surface: '#f8fafc',
    titleColor: '#0f172a',
    textColor: '#334155',
    accentColor: '#0284c7',
    fontFamily: "'Segoe UI', Arial, sans-serif",
  },
  burgundy: {
    id: 'burgundy',
    name: 'Vișiniu academic',
    bg: '#fff1f2',
    surface: '#ffffff',
    titleColor: '#881337',
    textColor: '#1f2937',
    accentColor: '#be123c',
    fontFamily: "'Georgia', 'Times New Roman', serif",
  },
};

let seq = 1;
export function nextSlideId(prefix: string): string {
  seq += 1;
  return `${prefix}-${Date.now().toString(36)}-${seq}`;
}

export function createTextBox(
  opts: Partial<Omit<SlideTextBox, 'kind'>> & { html?: string } = {},
): SlideTextBox {
  return {
    id: opts.id ?? nextSlideId('tb'),
    kind: 'text',
    x: opts.x ?? 120,
    y: opts.y ?? 180,
    w: opts.w ?? 640,
    h: opts.h ?? 180,
    role: opts.role ?? 'body',
    html: opts.html ?? '<p></p>',
    ...(opts.placeholder !== undefined
      ? { placeholder: opts.placeholder }
      : opts.html === undefined
        ? { placeholder: 'Scrie aici…' }
        : {}),
  };
}

export function createImageBox(
  src: string,
  opts: Partial<Omit<SlideImageBox, 'kind' | 'src'>> = {},
): SlideImageBox {
  return {
    id: opts.id ?? nextSlideId('img'),
    kind: 'image',
    x: opts.x ?? 340,
    y: opts.y ?? 160,
    w: opts.w ?? 600,
    h: opts.h ?? 400,
    src,
    alt: opts.alt ?? '',
  };
}

export function createShapeBox(
  shape: 'rect' | 'circle' | 'arrow' | 'line',
  strokeColor = '#0b57d0',
  pos?: { x: number; y: number },
): {
  id: string;
  kind: 'shape';
  shape: 'rect' | 'circle' | 'arrow' | 'line';
  x: number;
  y: number;
  w: number;
  h: number;
  strokeColor: string;
  fillColor: string;
  strokeWidth: number;
  text?: string;
} {
  return {
    id: nextSlideId('shp'),
    kind: 'shape',
    shape,
    x: pos?.x ?? 256,
    y: pos?.y ?? 144,
    w: shape === 'line' || shape === 'arrow' ? 320 : 240,
    h: shape === 'line' || shape === 'arrow' ? 60 : 180,
    strokeColor,
    fillColor: shape === 'rect' || shape === 'circle' ? `${strokeColor}1a` : 'none',
    strokeWidth: 3,
  };
}

export function fitImageBoxDimensions(
  naturalWidth: number,
  naturalHeight: number,
  bounds: { x: number; y: number; w: number; h: number },
): { x: number; y: number; w: number; h: number } {
  const safeNatW = naturalWidth > 0 ? naturalWidth : bounds.w;
  const safeNatH = naturalHeight > 0 ? naturalHeight : bounds.h;
  const scale = Math.min(bounds.w / safeNatW, bounds.h / safeNatH, 1);
  const w = Math.max(80, Math.round(safeNatW * scale));
  const h = Math.max(60, Math.round(safeNatH * scale));
  const x = Math.round(bounds.x + (bounds.w - w) / 2);
  const y = Math.round(bounds.y + (bounds.h - h) / 2);
  return { x, y, w, h };
}

export function findFreeShapePosition(
  existingBoxes: SlideBox[],
  w: number,
  h: number,
  slideHeight = SLIDE_HEIGHT,
): { x: number; y: number } {
  const candidates = [
    { x: Math.round((SLIDE_WIDTH - w) / 2), y: Math.round((slideHeight - h) / 2) },
    { x: Math.round(SLIDE_WIDTH * 0.68 - w / 2), y: Math.round(slideHeight * 0.55 - h / 2) },
    { x: Math.round(SLIDE_WIDTH * 0.2), y: Math.round(slideHeight * 0.65 - h / 2) },
    { x: Math.round(SLIDE_WIDTH * 0.2), y: Math.round(slideHeight * 0.2) },
  ];
  const overlaps = (ax: number, ay: number, b: SlideBox) =>
    ax < b.x + b.w && ax + w > b.x && ay < b.y + b.h && ay + h > b.y;

  for (const cand of candidates) {
    const cx = Math.max(0, Math.min(SLIDE_WIDTH - w, cand.x));
    const cy = Math.max(0, Math.min(slideHeight - h, cand.y));
    if (!existingBoxes.some((b) => overlaps(cx, cy, b))) {
      return { x: cx, y: cy };
    }
  }
  return {
    x: Math.max(0, Math.min(SLIDE_WIDTH - w, Math.round(SLIDE_WIDTH * 0.2))),
    y: Math.max(0, Math.min(slideHeight - h, Math.round(slideHeight * 0.2))),
  };
}

export function createSlideFromLayout(layout: SlideLayoutKind, slideHeight = SLIDE_HEIGHT): SlideItem {
  const id = nextSlideId('slide');
  let boxes: SlideBox[];
  switch (layout) {
    case 'title':
      boxes = [
        createTextBox({
          x: 110,
          y: 210,
          w: 1060,
          h: 130,
          role: 'title',
          html: '<h1 style="text-align: center"></h1>',
          placeholder: 'Titlul prezentării',
        }),
        createTextBox({
          x: 190,
          y: 360,
          w: 900,
          h: 110,
          role: 'subtitle',
          html: '<p style="text-align: center"></p>',
          placeholder: 'Nume elev · Clasa · Școala',
        }),
      ];
      break;
    case 'title-image':
      boxes = [
        createTextBox({
          x: 80,
          y: 54,
          w: 1120,
          h: 96,
          role: 'title',
          html: '<h2></h2>',
          placeholder: 'Titlu slide',
        }),
        createTextBox({
          x: 80,
          y: 175,
          w: 520,
          h: 450,
          role: 'body',
          html: '<ul><li><p></p></li></ul>',
          placeholder: 'Idee principală 1',
        }),
        createImageBox('', {
          x: 640,
          y: 175,
          w: 560,
          h: 450,
          alt: 'Adaugă imagine',
        }),
      ];
      break;
    case 'two-columns':
      boxes = [
        createTextBox({
          x: 80,
          y: 54,
          w: 1120,
          h: 96,
          role: 'title',
          html: '<h2></h2>',
          placeholder: 'Comparație / Două coloane',
        }),
        createTextBox({
          x: 80,
          y: 175,
          w: 530,
          h: 455,
          role: 'body',
          html: '<ul><li><p></p></li></ul>',
          placeholder: 'Coloana 1',
        }),
        createTextBox({
          x: 670,
          y: 175,
          w: 530,
          h: 455,
          role: 'body',
          html: '<ul><li><p></p></li></ul>',
          placeholder: 'Coloana 2',
        }),
      ];
      break;
    case 'image-only':
      boxes = [];
      break;
    case 'title-body':
    default:
      boxes = [
        createTextBox({
          x: 80,
          y: 54,
          w: 1120,
          h: 96,
          role: 'title',
          html: '<h2></h2>',
          placeholder: 'Titlu slide',
        }),
        createTextBox({
          x: 80,
          y: 175,
          w: 1120,
          h: 460,
          role: 'body',
          html: '<ul><li><p></p></li></ul>',
          placeholder: 'Primul punct',
        }),
      ];
      break;
  }
  // Aranjamentele sunt desenate pentru 720 px: pe alt raport se întind pe înălțime.
  if (slideHeight !== SLIDE_HEIGHT) {
    const k = slideHeight / SLIDE_HEIGHT;
    boxes = boxes.map((b) => ({ ...b, y: Math.round(b.y * k), h: Math.round(b.h * k) }));
  }
  return { id, layout, boxes };
}

export const SLIDE_LAYOUT_LABELS: Record<SlideLayoutKind, string> = {
  title: 'Titlu',
  'title-body': 'Titlu + text',
  'title-image': 'Titlu + imagine',
  'two-columns': 'Două coloane',
  'image-only': 'Doar imagine',
};

export function duplicateSlideItem(slide: SlideItem): SlideItem {
  return {
    id: nextSlideId('slide'),
    layout: slide.layout,
    ...(slide.transition ? { transition: slide.transition } : {}),
    ...(slide.transitionDuration !== undefined ? { transitionDuration: slide.transitionDuration } : {}),
    ...(slide.backgroundColor ? { backgroundColor: slide.backgroundColor } : {}),
    ...(slide.backgroundImage ? { backgroundImage: slide.backgroundImage } : {}),
    ...(slide.notes ? { notes: slide.notes } : {}),
    ...(slide.backdrop && slide.backdrop.length > 0
      ? {
          backdrop: slide.backdrop.map((b) => ({
            ...b,
            id: nextSlideId(b.kind === 'image' ? 'bimg' : b.kind === 'shape' ? 'bshp' : 'btb'),
          })),
        }
      : {}),
    boxes: slide.boxes.map((b) => ({
      ...b,
      id: nextSlideId(b.kind === 'image' ? 'img' : b.kind === 'shape' ? 'shp' : 'tb'),
    })),
  };
}

export interface SlideBackdropTemplate {
  backdrop?: SlideBox[];
  backgroundColor?: string;
  backgroundImage?: string;
}

function backdropSignature(slide: SlideItem): string | null {
  const hasBackdrop = Boolean(slide.backdrop && slide.backdrop.length > 0);
  if (!hasBackdrop && !slide.backgroundColor && !slide.backgroundImage) return null;
  return JSON.stringify({
    bg: slide.backgroundColor ?? null,
    bgImg: slide.backgroundImage ?? null,
    backdrop: (slide.backdrop ?? []).map(({ id: _id, ...rest }) => rest),
  });
}

/**
 * Alege fundalul cel mai frecvent din prezentare pentru un slide nou.
 * La egalitate, păstrează fundalul slide-ului activ. Fără fundaluri → null.
 */
export function pickBackdropForNewSlide(
  deck: SlideDeck,
  activeIndex: number,
): SlideBackdropTemplate | null {
  const counts = new Map<string, { count: number; slide: SlideItem }>();
  for (const sl of deck.slides) {
    const key = backdropSignature(sl);
    if (!key) continue;
    const prev = counts.get(key);
    if (prev) prev.count += 1;
    else counts.set(key, { count: 1, slide: sl });
  }
  if (counts.size === 0) return null;

  let maxCount = 0;
  for (const entry of counts.values()) {
    if (entry.count > maxCount) maxCount = entry.count;
  }

  const activeSlide = deck.slides[activeIndex];
  const activeKey = activeSlide ? backdropSignature(activeSlide) : null;
  let winner: SlideItem | undefined;
  if (activeKey && counts.get(activeKey)?.count === maxCount) {
    winner = activeSlide;
  } else {
    for (const entry of counts.values()) {
      if (entry.count === maxCount) {
        winner = entry.slide;
        break;
      }
    }
  }
  if (!winner) return null;

  return {
    ...(winner.backgroundColor ? { backgroundColor: winner.backgroundColor } : {}),
    ...(winner.backgroundImage ? { backgroundImage: winner.backgroundImage } : {}),
    ...(winner.backdrop && winner.backdrop.length > 0
      ? {
          backdrop: winner.backdrop.map((b) => ({
            ...b,
            id: nextSlideId(b.kind === 'image' ? 'bimg' : b.kind === 'shape' ? 'bshp' : 'btb'),
          })),
        }
      : {}),
  };
}

export function createDefaultDeck(): SlideDeck {
  return {
    title: 'Prezentare fără titlu.pptx',
    themeId: 'classic-blue',
    slides: [createSlideFromLayout('title')],
  };
}
