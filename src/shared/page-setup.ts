import type { DocPageSetup } from './doc-style';
import type { PageMargins, PageOrientation, PageSize } from './types';

export const PX_PER_CM = 96 / 2.54;
export const TWIP_PER_CM = 1440 / 2.54;

export const PAGE_MM = {
  A4: { w: 210, h: 297 },
  Letter: { w: 215.9, h: 279.4 },
} as const;

export const MARGINS_CM = {
  normal: { top: 2.54, right: 2.54, bottom: 2.54, left: 2.54 },
  narrow: { top: 1.27, right: 1.27, bottom: 1.27, left: 1.27 },
  wide: { top: 2.54, right: 5.08, bottom: 2.54, left: 5.08 },
} as const;

export const MARGIN_LABELS: Record<PageMargins, string> = {
  document: 'Din document',
  normal: 'Normale (2,54 cm)',
  narrow: 'Înguste (1,27 cm)',
  wide: 'Late (5,08 cm stânga/dreapta)',
};

/** Diferența (twips) sub care valoarea din fișier e socotită aceeași cu presetarea. */
const SAME_TW = 12;
const PX_PER_TWIP = 1 / 15;

export function getPageTwips(pageSize: PageSize = 'A4', page?: DocPageSetup): { width: number; height: number } {
  if (pageSize === 'document' && page) return { width: page.shortTw, height: page.longTw };
  const mm = PAGE_MM[pageSize === 'Letter' ? 'Letter' : 'A4'];
  const preset = {
    width: Math.round((mm.w / 10) * TWIP_PER_CM),
    height: Math.round((mm.h / 10) * TWIP_PER_CM),
  };
  // Valoarea exactă din fișier, când presetarea e tot ea (A4 scris 11900 × 16840).
  const near =
    page && Math.abs(page.shortTw - preset.width) <= SAME_TW && Math.abs(page.longTw - preset.height) <= SAME_TW;
  return near ? { width: page.shortTw, height: page.longTw } : preset;
}

export function getPagePx(
  pageSize: PageSize = 'A4',
  orientation: PageOrientation = 'portrait',
  page?: DocPageSetup,
): { width: number; height: number } {
  const tw = getPageTwips(pageSize, page);
  const baseW = Math.round(tw.width * PX_PER_TWIP);
  const baseH = Math.round(tw.height * PX_PER_TWIP);
  return orientation === 'landscape'
    ? { width: baseH, height: baseW }
    : { width: baseW, height: baseH };
}

type Sides = { top: number; right: number; bottom: number; left: number };

function presetTwips(margins: PageMargins): Sides {
  const m = MARGINS_CM[margins === 'document' ? 'normal' : margins];
  return {
    top: Math.round(m.top * TWIP_PER_CM),
    right: Math.round(m.right * TWIP_PER_CM),
    bottom: Math.round(m.bottom * TWIP_PER_CM),
    left: Math.round(m.left * TWIP_PER_CM),
  };
}

const nearSides = (a: Sides, b: Sides) =>
  (['top', 'right', 'bottom', 'left'] as const).every((k) => Math.abs(a[k] - b[k]) <= SAME_TW);

const pageSides = (p: DocPageSetup): Sides => ({ top: p.topTw, right: p.rightTw, bottom: p.bottomTw, left: p.leftTw });

/** Marginile scrise în fișier (fără `gutter`). */
export function getMarginsTwips(margins: PageMargins = 'normal', page?: DocPageSetup): Sides {
  if (margins === 'document' && page) return pageSides(page);
  const preset = presetTwips(margins);
  return page && nearSides(pageSides(page), preset) ? pageSides(page) : preset;
}

/** Marginile de pe ecran și de la tipărire: `gutter` lărgește stânga. */
export function getMarginsPx(margins: PageMargins = 'normal', page?: DocPageSetup): Sides {
  const tw = getMarginsTwips(margins, page);
  return {
    top: Math.round(tw.top * PX_PER_TWIP),
    right: Math.round(tw.right * PX_PER_TWIP),
    bottom: Math.round(tw.bottom * PX_PER_TWIP),
    left: Math.round((tw.left + (page?.gutterTw ?? 0)) * PX_PER_TWIP),
  };
}

/** Presetarea care e de fapt în fișier sau „Din document”. */
export function pageChoice(page: DocPageSetup): { pageSize: PageSize; margins: PageMargins } {
  const size = (['A4', 'Letter'] as const).find((s) => {
    const tw = getPageTwips(s);
    return Math.abs(page.shortTw - tw.width) <= SAME_TW && Math.abs(page.longTw - tw.height) <= SAME_TW;
  });
  const margins =
    page.gutterTw === 0
      ? (['normal', 'narrow', 'wide'] as const).find((m) => nearSides(pageSides(page), presetTwips(m)))
      : undefined;
  return { pageSize: size ?? 'document', margins: margins ?? 'document' };
}
