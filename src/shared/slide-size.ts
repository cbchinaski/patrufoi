/** Lățimea unui slide în px PatruFoi; înălțimea urmează raportul (16:9 = 720, 4:3 = 960). */
export const SLIDE_WIDTH_PX = 1280;
export const SLIDE_HEIGHT_PX = 720;

/** Limitele PowerPoint pentru o latură: 1 in – 56 in. */
export const SLIDE_EMU_MIN = 914_400;
export const SLIDE_EMU_MAX = 51_206_400;

export function slideHeightPx(cx: number, cy: number): number {
  const h = Math.round((SLIDE_WIDTH_PX * cy) / cx);
  // 16:9 rotunjit altfel în EMU (ex. 12188825 × 6858000) rămâne 1280 × 720.
  return Math.abs(h - SLIDE_HEIGHT_PX) <= 1 ? SLIDE_HEIGHT_PX : h;
}
