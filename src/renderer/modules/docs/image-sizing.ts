export function computeInitialImageWidthPx(
  naturalWidth: number,
  naturalHeight: number,
  columnWidthPx: number,
  usablePageHeightPx: number,
  maxHeightRatio = 0.55,
): number {
  const safeColW = Math.max(120, columnWidthPx);
  if (
    !Number.isFinite(naturalWidth) ||
    !Number.isFinite(naturalHeight) ||
    naturalWidth <= 0 ||
    naturalHeight <= 0
  ) {
    return Math.round(safeColW);
  }

  let width = Math.min(naturalWidth, safeColW);
  const resultingHeight = width * (naturalHeight / naturalWidth);
  const maxAllowedHeight = Math.max(120, usablePageHeightPx * maxHeightRatio);

  if (resultingHeight > maxAllowedHeight) {
    width = maxAllowedHeight * (naturalWidth / naturalHeight);
  }

  return Math.max(60, Math.min(safeColW, Math.round(width)));
}
