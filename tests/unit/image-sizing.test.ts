import { describe, expect, it } from 'vitest';
import { computeInitialImageWidthPx } from '../../src/renderer/modules/docs/image-sizing';

describe('Writer image initial sizing (V09.5)', () => {
  const colW = 602; // A4 portrait normal margins
  const usableH = 931;

  it('clamps wide landscape images to column width when height fits within 55% of page', () => {
    expect(computeInitialImageWidthPx(1200, 600, colW, usableH)).toBe(602);
  });

  it('scales tall vertical images proportionally so height does not exceed 55% of usable page', () => {
    // 624x1350 (vertical photo): 55% of 931 = 512.05px -> width = 512.05 * (624 / 1350) ~= 237px
    const w = computeInitialImageWidthPx(624, 1350, colW, usableH);
    expect(w).toBeGreaterThanOrEqual(235);
    expect(w).toBeLessThanOrEqual(239);
    const resultingH = w * (1350 / 624);
    expect(resultingH).toBeLessThanOrEqual(usableH * 0.55 + 2);
  });

  it('keeps small images at their natural width', () => {
    expect(computeInitialImageWidthPx(300, 200, colW, usableH)).toBe(300);
  });
});
