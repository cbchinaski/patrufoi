import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { SlideDeck, SlideShapeBox, SlideTextBox } from '../../src/shared/types';
import { exportSlidesToPptx, importPptxToDeck } from '../../src/main/pptx-io';
import { createShapeBox } from '../../src/renderer/modules/slides/slides-model';

const TOLERANCE_PX = 1;

const SOURCE_DECK: SlideDeck = {
  title: 'Proba.pptx',
  themeId: 'classic-blue',
  slides: [
    {
      id: 'slide-1',
      layout: 'title-body',
      boxes: [
        {
          id: 't1',
          kind: 'text',
          x: 100,
          y: 120,
          w: 800,
          h: 200,
          html: '<p><span style="font-size: 40px">Mare</span> normal</p>',
          role: 'body',
        },
        {
          id: 's1',
          kind: 'shape',
          x: 100,
          y: 400,
          w: 300,
          h: 160,
          shape: 'rect',
          strokeColor: '#0b57d0',
          fillColor: '#0b57d01a',
          strokeWidth: 3,
          text: 'Text în formă',
        },
        {
          id: 's2',
          kind: 'shape',
          x: 600,
          y: 200,
          w: 300,
          h: 40,
          shape: 'line',
          strokeColor: '#d93025',
          fillColor: 'none',
          strokeWidth: 3,
        },
        {
          id: 's3',
          kind: 'shape',
          x: 600,
          y: 450,
          w: 320,
          h: 60,
          shape: 'arrow',
          strokeColor: '#188038',
          fillColor: 'none',
          strokeWidth: 3,
        },
      ],
    },
  ],
};

let tempDir = '';
let importedBoxes: (SlideTextBox | SlideShapeBox)[] = [];

const findTextWithMare = (): SlideTextBox | undefined =>
  importedBoxes.find(
    (box): box is SlideTextBox => box.kind === 'text' && box.html.includes('Mare'),
  );

const findShape = (shape: SlideShapeBox['shape']): SlideShapeBox | undefined =>
  importedBoxes.find(
    (box): box is SlideShapeBox => box.kind === 'shape' && box.shape === shape,
  );

const expectWithinOnePixel = (actual: number, expected: number, label: string): void => {
  expect(Math.abs(actual - expected), `${label} (actual ${actual}, expected ${expected})`).toBeLessThanOrEqual(
    TOLERANCE_PX,
  );
};

describe('pptx-io: round-trip of fonts, lines, transparency and text in shapes (Q8)', () => {
  beforeAll(async () => {
    tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-'));
    const filePath = path.join(tempDir, 'proba.pptx');
    await exportSlidesToPptx(filePath, SOURCE_DECK);
    const imported = await importPptxToDeck(filePath);
    importedBoxes = imported.deck.slides[0]?.boxes ?? [];
  });

  afterAll(async () => {
    if (tempDir !== '') {
      await fs.rm(tempDir, { recursive: true, force: true });
    }
  });

  it('P1: keeps the text box after reopening', () => {
    expect(findTextWithMare()).toBeDefined();
  });

  it('P2: keeps the explicit font size of the span', () => {
    const textBox = findTextWithMare();
    expect(textBox).toBeDefined();
    expect(textBox?.html).toContain('font-size: 40px');
  });

  it('P3: keeps the plain text without inventing its own font size', () => {
    const textBox = findTextWithMare();
    expect(textBox).toBeDefined();
    expect(textBox?.html).toContain('normal');
    expect(textBox?.html).not.toContain('font-size: 24px');
  });

  it('P4: keeps the rectangle together with its text', () => {
    const rect = findShape('rect');
    expect(rect).toBeDefined();
    expect(rect?.text).toBe('Text în formă');
  });

  it('P5: keeps the fill transparency of the rectangle', () => {
    const rect = findShape('rect');
    expect(rect).toBeDefined();
    const fillColor = rect?.fillColor ?? '';
    expect(fillColor).toHaveLength(9);
    expect(fillColor.startsWith('#0b57d0')).toBe(true);
    const alpha = parseInt(fillColor.slice(7), 16);
    expect(alpha).toBeGreaterThanOrEqual(24);
    expect(alpha).toBeLessThanOrEqual(28);
  });

  it('P6: keeps the rectangle geometry', () => {
    const rect = findShape('rect');
    expect(rect).toBeDefined();
    expectWithinOnePixel(rect?.x ?? Number.NaN, 100, 'rect.x');
    expectWithinOnePixel(rect?.y ?? Number.NaN, 400, 'rect.y');
    expectWithinOnePixel(rect?.w ?? Number.NaN, 300, 'rect.w');
    expectWithinOnePixel(rect?.h ?? Number.NaN, 160, 'rect.h');
  });

  it('P7: keeps the line after reopening', () => {
    expect(findShape('line')).toBeDefined();
  });

  it('P8: keeps the flat line geometry with its 40px height', () => {
    const line = findShape('line');
    expect(line).toBeDefined();
    expectWithinOnePixel(line?.x ?? Number.NaN, 600, 'line.x');
    expectWithinOnePixel(line?.y ?? Number.NaN, 200, 'line.y');
    expectWithinOnePixel(line?.w ?? Number.NaN, 300, 'line.w');
    expectWithinOnePixel(line?.h ?? Number.NaN, 40, 'line.h');
  });

  it('P9: keeps the arrow as an arrow', () => {
    expect(findShape('arrow')).toBeDefined();
  });

  it('P10: keeps the arrow vertical center and horizontal span', () => {
    const arrow = findShape('arrow');
    expect(arrow).toBeDefined();
    const centerY = (arrow?.y ?? Number.NaN) + (arrow?.h ?? Number.NaN) / 2;
    expectWithinOnePixel(centerY, 450 + 60 / 2, 'arrow.centerY');
    expectWithinOnePixel(arrow?.x ?? Number.NaN, 600, 'arrow.x');
    expectWithinOnePixel(arrow?.w ?? Number.NaN, 320, 'arrow.w');
  });

  it('P11: keeps the stroke colors of the line and the arrow', () => {
    const line = findShape('line');
    const arrow = findShape('arrow');
    expect(line).toBeDefined();
    expect(arrow).toBeDefined();
    expect((line?.strokeColor ?? '').toLowerCase()).toBe('#d93025');
    expect((arrow?.strokeColor ?? '').toLowerCase()).toBe('#188038');
  });
});

describe('pptx-io: round-trip of rectangle cornerRadius (V093.1-R6)', () => {
  it('R6.1: a PatruFoi rectangle (createShapeBox) keeps default rounding (no cornerRadius) after export and reimport', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-r6-round-'));
    try {
      const drawn = createShapeBox('rect');
      const deck: SlideDeck = {
        title: 'Rotunjit.pptx',
        themeId: 'classic-blue',
        slides: [{ id: 's1', layout: 'title-body', boxes: [drawn] }],
      };
      const filePath = path.join(dir, 'rotunjit.pptx');
      await exportSlidesToPptx(filePath, deck);
      const { deck: reimported } = await importPptxToDeck(filePath);
      const rect = reimported.slides[0].boxes.find(
        (b): b is SlideShapeBox => b.kind === 'shape' && b.shape === 'rect',
      );
      expect(rect).toBeDefined();
      expect(rect?.cornerRadius).toBeUndefined();
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });

  it('R6.2: a square rectangle (cornerRadius: 0) stays 0 after export and reimport', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-pptx-r6-square-'));
    try {
      const square: SlideShapeBox = {
        ...createShapeBox('rect'),
        cornerRadius: 0,
      };
      const deck: SlideDeck = {
        title: 'Patrat.pptx',
        themeId: 'classic-blue',
        slides: [{ id: 's1', layout: 'title-body', boxes: [square] }],
      };
      const filePath = path.join(dir, 'patrat.pptx');
      await exportSlidesToPptx(filePath, deck);
      const { deck: reimported } = await importPptxToDeck(filePath);
      const rect = reimported.slides[0].boxes.find(
        (b): b is SlideShapeBox => b.kind === 'shape' && b.shape === 'rect',
      );
      expect(rect).toBeDefined();
      expect(rect?.cornerRadius).toBe(0);
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });
});
