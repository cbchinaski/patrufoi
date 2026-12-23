import { describe, expect, it } from 'vitest';
import type { SlideDeck, SlideTextBox } from '../../src/shared/types';
import {
  SLIDE_HEIGHT,
  SLIDE_WIDTH,
  createDefaultDeck,
  createSlideFromLayout,
  findFreeShapePosition,
  fitImageBoxDimensions,
  pickBackdropForNewSlide,
} from '../../src/renderer/modules/slides/slides-model';

describe('slides-model (V09.7)', () => {
  it('title-image layout includes a dedicated empty image slot on the right half', () => {
    const slide = createSlideFromLayout('title-image');
    const slot = slide.boxes.find((b) => b.kind === 'image');
    expect(slot).toBeDefined();
    expect(slot?.kind === 'image' && slot.src).toBe('');
    expect(slot!.x).toBeGreaterThanOrEqual(600);
  });

  it('fits images proportionally inside bounds without exceeding the slide', () => {
    const fitted = fitImageBoxDimensions(2000, 1000, { x: 640, y: 175, w: 560, h: 450 });
    expect(fitted.w).toBe(560);
    expect(fitted.h).toBe(280);
    expect(fitted.x).toBe(640);
    expect(fitted.y).toBe(175 + Math.round((450 - 280) / 2));
    expect(fitted.x + fitted.w).toBeLessThanOrEqual(SLIDE_WIDTH);
    expect(fitted.y + fitted.h).toBeLessThanOrEqual(SLIDE_HEIGHT);
  });

  it('finds a non-overlapping position for shapes when center is occupied', () => {
    const slide = createSlideFromLayout('title');
    const pos = findFreeShapePosition(slide.boxes, 240, 180);
    expect(pos.x).toBeGreaterThanOrEqual(0);
    expect(pos.y).toBeGreaterThanOrEqual(0);
    expect(pos.x + 240).toBeLessThanOrEqual(SLIDE_WIDTH);
    expect(pos.y + 180).toBeLessThanOrEqual(SLIDE_HEIGHT);
  });
});

describe('slides-model: pickBackdropForNewSlide (V093.1-R2)', () => {
  const makeBdText = (id: string, html: string): SlideTextBox => ({
    id,
    kind: 'text',
    x: 40,
    y: 660,
    w: 400,
    h: 40,
    role: 'body',
    html,
  });

  it('picks the most frequent backdrop (content) even when adding after slide 1 (title)', () => {
    const deck: SlideDeck = {
      title: 'Test.pptx',
      themeId: 'clean-white',
      slides: [
        {
          id: 's1',
          layout: 'title',
          backgroundColor: '#111111',
          backdrop: [makeBdText('bd-title', '<p>Copertă</p>')],
          boxes: [],
        },
        {
          id: 's2',
          layout: 'title-body',
          backgroundColor: '#f8fafc',
          backdrop: [makeBdText('bd-c1', '<p>Subsol conținut</p>')],
          boxes: [],
        },
        {
          id: 's3',
          layout: 'title-body',
          backgroundColor: '#f8fafc',
          backdrop: [makeBdText('bd-c2', '<p>Subsol conținut</p>')],
          boxes: [],
        },
        {
          id: 's4',
          layout: 'title-body',
          backgroundColor: '#f8fafc',
          backdrop: [makeBdText('bd-c3', '<p>Subsol conținut</p>')],
          boxes: [],
        },
      ],
    };

    const picked = pickBackdropForNewSlide(deck, 0);
    expect(picked).not.toBeNull();
    expect(picked!.backgroundColor).toBe('#f8fafc');
    expect(picked!.backdrop).toHaveLength(1);
    expect((picked!.backdrop![0] as SlideTextBox).html).toBe('<p>Subsol conținut</p>');
    // Fresh ID, not reused from existing slides
    expect(['bd-c1', 'bd-c2', 'bd-c3']).not.toContain(picked!.backdrop![0].id);
  });

  it('breaks ties in favor of the active slide backdrop', () => {
    const deck: SlideDeck = {
      title: 'Egal.pptx',
      themeId: 'clean-white',
      slides: [
        {
          id: 's1',
          layout: 'title',
          backgroundColor: '#111111',
          backdrop: [makeBdText('bd-1', '<p>Unu</p>')],
          boxes: [],
        },
        {
          id: 's2',
          layout: 'title-body',
          backgroundColor: '#222222',
          backdrop: [makeBdText('bd-2', '<p>Doi</p>')],
          boxes: [],
        },
      ],
    };

    const picked = pickBackdropForNewSlide(deck, 1);
    expect(picked?.backgroundColor).toBe('#222222');
    expect((picked?.backdrop?.[0] as SlideTextBox).html).toBe('<p>Doi</p>');
  });

  it('returns null when the presentation has no backdrops', () => {
    const deck = createDefaultDeck();
    expect(pickBackdropForNewSlide(deck, 0)).toBeNull();
  });
});
