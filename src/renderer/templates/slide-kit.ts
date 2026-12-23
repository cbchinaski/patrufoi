/** Aranjamentele șabloanelor de prezentare, pe planșa de 1280 × 720. Culorile vin din tema aleasă. */
import type {
  SlideBox,
  SlideChartData,
  SlideDeck,
  SlideItem,
  SlideShapeBox,
  SlideTableCell,
  SlideTextBox,
  SlideThemeId,
} from '@shared/types';
import {
  createImageBox,
  createTextBox,
  nextSlideId,
  SLIDE_THEMES,
  type SlideThemeSpec,
} from '../modules/slides/slides-model';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export function deckKit(themeId: SlideThemeId) {
  const theme: SlideThemeSpec = SLIDE_THEMES[themeId];
  const soft = `${theme.accentColor}1a`;

  const text = (x: number, y: number, w: number, h: number, html: string, more: Partial<SlideTextBox> = {}): SlideTextBox => ({
    ...createTextBox({ x, y, w, h, html }),
    ...more,
  });

  /** Un paragraf; `size` doar când diferă de cele 24 px ale casetei. */
  const p = (s: string, opts: { size?: number; bold?: boolean; accent?: boolean; center?: boolean } = {}): string => {
    let inner = esc(s);
    const style = [opts.size ? `font-size: ${opts.size}px` : '', opts.accent ? `color: ${theme.accentColor}` : '']
      .filter(Boolean)
      .join('; ');
    if (style) inner = `<span style="${style}">${inner}</span>`;
    if (opts.bold) inner = `<strong>${inner}</strong>`;
    return `<p${opts.center ? ' style="text-align: center"' : ''}>${inner}</p>`;
  };

  const ul = (items: string[], size?: number) =>
    `<ul>${items.map((i) => `<li>${p(i, { size })}</li>`).join('')}</ul>`;

  /** Titlul mare al copertei și al încheierii. */
  const big = (s: string) =>
    `<h1 style="text-align: center"><span style="font-size: 60px">${esc(s)}</span></h1>`;

  const rect = (x: number, y: number, w: number, h: number, fill: string): SlideShapeBox => ({
    id: nextSlideId('shp'),
    kind: 'shape',
    shape: 'rect',
    x,
    y,
    w,
    h,
    fillColor: fill,
    strokeColor: 'none',
    strokeWidth: 1,
    cornerRadius: 0,
  });

  const heading = (s: string): SlideBox[] => [
    text(80, 48, 1120, 84, `<h2>${esc(s)}</h2>`, { role: 'title' }),
    rect(94, 138, 120, 6, theme.accentColor),
  ];

  const slide = (boxes: SlideBox[], layout: SlideItem['layout'] = 'title-body'): SlideItem => ({
    id: nextSlideId('slide'),
    layout,
    boxes,
  });

  const cover = (title: string, subtitle: string, detail: string): SlideItem =>
    slide(
      [
        rect(0, 0, 1280, 16, theme.accentColor),
        text(110, 160, 1060, 170, big(title), { role: 'title', valign: 'bottom' }),
        rect(560, 350, 160, 6, theme.accentColor),
        text(160, 378, 960, 80, p(subtitle, { center: true, size: 32 }), { role: 'subtitle' }),
        text(160, 560, 960, 60, p(detail, { center: true, size: 20 })),
      ],
      'title',
    );

  const bullets = (title: string, items: string[], hint?: string): SlideItem =>
    slide([
      ...heading(title),
      // Listele scurte primesc text mai mare și rânduri mai aerisite, ca slide-ul să nu pară gol.
      text(80, 188, 1120, hint ? 372 : 470, ul(items, 30), { lineHeight: 1.7 }),
      ...(hint ? [card(80, 580, 1120, 90, p(hint, { size: 20 }))] : []),
    ]);

  const card = (x: number, y: number, w: number, h: number, html: string, more: Partial<SlideTextBox> = {}): SlideTextBox =>
    text(x, y, w, h, html, {
      fillColor: soft,
      geometry: 'roundRect',
      cornerRadius: 12,
      insets: [16, 22, 16, 22],
      ...more,
    });

  const columns = (title: string, left: [string, string[]], right: [string, string[]]): SlideItem =>
    slide(
      [
        ...heading(title),
        ...[left, right].map(([name, items], i) =>
          card(80 + i * 570, 190, 550, 400, p(name, { bold: true, size: 32, accent: true }) + ul(items, 26), { lineHeight: 1.7 }),
        ),
      ],
      'two-columns',
    );

  /** Trei sau patru cifre mari, fiecare cu explicația ei. */
  const numbers = (title: string, items: [string, string][], note: string): SlideItem => {
    const w = Math.floor((1120 - (items.length - 1) * 30) / items.length);
    return slide([
      ...heading(title),
      ...items.map(([value, label], i) =>
        card(80 + i * (w + 30), 210, w, 260, p(value, { size: 64, bold: true, accent: true, center: true }) + p(label, { center: true, size: 22 }), { valign: 'middle' }),
      ),
      text(80, 510, 1120, 120, p(note, { center: true })),
    ]);
  };

  /** Cronologie orizontală cu cel mult patru pași. */
  const timeline = (title: string, steps: [string, string][]): SlideItem => {
    const w = Math.floor(1120 / steps.length);
    const center = (i: number) => 80 + i * w + Math.floor(w / 2);
    return slide([
      ...heading(title),
      rect(center(0), 297, center(steps.length - 1) - center(0), 6, theme.accentColor),
      ...steps.flatMap(([when, what], i): SlideBox[] => [
        { ...rect(center(i) - 34, 266, 68, 68, theme.accentColor), shape: 'circle' },
        text(80 + i * w + 8, 188, w - 16, 58, p(when, { center: true, bold: true, size: 24, accent: true })),
        card(80 + i * w + 12, 372, w - 24, 190, p(what, { center: true, size: 24 }), { valign: 'middle' }),
      ]),
    ]);
  };

  const table = (title: string, rows: string[][], cols: number[], note?: string): SlideItem => {
    const line = { color: '#cbd5e1', width: 1 };
    const cells = rows.map((row, r) => ({
      h: 64,
      cells: row.map(
        (value): SlideTableCell => ({
          html: `<p>${r === 0 ? `<strong><span style="font-size: 24px">${esc(value)}</span></strong>` : `<span style="font-size: 22px">${esc(value)}</span>`}</p>`,
          // Culori proprii, ca tabelul să se citească și pe temele închise.
          fill: r === 0 ? theme.accentColor : r % 2 ? '#ffffff' : '#f1f5f9',
          color: r === 0 ? (themeId === 'slate-dark' ? '#0f172a' : '#ffffff') : '#1e293b',
          borders: [line, line, line, line],
          insets: [10, 14, 10, 14],
          valign: 'middle',
        }),
      ),
    }));
    const h = rows.length * 64;
    return slide([
      ...heading(title),
      { id: nextSlideId('tbl'), kind: 'table', x: 80, y: 184, w: 1120, h, cols, rows: cells },
      ...(note ? [text(80, 184 + h + 28, 1120, 70, p(note, { size: 20 }))] : []),
    ]);
  };

  const chart = (title: string, data: Omit<SlideChartData, 'showValues' | 'legend'> & Partial<SlideChartData>, points: string[]): SlideItem =>
    slide([
      ...heading(title),
      {
        id: nextSlideId('chart'),
        kind: 'chart',
        x: 80,
        y: 180,
        w: 720,
        h: 470,
        chart: {
          showValues: true,
          legend: 'bottom',
          textColor: theme.textColor,
          titleColor: theme.textColor,
          labelColor: theme.textColor,
          textPt: 14,
          ...data,
          series: data.series.map((s, i) => ({ color: i === 0 ? theme.accentColor : '#94a3b8', ...s })),
        },
      },
      card(830, 200, 370, 420, ul(points, 24), { valign: 'middle', lineHeight: 1.5 }),
    ]);

  /** Fotografii de adăugat: fiecare loc are legenda lui dedesubt. */
  const photos = (title: string, captions: string[]): SlideItem => {
    const w = Math.floor((1120 - (captions.length - 1) * 30) / captions.length);
    const h = captions.length === 1 ? 420 : 380;
    return slide(
      [
        ...heading(title),
        ...captions.flatMap((caption, i): SlideBox[] => [
          // Dreptunghiul rămâne în fișierul salvat, unde un loc de imagine gol nu se scrie.
          rect(80 + i * (w + 30), 178, w, h, soft),
          createImageBox('', { x: 80 + i * (w + 30), y: 178, w, h, alt: 'Adaugă imagine' }),
          text(80 + i * (w + 30), 178 + h + 18, w, 70, p(caption, { center: true, size: 22 })),
        ]),
      ],
      'image-only',
    );
  };

  const closing = (title: string, lines: string[]): SlideItem =>
    slide(
      [
        rect(0, 704, 1280, 16, theme.accentColor),
        text(110, 140, 1060, 160, big(title), { role: 'title', valign: 'bottom' }),
        rect(560, 320, 160, 6, theme.accentColor),
        text(190, 356, 900, 260, lines.map((l) => p(l, { center: true, size: 28 })).join(''), { lineHeight: 1.6 }),
      ],
      'title',
    );

  const deck = (fileName: string, slides: SlideItem[]): SlideDeck => ({ title: fileName, themeId, slides });

  return { theme, deck, cover, bullets, columns, numbers, timeline, table, chart, photos, closing };
}
