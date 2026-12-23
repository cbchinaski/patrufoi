/**
 * Desenul formelor din .pptx (geometrie, umpleri, contur, umbră), același pe planșă, în miniatură, în
 * prezentare și la tipărire. Cât timp omul nu schimbă culoarea sau conturul, se vede aspectul din fișier.
 */
import React, { useEffect, useId, useMemo, useState } from 'react';
import type { SlideArrowEnd, SlideArt, SlideImageBox, SlidePaint, SlideShapeBox, SlideStroke, SlideTextBox } from '@shared/types';
import { evaluateGeometry, type GeomPath, type Geometry } from './geom/evaluate';
import { PATTERNS } from './geom/patterns';
import { presetGeometry } from './geom/presets';

/** Px într-un punct și EMU într-un px, la slide-ul de 10 inch pe 1280 px. */
const PX_PER_PT = 128 / 72;
const EMU_PER_PX = 9_144_000 / 1280;

const RECT = { guides: [], paths: [{ cmds: 'M l t L r t L r b L l b Z' }] } as const;

/** Aceeași formă se desenează pe planșă și în miniatură, la fiecare trecere între slide-uri: se calculează o dată. */
const geometries = new WeakMap<SlideArt, { w: number; h: number; geometry: Geometry }>();

/** Geometria formei pentru mărimea casetei. Aspectul (`art`) nu se modifică pe loc. */
export function artGeometry(art: SlideArt, w: number, h: number): Geometry {
  const known = geometries.get(art);
  if (known && known.w === w && known.h === h) return known.geometry;
  const def = art.custom ?? presetGeometry(art.prst ?? 'rect', art.av) ?? (RECT as never);
  const geometry = evaluateGeometry(def, w, h, EMU_PER_PX);
  geometries.set(art, { w, h, geometry });
  return geometry;
}

/** Umplerea și conturul de desenat: cele din fișier, sau culorile alese de om. */
function lookOf(box: SlideShapeBox | SlideTextBox): { fill?: SlidePaint; line?: SlideStroke } {
  const art = box.art!;
  const visible = (c: string | undefined): c is string => Boolean(c) && c!.startsWith('#');
  const fill = box.fillColor === art.was.fill ? art.fill : visible(box.fillColor) ? ({ type: 'solid', color: box.fillColor } as const) : undefined;
  let line = art.line;
  if (box.strokeColor !== art.was.stroke || box.strokeWidth !== art.was.strokeWidth) {
    line = visible(box.strokeColor)
      ? {
          ...art.line,
          color: box.strokeColor,
          width: box.strokeWidth !== art.was.strokeWidth || !art.line ? (box.strokeWidth ?? 1) * PX_PER_PT : art.line.width,
        }
      : undefined;
  }
  return { fill, line };
}

function useImageSize(src: string | undefined): { w: number; h: number } | null {
  const [size, setSize] = useState<{ w: number; h: number } | null>(null);
  useEffect(() => {
    if (!src) return;
    const image = new Image();
    image.onload = () => setSize({ w: image.naturalWidth || 96, h: image.naturalHeight || 96 });
    image.src = src;
    return () => {
      image.onload = null;
    };
  }, [src]);
  return size;
}

const channels = (color: string): number[] => [1, 3, 5, 7].map((i) => (color.length > i ? parseInt(color.slice(i, i + 2), 16) / 255 : 1));
const toLinear = (v: number) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4);
const fromLinear = (v: number) => (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055);

/**
 * PowerPoint nu amestecă opririle liniar în sRGB, ci în lumină liniară și cu trecere lină; SVG știe doar
 * sRGB, deci adăugăm opriri intermediare.
 */
export function smoothStops(stops: { pos: number; color: string }[]): { pos: number; color: string; opacity: number }[] {
  const out: { pos: number; color: string; opacity: number }[] = [];
  stops.forEach((stop, i) => {
    const a = channels(stop.color);
    out.push({ pos: stop.pos, color: stop.color.slice(0, 7), opacity: a[3] });
    const next = stops[i + 1];
    if (!next || next.pos - stop.pos < 0.02 || next.color === stop.color) return;
    const b = channels(next.color);
    for (let k = 1; k < 8; k++) {
      const t = (1 - Math.cos((Math.PI * k) / 8)) / 2;
      const rgb = [0, 1, 2].map((c) => fromLinear(toLinear(a[c]) * (1 - t) + toLinear(b[c]) * t));
      out.push({
        pos: stop.pos + ((next.pos - stop.pos) * k) / 8,
        color: `#${rgb.map((v) => Math.round(v * 255).toString(16).padStart(2, '0')).join('')}`,
        opacity: a[3] * (1 - t) + b[3] * t,
      });
    }
  });
  return out;
}

/** `a:duotone`: luminanța imaginii, între cele două culori. */
const Duotone: React.FC<{ id: string; tones: [string, string] }> = ({ id, tones }) => {
  const channel = (i: number) => {
    const [from, to] = tones.map((c) => parseInt(c.slice(1 + 2 * i, 3 + 2 * i), 16) / 255);
    return { type: 'linear' as const, slope: to - from, intercept: from };
  };
  return (
    <filter id={id} x="0" y="0" width="100%" height="100%" colorInterpolationFilters="sRGB">
      <feColorMatrix type="matrix" values="0.299 0.587 0.114 0 0  0.299 0.587 0.114 0 0  0.299 0.587 0.114 0 0  0 0 0 1 0" />
      <feComponentTransfer>
        <feFuncR {...channel(0)} />
        <feFuncG {...channel(1)} />
        <feFuncB {...channel(2)} />
      </feComponentTransfer>
    </filter>
  );
};

/** Definiția SVG a unei umpleri pentru o casetă `w` × `h`; `ref` = valoarea atributului `fill`. */
const PaintDef: React.FC<{ id: string; paint: SlidePaint; w: number; h: number; rot: number }> = ({ id, paint, w, h, rot }) => {
  const size = useImageSize(paint.type === 'image' && paint.tile ? paint.src : undefined);
  if (paint.type === 'gradient') {
    const stops = smoothStops(paint.stops).map((s, i) => <stop key={i} offset={s.pos} stopColor={s.color} stopOpacity={s.opacity} />);
    if (paint.kind === 'rect') {
      // `path="rect"`: culoarea crește din dreptunghiul din mijloc spre fiecare latură.
      const [l, t, r, b] = paint.focus ?? [0.5, 0.5, 0.5, 0.5];
      const [x1, y1, x2, y2] = [l * w, t * h, (1 - r) * w, (1 - b) * h];
      const sides = [
        { points: `0,0 ${w},0 ${x2},${y1} ${x1},${y1}`, from: [0, y1], to: [0, 0] },
        { points: `${w},0 ${w},${h} ${x2},${y2} ${x2},${y1}`, from: [x2, 0], to: [w, 0] },
        { points: `${w},${h} 0,${h} ${x1},${y2} ${x2},${y2}`, from: [0, y2], to: [0, h] },
        { points: `0,${h} 0,0 ${x1},${y1} ${x1},${y2}`, from: [x1, 0], to: [0, 0] },
      ];
      return (
        <pattern id={id} patternUnits="userSpaceOnUse" width={Math.max(1, w)} height={Math.max(1, h)}>
          <rect width={w} height={h} fill={stops.length > 0 ? paint.stops[0].color : 'none'} />
          {sides.map((side, i) => (
            <React.Fragment key={i}>
              <linearGradient id={`${id}s${i}`} gradientUnits="userSpaceOnUse" x1={side.from[0]} y1={side.from[1]} x2={side.to[0]} y2={side.to[1]}>
                {stops}
              </linearGradient>
              {/* Conturul de aceeași culoare acoperă rosturile dintre trapeze. */}
              <polygon points={side.points} fill={`url(#${id}s${i})`} stroke={`url(#${id}s${i})`} strokeWidth={0.6} />
            </React.Fragment>
          ))}
        </pattern>
      );
    }
    if (paint.kind === 'radial') {
      const [l, t, r, b] = paint.focus ?? [0.5, 0.5, 0.5, 0.5];
      const cx = ((l + 1 - r) / 2) * w;
      const cy = ((t + 1 - b) / 2) * h;
      const radius = Math.max(...[[0, 0], [w, 0], [0, h], [w, h]].map(([x, y]) => Math.hypot(x - cx, y - cy)));
      return (
        <radialGradient id={id} gradientUnits="userSpaceOnUse" cx={cx} cy={cy} r={radius || 1}>
          {stops}
        </radialGradient>
      );
    }
    const a = ((paint.angle - (paint.rotate ? 0 : rot)) * Math.PI) / 180;
    // Scalat: unghiul se socotește într-un pătrat, apoi se întinde cu forma.
    const [bw, bh] = paint.scaled ? [1, 1] : [w, h];
    const dx = Math.cos(a);
    const dy = Math.sin(a);
    const half = (Math.abs(bw * dx) + Math.abs(bh * dy)) / 2;
    return (
      <linearGradient
        id={id}
        gradientUnits="userSpaceOnUse"
        x1={bw / 2 - dx * half}
        y1={bh / 2 - dy * half}
        x2={bw / 2 + dx * half}
        y2={bh / 2 + dy * half}
        {...(paint.scaled ? { gradientTransform: `scale(${w} ${h})` } : {})}
      >
        {stops}
      </linearGradient>
    );
  }
  if (paint.type === 'pattern') {
    const bits = PATTERNS[paint.preset] ?? PATTERNS.pct50;
    let d = '';
    for (let y = 0; y < 8; y++) {
      const row = parseInt(bits.slice(y * 2, y * 2 + 2), 16);
      for (let x = 0; x < 8; x++) if (row & (0x80 >> x)) d += `M${x} ${y}h1v1h-1z`;
    }
    // 8 puncte la 96 dpi = 6 pt, ca în PowerPoint.
    const side = 6 * PX_PER_PT;
    return (
      <pattern id={id} patternUnits="userSpaceOnUse" width={side} height={side}>
        <g transform={`scale(${side / 8})`} shapeRendering="crispEdges">
          <rect width={8} height={8} fill={paint.bg} />
          <path d={d} fill={paint.fg} />
        </g>
      </pattern>
    );
  }
  if (paint.type === 'image') {
    if (paint.tile) {
      // Mărimea dalei: imaginea la 96 dpi, pe scara din fișier.
      const tw = Math.max(2, (size?.w ?? 96) * paint.tile.sx * ((72 / 96) * PX_PER_PT));
      const th = Math.max(2, (size?.h ?? 96) * paint.tile.sy * ((72 / 96) * PX_PER_PT));
      return (
        <pattern id={id} patternUnits="userSpaceOnUse" x={paint.tile.tx} y={paint.tile.ty} width={tw} height={th}>
          {paint.duotone && <Duotone id={`${id}d`} tones={paint.duotone} />}
          <image href={paint.src} width={tw} height={th} preserveAspectRatio="none" opacity={paint.opacity} filter={paint.duotone ? `url(#${id}d)` : undefined} />
        </pattern>
      );
    }
    const tint = paint.duotone ? `url(#${id}d)` : undefined;
    const [l, t, r, b] = paint.crop ?? [0, 0, 0, 0];
    const iw = w / Math.max(0.01, 1 - l - r);
    const ih = h / Math.max(0.01, 1 - t - b);
    return (
      <pattern id={id} patternUnits="userSpaceOnUse" width={Math.max(1, w)} height={Math.max(1, h)}>
        {paint.duotone && <Duotone id={`${id}d`} tones={paint.duotone} />}
        <image href={paint.src} x={-l * iw} y={-t * ih} width={iw} height={ih} preserveAspectRatio="none" opacity={paint.opacity} filter={tint} />
      </pattern>
    );
  }
  return null;
};

const paintRef = (paint: SlidePaint | undefined, id: string): string =>
  !paint ? 'none' : paint.type === 'solid' ? paint.color : `url(#${id})`;

const DASHES: Record<string, number[]> = {
  dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

const SHADES: Record<string, string> = {
  lighten: 'rgba(255,255,255,0.4)',
  lightenLess: 'rgba(255,255,255,0.2)',
  darken: 'rgba(0,0,0,0.4)',
  darkenLess: 'rgba(0,0,0,0.2)',
};

const END_SCALE = { sm: 2, med: 3, lg: 5 } as const;

/** Vârful de săgeată în capătul `at`, cu direcția spre exterior. */
function arrowHead(end: SlideArrowEnd, at: NonNullable<GeomPath['end']>, line: SlideStroke): { d: string; open: boolean; inset: number } {
  const unit = Math.max(line.width, 2 * PX_PER_PT);
  const len = unit * END_SCALE[end.len];
  const half = (unit * END_SCALE[end.w]) / 2;
  const n = Math.hypot(at.dx, at.dy) || 1;
  const ux = at.dx / n;
  const uy = at.dy / n;
  const p = (back: number, side: number) => `${at.x - ux * back - uy * side} ${at.y - uy * back + ux * side}`;
  if (end.type === 'oval') {
    const r = `${len / 2} ${half}`;
    const angle = (Math.atan2(uy, ux) * 180) / Math.PI;
    return { d: `M${p(len / 2, 0)}A${r} ${angle} 1 0 ${p(-len / 2, 0)}A${r} ${angle} 1 0 ${p(len / 2, 0)}Z`, open: false, inset: 0 };
  }
  if (end.type === 'diamond') return { d: `M${p(len / 2, 0)}L${p(0, half)}L${p(-len / 2, 0)}L${p(0, -half)}Z`, open: false, inset: 0 };
  if (end.type === 'arrow') return { d: `M${p(len, half)}L${p(line.width / 2, 0)}L${p(len, -half)}`, open: true, inset: line.width / 2 };
  if (end.type === 'stealth') return { d: `M${p(0, 0)}L${p(len, half)}L${p(len * 0.6, 0)}L${p(len, -half)}Z`, open: false, inset: len * 0.5 };
  return { d: `M${p(0, 0)}L${p(len, half)}L${p(len, -half)}Z`, open: false, inset: len * 0.7 };
}

/** Scurtează capătul unui segment drept, ca linia groasă să nu iasă prin vârf. */
function trimEnd(d: string, which: 'start' | 'end', at: NonNullable<GeomPath['end']>, by: number): string {
  if (by <= 0) return d;
  const n = Math.hypot(at.dx, at.dy) || 1;
  const x = Math.round((at.x - (at.dx / n) * by) * 100) / 100;
  const y = Math.round((at.y - (at.dy / n) * by) * 100) / 100;
  return which === 'start'
    ? d.replace(/^M-?[\d.]+ -?[\d.]+(?=L|C|Q)/, `M${x} ${y}`)
    : d.replace(/([L ])-?[\d.]+ -?[\d.]+$/, `$1${x} ${y}`);
}

/** Căile formei, desenate cu umplerea și conturul date. */
const Paths: React.FC<{ paths: GeomPath[]; fill: string; line?: SlideStroke; stroke: string; lineId?: string }> = ({ paths, fill, line, stroke }) => (
  <>
    {paths.map((path, i) => {
      if (!path.d) return null;
      const heads: { d: string; open: boolean }[] = [];
      let d = path.d;
      if (line && path.stroke) {
        for (const [which, end, at] of [['start', line.head, path.start], ['end', line.tail, path.end]] as const) {
          if (!end || !at) continue;
          const head = arrowHead(end, at, line);
          heads.push(head);
          d = trimEnd(d, which, at, head.inset);
        }
      }
      const filled = path.fill !== 'none' && fill !== 'none';
      // La linia întreruptă PowerPoint nu lungește liniuțele cu capătul pătrat, iar cel rotund intră în lungime.
      const round = line?.cap === 'round';
      const dash = line?.dash ? DASHES[line.dash]?.map((v, k) => (round ? (k % 2 ? v + 1 : Math.max(0.01, v - 1)) : v)) : undefined;
      return (
        <React.Fragment key={i}>
          {filled && <path d={path.d} fill={fill} fillRule="evenodd" />}
          {filled && SHADES[path.fill] && <path d={path.d} fill={SHADES[path.fill]} fillRule="evenodd" />}
          {line && path.stroke && (
            <path
              d={d}
              fill="none"
              stroke={stroke}
              strokeWidth={line.width}
              strokeLinecap={dash && line.cap === 'square' ? 'butt' : (line.cap ?? 'butt')}
              strokeLinejoin={line.join ?? 'round'}
              strokeDasharray={dash?.map((v) => v * line.width).join(' ')}
            />
          )}
          {line &&
            heads.map((head, k) =>
              head.open ? (
                <path key={k} d={head.d} fill="none" stroke={stroke} strokeWidth={line.width} strokeLinecap="round" />
              ) : (
                <path key={k} d={head.d} fill={stroke} />
              ),
            )}
        </React.Fragment>
      );
    })}
  </>
);

/** Linia dreaptă: un `<line>` cu vârfurile ca markere, în px. */
const StraightLine: React.FC<{ id: string; a: { x: number; y: number }; b: { x: number; y: number }; line: SlideStroke }> = ({ id, a, b, line }) => {
  const length = Math.hypot(b.x - a.x, b.y - a.y) || 1;
  const ux = (b.x - a.x) / length;
  const uy = (b.y - a.y) / length;
  // Vârful desenat în origine, spre +x; `refX` îl pune în capătul scurtat al liniei.
  const head = (end: SlideArrowEnd | undefined) => (end ? arrowHead(end, { x: 0, y: 0, dx: 1, dy: 0 }, line) : null);
  const start = head(line.head);
  const end = head(line.tail);
  const s = start?.inset ?? 0;
  const e = end?.inset ?? 0;
  const round = line.cap === 'round';
  const dash = line.dash ? DASHES[line.dash]?.map((v, k) => (round ? (k % 2 ? v + 1 : Math.max(0.01, v - 1)) : v)) : undefined;
  return (
    <>
      <defs>
        {(
          [
            ['s', start],
            ['e', end],
          ] as const
        ).map(([key, mark]) =>
          mark ? (
            <marker key={key} id={`${id}-${key}`} markerUnits="userSpaceOnUse" markerWidth={1} markerHeight={1} refX={-mark.inset} refY={0} orient="auto-start-reverse" style={{ overflow: 'visible' }}>
              {mark.open ? (
                <path d={mark.d} fill="none" stroke={line.color} strokeWidth={line.width} strokeLinecap="round" />
              ) : (
                <path d={mark.d} fill={line.color} />
              )}
            </marker>
          ) : null,
        )}
      </defs>
      <line
        data-testid="pf-slide-line"
        x1={a.x + ux * s}
        y1={a.y + uy * s}
        x2={b.x - ux * e}
        y2={b.y - uy * e}
        stroke={line.color}
        strokeWidth={line.width}
        strokeLinecap={dash && line.cap === 'square' ? 'butt' : (line.cap ?? 'butt')}
        strokeDasharray={dash?.map((v) => v * line.width).join(' ')}
        markerStart={start ? `url(#${id}-s)` : undefined}
        markerEnd={end ? `url(#${id}-e)` : undefined}
      />
    </>
  );
};

const shadowFilter = (art: SlideArt): string | undefined =>
  art.shadow ? `drop-shadow(${art.shadow.dx}px ${art.shadow.dy}px ${art.shadow.blur / 2}px ${art.shadow.color})` : undefined;

/** Oglindirea de desenat; la textul răsturnat caseta e deja rotită cu 180°. */
function flips(art: SlideArt): [boolean, boolean] {
  return art.textFlipped ? [!art.flipH, false] : [Boolean(art.flipH), Boolean(art.flipV)];
}

export const ArtShape = React.memo(function ArtShape({ box }: { box: SlideShapeBox | SlideTextBox }) {
  const art = box.art!;
  const id = `pf-art-${useId().replace(/[^a-zA-Z0-9_-]/g, '')}`;
  const [sx, sy] = art.slack ?? [0, 0];
  const w = Math.max(0.01, box.w - 2 * sx);
  const h = Math.max(0.01, box.h - 2 * sy);
  const straight = box.kind === 'shape' && !art.connector && (box.shape === 'line' || box.shape === 'arrow');
  const ends = box.kind === 'shape' ? box.lineEnds : undefined;
  const paths = useMemo<GeomPath[]>(() => (straight ? [] : artGeometry(art, w, h).paths), [art, w, h, straight]);
  const [x1, y1, x2, y2] = ends ?? [0, 0.5, 1, 0.5];
  const { fill, line } = lookOf(box);
  const [flipH, flipV] = straight ? [false, false] : flips(art);
  const flip = flipH || flipV ? `translate(${flipH ? w : 0} ${flipV ? h : 0}) scale(${flipH ? -1 : 1} ${flipV ? -1 : 1})` : '';
  const transform = `${sx || sy ? `translate(${sx} ${sy}) ` : ''}${flip}`.trim();
  return (
    <svg
      data-testid="pf-slide-art"
      data-geometry={art.prst ?? 'custom'}
      className="pf-art absolute left-0 top-0 pointer-events-none select-none"
      width={box.w}
      height={box.h}
      style={{ overflow: 'visible', filter: shadowFilter(art) }}
    >
      {fill && fill.type !== 'solid' && (
        <defs>
          <PaintDef id={id} paint={fill} w={w} h={h} rot={box.rot ?? 0} />
        </defs>
      )}
      <g transform={transform || undefined}>
        {straight ? (
          line && <StraightLine id={id} a={{ x: x1 * box.w, y: y1 * box.h }} b={{ x: x2 * box.w, y: y2 * box.h }} line={line} />
        ) : (
          <Paths paths={paths} fill={paintRef(fill, id)} line={line} stroke={line?.color ?? 'none'} />
        )}
      </g>
    </svg>
  );
});

/** Marginile textului într-o formă: dreptunghiul de text al geometriei plus marginile casetei. */
export function artTextPadding(box: SlideTextBox): string {
  const art = box.art!;
  let [left, top, right, bottom] = artGeometry(art, box.w, box.h).text;
  const [flipH, flipV] = flips(art);
  if (flipH) [left, right] = [box.w - right, box.w - left];
  if (flipV) [top, bottom] = [box.h - bottom, box.h - top];
  const [it, ir, ib, il] = box.insets ?? [8, 12, 8, 12];
  const pad = (v: number) => `${Math.round(Math.max(0, v) * 100) / 100}px`;
  return [top + it, box.w - right + ir, box.h - bottom + ib, left + il].map(pad).join(' ');
}

/** Fundalul din fișier (degradeu, model, dale). */
export const ArtBackground: React.FC<{ paint: SlidePaint; width: number; height: number }> = ({ paint, width, height }) => {
  const id = `pf-bg-${useId().replace(/[^a-zA-Z0-9_-]/g, '')}`;
  return (
    <svg data-testid="pf-slide-bg-fill" className="absolute inset-0 pointer-events-none select-none" width={width} height={height}>
      <defs>
        <PaintDef id={id} paint={paint} w={width} h={height} rot={0} />
      </defs>
      <rect width={width} height={height} fill={paintRef(paint, id)} />
    </svg>
  );
};

/** Imaginea cu altă formă decât dreptunghiul, cu contur sau umbră: decupată pe geometrie. */
export const ArtPicture: React.FC<{ box: SlideImageBox; children: React.ReactNode }> = ({ box, children }) => {
  const art = box.art!;
  const geometry = useMemo(() => artGeometry(art, box.w, box.h), [art, box.w, box.h]);
  const outline = geometry.paths.map((p) => p.d).join(' ');
  return (
    <div className="relative w-full h-full pointer-events-none select-none" style={{ filter: shadowFilter(art) }} data-testid="pf-slide-art-picture">
      <div className="w-full h-full" style={{ clipPath: `path('${outline}')` }}>
        {children}
      </div>
      {art.line && (
        <svg className="absolute left-0 top-0" width={box.w} height={box.h} style={{ overflow: 'visible' }}>
          <Paths paths={geometry.paths} fill="none" line={art.line} stroke={art.line.color} />
        </svg>
      )}
    </div>
  );
};
