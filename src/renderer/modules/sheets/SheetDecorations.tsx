/** Ce se desenează peste grilă și în celule din fișierul deschis: imagini, forme, bare și pictograme. */
import React from 'react';
import type { DrawingAnchor, DrawingPart, DrawingShape, SheetDrawing } from '@shared/sheet-extras';
import type { CfBar } from './sheet-cf';

export function DataBar({ bar }: { bar: CfBar }) {
  const fade = `linear-gradient(to ${bar.reverse ? 'left' : 'right'}, ${bar.color}, color-mix(in srgb, ${bar.color} 12%, transparent))`;
  return (
    <span aria-hidden="true" data-testid="pf-cf-bar" className="absolute inset-y-[2px] left-[2px] right-[2px] pointer-events-none dark:opacity-50">
      <span
        className="absolute top-0 bottom-0"
        style={{
          left: `${bar.from}%`,
          width: `${bar.width}%`,
          background: bar.gradient ? fade : bar.color,
          border: bar.border ? `1px solid ${bar.border}` : undefined,
        }}
      />
      {bar.axis !== undefined && (
        <span
          className="absolute -top-[2px] -bottom-[2px] border-l border-dashed"
          style={{ left: `${bar.axis}%`, borderColor: bar.axisColor }}
        />
      )}
    </span>
  );
}

const RED = '#d9452f';
const YELLOW = '#f2b50f';
const GREEN = '#3f9e4d';
const GRAY = '#7f7f7f';
const BLACK = '#3a3a3a';
const PINK = '#eb9a8c';
const BLUE = '#4472c4';

const arrow = (angle: number, color: string) => (
  <path d="M8 1 14.5 8H11v7H5V8H1.5Z" fill={color} transform={`rotate(${angle} 8 8)`} />
);
const dot = (color: string) => <circle cx="8" cy="8" r="6.5" fill={color} />;
const flag = (color: string) => (
  <>
    <path d="M3 1v14" stroke={GRAY} strokeWidth="1.6" />
    <path d="M4 2h10l-3 3.5 3 3.5H4Z" fill={color} />
  </>
);
const mark = (kind: 'check' | 'bang' | 'cross', color: string) =>
  kind === 'check' ? (
    <path d="M2.5 8.5 6 12l7.5-8" fill="none" stroke={color} strokeWidth="2.6" />
  ) : kind === 'cross' ? (
    <path d="M3 3l10 10M13 3 3 13" stroke={color} strokeWidth="2.6" />
  ) : (
    <path d="M8 2v8M8 12.2v2.3" stroke={color} strokeWidth="2.8" />
  );
const inCircle = (kind: 'check' | 'bang' | 'cross', color: string) => (
  <>
    {dot(color)}
    <g transform="translate(3.2 3.2) scale(.6)">{mark(kind, '#fff')}</g>
  </>
);
const pie = (quarters: number) => (
  <>
    <circle cx="8" cy="8" r="6.3" fill="#fff" stroke={BLACK} strokeWidth="1.2" />
    {quarters >= 4 ? (
      <circle cx="8" cy="8" r="6.3" fill={BLACK} />
    ) : quarters > 0 ? (
      <path d={`M8 8V1.7A6.3 6.3 0 ${quarters > 2 ? 1 : 0} 1 ${quarters === 1 ? '14.3 8' : quarters === 2 ? '8 14.3' : '1.7 8'}Z`} fill={BLACK} />
    ) : null}
  </>
);
const bars = (count: number, of: number) =>
  Array.from({ length: of }, (_, i) => {
    const h = 4 + (i * 10) / (of - 1);
    return <rect key={i} x={1 + (i * 14) / of} y={15 - h} width={14 / of - 1} height={h} fill={i < count ? BLUE : '#c8c8c8'} />;
  });
const star = (fill: number) => {
  const d = 'M8 1.2 10 6h5l-4 3.3 1.5 5.2L8 11.400 3.5 14.500 5 9.300 1 6h5Z';
  return (
    <>
      <path d={d} fill="#fff" stroke="#b9892a" strokeWidth="1" />
      {fill > 0 && <path d={d} fill={YELLOW} style={fill === 1 ? { clipPath: 'inset(0 50% 0 0)' } : undefined} />}
    </>
  );
};
const boxes = (filled: number) =>
  [[1, 8.500], [8.500, 8.500], [1, 1], [8.500, 1]].map(([x, y], i) => (
    <rect key={i} x={x} y={y} width="6.500" height="6.500" fill={i < filled ? BLUE : '#c8c8c8'} />
  ));

function iconBody(set: string, i: number): React.ReactNode {
  const by = <T,>(list: T[]) => list[Math.min(i, list.length - 1)];
  switch (set) {
    case '3Arrows':
      return by([arrow(180, RED), arrow(90, YELLOW), arrow(0, GREEN)]);
    case '3ArrowsGray':
      return by([arrow(180, GRAY), arrow(90, GRAY), arrow(0, GRAY)]);
    case '4Arrows':
      return by([arrow(180, RED), arrow(135, YELLOW), arrow(45, YELLOW), arrow(0, GREEN)]);
    case '4ArrowsGray':
      return by([arrow(180, GRAY), arrow(135, GRAY), arrow(45, GRAY), arrow(0, GRAY)]);
    case '5Arrows':
      return by([arrow(180, RED), arrow(135, YELLOW), arrow(90, YELLOW), arrow(45, YELLOW), arrow(0, GREEN)]);
    case '5ArrowsGray':
      return by([180, 135, 90, 45, 0].map((a) => arrow(a, GRAY)));
    case '3Flags':
      return flag(by([RED, YELLOW, GREEN]));
    case '3TrafficLights2':
      return (
        <>
          <rect x="0.500" y="0.500" width="15" height="15" rx="2" fill={BLACK} />
          <circle cx="8" cy="8" r="5.500" fill={by([RED, YELLOW, GREEN])} />
        </>
      );
    case '3Signs':
      return by([
        <path key="d" d="M8 1 15 8 8 15 1 8Z" fill={RED} />,
        <path key="t" d="M8 1.500 15 14H1Z" fill={YELLOW} />,
        dot(GREEN),
      ]);
    case '3Symbols':
      return by([inCircle('cross', RED), inCircle('bang', YELLOW), inCircle('check', GREEN)]);
    case '3Symbols2':
      return by([mark('cross', RED), mark('bang', YELLOW), mark('check', GREEN)]);
    case '3Triangles':
      return by([
        <path key="d" d="M8 13 14 4H2Z" fill={RED} />,
        <path key="f" d="M2 6.500h12v3H2Z" fill={YELLOW} />,
        <path key="u" d="M8 3 14 12H2Z" fill={GREEN} />,
      ]);
    case '3Stars':
      return star(i);
    case '4RedToBlack':
      return dot(by([BLACK, GRAY, PINK, RED]));
    case '4TrafficLights':
      return dot(by([BLACK, RED, YELLOW, GREEN]));
    case '4Rating':
      return bars(i + 1, 4);
    case '5Rating':
      return bars(i, 4);
    case '5Quarters':
      return pie(i);
    case '5Boxes':
      return boxes(i);
    default:
      return dot(by([RED, YELLOW, GREEN]));
  }
}

export function CfIcon({ set, index }: { set: string; index: number }) {
  return (
    <svg viewBox="0 0 16 16" width="13" height="13" aria-hidden="true" data-testid="pf-cf-icon" data-icon={`${set}:${index}`} className="shrink-0">
      {iconBody(set, index)}
    </svg>
  );
}

export interface GridGeometry {
  /** Marginea din stânga a coloanei, în px de grilă. */
  left: (col: number) => number;
  top: (row: number) => number;
}

export interface Placement {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** Cât ține ancora pe o axă în grila dată. */
function spanIn(anchor: DrawingAnchor, geo: GridGeometry, axis: 'col' | 'row'): number {
  const { from, to } = anchor;
  if (!from || !to) return 0;
  const at = axis === 'col' ? geo.left : geo.top;
  const off = axis === 'col' ? 'colOff' : 'rowOff';
  const clamped = (m: NonNullable<DrawingAnchor['from']>) => at(m[axis]) + Math.min(m[off], at(m[axis] + 1) - at(m[axis]));
  return clamped(to) - clamped(from);
}

/**
 * Locul din grilă: colțul stă în celula din fișier, mărimea e cea din Excel. La ancora „pe două celule”
 * mărimea urmează redimensionarea față de deschidere (`open` = aceeași ancoră în grila de atunci;
 * `full` = grila de atunci cu totul afișat, pentru ce era ascuns de tot).
 */
export function placeDrawing(
  anchor: DrawingAnchor,
  now: GridGeometry,
  open: { anchor: DrawingAnchor; geo: GridGeometry; full: GridGeometry },
): Placement {
  if (!anchor.from) return { left: anchor.x ?? 0, top: anchor.y ?? 0, width: anchor.width, height: anchor.height };
  const { from } = anchor;
  const left = now.left(from.col) + Math.min(from.colOff, now.left(from.col + 1) - now.left(from.col));
  const top = now.top(from.row) + Math.min(from.rowOff, now.top(from.row + 1) - now.top(from.row));
  let { width, height } = anchor;
  if (anchor.editAs === 'twoCell' && anchor.to) {
    const scaled = (axis: 'col' | 'row', size: number, full = size): number => {
      const [from, base] = [open.geo, open.full].map((geo) => spanIn(open.anchor, geo, axis));
      if (from > 0) return (size * spanIn(anchor, now, axis)) / from;
      return base > 0 ? (full * spanIn(anchor, now, axis)) / base : size;
    };
    width = scaled('col', width, anchor.full?.width);
    height = scaled('row', height, anchor.full?.height);
  }
  return { left, top, width, height };
}

const PT = 96 / 72;

function Shape({ shape }: { shape: DrawingShape }) {
  const empty = shape.paragraphs.every((p) => p.runs.every((r) => !r.text));
  return (
    <div
      className="w-full h-full overflow-hidden flex flex-col"
      style={{
        background: shape.fill,
        border: shape.line ? `${shape.lineWidth ?? 1}px ${shape.dashed ? 'dashed' : 'solid'} ${shape.line}` : undefined,
        borderRadius: shape.geometry === 'ellipse' ? '50%' : shape.geometry === 'roundRect' ? '12px' : undefined,
        justifyContent: shape.anchor === 'center' ? 'center' : shape.anchor === 'bottom' ? 'flex-end' : 'flex-start',
        padding: shape.inset.map((v) => `${v}px`).join(' ').replace(/^(\S+) (\S+) (\S+) (\S+)$/, '$2 $3 $4 $1'),
        // Fontul obișnuit din Office: cu altul, textul nu mai încape în forma desenată pentru el.
        fontFamily: 'Calibri, Carlito, sans-serif',
        color: shape.textColor ?? (shape.fill ? '#000000' : 'var(--pf-text)'),
        fontSize: `${11 * PT}px`,
        lineHeight: 1.2,
      }}
    >
      {!empty &&
        shape.paragraphs.map((p, i) => (
          <p
            key={i}
            className={`min-h-[1.2em] ${shape.noWrap ? 'whitespace-pre' : 'whitespace-pre-wrap'}`}
            style={{ textAlign: p.align }}
          >
            {p.runs.map((r, j) => (
              <span
                key={j}
                style={{
                  fontWeight: r.bold ? 700 : undefined,
                  fontStyle: r.italic ? 'italic' : undefined,
                  textDecorationLine: r.underline ? 'underline' : undefined,
                  color: r.color,
                  fontSize: r.size ? `${r.size * PT}px` : undefined,
                  fontFamily: r.font,
                }}
              >
                {r.text}
              </span>
            ))}
          </p>
        ))}
    </div>
  );
}

function Part({ part, box, url }: { part: DrawingPart; box: Placement; url: string | null | undefined }) {
  const width = part.w * box.width;
  const height = part.h * box.height;
  const transform = [
    part.rotation ? `rotate(${part.rotation}deg)` : '',
    part.flipH ? 'scaleX(-1)' : '',
    part.flipV ? 'scaleY(-1)' : '',
  ]
    .filter(Boolean)
    .join(' ');
  const crop = part.crop ?? { left: 0, top: 0, right: 0, bottom: 0 };
  const fullW = width / Math.max(0.01, 1 - crop.left - crop.right);
  const fullH = height / Math.max(0.01, 1 - crop.top - crop.bottom);
  return (
    <div
      className="absolute"
      style={{ left: part.x * box.width, top: part.y * box.height, width, height, transform: transform || undefined }}
    >
      {part.shape ? (
        <Shape shape={part.shape} />
      ) : url ? (
        <div className="relative w-full h-full overflow-hidden">
          <img
            src={url}
            alt=""
            draggable={false}
            decoding="async"
            data-testid="pf-sheet-image"
            className="absolute max-w-none"
            style={{ width: fullW, height: fullH, left: -crop.left * fullW, top: -crop.top * fullH }}
          />
        </div>
      ) : (
        <div
          data-testid="pf-sheet-image-missing"
          className="w-full h-full border border-dashed border-line-strong bg-surface-2/60 flex items-center justify-center text-[11px] text-ink-3 text-center overflow-hidden"
        >
          Imagine într-un format care nu poate fi afișat
        </div>
      )}
    </div>
  );
}

export function SheetDrawingView({
  drawing,
  place,
  urls,
}: {
  drawing: SheetDrawing;
  place: Placement;
  urls: Record<string, string | null>;
}) {
  return (
    <div
      data-testid="pf-sheet-drawing"
      className="absolute pointer-events-none z-[11]"
      style={{ left: place.left, top: place.top, width: place.width, height: place.height }}
    >
      {drawing.parts.map((part, i) => (
        <Part key={i} part={part} box={place} url={part.image ? urls[part.image] : undefined} />
      ))}
    </div>
  );
}
