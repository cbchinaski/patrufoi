import React, { useEffect, useRef, useState } from 'react';
import { EditorContent, useEditor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import Underline from '@tiptap/extension-underline';
import TextStyle from '@tiptap/extension-text-style';
import Color from '@tiptap/extension-color';
import FontFamily from '@tiptap/extension-font-family';
import TextAlign from '@tiptap/extension-text-align';
import Placeholder from '@tiptap/extension-placeholder';
import type { Editor } from '@tiptap/react';
import { ImagePlus, Move, Trash2 } from 'lucide-react';
import type { SlideBox, SlideShapeBox, SlideTableBox, SlideTextBox } from '@shared/types';
import { fixCedillaDiacritics } from '@shared/diacritics';
import { slideHtmlForDisplay, smallestExplicitFontPx } from '@shared/slide-text';
import { FontSizeExtension } from '../docs/FontSizeExtension';
import { SlideBoxEmptyKeymap, SlideBoxShapeExtension } from './slide-box-shape';
import { SlideBulletExtension, SlideCapsExtension, SlideIndentExtension } from './SlideCapsExtension';
import { SLIDE_HEIGHT, SLIDE_WIDTH, type SlideThemeSpec } from './slides-model';
import { SlideImageView, SlideObject, SlideTableView, boxTransform, cellFontPx } from './SlideObjectView';
import { moveLimits, resizeRotated } from './slide-geometry';
import { ArtShape, artTextPadding } from './ShapeArt';

/** Umplerea și conturul unei casete cu text (planșă, miniatură, prezentare, tipărire). */
export function textBoxLookStyle(box: SlideTextBox): React.CSSProperties {
  // Forma din fișier e desenată de `ArtShape`, în spatele textului.
  if (box.art) return {};
  return {
    ...(box.fillColor ? { backgroundColor: box.fillColor } : {}),
    // outline, nu border: conturul nu mută textul.
    ...(box.strokeColor
      ? { outline: `${box.strokeWidth ?? 1}px solid ${box.strokeColor}`, outlineOffset: `-${box.strokeWidth ?? 1}px` }
      : {}),
    ...(box.fillColor || box.strokeColor
      ? {
          borderRadius:
            box.geometry === 'ellipse' ? '50%' : box.geometry === 'roundRect' ? `${box.cornerRadius ?? 16}px` : 0,
        }
      : {}),
  };
}

/** Clasele unei casete al cărei text nu se rupe pe rânduri (planșă, miniatură, prezentare, tipărire). */
export function textBoxWrapClass(box: SlideTextBox): string {
  return box.noWrap ? ` pf-nowrap${box.anchorCtr ? ' pf-anchor-ctr' : ''}` : '';
}

/** Marginile din fișier ale unei casete importate; fără ele, cele implicite ale locului în care se desenează. */
export function textBoxPadding(box: SlideTextBox): string | undefined {
  if (box.art) return artTextPadding(box);
  return box.insets?.map((px) => `${px}px`).join(' ');
}

/** Interlinia unei casete importate și mărimea de bază care o face să se vadă. Se aplică după stilul rolului. */
export function textBoxTypeStyle(box: SlideTextBox): React.CSSProperties {
  const bullets = box.bulletIndent
    ? ({ '--pf-bullet-indent': `${box.bulletIndent}px` } as React.CSSProperties)
    : {};
  if (!box.lineHeight) return bullets;
  const base = smallestExplicitFontPx(box.html);
  // Cu fontul rolului în spatele unui text în alt font, rândul ar ieși mai înalt decât în PowerPoint.
  const font = box.html.match(/font-family:\s*([^;"]*(?:&quot;[^;"]*)*)/)?.[1]?.replace(/&quot;/g, '"');
  return {
    ...bullets,
    lineHeight: box.lineHeight,
    ...(base ? { fontSize: `${base}px` } : {}),
    ...(font ? { fontFamily: font } : {}),
  };
}

export const SlideShapeSvg: React.FC<{ box: SlideShapeBox; hideText?: boolean }> = ({
  box,
  hideText = false,
}) => {
  const instanceId = React.useId().replace(/[^a-zA-Z0-9_-]/g, '');
  const stroke = box.strokeColor === 'none' ? 'none' : (box.strokeColor ?? '#0b57d0');
  const fill = box.fillColor === 'none' ? 'transparent' : (box.fillColor ?? 'transparent');
  const strokeWidth = Math.max(1, Math.min(8, box.strokeWidth ?? 3));
  const w = box.lineEnds ? Math.max(1, box.w) : Math.max(20, box.w);
  const h = box.lineEnds ? Math.max(1, box.h) : Math.max(20, box.h);
  const markerId = `pf-arrow-${box.id.replace(/[^a-zA-Z0-9_-]/g, '')}-${instanceId}`;
  const isLine = box.shape === 'line' || box.shape === 'arrow';
  const lineColor = stroke === 'none' ? '#0b57d0' : stroke;
  const showText =
    !hideText && (box.shape === 'rect' || box.shape === 'circle') && Boolean(box.text);

  const text = showText && (
    <div className="absolute inset-0 flex items-center justify-center p-4 pointer-events-none">
      <div className="w-full text-center text-[20px] font-medium whitespace-pre-wrap break-words leading-snug">
        {box.text}
      </div>
    </div>
  );
  if (box.art) {
    return (
      <>
        <ArtShape box={box} />
        {text}
      </>
    );
  }

  return (
    <>
    <svg
      viewBox={`0 0 ${w} ${h}`}
      preserveAspectRatio="none"
      className="w-full h-full pointer-events-none select-none overflow-visible"
    >
      {box.shape === 'rect' && (
        <rect
          x={4}
          y={4}
          width={Math.max(4, w - 8)}
          height={Math.max(4, h - 8)}
          rx={box.cornerRadius ?? 8}
          fill={fill}
          stroke={stroke}
          strokeWidth={strokeWidth}
        />
      )}
      {box.shape === 'circle' && (
        <ellipse
          cx={w / 2}
          cy={h / 2}
          rx={Math.max(4, w / 2 - 4)}
          ry={Math.max(4, h / 2 - 4)}
          fill={fill}
          stroke={stroke}
          strokeWidth={strokeWidth}
        />
      )}
      {isLine && (box.lineEnds || box.headArrow) && (
        <>
          <defs>
            <marker id={markerId} markerWidth="6" markerHeight="6" refX="4.5" refY="3" orient="auto-start-reverse">
              <path d="M 0 0.5 L 5.5 3 L 0 5.5 z" fill={lineColor} />
            </marker>
          </defs>
          <line
            data-testid="pf-slide-line"
            x1={box.lineEnds ? box.lineEnds[0] * w : 6}
            y1={box.lineEnds ? box.lineEnds[1] * h : h / 2}
            x2={box.lineEnds ? box.lineEnds[2] * w : Math.max(10, w - 6)}
            y2={box.lineEnds ? box.lineEnds[3] * h : h / 2}
            stroke={lineColor}
            strokeWidth={strokeWidth}
            strokeLinecap="round"
            markerStart={box.headArrow ? `url(#${markerId})` : undefined}
            markerEnd={box.shape === 'arrow' ? `url(#${markerId})` : undefined}
          />
        </>
      )}
      {box.shape === 'line' && !box.lineEnds && !box.headArrow && (
        <line
          x1={6}
          y1={h / 2}
          x2={Math.max(10, w - 6)}
          y2={h / 2}
          stroke={stroke === 'none' ? '#0b57d0' : stroke}
          strokeWidth={strokeWidth}
          strokeLinecap="round"
        />
      )}
      {box.shape === 'arrow' && !box.lineEnds && !box.headArrow && (
        <>
          <defs>
            <marker
              id={markerId}
              markerWidth="10"
              markerHeight="10"
              refX="8"
              refY="5"
              orient="auto"
            >
              <path d="M 0 1 L 9 5 L 0 9 z" fill={stroke === 'none' ? '#0b57d0' : stroke} />
            </marker>
          </defs>
          <line
            x1={6}
            y1={h / 2}
            x2={Math.max(16, w - 12)}
            y2={h / 2}
            stroke={stroke === 'none' ? '#0b57d0' : stroke}
            strokeWidth={strokeWidth}
            strokeLinecap="round"
            markerEnd={`url(#${markerId})`}
          />
        </>
      )}
    </svg>
    {text}
    </>
  );
};

function withCellHtml(box: SlideTableBox, row: number, col: number, html: string): SlideTableBox['rows'] {
  return box.rows.map((r, i) =>
    i === row ? { ...r, cells: r.cells.map((cell, j) => (j === col ? { ...cell, html } : cell)) } : r,
  );
}

/** Editorul unei celule de tabel: aceleași comenzi de text ca o casetă. */
const CellEditor: React.FC<{
  html: string;
  onChange: (html: string) => void;
  onActiveEditor: (editor: Editor | null) => void;
  onExit: () => void;
  fontPx: number;
}> = ({ html, onChange, onActiveEditor, onExit, fontPx }) => {
  const editor = useEditor({
    extensions: [
      StarterKit,
      Underline,
      TextStyle,
      FontSizeExtension,
      SlideCapsExtension,
      SlideIndentExtension,
      SlideBulletExtension,
      Color,
      FontFamily,
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
    ],
    content: html,
    // Spațiile de la începutul rândului (cod, aliniere) sunt ale textului.
    parseOptions: { preserveWhitespace: true },
    autofocus: 'end',
    editorProps: {
      attributes: { class: 'pf-slide-tiptap outline-none w-full', spellcheck: 'true' },
      transformPastedText: (text) => fixCedillaDiacritics(text),
      transformPastedHTML: (pasted) => fixCedillaDiacritics(pasted),
    },
    onFocus: ({ editor: ed }) => onActiveEditor(ed),
    onUpdate: ({ editor: ed }) => onChange(ed.getHTML()),
  });

  useEffect(() => {
    if (editor) onActiveEditor(editor);
    return () => onActiveEditor(null);
  }, [editor, onActiveEditor]);

  return (
    <div
      data-testid="pf-slide-cell-editor"
      style={{ fontSize: fontPx }}
      onMouseDown={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onExit();
      }}
    >
      <EditorContent editor={editor} />
    </div>
  );
};

interface SlideBoxItemProps {
  box: SlideBox;
  themeSpec: SlideThemeSpec;
  scale: number;
  /** Înălțimea slide-ului în px (720 la 16:9). */
  slideHeight?: number;
  selected: boolean;
  onSelect: () => void;
  onActiveEditor: (editor: Editor | null) => void;
  onChangeBox: (patch: Partial<SlideBox>) => void;
  /** Prima mișcare dintr-o tragere (mutare sau redimensionare): de aici începe un pas de Undo. */
  onGestureStart?: () => void;
  onDelete: () => void;
  onPickImageForSlot?: (slotId: string) => void;
}

const MIN_W = 120;
const MIN_H = 52;

function clamp(val: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, val));
}

function boxRoleStyle(box: SlideBox, themeSpec: SlideThemeSpec): React.CSSProperties {
  const isText = box.kind === 'text';
  return isText && box.kind === 'text' && box.role === 'title'
      ? {
          color: themeSpec.titleColor,
          fontSize: '42px',
          fontWeight: box.plainTitle ? 400 : 700,
          lineHeight: 1.18,
          fontFamily: themeSpec.fontFamily,
        }
      : isText && box.kind === 'text' && box.role === 'subtitle'
        ? {
            color: themeSpec.textColor,
            fontSize: '26px',
            lineHeight: 1.35,
            fontFamily: themeSpec.fontFamily,
          }
        : {
            color: themeSpec.textColor,
            fontSize: '24px',
            lineHeight: 1.4,
            fontFamily: themeSpec.fontFamily,
          };
}

export const SlideBoxItem: React.FC<SlideBoxItemProps> = ({
  box,
  themeSpec,
  scale,
  slideHeight = SLIDE_HEIGHT,
  selected,
  onSelect,
  onActiveEditor,
  onChangeBox,
  onGestureStart,
  onDelete,
  onPickImageForSlot,
}) => {
  const isText = box.kind === 'text';
  const [editingShapeText, setEditingShapeText] = useState(false);
  const shapeInputRef = useRef<HTMLTextAreaElement | null>(null);
  const placeholderText = isText ? (box.placeholder ?? '') : '';
  const lastHtmlRef = useRef<string>(isText ? box.html : '');
  const [editingCell, setEditingCell] = useState<{ row: number; col: number } | null>(null);

  useEffect(() => {
    if (!selected) setEditingCell(null);
  }, [selected]);

  const editor = useEditor(
    {
      extensions: [
        StarterKit,
        Underline,
        TextStyle,
        FontSizeExtension,
        SlideCapsExtension,
        SlideIndentExtension,
        SlideBulletExtension,
      SlideBulletExtension,
        Color,
        FontFamily,
        TextAlign.configure({ types: ['heading', 'paragraph'] }),
        SlideBoxEmptyKeymap,
        SlideBoxShapeExtension,
        ...(placeholderText
          ? [
              Placeholder.configure({
                includeChildren: true,
                showOnlyCurrent: false,
                placeholder: ({ node, pos }) => {
                  if (
                    node.type.name === 'bulletList' ||
                    node.type.name === 'orderedList' ||
                    node.type.name === 'listItem'
                  ) {
                    return '';
                  }
                  return pos <= 2 ? placeholderText : '';
                },
              }),
            ]
          : []),
      ],
      content: isText ? box.html : '',
      parseOptions: { preserveWhitespace: true },
      editable: isText,
      editorProps: {
        attributes: {
          class: `pf-slide-tiptap outline-none w-full h-full${
            isText && box.valign === 'bottom'
              ? ' flex flex-col justify-end'
              : isText && box.valign === 'middle'
                ? ' flex flex-col justify-center'
                : ''
          }`,
          spellcheck: 'true',
        },
        transformPastedText: (text) => fixCedillaDiacritics(text),
        transformPastedHTML: (html) => fixCedillaDiacritics(html),
      },
      onFocus: ({ editor: ed }) => {
        onSelect();
        onActiveEditor(ed);
      },
      onUpdate: ({ editor: ed }) => {
        if (!isText) return;
        const html = ed.getHTML();
        lastHtmlRef.current = html;
        onChangeBox({ html });
      },
    },
    [box.id, isText, isText ? box.valign : undefined],
  );

  useEffect(() => {
    if (box.kind !== 'text' || !editor) return;
    if (box.html !== lastHtmlRef.current) {
      lastHtmlRef.current = box.html;
      if (editor.getHTML() !== box.html) {
        editor.commands.setContent(box.html, false, { preserveWhitespace: true });
      }
    }
  }, [box, editor]);

  useEffect(() => {
    if (selected && isText && editor) {
      onActiveEditor(editor);
    }
  }, [selected, isText, editor, onActiveEditor]);

  const startDrag = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    onSelect();
    const startX = e.clientX;
    const startY = e.clientY;
    const origX = box.x;
    const origY = box.y;
    const invScale = scale > 0 ? 1 / scale : 1;
    let moved = false;
    const limits = moveLimits(box, SLIDE_WIDTH, slideHeight);

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) * invScale;
      const dy = (ev.clientY - startY) * invScale;
      if (!moved) {
        if (dx === 0 && dy === 0) return;
        moved = true;
        onGestureStart?.();
      }
      onChangeBox({
        x: Math.round(clamp(origX + dx, limits.minX, limits.maxX)),
        y: Math.round(clamp(origY + dy, limits.minY, limits.maxY)),
      });
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  useEffect(() => {
    if (!selected && editingShapeText) {
      setEditingShapeText(false);
    }
  }, [selected, editingShapeText]);

  useEffect(() => {
    if (editingShapeText) {
      shapeInputRef.current?.focus();
    }
  }, [editingShapeText]);

  const startResize = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    onSelect();
    const startX = e.clientX;
    const startY = e.clientY;
    const origW = box.w;
    const origH = box.h;
    const ratio = origH > 0 ? origW / origH : 1;
    const keepAspect = box.kind === 'image' && Boolean(box.src);
    const invScale = scale > 0 ? 1 / scale : 1;
    let moved = false;

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) * invScale;
      const dy = (ev.clientY - startY) * invScale;
      if (!moved) {
        if (dx === 0 && dy === 0) return;
        moved = true;
        onGestureStart?.();
      }
      if (box.rot) {
        onChangeBox(resizeRotated(box, dx, dy, MIN_W, MIN_H, keepAspect));
        return;
      }
      if (keepAspect) {
        let nextW = Math.round(clamp(origW + dx, MIN_W, SLIDE_WIDTH - box.x));
        let nextH = Math.round(nextW / ratio);
        if (nextH < MIN_H) {
          nextH = MIN_H;
          nextW = Math.round(nextH * ratio);
        }
        if (box.y + nextH > slideHeight) {
          nextH = slideHeight - box.y;
          nextW = Math.round(nextH * ratio);
        }
        onChangeBox({ w: nextW, h: nextH });
      } else {
        // Obiectele mici (din grupurile desfăcute) nu sar la mărimea minimă când sunt apucate.
        onChangeBox({
          w: Math.round(clamp(origW + dx, Math.min(MIN_W, origW), Math.max(origW, SLIDE_WIDTH - box.x))),
          h: Math.round(clamp(origH + dy, Math.min(MIN_H, origH), Math.max(origH, slideHeight - box.y))),
        });
      }
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const roleStyle = boxRoleStyle(box, themeSpec);

  return (
    <div
      data-testid="pf-slide-box"
      onMouseDown={(e) => {
        e.stopPropagation();
        onSelect();
      }}
      style={{
        left: `${box.x}px`,
        top: `${box.y}px`,
        width: `${box.w}px`,
        height: `${box.h}px`,
        transform: boxTransform(box),
        ...roleStyle,
        ...(box.kind === 'text' ? { ...textBoxLookStyle(box), ...textBoxTypeStyle(box) } : {}),
      }}
      className={`absolute rounded-md transition-shadow ${
        selected
          ? 'ring-2 ring-blue-500 shadow-sm'
          : 'hover:ring-1 hover:ring-blue-400/50'
      }`}
    >
      {selected && (
        <div
          className="no-print absolute -top-8 left-0 z-20 flex items-center gap-1 px-1.5 py-0.5 rounded bg-slate-900 text-white text-[11px] shadow"
          onMouseDown={(e) => e.stopPropagation()}
        >
          <button
            type="button"
            onMouseDown={startDrag}
            title="Trage pentru a muta caseta"
            className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded hover:bg-slate-700 cursor-move"
          >
            <Move className="w-3 h-3" />
            <span>Mută</span>
          </button>
          <button
            type="button"
            onClick={onDelete}
            title="Șterge caseta"
            className="p-1 rounded text-red-300 hover:bg-red-900/60 cursor-pointer"
            aria-label="Șterge caseta"
          >
            <Trash2 className="w-3 h-3" />
          </button>
        </div>
      )}

      {isText && box.art ? <ArtShape box={box} /> : null}
      {isText ? (
        <div
          className={`relative w-full h-full px-3 py-2 ${box.showOverflow ? 'overflow-visible' : 'overflow-hidden'}${textBoxWrapClass(box)}`}
          style={{ padding: textBoxPadding(box) }}
        >
          <EditorContent editor={editor} className="w-full h-full" />
        </div>
      ) : box.kind === 'shape' ? (
        <div
          className="relative w-full h-full"
          onDoubleClick={(e) => {
            if (box.shape === 'rect' || box.shape === 'circle') {
              e.stopPropagation();
              onSelect();
              setEditingShapeText(true);
            }
          }}
        >
          <SlideShapeSvg box={box} hideText />
          {(box.shape === 'rect' || box.shape === 'circle') && (
            <div className="absolute inset-0 flex items-center justify-center p-4">
              {editingShapeText ? (
                <textarea
                  ref={shapeInputRef}
                  data-testid="pf-shape-text-input"
                  value={box.text ?? ''}
                  onChange={(e) => onChangeBox({ text: e.target.value } as Partial<SlideBox>)}
                  onMouseDown={(e) => e.stopPropagation()}
                  onKeyDown={(e) => {
                    e.stopPropagation();
                    if (e.key === 'Escape') {
                      setEditingShapeText(false);
                    }
                  }}
                  onBlur={() => setEditingShapeText(false)}
                  placeholder="Scrie text…"
                  className="w-full h-full resize-none bg-transparent text-center text-[20px] font-medium outline-none leading-snug"
                  style={{ color: themeSpec.textColor }}
                />
              ) : box.text ? (
                <div
                  data-testid="pf-shape-text"
                  className="w-full text-center text-[20px] font-medium whitespace-pre-wrap break-words pointer-events-none leading-snug"
                  style={{ color: themeSpec.textColor }}
                >
                  {box.text}
                </div>
              ) : null}
            </div>
          )}
        </div>
      ) : box.kind === 'table' ? (
        <SlideTableView
          box={box}
          onCellDoubleClick={(row, col) => {
            onSelect();
            setEditingCell({ row, col });
          }}
          renderCell={(row, col) =>
            editingCell?.row === row && editingCell.col === col ? (
              <CellEditor
                key={`${row}-${col}`}
                fontPx={cellFontPx(box, box.rows[row].cells[col])}
                html={box.rows[row].cells[col].html}
                onChange={(html) => onChangeBox({ rows: withCellHtml(box, row, col, html) } as Partial<SlideBox>)}
                onActiveEditor={onActiveEditor}
                onExit={() => setEditingCell(null)}
              />
            ) : null
          }
        />
      ) : box.kind !== 'image' ? (
        <SlideObject box={box} />
      ) : !box.src ? (
        <button
          type="button"
          data-testid="pf-slide-image-slot"
          onClick={(e) => {
            e.stopPropagation();
            onPickImageForSlot?.(box.id);
          }}
          className="w-full h-full rounded-lg border-2 border-dashed border-slate-400/70 bg-slate-100/60 dark:bg-slate-800/40 hover:border-blue-500 hover:bg-blue-50/40 flex flex-col items-center justify-center gap-3 text-slate-500 dark:text-slate-300 cursor-pointer transition"
        >
          <ImagePlus className="w-12 h-12 opacity-75" />
          <span className="text-xl font-medium">Adaugă imagine</span>
        </button>
      ) : (
        <SlideImageView box={box} className="w-full h-full object-contain pointer-events-none select-none" />
      )}

      {selected && (
        <span
          onMouseDown={startResize}
          title="Trage pentru a redimensiona caseta"
          className="no-print absolute -right-1.5 -bottom-1.5 w-3.5 h-3.5 bg-blue-600 border-2 border-white rounded-xs cursor-nwse-resize shadow"
        />
      )}
    </div>
  );
};

/** Peste atâtea casete, cele de text și formele primesc editorul abia când sunt atinse. */
export const HEAVY_SLIDE_BOXES = 40;

/**
 * O casetă de pe planșă. Pe un slide cu sute de forme un editor pentru fiecare face trecerea între
 * slide-uri să dureze secunde; până la prima atingere caseta e doar desenată.
 */
export const SlideBoardBox: React.FC<SlideBoxItemProps & { lazy: boolean }> = ({ lazy, ...props }) => {
  const [awake, setAwake] = useState(false);
  const { box, themeSpec } = props;
  const sleeps = lazy && !awake && !props.selected && (box.kind === 'text' || box.kind === 'shape');
  if (!sleeps) return <SlideBoxItem {...props} />;
  return (
    <div
      data-testid="pf-slide-box"
      onPointerEnter={() => setAwake(true)}
      onMouseDown={(e) => {
        e.stopPropagation();
        props.onSelect();
      }}
      style={{
        left: `${box.x}px`,
        top: `${box.y}px`,
        width: `${box.w}px`,
        height: `${box.h}px`,
        transform: boxTransform(box),
        ...boxRoleStyle(box, themeSpec),
        ...(box.kind === 'text' ? { ...textBoxLookStyle(box), ...textBoxTypeStyle(box) } : {}),
      }}
      className="absolute rounded-md"
    >
      {box.kind === 'text' ? (
        <>
          {box.art ? <ArtShape box={box} /> : null}
          <div
            className={`relative w-full h-full px-3 py-2 ${box.showOverflow ? 'overflow-visible' : 'overflow-hidden'}${textBoxWrapClass(box)}`}
            style={{ padding: textBoxPadding(box) }}
          >
            <div
              className={`pf-slide-html w-full h-full${box.valign === 'bottom' ? ' flex flex-col justify-end' : box.valign === 'middle' ? ' flex flex-col justify-center' : ''}`}
              dangerouslySetInnerHTML={{ __html: slideHtmlForDisplay(box.html) }}
            />
          </div>
        </>
      ) : box.kind === 'shape' ? (
        <div className="relative w-full h-full">
          <SlideShapeSvg box={box} />
        </div>
      ) : null}
    </div>
  );
};
