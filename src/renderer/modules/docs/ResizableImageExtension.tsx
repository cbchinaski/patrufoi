import React, { useRef } from 'react';
import Image from '@tiptap/extension-image';
import { NodeSelection } from '@tiptap/pm/state';
import { NodeViewWrapper, ReactNodeViewRenderer } from '@tiptap/react';
import type { Editor, NodeViewProps } from '@tiptap/react';
import { Captions, Trash2 } from 'lucide-react';

export type ImageWrapMode = 'inline' | 'center' | 'left' | 'right';

function computeFigureNumber(editor: Editor, getPos: (() => number | undefined) | boolean): number {
  const currentPos = typeof getPos === 'function' ? getPos() : undefined;
  let count = 0;
  editor.state.doc.descendants((n, pos) => {
    if (n.type.name === 'image' && n.attrs.caption !== null && n.attrs.caption !== undefined) {
      if (typeof currentPos === 'number' && pos < currentPos) {
        count += 1;
      }
    }
    return true;
  });
  return count + 1;
}

const ResizableImageView: React.FC<NodeViewProps> = ({
  editor,
  getPos,
  node,
  selected,
  updateAttributes,
  deleteNode,
}) => {
  const imgRef = useRef<HTMLImageElement | null>(null);
  const captionInputRef = useRef<HTMLInputElement | null>(null);
  const wrap = (node.attrs.wrap as ImageWrapMode | undefined) ?? 'inline';
  const width = node.attrs.width as string | number | undefined;
  const caption = node.attrs.caption as string | null | undefined;
  const hasCaption = caption !== null && caption !== undefined;

  const toggleCaption = () => {
    if (hasCaption) {
      updateAttributes({ caption: null });
      return;
    }
    const figNum = computeFigureNumber(editor, getPos);
    updateAttributes({ caption: `Figura ${figNum}. ` });
    requestAnimationFrame(() => {
      captionInputRef.current?.focus();
    });
  };

  const getColumnWidth = (): number => {
    const editorHost = imgRef.current?.closest('.pf-doc-editor') as HTMLElement | null;
    if (editorHost && editorHost.clientWidth > 120) {
      const cs = window.getComputedStyle(editorHost);
      const padL = parseFloat(cs.paddingLeft) || 0;
      const padR = parseFloat(cs.paddingRight) || 0;
      return Math.max(120, Math.floor(editorHost.clientWidth - padL - padR));
    }
    return 602;
  };

  const applyWrapMode = (nextWrap: ImageWrapMode) => {
    updateAttributes({ wrap: nextWrap });
    const pos = typeof getPos === 'function' ? getPos() : undefined;
    if (typeof pos === 'number' && editor && !editor.isDestroyed) {
      const $pos = editor.state.doc.resolve(pos);
      const parent = $pos.parent;
      if (parent.type.name === 'paragraph' && parent.childCount === 1) {
        const parentPos = $pos.before($pos.depth);
        const nextAlign = nextWrap === 'center' ? 'center' : 'left';
        const tr = editor.state.tr.setNodeMarkup(parentPos, undefined, {
          ...parent.attrs,
          textAlign: nextAlign,
        });
        tr.setSelection(NodeSelection.create(tr.doc, pos));
        editor.view.dispatch(tr);
      }
    }
  };

  const applyPresetPercent = (pct: '25%' | '50%' | '75%' | '100%') => {
    const factor = Number(pct.replace('%', '')) / 100;
    const colW = getColumnWidth();
    const px = Math.max(60, Math.round(colW * factor));
    const pos = typeof getPos === 'function' ? getPos() : undefined;
    if (typeof pos === 'number' && editor && !editor.isDestroyed) {
      const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        width: `${px}px`,
      });
      tr.setSelection(NodeSelection.create(tr.doc, pos));
      editor.view.dispatch(tr);
    } else {
      updateAttributes({ width: `${px}px` });
    }
  };

  const startResize = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const img = imgRef.current;
    if (!img) return;

    const startX = e.clientX;
    const startWidth = img.getBoundingClientRect().width;
    const maxWidth = getColumnWidth();

    const onMove = (moveEvent: MouseEvent) => {
      const nextWidth = Math.max(
        60,
        Math.min(maxWidth, Math.round(startWidth + (moveEvent.clientX - startX))),
      );
      updateAttributes({ width: `${nextWidth}px` });
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const wrapperClass =
    wrap === 'left'
      ? 'pf-img-wrap-left'
      : wrap === 'right'
        ? 'pf-img-wrap-right'
        : wrap === 'center'
          ? 'pf-img-wrap-center'
          : 'pf-img-wrap-inline';

  const markdownMode = Boolean(
    (editor.storage as unknown as Record<string, unknown>).pfMarkdownMode,
  );
  const mdDisabledTitle = 'Nu există în Markdown — salvează ca .docx pentru această formatare';

  const resolvedWidthStyle = (() => {
    if (!width) return undefined;
    const s = String(width).trim();
    if (s.endsWith('%')) {
      const pct = parseFloat(s);
      if (Number.isFinite(pct) && pct > 0) {
        return `${Math.max(60, Math.round((getColumnWidth() * pct) / 100))}px`;
      }
    }
    return s;
  })();

  return (
    <NodeViewWrapper as="span" className={`pf-img-node ${wrapperClass}`} data-wrap={wrap}>
      <span
        style={{ width: resolvedWidthStyle }}
        className={`relative inline-block max-w-full align-top ${
          selected ? 'ring-2 ring-blue-500 rounded-xs' : ''
        }`}
      >
        {selected && (
          <div
            contentEditable={false}
            data-testid="pf-img-toolbar"
            onMouseDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
            }}
            className="no-print absolute -top-10 left-0 z-20 flex items-center gap-1 bg-slate-900 text-white text-[11px] px-2 py-1 rounded-md shadow-lg whitespace-nowrap"
          >
            <button
              type="button"
              disabled={markdownMode}
              onClick={() => applyWrapMode('inline')}
              className={`px-1.5 py-0.5 rounded cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${wrap === 'inline' ? 'bg-blue-600' : 'hover:bg-slate-700'}`}
              title={markdownMode ? mdDisabledTitle : 'În linie / aliniat la stânga'}
            >
              În linie
            </button>
            <button
              type="button"
              disabled={markdownMode}
              onClick={() => applyWrapMode('center')}
              className={`px-1.5 py-0.5 rounded cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${wrap === 'center' ? 'bg-blue-600' : 'hover:bg-slate-700'}`}
              title={markdownMode ? mdDisabledTitle : 'Centrat (bloc)'}
            >
              Centrat
            </button>
            <span className="h-3.5 w-px bg-slate-600 mx-0.5" />
            {(['25%', '50%', '75%', '100%'] as const).map((pct) => (
              <button
                key={pct}
                type="button"
                disabled={markdownMode}
                title={markdownMode ? mdDisabledTitle : undefined}
                onClick={() => applyPresetPercent(pct)}
                className={`px-1 py-0.5 rounded cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${width === pct ? 'bg-blue-600' : 'hover:bg-slate-700'}`}
              >
                {pct}
              </button>
            ))}
            <span className="h-3.5 w-px bg-slate-600 mx-0.5" />
            <button
              type="button"
              onClick={toggleCaption}
              data-testid="pf-img-caption-btn"
              className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded cursor-pointer ${
                hasCaption ? 'bg-blue-600' : 'hover:bg-slate-700'
              }`}
              title={hasCaption ? 'Elimină legenda' : 'Adaugă legendă (Figura 1. …)'}
            >
              <Captions className="w-3.5 h-3.5" />
              <span>Legendă</span>
            </button>
            <span className="h-3.5 w-px bg-slate-600 mx-0.5" />
            <button
              type="button"
              onClick={() => deleteNode()}
              className="p-0.5 rounded text-red-300 hover:bg-red-900/60 cursor-pointer"
              title="Șterge imaginea"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          </div>
        )}

        <figure className="m-0 block w-full">
          <img
            ref={imgRef}
            src={node.attrs.src as string}
            alt={(node.attrs.alt as string | undefined) ?? ''}
            onLoad={(e) => {
              const el = e.currentTarget;
              if (
                el.naturalWidth > 0 &&
                el.naturalHeight > 0 &&
                (!node.attrs.naturalWidth || !node.attrs.naturalHeight)
              ) {
                const pos = typeof getPos === 'function' ? getPos() : undefined;
                if (typeof pos === 'number' && editor && !editor.isDestroyed) {
                  const tr = editor.state.tr
                    .setNodeMarkup(pos, undefined, {
                      ...node.attrs,
                      naturalWidth: el.naturalWidth,
                      naturalHeight: el.naturalHeight,
                    })
                    .setMeta('addToHistory', false)
                    .setMeta('pfSilentAttrSync', true);
                  editor.view.dispatch(tr);
                }
              }
            }}
            style={{
              width: resolvedWidthStyle ? '100%' : undefined,
              maxWidth: '100%',
              height: 'auto',
              display: 'block',
            }}
            draggable={false}
          />
          {hasCaption && (
            <figcaption className="mt-1 w-full text-center text-xs italic text-slate-600">
              <input
                ref={captionInputRef}
                type="text"
                data-testid="pf-img-caption-input"
                value={caption ?? ''}
                onChange={(e) => updateAttributes({ caption: e.target.value })}
                onMouseDown={(e) => e.stopPropagation()}
                onClick={(e) => e.stopPropagation()}
                onKeyDown={(e) => e.stopPropagation()}
                placeholder="Figura 1. Descriere…"
                className="w-full bg-transparent text-center text-xs italic text-slate-600 border-b border-transparent focus:border-blue-500 focus:outline-none px-1 py-0.5"
              />
            </figcaption>
          )}
        </figure>

        {selected && (
          <span
            contentEditable={false}
            data-testid="pf-img-resize-handle"
            onMouseDown={startResize}
            title="Trage pentru a redimensiona imaginea"
            className="no-print absolute -right-1.5 -bottom-1.5 w-3.5 h-3.5 bg-blue-600 border-2 border-white rounded-xs cursor-nwse-resize shadow"
          />
        )}
      </span>
    </NodeViewWrapper>
  );
};

export const ResizableImageExtension = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      width: {
        default: null,
        parseHTML: (element) => element.getAttribute('width') || element.style.width || null,
        renderHTML: (attributes) => {
          if (!attributes.width) return {};
          return { width: attributes.width, style: `width: ${attributes.width}` };
        },
      },
      wrap: {
        default: 'inline',
        parseHTML: (element) => element.getAttribute('data-wrap') || 'inline',
        renderHTML: (attributes) => {
          const w = (attributes.wrap as ImageWrapMode | undefined) ?? 'inline';
          return { 'data-wrap': w };
        },
      },
      naturalWidth: {
        default: null,
        parseHTML: (element) => {
          const v = Number(element.getAttribute('data-natural-width'));
          return Number.isFinite(v) && v > 0 ? v : null;
        },
        renderHTML: (attributes) =>
          attributes.naturalWidth ? { 'data-natural-width': String(attributes.naturalWidth) } : {},
      },
      naturalHeight: {
        default: null,
        parseHTML: (element) => {
          const v = Number(element.getAttribute('data-natural-height'));
          return Number.isFinite(v) && v > 0 ? v : null;
        },
        renderHTML: (attributes) =>
          attributes.naturalHeight ? { 'data-natural-height': String(attributes.naturalHeight) } : {},
      },
      caption: {
        default: null,
        parseHTML: (element) => element.getAttribute('data-caption'),
        renderHTML: (attributes) =>
          attributes.caption !== null && attributes.caption !== undefined
            ? { 'data-caption': String(attributes.caption) }
            : {},
      },
      // Imaginea din fișier pe care n-o putem desena (EMF, WMF): se scrie înapoi la salvare.
      original: {
        default: null,
        parseHTML: (element) => element.getAttribute('data-pf-original'),
        renderHTML: (attributes) =>
          attributes.original ? { 'data-pf-original': String(attributes.original) } : {},
      },
      mdSrc: {
        default: null,
        parseHTML: (element) => element.getAttribute('data-md-src'),
        renderHTML: (attributes) =>
          attributes.mdSrc ? { 'data-md-src': String(attributes.mdSrc) } : {},
      },
    };
  },

  addNodeView() {
    return ReactNodeViewRenderer(ResizableImageView);
  },
});
