import { Extension } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { EditorView } from '@tiptap/pm/view';
import type { Node as PMNode } from '@tiptap/pm/model';
import type { PageNumberAlign, PageNumberFormat, PageNumberPosition } from '@shared/types';
import { fontCss, type DocBandStyle, type DocFlow } from '@shared/doc-style';

export interface PaginationOptions {
  pageHeight: number;
  marginTop: number;
  marginBottom: number;
  marginLeft: number;
  marginRight: number;
  gapHeight: number;
  headerText: string;
  footerText: string;
  showPageNumbers: boolean;
  pageNumberPosition: PageNumberPosition;
  pageNumberFormat: PageNumberFormat;
  pageNumberAlign: PageNumberAlign;
  hideFirstPageNumber: boolean;
  headerStyle?: DocBandStyle;
  footerStyle?: DocBandStyle;
  /** Distanța antetului și a subsolului de marginea foii, în pixeli. */
  headerDistance?: number;
  footerDistance?: number;
  /** La documentele din Word marginile vecine se suprapun, deci nu se adună. */
  collapseMargins?: boolean;
  onPageCountChange?: (count: number) => void;
}

interface PaginationPluginState {
  decorations: DecorationSet;
  refreshTick: number;
  headingPages: Record<number, number>;
}

export const paginationPluginKey = new PluginKey<PaginationPluginState>('pfPagination');

interface PageBreakPoint {
  pos: number;
  fillerHeight: number;
  pageNumber: number;
  isManual?: boolean;
  inset?: { left: number; right: number };
}

export function formatPageNumberLabel(
  pageNumber: number,
  totalPages: number,
  format: PageNumberFormat,
): string {
  if (format === 'number') return `${pageNumber}`;
  if (format === 'page-n-of-total') return `Pagina ${pageNumber} din ${totalPages}`;
  return `Pagina ${pageNumber}`;
}

function alignToJustify(align: PageNumberAlign): string {
  if (align === 'left') return 'flex-start';
  if (align === 'right') return 'flex-end';
  return 'center';
}

export function applyBandTextStyle(el: HTMLElement, style: DocBandStyle | undefined): void {
  if (!style) return;
  if (style.font) el.style.fontFamily = fontCss(style.font);
  if (style.sizePt) el.style.fontSize = `${style.sizePt}pt`;
  el.style.color = style.color ?? '#000000';
}

function composeBandText(
  customText: string,
  pageNumber: number,
  totalPages: number,
  includeNumber: boolean,
  options: PaginationOptions,
): string {
  if (options.hideFirstPageNumber && pageNumber === 1) return '';
  const numLabel = includeNumber
    ? formatPageNumberLabel(pageNumber, totalPages, options.pageNumberFormat)
    : '';
  if (customText && numLabel) return `${customText}   —   ${numLabel}`;
  return customText || numLabel;
}

function createBreakWidget(
  fillerHeight: number,
  pageNumber: number,
  totalPages: number,
  options: PaginationOptions,
  isManual = false,
  inset = { left: 0, right: 0 },
): HTMLElement {
  const wrapper = document.createElement('div');
  wrapper.className = 'pf-page-break-widget';
  wrapper.contentEditable = 'false';
  // În listă, banda iese din retragerea elementului.
  wrapper.style.marginLeft = `${-inset.left}px`;
  wrapper.style.marginRight = `${-inset.right}px`;
  wrapper.style.textIndent = '0';
  if (isManual) {
    wrapper.dataset.manualBreakWidget = 'true';
  }

  if (fillerHeight > 0) {
    const filler = document.createElement('div');
    filler.className = 'pf-page-filler';
    filler.style.height = `${Math.round(fillerHeight)}px`;
    wrapper.appendChild(filler);
  }

  // Bottom margin & footer of current page (pageNumber)
  const footerBand = document.createElement('div');
  footerBand.className = 'pf-page-footer-band';
  footerBand.style.height = `${options.marginBottom}px`;
  footerBand.style.paddingBottom = `${options.footerDistance ?? 18}px`;
  footerBand.style.marginLeft = `-${options.marginLeft}px`;
  footerBand.style.marginRight = `-${options.marginRight}px`;
  footerBand.style.paddingLeft = `${options.marginLeft}px`;
  footerBand.style.paddingRight = `${options.marginRight}px`;
  const footerHasNum = options.showPageNumbers && options.pageNumberPosition === 'footer';
  footerBand.style.justifyContent = footerHasNum
    ? alignToJustify(options.pageNumberAlign)
    : alignToJustify(options.footerStyle?.align ?? 'center');

  const footerStr = composeBandText(options.footerText, pageNumber, totalPages, footerHasNum, options);
  if (footerStr) {
    const footerContent = document.createElement('div');
    footerContent.className = 'pf-page-footer-text';
    footerContent.textContent = footerStr;
    applyBandTextStyle(footerContent, options.footerStyle);
    footerBand.appendChild(footerContent);
  }
  wrapper.appendChild(footerBand);

  // Grey gap between physical pages
  const gap = document.createElement('div');
  gap.className = 'pf-page-gap';
  gap.style.height = `${options.gapHeight}px`;
  gap.style.marginLeft = `-${options.marginLeft}px`;
  gap.style.marginRight = `-${options.marginRight}px`;
  wrapper.appendChild(gap);

  // Top margin & header of next page (pageNumber + 1)
  const nextPage = pageNumber + 1;
  const headerBand = document.createElement('div');
  headerBand.className = 'pf-page-header-band';
  headerBand.style.height = `${options.marginTop}px`;
  headerBand.style.paddingTop = `${options.headerDistance ?? 18}px`;
  headerBand.style.marginLeft = `-${options.marginLeft}px`;
  headerBand.style.marginRight = `-${options.marginRight}px`;
  headerBand.style.paddingLeft = `${options.marginLeft}px`;
  headerBand.style.paddingRight = `${options.marginRight}px`;
  const headerHasNum = options.showPageNumbers && options.pageNumberPosition === 'header';
  headerBand.style.justifyContent = headerHasNum
    ? alignToJustify(options.pageNumberAlign)
    : alignToJustify(options.headerStyle?.align ?? 'right');

  const headerStr = composeBandText(options.headerText, nextPage, totalPages, headerHasNum, options);
  if (headerStr) {
    const headerContent = document.createElement('div');
    headerContent.className = 'pf-page-header-text';
    headerContent.textContent = headerStr;
    applyBandTextStyle(headerContent, options.headerStyle);
    headerBand.appendChild(headerContent);
  }
  wrapper.appendChild(headerBand);

  return wrapper;
}

/**
 * Clicking the blank (non-editable) area of a page — the filler below the text, footer/header
 * bands — must behave like Word: put the caret at the nearest text position and keep typing working.
 */
function attachCaretOnClick(
  el: HTMLElement,
  view: EditorView,
  getPos: () => number,
  bias: -1 | 1,
): HTMLElement {
  el.addEventListener('mousedown', (event) => {
    if (event.button !== 0) return;
    event.preventDefault();
    const { state } = view;
    const pos = Math.max(0, Math.min(getPos(), state.doc.content.size));
    const selection = TextSelection.near(state.doc.resolve(pos), bias);
    view.dispatch(state.tr.setSelection(selection).scrollIntoView());
    view.focus();
  });
  return el;
}

/** Ce se poate muta întreg pe altă pagină: un bloc din document sau un bloc dintr-un element de listă. */
interface PageUnit {
  node: PMNode;
  /** Locul unei pagini noi înaintea lui; `end` e sfârșitul blocului. */
  pos: number;
  end: number;
  height: number;
}

const isList = (node: PMNode) => node.type.name === 'bulletList' || node.type.name === 'orderedList';
const OWN_WIDGETS = '.pf-page-break-widget, .pf-oversized-notice';

/** Bucata din arborele intern al vederii de care avem nevoie (`view.docView`). */
interface Desc {
  node?: PMNode;
  nodeDOM?: Node;
  children: Desc[];
  size: number;
  border: number;
}

/**
 * Elementul fiecărui bloc după poziția lui, dintr-o singură trecere. `view.nodeDOM` caută de fiecare dată
 * de la începutul documentului, deci pe documente lungi costul creștea cu pătratul lungimii.
 */
function blockDoms(view: EditorView): (pos: number) => Node | null {
  const root = (view as unknown as { docView?: Desc }).docView;
  if (!root) return (pos) => view.nodeDOM(pos);
  const found = new Map<number, Node>();
  const walk = (desc: Desc, start: number) => {
    let pos = start;
    for (const child of desc.children) {
      if (child.node && child.nodeDOM && !found.has(pos)) found.set(pos, child.nodeDOM);
      if (!child.node?.isTextblock) walk(child, pos + child.border);
      pos += child.size;
    }
  };
  walk(root, 0);
  return (pos) => found.get(pos) ?? null;
}

/** Blocurile unei liste cu înălțimea lor, fără paginile puse deja între ele. */
function listUnits(
  domOf: (pos: number) => Node | null,
  list: PMNode,
  pos: number,
  dom: HTMLElement,
  above: number,
  below: number,
): PageUnit[] {
  const blocks: { node: PMNode; pos: number; end: number; dom: HTMLElement }[] = [];
  const walk = (node: PMNode, at: number, before: number) => {
    node.forEach((item, itemOffset, itemIndex) => {
      const itemPos = at + 1 + itemOffset;
      item.forEach((child, childOffset, childIndex) => {
        const childPos = itemPos + 1 + childOffset;
        const own = childIndex > 0 ? childPos : itemIndex > 0 ? itemPos : before;
        if (isList(child)) {
          walk(child, childPos, own);
          return;
        }
        const el = domOf(childPos);
        if (el instanceof HTMLElement) blocks.push({ node: child, pos: own, end: childPos + child.nodeSize, dom: el });
      });
    });
  };
  walk(list, pos, pos);

  const box = dom.getBoundingClientRect();
  const scale = dom.offsetHeight > 0 ? box.height / dom.offsetHeight : 1;
  const widgets = [...dom.querySelectorAll<HTMLElement>(OWN_WIDGETS)];
  const total = dom.offsetHeight - widgets.reduce((sum, w) => sum + w.offsetHeight, 0);
  const tops = blocks.map((b, i) => {
    if (i === 0) return 0;
    const added = widgets
      .filter((w) => w.compareDocumentPosition(b.dom) & Node.DOCUMENT_POSITION_FOLLOWING)
      .reduce((sum, w) => sum + w.offsetHeight, 0);
    return (b.dom.getBoundingClientRect().top - box.top) / (scale || 1) - added;
  });
  return blocks.map((b, i) => ({
    node: b.node,
    pos: b.pos,
    end: b.end,
    height: Math.max(0, (tops[i + 1] ?? total) - tops[i]) + (i === 0 ? above : 0) + (i === blocks.length - 1 ? below : 0),
  }));
}

/** Cât e retras locul paginii noi față de textul foii: banda ei trebuie să acopere toată foaia. */
function breakInset(view: EditorView, pos: number): { left: number; right: number } {
  // Între blocurile documentului locul paginii e chiar foaia: n-are retragere.
  if (view.state.doc.resolve(pos).depth === 0) return { left: 0, right: 0 };
  const at = view.domAtPos(pos).node;
  const el = at instanceof HTMLElement ? at : at.parentElement;
  if (!el || el === view.dom) return { left: 0, right: 0 };
  const inner = (node: HTMLElement) => {
    const box = node.getBoundingClientRect();
    const scale = node.offsetWidth > 0 ? box.width / node.offsetWidth : 1;
    const css = window.getComputedStyle(node);
    const px = (value: string) => (parseFloat(value) || 0) * scale;
    return {
      left: box.left + px(css.borderLeftWidth) + px(css.paddingLeft),
      right: box.right - px(css.borderRightWidth) - px(css.paddingRight),
      scale: scale || 1,
    };
  };
  const page = inner(view.dom);
  const own = inner(el);
  return { left: (own.left - page.left) / page.scale, right: (page.right - own.right) / page.scale };
}

function computeBreaks(
  view: EditorView,
  options: PaginationOptions,
): {
  breaks: PageBreakPoint[];
  pageCount: number;
  lastPageFiller: number;
  oversizedEnds: number[];
  headingPages: Record<number, number>;
} {
  const usableHeight = Math.max(200, options.pageHeight - options.marginTop - options.marginBottom);
  const breaks: PageBreakPoint[] = [];
  const oversizedEnds: number[] = [];
  const headingPages: Record<number, number> = {};

  let currentHeight = 0;
  let pageNumber = 1;

  const { doc } = view.state;
  const domOf = blockDoms(view);
  let offset = 0;
  let previousBottom = 0;
  const units: PageUnit[] = [];
  /** Blocurile paginii curente, pentru „împreună cu următorul”. */
  let onPage: { pos: number; before: number; next: boolean }[] = [];

  for (let i = 0; i < doc.childCount; i++) {
    const child = doc.child(i);
    const pos = offset;
    offset += child.nodeSize;

    const dom = domOf(pos);
    if (!(dom instanceof HTMLElement)) continue;

    const style = window.getComputedStyle(dom);
    const marginTop = parseFloat(style.marginTop) || 0;
    const marginBottom = parseFloat(style.marginBottom) || 0;
    const overlap = options.collapseMargins ? Math.min(marginTop, previousBottom) : 0;
    previousBottom = marginBottom;
    if (isList(child)) units.push(...listUnits(domOf, child, pos, dom, marginTop - overlap, marginBottom));
    else units.push({ node: child, pos, end: offset, height: dom.offsetHeight + marginTop + marginBottom - overlap });
  }

  for (const { node: child, pos, end, height: blockHeight } of units) {
    const isExplicitBreak = child.type.name === 'pageBreak';
    const isHeading =
      child.type.name === 'heading' &&
      Number(child.attrs.level ?? 0) >= 1 &&
      Number(child.attrs.level ?? 0) <= 3;

    if (isExplicitBreak) {
      const filler = Math.max(0, usableHeight - currentHeight);
      breaks.push({ pos, fillerHeight: filler, pageNumber, isManual: true });
      pageNumber += 1;
      currentHeight = 0;
      onPage = [];
      continue;
    }

    const flow = child.attrs.docxFlow as DocFlow | null | undefined;
    if (flow?.page && currentHeight > 0) {
      breaks.push({ pos, fillerHeight: Math.max(0, usableHeight - currentHeight), pageNumber });
      pageNumber += 1;
      currentHeight = 0;
      onPage = [];
    }

    if (blockHeight > usableHeight) {
      onPage = [];
      if (isHeading) headingPages[pos] = pageNumber;
      // Oversized block (e.g. long table/list) flows across pages on print; count all pages it spans.
      const totalHeight = currentHeight + blockHeight;
      const extraPages = Math.ceil(totalHeight / usableHeight) - 1;
      pageNumber += extraPages;
      const rem = totalHeight % usableHeight;
      currentHeight = rem === 0 ? usableHeight : rem;
      oversizedEnds.push(end);
      continue;
    }

    // Marginile foii sunt rotunjite la pixeli: un rând care încape la limită rămâne, ca în Word.
    if (currentHeight > 0 && currentHeight + blockHeight > usableHeight + 1.5) {
      // Paragrafele legate de acesta trec împreună cu el, dacă nu ocupă ele toată pagina.
      let first = onPage.length;
      while (first > 0 && onPage[first - 1].next) first -= 1;
      const moved = first > 0 ? onPage[first] : undefined;
      const kept = moved ? moved.before : currentHeight;
      const carried = currentHeight - kept;
      const at = moved && carried + blockHeight <= usableHeight ? moved.pos : pos;
      const height = at === pos ? currentHeight : kept;
      breaks.push({ pos: at, fillerHeight: Math.max(0, usableHeight - height), pageNumber });
      pageNumber += 1;
      for (const key of Object.keys(headingPages)) if (Number(key) >= at) headingPages[Number(key)] = pageNumber;
      onPage = at === pos ? [] : onPage.slice(first).map((b) => ({ ...b, before: b.before - kept }));
      onPage.push({ pos, before: currentHeight - height, next: Boolean(flow?.next) });
      currentHeight = currentHeight - height + blockHeight;
    } else {
      onPage.push({ pos, before: currentHeight, next: Boolean(flow?.next) });
      currentHeight += blockHeight;
    }

    if (isHeading) {
      headingPages[pos] = pageNumber;
    }
  }

  for (const b of breaks) b.inset = breakInset(view, b.pos);

  const lastPageFiller = Math.max(0, usableHeight - currentHeight);
  return { breaks, pageCount: pageNumber, lastPageFiller, oversizedEnds, headingPages };
}

const SLOW_MEASURE_MS = 12;
const MEASURE_PAUSE_MS = 180;

export const PaginationExtension = Extension.create<PaginationOptions>({
  name: 'pfPagination',

  addOptions() {
    return {
      pageHeight: 1123,
      marginTop: 96,
      marginBottom: 96,
      marginLeft: 96,
      marginRight: 96,
      gapHeight: 24,
      headerText: '',
      footerText: '',
      showPageNumbers: true,
      pageNumberPosition: 'footer',
      pageNumberFormat: 'page-n',
      pageNumberAlign: 'center',
      hideFirstPageNumber: false,
      onPageCountChange: undefined,
    };
  },

  addProseMirrorPlugins() {
    const ext = this;
    let rafId: number | null = null;
    let lastSignature = '';
    let timer: ReturnType<typeof setTimeout> | null = null;
    /** Cât a durat ultima măsurare; cât e scurtă, paginile se refac la următorul cadru, ca înainte. */
    let cost = 0;

    const cancelMeasure = () => {
      if (rafId !== null) cancelAnimationFrame(rafId);
      if (timer !== null) clearTimeout(timer);
      rafId = null;
      timer = null;
    };

    const scheduleMeasure = (view: EditorView, typing = false) => {
      cancelMeasure();
      // Pe un document lung, o măsurare la fiecare tastă ar ține literele pe loc: se face la prima pauză.
      if (typing && cost > SLOW_MEASURE_MS) {
        timer = setTimeout(() => {
          timer = null;
          scheduleMeasure(view);
        }, MEASURE_PAUSE_MS);
        return;
      }
      rafId = requestAnimationFrame(() => {
        rafId = null;
        if (view.isDestroyed) return;
        const started = performance.now();
        const { breaks, pageCount, lastPageFiller, oversizedEnds, headingPages } = computeBreaks(
          view,
          ext.options,
        );
        cost = performance.now() - started;
        const o = ext.options;
        const roundedLastFiller = Math.round(lastPageFiller);
        const signature = [
          pageCount,
          o.pageHeight,
          o.marginTop,
          o.marginBottom,
          o.marginLeft,
          o.marginRight,
          o.headerText,
          o.footerText,
          o.showPageNumbers,
          o.pageNumberPosition,
          o.pageNumberFormat,
          o.pageNumberAlign,
          o.hideFirstPageNumber,
          JSON.stringify([o.headerStyle, o.footerStyle, o.headerDistance, o.footerDistance]),
          roundedLastFiller,
          oversizedEnds.join(','),
          breaks.map((b) => `${b.pos}:${Math.round(b.fillerHeight)}`).join(','),
        ].join('|');
        const expectedDecoCount =
          breaks.length + oversizedEnds.length + (roundedLastFiller > 0 ? 1 : 0);
        const currentCount =
          paginationPluginKey.getState(view.state)?.decorations.find().length ?? 0;
        if (signature === lastSignature && currentCount === expectedDecoCount) return;
        lastSignature = signature;

        const snapshot: PaginationOptions = { ...ext.options };
        const decorations = breaks.map((b) =>
          Decoration.widget(
            b.pos,
            (widgetView, getPos) =>
              attachCaretOnClick(
                createBreakWidget(b.fillerHeight, b.pageNumber, pageCount, snapshot, b.isManual, b.inset),
                widgetView,
                () => getPos() ?? b.pos,
                -1,
              ),
            {
              side: -1,
              ignoreSelection: true,
              key: `pb-${b.pageNumber}-${signature}`,
            },
          ),
        );
        for (const endPos of oversizedEnds) {
          decorations.push(
            Decoration.widget(
              endPos,
              () => {
                const badge = document.createElement('div');
                badge.className = 'pf-oversized-notice';
                badge.contentEditable = 'false';
                badge.textContent = 'continuă pe pagina următoare la tipărire';
                return badge;
              },
              {
                side: 1,
                ignoreSelection: true,
                key: `pb-over-${endPos}-${signature}`,
              },
            ),
          );
        }
        if (roundedLastFiller > 0) {
          decorations.push(
            Decoration.widget(
              view.state.doc.content.size,
              (widgetView) => {
                const filler = document.createElement('div');
                filler.className = 'pf-page-filler pf-last-page-filler';
                filler.contentEditable = 'false';
                filler.style.height = `${roundedLastFiller}px`;
                return attachCaretOnClick(filler, widgetView, () => widgetView.state.doc.content.size, -1);
              },
              {
                side: 1,
                ignoreSelection: true,
                key: `pb-last-${roundedLastFiller}`,
              },
            ),
          );
        }
        const decoSet = DecorationSet.create(view.state.doc, decorations);
        ext.options.onPageCountChange?.(pageCount);
        view.dispatch(
          view.state.tr.setMeta(paginationPluginKey, { decorations: decoSet, headingPages }),
        );
      });
    };

    return [
      new Plugin<PaginationPluginState>({
        key: paginationPluginKey,
        state: {
          init() {
            return { decorations: DecorationSet.empty, refreshTick: 0, headingPages: {} };
          },
          apply(tr, prev) {
            const nextMeta = tr.getMeta(paginationPluginKey) as
              | { decorations: DecorationSet; headingPages: Record<number, number> }
              | undefined;
            const refresh = Boolean(tr.getMeta('pfPaginationRefresh'));
            return {
              decorations: nextMeta ? nextMeta.decorations : prev.decorations.map(tr.mapping, tr.doc),
              refreshTick: refresh ? prev.refreshTick + 1 : prev.refreshTick,
              headingPages: nextMeta ? nextMeta.headingPages : prev.headingPages,
            };
          },
        },
        props: {
          decorations(state) {
            return paginationPluginKey.getState(state)?.decorations;
          },
        },
        view(editorView) {
          scheduleMeasure(editorView);
          // Imaginile și graficele au înălțimea abia după ce s-au încărcat (`load` nu urcă, deci pe captură).
          const onLoad = () => scheduleMeasure(editorView);
          editorView.dom.addEventListener('load', onLoad, true);
          return {
            update(view, prevState) {
              const curr = paginationPluginKey.getState(view.state);
              const prev = paginationPluginKey.getState(prevState);
              if (
                !view.state.doc.eq(prevState.doc) ||
                (curr && prev && curr.refreshTick !== prev.refreshTick)
              ) {
                scheduleMeasure(view, curr?.refreshTick === prev?.refreshTick);
              }
            },
            destroy() {
              editorView.dom.removeEventListener('load', onLoad, true);
              cancelMeasure();
            },
          };
        },
      }),
    ];
  },
});
