/** Listele și tabelele venite din .docx: semnul și retragerea listei, aspectul celulelor, rândurile noi. */
import { Extension } from '@tiptap/core';
import type { Node as PmNode } from '@tiptap/pm/model';
import { Plugin } from '@tiptap/pm/state';
import { TableMap } from '@tiptap/pm/tables';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import Table, { TableView } from '@tiptap/extension-table';
import TableRow from '@tiptap/extension-table-row';
import {
  cellCss,
  declarationsToCss,
  fontCss,
  listLabel,
  readCellFormat,
  readRowFormat,
  readTableFormat,
  type DocCellFormat,
  type DocListLevel,
  type DocParaFormat,
  type DocRowFormat,
  type DocTableFormat,
} from '@shared/doc-style';

type Lists = Record<string, DocListLevel[]>;

/** Un nivel al butonului de retragere, în pixeli. */
const LEVEL_PX = 36;

function markerStyle(def: DocListLevel, para: DocParaFormat, level: number, font: string | undefined): string {
  const left = para.left ?? def.left;
  const first = para.first ?? def.first;
  // Cu prima linie atârnată textul începe la `left`; altfel la următorul tab de 36 pt.
  const tab = first < 0 ? -first : (Math.floor((left + first) / 36) + 1) * 36 - (left + first);
  const css: [string, string][] = [
    ['margin-left', level > 0 ? `calc(${left}pt + ${level * LEVEL_PX}px)` : `${left}pt`],
    ['text-indent', `${first}pt`],
    ['--pf-wl-tab', def.suff ? '0pt' : `${tab}pt`],
  ];
  if (font) css.push(['--pf-wl-font', fontCss(font)]);
  if (def.sizePt) css.push(['--pf-wl-size', `${def.sizePt}pt`]);
  if (def.color) css.push(['--pf-wl-color', def.color]);
  if (def.bold) css.push(['--pf-wl-weight', '700']);
  if (def.italic) css.push(['--pf-wl-style', 'italic']);
  return declarationsToCss(css);
}

function listDecorations(doc: PmNode, lists: Lists): Decoration[] {
  const out: Decoration[] = [];
  const walk = (node: PmNode, pos: number, depth: number, counters: number[]) => {
    const isList = node.type.name === 'bulletList' || node.type.name === 'orderedList';
    if (!isList) {
      node.forEach((child, offset) => walk(child, pos + 1 + offset, depth, counters));
      return;
    }
    const start = node.type.name === 'orderedList' ? Number(node.attrs.start ?? 1) : 1;
    let decorated = false;
    node.forEach((item, itemOffset, index) => {
      const itemPos = pos + 1 + itemOffset;
      // Nivelul din fișier poate fi peste adâncimea din editor: un element fără părinte.
      const own = item.firstChild?.attrs.docxPara as DocParaFormat | null | undefined;
      const levels = own?.list ? lists[own.list] : undefined;
      const level = levels ? Math.max(0, Math.min(levels.length - 1, depth + (own!.levelOffset ?? 0))) : depth;
      const numbers = Array.from({ length: level }, (_, i) => counters[i] ?? levels?.[i]?.start ?? 1);
      numbers[level] = start + index;
      let marked = false;
      item.forEach((child, offset) => {
        const childPos = itemPos + 1 + offset;
        const para = child.attrs.docxPara as DocParaFormat | null | undefined;
        if (!para?.list || !levels || marked) {
          walk(child, childPos, depth + 1, numbers);
          return;
        }
        marked = true;
        decorated = true;
        const def = levels[level];
        const label = listLabel(levels, level, numbers);
        out.push(
          Decoration.node(childPos, childPos + child.nodeSize, {
            class: 'pf-wl',
            'data-pf-marker': def.suff === 'space' ? `${label.glyph} ` : label.glyph,
            style: markerStyle(def, para, Number(child.attrs.indent) || 0, label.font),
          }),
        );
      });
      if (marked) out.push(Decoration.node(itemPos, itemPos + item.nodeSize, { class: 'pf-wl-item' }));
    });
    if (decorated) out.push(Decoration.node(pos, pos + node.nodeSize, { class: 'pf-wl-list' }));
  };
  doc.forEach((child, offset) => walk(child, offset, 0, []));
  return out;
}

/**
 * Word adaugă la înălțimea minimă a rândului marginile de sus și de jos ale celulelor și jumătate din
 * chenar; la „exact” înălțimea e cea scrisă.
 */
function rowExtra(row: PmNode): number {
  const format = row.attrs.docxRow as DocRowFormat | null;
  if (!format?.height || format.exact) return 0;
  let margins = 0;
  let border = 0;
  row.forEach((node) => {
    const cell = node.attrs.docxCell as DocCellFormat | null;
    if (!cell) return;
    margins = Math.max(margins, ((cell.margins?.[0] ?? 0) + (cell.margins?.[2] ?? 0)) / 20);
    border = Math.max(border, (cell.borders?.top?.size ?? 0) / 16);
  });
  return margins + border;
}

function tableDecorations(doc: PmNode): Decoration[] {
  const out: Decoration[] = [];
  doc.descendants((node, pos) => {
    if (node.type.name !== 'table') return true;
    const format = node.attrs.docxTable as DocTableFormat | null;
    if (!format) return true;
    const first = node.firstChild;
    let width = 0;
    first?.forEach((cell) => {
      const widths = cell.attrs.colwidth as number[] | null;
      width += widths?.reduce((a, b) => a + (b || 0), 0) ?? 0;
    });
    const css: [string, string][] = [['--pf-tbl-ml', `${(format.indent ?? 0) / 20}pt`]];
    if (width) css.push(['--pf-tbl-w', `${width}px`]);
    node.forEach((row, offset) => {
      const extra = rowExtra(row);
      if (!extra) return;
      const from = pos + 1 + offset;
      const height = (row.attrs.docxRow as DocRowFormat).height! / 20 + extra;
      out.push(Decoration.node(from, from + row.nodeSize, { style: `height: ${height}pt` }));
    });
    out.push(
      Decoration.node(pos, pos + node.nodeSize, {
        class: `pf-wt${format.jc ? ` pf-wt-${format.jc}` : ''}`,
        style: declarationsToCss(css),
      }),
    );
    return true;
  });
  return out;
}

/** Celulele și rândurile noi dintr-un tabel din fișier iau aspectul vecinului. */
function copyNeighbourLook(doc: PmNode) {
  const changes: { pos: number; attrs: Record<string, unknown> }[] = [];
  doc.descendants((table, tablePos) => {
    if (table.type.name !== 'table' || !table.attrs.docxTable) return true;
    const map = TableMap.get(table);
    const start = tablePos + 1;
    const cellAt = (row: number, col: number): PmNode | null =>
      row < 0 || col < 0 || row >= map.height || col >= map.width ? null : table.nodeAt(map.map[row * map.width + col]);
    const newRow = (row: number) =>
      Array.from({ length: map.width }, (_, col) => cellAt(row, col)).every((c) => !c?.attrs.docxCell);
    const done = new Set<number>();
    for (let row = 0; row < map.height; row++) {
      for (let col = 0; col < map.width; col++) {
        const offset = map.map[row * map.width + col];
        if (done.has(offset)) continue;
        done.add(offset);
        const cell = table.nodeAt(offset);
        if (!cell || cell.attrs.docxCell) continue;
        const vertical = [cellAt(row - 1, col), cellAt(row + 1, col)];
        const horizontal = [cellAt(row, col - 1), cellAt(row, col + 1)];
        const order = newRow(row) ? [...vertical, ...horizontal] : [...horizontal, ...vertical];
        const source = order.find((c) => c?.attrs.docxCell);
        if (!source) continue;
        const widths =
          (cell.attrs.colwidth as number[] | null) ??
          Array.from({ length: Number(cell.attrs.colspan) || 1 }, () => {
            for (let r = 0; r < map.height; r++) {
              const other = cellAt(r, col);
              const known = other?.attrs.colwidth as number[] | null | undefined;
              if (other?.attrs.colspan === 1 && known?.[0]) return known[0];
            }
            return (source.attrs.colwidth as number[] | null)?.[0] ?? 96;
          });
        changes.push({
          pos: start + offset,
          attrs: { ...cell.attrs, docxCell: source.attrs.docxCell, colwidth: widths },
        });
        // Paragraful gol ia și el spațierea și alinierea din celula vecină.
        const model = source.firstChild;
        const own = cell.firstChild;
        if (model?.type.name === 'paragraph' && own?.type.name === 'paragraph' && own.content.size === 0) {
          const { list: _list, ...para } = (model.attrs.docxPara ?? {}) as DocParaFormat;
          changes.push({
            pos: start + offset + 1,
            attrs: {
              ...own.attrs,
              docxPara: Object.keys(para).length ? para : null,
              textAlign: model.attrs.textAlign,
            },
          });
        }
      }
    }
    let previous: DocRowFormat | null = null;
    let rowPos = start;
    table.forEach((row) => {
      const format = row.attrs.docxRow as DocRowFormat | null;
      if (!format && previous) {
        const { header: _header, ...rest } = previous;
        changes.push({ pos: rowPos, attrs: { ...row.attrs, docxRow: rest } });
      }
      previous = format ?? previous;
      rowPos += row.nodeSize;
    });
    return true;
  });
  return changes;
}

export const DocxLayoutExtension = Extension.create({
  name: 'docxLayout',

  addStorage() {
    return { lists: {} as Lists };
  },

  addProseMirrorPlugins() {
    const storage = this.storage as { lists: Lists };
    let cache: { doc: PmNode; lists: Lists; set: DecorationSet } | undefined;
    return [
      new Plugin({
        props: {
          decorations(state) {
            if (cache?.doc !== state.doc || cache.lists !== storage.lists) {
              const all = [...listDecorations(state.doc, storage.lists), ...tableDecorations(state.doc)];
              cache = { doc: state.doc, lists: storage.lists, set: DecorationSet.create(state.doc, all) };
            }
            return cache.set;
          },
        },
        appendTransaction(transactions, _old, state) {
          // Anularea aduce înapoi exact ce era; nu are ce completa.
          if (!transactions.some((tr) => tr.docChanged && !tr.getMeta('history$'))) return null;
          const changes = copyNeighbourLook(state.doc);
          if (changes.length === 0) return null;
          const tr = state.tr;
          for (const change of changes) tr.setNodeMarkup(change.pos, undefined, change.attrs);
          return tr;
        },
      }),
    ];
  },
});

/** Coloanele din fișier își păstrează lățimea și sub minimul de 25 px al tabelelor făcute aici. */
export class DocxTableView extends TableView {
  constructor(node: PmNode, cellMinWidth: number) {
    super(node, node.attrs.docxTable ? 1 : cellMinWidth);
  }
}

export const DocxTable = Table.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      docxTable: {
        default: null as DocTableFormat | null,
        parseHTML: (element: HTMLElement) => readTableFormat(element.getAttribute('data-pf-table')),
        renderHTML: (attributes: Record<string, unknown>) =>
          attributes.docxTable ? { 'data-pf-table': JSON.stringify(attributes.docxTable) } : {},
      },
    };
  },
});

export const DocxTableRow = TableRow.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      docxRow: {
        default: null as DocRowFormat | null,
        parseHTML: (element: HTMLElement) => readRowFormat(element.getAttribute('data-pf-row')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const row = attributes.docxRow as DocRowFormat | null;
          if (!row) return {};
          const classes = [row.header ? 'pf-row-header' : '', row.cantSplit ? 'pf-row-whole' : ''].join(' ').trim();
          return {
            'data-pf-row': JSON.stringify(row),
            ...(classes ? { class: classes } : {}),
            ...(row.height ? { style: `height: ${row.height / 20}pt` } : {}),
          };
        },
      },
    };
  },
});

export const docxCellAttribute = {
  docxCell: {
    default: null as DocCellFormat | null,
    parseHTML: (element: HTMLElement) => readCellFormat(element.getAttribute('data-pf-cell')),
    renderHTML: (attributes: Record<string, unknown>) => {
      const cell = attributes.docxCell as DocCellFormat | null;
      if (!cell) return {};
      return { 'data-pf-cell': JSON.stringify(cell), style: declarationsToCss(cellCss(cell)) };
    },
  },
};
