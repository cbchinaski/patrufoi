import { Node } from '@tiptap/core';
import { Fragment, Slice, type Node as PmNode, type Schema } from '@tiptap/pm/model';
import { NodeSelection, Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { TableMap } from '@tiptap/pm/tables';
import type { EditorView } from '@tiptap/pm/view';

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    pageBreak: {
      setPageBreak: () => ReturnType;
    };
  }
}

function splitTableAtRow(
  tableNode: PmNode,
  rowIndex: number,
  schema: Schema,
): { tableA: PmNode; tableB: PmNode } | null {
  const map = TableMap.get(tableNode);
  const rowsA: PmNode[] = [];
  let rowOffset = 0;

  for (let r = 0; r < rowIndex; r++) {
    const rowNode = tableNode.child(r);
    const cellsA: PmNode[] = [];
    let cellOffset = rowOffset + 1;

    for (let c = 0; c < rowNode.childCount; c++) {
      const cellNode = rowNode.child(c);
      const rect = map.findCell(cellOffset);
      if (rect.bottom > rowIndex) {
        const trimmedRowspan = rowIndex - rect.top;
        cellsA.push(
          cellNode.type.create(
            { ...cellNode.attrs, rowspan: trimmedRowspan },
            cellNode.content,
            cellNode.marks,
          ),
        );
      } else {
        cellsA.push(cellNode);
      }
      cellOffset += cellNode.nodeSize;
    }

    rowsA.push(rowNode.type.create(rowNode.attrs, cellsA, rowNode.marks));
    rowOffset += rowNode.nodeSize;
  }

  const splitRowNode = tableNode.child(rowIndex);
  const cellsBFirst: PmNode[] = [];
  const seenOffsets = new Set<number>();

  for (let col = 0; col < map.width; col++) {
    const cellPos = map.map[rowIndex * map.width + col];
    if (seenOffsets.has(cellPos)) continue;
    seenOffsets.add(cellPos);

    const rect = map.findCell(cellPos);
    const origCell = tableNode.nodeAt(cellPos);
    if (!origCell) continue;

    if (rect.top === rowIndex) {
      cellsBFirst.push(origCell);
    } else {
      const remainingRowspan = rect.bottom - rowIndex;
      const emptyPara = schema.nodes.paragraph.create();
      cellsBFirst.push(
        origCell.type.create(
          { ...origCell.attrs, rowspan: remainingRowspan },
          [emptyPara],
          origCell.marks,
        ),
      );
    }
  }

  const rowsB: PmNode[] = [
    splitRowNode.type.create(splitRowNode.attrs, cellsBFirst, splitRowNode.marks),
  ];
  for (let r = rowIndex + 1; r < tableNode.childCount; r++) {
    rowsB.push(tableNode.child(r));
  }

  const tableA = tableNode.type.create(tableNode.attrs, rowsA, tableNode.marks);
  const tableB = tableNode.type.create(tableNode.attrs, rowsB, tableNode.marks);

  // Verify column counts match the original table in both halves
  const mapA = TableMap.get(tableA);
  const mapB = TableMap.get(tableB);
  if (mapA.width !== map.width || mapB.width !== map.width) {
    console.warn(
      `[PageBreakNode] Table split column mismatch at row ${rowIndex} (table width ${map.width}: got ${mapA.width} and ${mapB.width})`,
    );
    return null;
  }

  return { tableA, tableB };
}

export const PageBreakNode = Node.create({
  name: 'pageBreak',
  group: 'topBlock',
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      // Din .docx: ruptura ține de același paragraf Word ca textul dinainte sau de după.
      join: {
        default: null as 'previous' | 'next' | null,
        parseHTML: (element) => element.getAttribute('data-pf-join'),
        renderHTML: (attributes) => (attributes.join ? { 'data-pf-join': attributes.join } : {}),
      },
    };
  },

  parseHTML() {
    return [
      {
        tag: 'div[data-page-break]',
        getAttrs: (node) => {
          if (typeof node === 'string') return false;
          if ((node as HTMLElement).parentElement?.closest('td, th, li, blockquote')) {
            return false;
          }
          return {};
        },
      },
    ];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      'div',
      {
        ...HTMLAttributes,
        'data-page-break': 'true',
        class: 'pf-manual-break',
        contenteditable: 'false',
      },
    ];
  },

  addCommands() {
    return {
      setPageBreak:
        () =>
        ({ state, tr, dispatch, chain }) => {
          const { selection, schema } = state;
          const pageBreakType = schema.nodes.pageBreak;
          const paragraphType = schema.nodes.paragraph;
          if (!pageBreakType || !paragraphType) return false;

          const { $from } = selection;

          if ($from.depth === 0) {
            if (
              selection instanceof NodeSelection &&
              selection.node.type.name === 'table'
            ) {
              if (dispatch) {
                tr.insert(selection.from, pageBreakType.create());
                tr.scrollIntoView();
                dispatch(tr);
              }
              return true;
            }
            if (dispatch) {
              tr.insert($from.pos, [pageBreakType.create(), paragraphType.create()]);
              const cursorPos = $from.pos + 2;
              tr.setSelection(TextSelection.near(tr.doc.resolve(cursorPos), 1));
              tr.scrollIntoView();
              dispatch(tr);
            }
            return true;
          }

          const topNode = $from.node(1);
          const topStart = $from.before(1);
          const topEnd = $from.after(1);

          // Top-level paragraph or heading: keep existing insertContent behavior
          if (
            $from.depth === 1 &&
            (topNode.type.name === 'paragraph' || topNode.type.name === 'heading')
          ) {
            return chain()
              .insertContent([{ type: 'pageBreak' }, { type: 'paragraph' }])
              .focus()
              .run();
          }

          // Top-level table: insert before table on row 0, or split before row r > 0
          if (topNode.type.name === 'table') {
            const rowIndex = $from.index(1);
            if (rowIndex === 0) {
              if (dispatch) {
                tr.insert(topStart, pageBreakType.create());
                tr.scrollIntoView();
                dispatch(tr);
              }
              return true;
            }

            const split = splitTableAtRow(topNode, rowIndex, schema);
            if (!split) return false;
            const { tableA, tableB } = split;
            const breakNode = pageBreakType.create();
            if (dispatch) {
              tr.replaceWith(topStart, topEnd, [tableA, breakNode, tableB]);
              const tableBStart = topStart + tableA.nodeSize + breakNode.nodeSize;
              const firstCellInner = tableBStart + 2;
              tr.setSelection(TextSelection.near(tr.doc.resolve(firstCellInner), 1));
              tr.scrollIntoView();
              dispatch(tr);
            }
            return true;
          }

          // List, blockquote, or any other nested container: insert pageBreak + empty paragraph after top
          const breakNode = pageBreakType.create();
          const emptyPara = paragraphType.create();
          if (dispatch) {
            tr.insert(topEnd, [breakNode, emptyPara]);
            const paraPos = topEnd + breakNode.nodeSize + 1;
            tr.setSelection(TextSelection.create(tr.doc, paraPos));
            tr.scrollIntoView();
            dispatch(tr);
          }
          return true;
        },
    };
  },

  addKeyboardShortcuts() {
    return {
      'Mod-Enter': () => this.editor.commands.setPageBreak(),
    };
  },

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('pfPageBreakPasteGuard'),
        props: {
          transformPasted(slice: Slice, view: EditorView) {
            const { $from } = view.state.selection;
            let inTableCell = false;
            for (let d = $from.depth; d > 0; d--) {
              const name = $from.node(d).type.name;
              if (name === 'tableCell' || name === 'tableHeader') {
                inTableCell = true;
                break;
              }
            }
            if (!inTableCell) return slice;

            const nextContent = stripPageBreaksFromFragment(slice.content);
            if (nextContent === slice.content) return slice;
            return new Slice(nextContent, slice.openStart, slice.openEnd);
          },
        },
      }),
    ];
  },
});

function stripPageBreaksFromFragment(fragment: Fragment): Fragment {
  const children: PmNode[] = [];
  let changed = false;
  fragment.forEach((child) => {
    if (child.type.name === 'pageBreak') {
      changed = true;
      return;
    }
    if (child.content.childCount > 0) {
      const nextContent = stripPageBreaksFromFragment(child.content);
      if (nextContent !== child.content) {
        changed = true;
        children.push(child.copy(nextContent));
        return;
      }
    }
    children.push(child);
  });
  return changed ? Fragment.fromArray(children) : fragment;
}
