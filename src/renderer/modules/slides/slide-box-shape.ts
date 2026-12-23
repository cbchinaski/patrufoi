import { Extension } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { ReplaceStep } from '@tiptap/pm/transform';
import type { Node as ProseMirrorNode } from '@tiptap/pm/model';

const slideBoxShapePluginKey = new PluginKey('slideBoxShape');

function sameNodeShape(a: ProseMirrorNode, b: ProseMirrorNode): boolean {
  if (a.type !== b.type) return false;
  if (JSON.stringify(a.attrs) !== JSON.stringify(b.attrs)) return false;
  if (a.type.name === 'bulletList' || a.type.name === 'orderedList') {
    const aPara = a.firstChild?.firstChild;
    const bPara = b.firstChild?.firstChild;
    if (aPara && bPara) {
      return (
        aPara.type === bPara.type &&
        JSON.stringify(aPara.attrs) === JSON.stringify(bPara.attrs)
      );
    }
  }
  return true;
}

function isSingleEmptyBlock(doc: ProseMirrorNode): boolean {
  if (doc.childCount !== 1) return false;
  const first = doc.firstChild;
  if (!first) return false;
  if (first.isTextblock) {
    return first.content.size === 0;
  }
  if (first.type.name === 'bulletList' || first.type.name === 'orderedList') {
    if (first.childCount !== 1) return false;
    const item = first.firstChild;
    if (!item || item.childCount !== 1) return false;
    const para = item.firstChild;
    return Boolean(para && para.isTextblock && para.content.size === 0);
  }
  return false;
}

export const SlideBoxEmptyKeymap = Extension.create({
  name: 'slideBoxEmptyKeymap',
  priority: 200,
  addKeyboardShortcuts() {
    const guardEmpty = () => isSingleEmptyBlock(this.editor.state.doc);
    return {
      Backspace: guardEmpty,
      Delete: guardEmpty,
    };
  },
});

export const SlideBoxShapeExtension = Extension.create({
  name: 'slideBoxShape',
  priority: 50,
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: slideBoxShapePluginKey,
        appendTransaction(transactions, oldState, newState) {
          if (transactions.some((tr) => tr.getMeta('history$') || tr.getMeta('slideBoxShapeFixed') || tr.getMeta('preventUpdate'))) {
            return null;
          }
          if (!transactions.some((tr) => tr.docChanged)) {
            return null;
          }

          const oldDoc = oldState.doc;
          const oldFirst = oldDoc.firstChild;
          const newFirst = newState.doc.firstChild;
          if (!oldFirst || !newFirst) {
            return null;
          }
          if (sameNodeShape(oldFirst, newFirst)) {
            return null;
          }

          const firstTr = transactions[0];
          const hasReplaceStep = firstTr.steps.some((step) => step instanceof ReplaceStep);
          const isEmptyBlockJoin =
            oldDoc.textContent.length === 0 &&
            isSingleEmptyBlock(newState.doc) &&
            newFirst.type.name === 'paragraph' &&
            firstTr.steps.some((step) => step instanceof ReplaceStep && step.from < step.to);
          const isEmptyPlaceholderReplace =
            oldDoc.textContent.length === 0 &&
            newFirst.type.name === 'paragraph' &&
            hasReplaceStep;

          if (oldDoc.textContent.length === 0 && !isEmptyBlockJoin && !isEmptyPlaceholderReplace) {
            return null;
          }

          if (oldDoc.textContent.length > 0) {
            const removedAllOldText = firstTr.steps.some((step) => {
              if (!(step instanceof ReplaceStep)) return false;
              if (step.from >= step.to) return false;
              return (
                oldDoc.textBetween(0, step.from, '', '') === '' &&
                oldDoc.textBetween(step.to, oldDoc.content.size, '', '') === ''
              );
            });
            if (!removedAllOldText) {
              return null;
            }
          }

          // Extract inline content from the new first block (handles p/heading or list > li > p)
          let inlineContent = newFirst.content;
          if (newFirst.type.name === 'bulletList' || newFirst.type.name === 'orderedList') {
            const innerPara = newFirst.firstChild?.firstChild;
            if (innerPara) {
              inlineContent = innerPara.content;
            }
          } else if (!newFirst.isTextblock) {
            return null;
          }

          let replacement: ProseMirrorNode;
          let cursorOffsetInside: number;
          if (oldFirst.type.name === 'bulletList' || oldFirst.type.name === 'orderedList') {
            const oldItem = oldFirst.firstChild;
            const oldPara = oldItem?.firstChild;
            const itemType = oldItem?.type ?? newState.schema.nodes.listItem;
            const paraType = oldPara?.type ?? newState.schema.nodes.paragraph;
            if (!itemType || !paraType) return null;
            const newPara = paraType.create(oldPara?.attrs ?? {}, inlineContent);
            const newItem = itemType.create(oldItem?.attrs ?? {}, newPara);
            replacement = oldFirst.type.create(oldFirst.attrs, newItem);
            cursorOffsetInside = 3 + inlineContent.size;
          } else if (oldFirst.isTextblock) {
            replacement = oldFirst.type.create(oldFirst.attrs, inlineContent);
            cursorOffsetInside = 1 + inlineContent.size;
          } else {
            return null;
          }

          const tr = newState.tr.replaceWith(0, newFirst.nodeSize, replacement);
          const safePos = Math.min(cursorOffsetInside, tr.doc.content.size);
          tr.setSelection(TextSelection.near(tr.doc.resolve(safePos)));
          tr.setMeta('slideBoxShapeFixed', true);
          return tr;
        },
      }),
    ];
  },
});
