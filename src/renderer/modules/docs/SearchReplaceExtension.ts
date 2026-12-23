import { Extension } from '@tiptap/core';
import type { Node as PmNode } from '@tiptap/pm/model';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { EditorView } from '@tiptap/pm/view';
import { foldForSearch } from './search-fold';

export interface SearchMatch {
  from: number;
  to: number;
}

export interface SearchSummary {
  current: number; // 1-based when total > 0, else 0
  total: number;
}

interface SearchPluginState {
  query: string;
  caseSensitive: boolean;
  matches: SearchMatch[];
  currentIndex: number;
  decorations: DecorationSet;
}

interface SearchMetaAction {
  type: 'set-query' | 'set-case' | 'set-index' | 'clear';
  query?: string;
  caseSensitive?: boolean;
  index?: number;
}

export interface SearchReplaceOptions {
  onChange?: (summary: SearchSummary) => void;
}

export const searchReplacePluginKey = new PluginKey<SearchPluginState>('pfSearchReplace');

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    searchReplace: {
      setSearchQuery: (query: string, caseSensitive?: boolean) => ReturnType;
      setSearchCaseSensitive: (caseSensitive: boolean) => ReturnType;
      clearSearch: () => ReturnType;
      nextSearchMatch: () => ReturnType;
      prevSearchMatch: () => ReturnType;
      replaceCurrentMatch: (replacement: string) => ReturnType;
      replaceAllMatches: (replacement: string) => ReturnType;
    };
  }
}

export function findMatchesInDoc(doc: PmNode, query: string, caseSensitive: boolean): SearchMatch[] {
  if (!query) return [];
  const needle = foldForSearch(query, caseSensitive);
  const matches: SearchMatch[] = [];

  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;

    let text = '';
    const posMap: number[] = [];

    node.forEach((child, offset) => {
      const childStart = pos + 1 + offset;
      if (child.isText && child.text) {
        for (let i = 0; i < child.text.length; i++) {
          text += child.text[i];
          posMap.push(childStart + i);
        }
      } else {
        // Non-text inline leaf (hardBreak, image, etc.) breaks text continuity
        text += '\uFFFC';
        posMap.push(childStart);
      }
    });

    const haystack = foldForSearch(text, caseSensitive);
    let searchFrom = 0;
    while (searchFrom <= haystack.length - needle.length) {
      const found = haystack.indexOf(needle, searchFrom);
      if (found === -1) break;
      const endIdx = found + needle.length - 1;
      const from = posMap[found];
      const to = posMap[endIdx] + 1;
      matches.push({ from, to });
      searchFrom = found + Math.max(1, needle.length);
    }

    return false;
  });

  return matches;
}

function buildDecorations(
  doc: PmNode,
  matches: SearchMatch[],
  currentIndex: number,
): DecorationSet {
  if (matches.length === 0) return DecorationSet.empty;
  const decos = matches.map((m, i) =>
    Decoration.inline(m.from, m.to, {
      class: i === currentIndex ? 'pf-search-hit is-current' : 'pf-search-hit',
    }),
  );
  return DecorationSet.create(doc, decos);
}

function makeState(
  doc: PmNode,
  query: string,
  caseSensitive: boolean,
  preferredIndex: number,
): SearchPluginState {
  const matches = findMatchesInDoc(doc, query, caseSensitive);
  let currentIndex = -1;
  if (matches.length > 0) {
    if (preferredIndex >= 0 && preferredIndex < matches.length) {
      currentIndex = preferredIndex;
    } else if (preferredIndex >= matches.length) {
      currentIndex = matches.length - 1;
    } else {
      currentIndex = 0;
    }
  }
  return {
    query,
    caseSensitive,
    matches,
    currentIndex,
    decorations: buildDecorations(doc, matches, currentIndex),
  };
}

function scrollCurrentHitIntoView(view: EditorView, match: SearchMatch | undefined): void {
  if (!match || view.isDestroyed) return;
  requestAnimationFrame(() => {
    if (view.isDestroyed) return;
    const hit = view.dom.querySelector('.pf-search-hit.is-current');
    if (hit instanceof HTMLElement) {
      hit.scrollIntoView({ block: 'center', behavior: 'smooth' });
      return;
    }
    try {
      const domPos = view.domAtPos(match.from);
      const node = domPos.node;
      const el = node instanceof HTMLElement ? node : node.parentElement;
      el?.scrollIntoView({ block: 'center', behavior: 'smooth' });
    } catch {
      // Ignore out-of-range DOM mapping during rapid edits
    }
  });
}

export const SearchReplaceExtension = Extension.create<SearchReplaceOptions>({
  name: 'pfSearchReplace',

  addOptions() {
    return {
      onChange: undefined,
    };
  },

  addCommands() {
    return {
      setSearchQuery:
        (query: string, caseSensitive?: boolean) =>
        ({ state, view, dispatch }) => {
          const prev = searchReplacePluginKey.getState(state);
          const nextCase = caseSensitive ?? prev?.caseSensitive ?? false;
          const nextMatches = findMatchesInDoc(state.doc, query, nextCase);
          const nextIndex = nextMatches.length > 0 ? 0 : -1;

          const tr = state.tr.setMeta(searchReplacePluginKey, {
            type: 'set-query',
            query,
            caseSensitive: nextCase,
            index: nextIndex,
          } satisfies SearchMetaAction);

          if (nextIndex >= 0) {
            const m = nextMatches[nextIndex];
            tr.setSelection(TextSelection.create(tr.doc, m.from, m.to)).scrollIntoView();
          }
          if (dispatch) {
            dispatch(tr);
            if (nextIndex >= 0) scrollCurrentHitIntoView(view, nextMatches[nextIndex]);
          }
          return true;
        },

      setSearchCaseSensitive:
        (caseSensitive: boolean) =>
        ({ state, view, dispatch }) => {
          const prev = searchReplacePluginKey.getState(state);
          const query = prev?.query ?? '';
          const nextMatches = findMatchesInDoc(state.doc, query, caseSensitive);
          const nextIndex = nextMatches.length > 0 ? 0 : -1;

          const tr = state.tr.setMeta(searchReplacePluginKey, {
            type: 'set-case',
            caseSensitive,
            index: nextIndex,
          } satisfies SearchMetaAction);

          if (nextIndex >= 0) {
            const m = nextMatches[nextIndex];
            tr.setSelection(TextSelection.create(tr.doc, m.from, m.to)).scrollIntoView();
          }
          if (dispatch) {
            dispatch(tr);
            if (nextIndex >= 0) scrollCurrentHitIntoView(view, nextMatches[nextIndex]);
          }
          return true;
        },

      clearSearch:
        () =>
        ({ state, dispatch }) => {
          const tr = state.tr.setMeta(searchReplacePluginKey, {
            type: 'clear',
          } satisfies SearchMetaAction);
          if (dispatch) dispatch(tr);
          return true;
        },

      nextSearchMatch:
        () =>
        ({ state, view, dispatch }) => {
          const pluginState = searchReplacePluginKey.getState(state);
          if (!pluginState || pluginState.matches.length === 0) return false;
          const nextIndex = (pluginState.currentIndex + 1) % pluginState.matches.length;
          const m = pluginState.matches[nextIndex];
          const tr = state.tr
            .setMeta(searchReplacePluginKey, {
              type: 'set-index',
              index: nextIndex,
            } satisfies SearchMetaAction)
            .setSelection(TextSelection.create(state.doc, m.from, m.to))
            .scrollIntoView();
          if (dispatch) {
            dispatch(tr);
            scrollCurrentHitIntoView(view, m);
          }
          return true;
        },

      prevSearchMatch:
        () =>
        ({ state, view, dispatch }) => {
          const pluginState = searchReplacePluginKey.getState(state);
          if (!pluginState || pluginState.matches.length === 0) return false;
          const len = pluginState.matches.length;
          const prevIndex = (pluginState.currentIndex - 1 + len) % len;
          const m = pluginState.matches[prevIndex];
          const tr = state.tr
            .setMeta(searchReplacePluginKey, {
              type: 'set-index',
              index: prevIndex,
            } satisfies SearchMetaAction)
            .setSelection(TextSelection.create(state.doc, m.from, m.to))
            .scrollIntoView();
          if (dispatch) {
            dispatch(tr);
            scrollCurrentHitIntoView(view, m);
          }
          return true;
        },

      replaceCurrentMatch:
        (replacement: string) =>
        ({ state, view, dispatch }) => {
          const pluginState = searchReplacePluginKey.getState(state);
          if (
            !pluginState ||
            pluginState.matches.length === 0 ||
            pluginState.currentIndex < 0
          ) {
            return false;
          }
          const m = pluginState.matches[pluginState.currentIndex];
          // insertText writes replacement literally (so "$1" is inserted as "$1")
          const tr = state.tr.insertText(replacement, m.from, m.to);
          const remaining = findMatchesInDoc(tr.doc, pluginState.query, pluginState.caseSensitive);
          const nextIdx =
            remaining.length > 0 ? Math.min(pluginState.currentIndex, remaining.length - 1) : -1;
          tr.setMeta(searchReplacePluginKey, {
            type: 'set-index',
            index: nextIdx,
          } satisfies SearchMetaAction);
          if (nextIdx >= 0) {
            const nextMatch = remaining[nextIdx];
            tr.setSelection(TextSelection.create(tr.doc, nextMatch.from, nextMatch.to)).scrollIntoView();
          }
          if (dispatch) {
            dispatch(tr);
            if (nextIdx >= 0) scrollCurrentHitIntoView(view, remaining[nextIdx]);
          }
          return true;
        },

      replaceAllMatches:
        (replacement: string) =>
        ({ state, dispatch }) => {
          const pluginState = searchReplacePluginKey.getState(state);
          if (!pluginState || pluginState.matches.length === 0) return false;
          const tr = state.tr;
          // Apply from end to start in a single transaction -> single Ctrl+Z undo
          for (let i = pluginState.matches.length - 1; i >= 0; i--) {
            const m = pluginState.matches[i];
            tr.insertText(replacement, m.from, m.to);
          }
          if (dispatch) dispatch(tr);
          return true;
        },
    };
  },

  addProseMirrorPlugins() {
    const ext = this;

    return [
      new Plugin<SearchPluginState>({
        key: searchReplacePluginKey,
        state: {
          init() {
            return {
              query: '',
              caseSensitive: false,
              matches: [],
              currentIndex: -1,
              decorations: DecorationSet.empty,
            };
          },
          apply(tr, prev) {
            const action = tr.getMeta(searchReplacePluginKey) as SearchMetaAction | undefined;
            if (action) {
              if (action.type === 'clear') {
                return {
                  query: '',
                  caseSensitive: prev.caseSensitive,
                  matches: [],
                  currentIndex: -1,
                  decorations: DecorationSet.empty,
                };
              }
              if (action.type === 'set-query') {
                return makeState(
                  tr.doc,
                  action.query ?? '',
                  action.caseSensitive ?? prev.caseSensitive,
                  action.index ?? 0,
                );
              }
              if (action.type === 'set-case') {
                return makeState(
                  tr.doc,
                  prev.query,
                  Boolean(action.caseSensitive),
                  action.index ?? 0,
                );
              }
              if (action.type === 'set-index') {
                if (tr.docChanged) {
                  return makeState(tr.doc, prev.query, prev.caseSensitive, action.index ?? 0);
                }
                const idx =
                  prev.matches.length > 0
                    ? Math.max(0, Math.min(action.index ?? 0, prev.matches.length - 1))
                    : -1;
                return {
                  ...prev,
                  currentIndex: idx,
                  decorations: buildDecorations(tr.doc, prev.matches, idx),
                };
              }
            }

            if (tr.docChanged && prev.query) {
              return makeState(tr.doc, prev.query, prev.caseSensitive, prev.currentIndex);
            }

            return prev;
          },
        },
        props: {
          decorations(state) {
            return searchReplacePluginKey.getState(state)?.decorations;
          },
        },
        view() {
          let lastCurrent = -1;
          let lastTotal = -1;
          return {
            update(view) {
              const st = searchReplacePluginKey.getState(view.state);
              const total = st?.matches.length ?? 0;
              const current = total > 0 && st && st.currentIndex >= 0 ? st.currentIndex + 1 : 0;
              if (current !== lastCurrent || total !== lastTotal) {
                lastCurrent = current;
                lastTotal = total;
                ext.options.onChange?.({ current, total });
              }
            },
          };
        },
      }),
    ];
  },
});
