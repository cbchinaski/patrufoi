import { Extension } from '@tiptap/core';

export const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72] as const;

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    fontSize: {
      setFontSize: (fontSize: string) => ReturnType;
      unsetFontSize: () => ReturnType;
      stepFontSize: (direction: 1 | -1) => ReturnType;
    };
  }
}

export function parseFontSizePt(raw: unknown, fallback = 11): number {
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 0) return raw;
  if (typeof raw !== 'string') return fallback;
  const trimmed = raw.trim().toLowerCase();
  const ptMatch = trimmed.match(/^(\d+(?:\.\d+)?)\s*pt$/);
  if (ptMatch) return Number(ptMatch[1]);
  const pxMatch = trimmed.match(/^(\d+(?:\.\d+)?)\s*px$/);
  if (pxMatch) return Math.round(Number(pxMatch[1]) * 0.75);
  const plain = Number(trimmed);
  return Number.isFinite(plain) && plain > 0 ? Math.round(plain) : fallback;
}

export const FontSizeExtension = Extension.create({
  name: 'fontSize',

  addGlobalAttributes() {
    return [
      {
        types: ['textStyle'],
        attributes: {
          fontSize: {
            default: null,
            parseHTML: (element) => element.style.fontSize || null,
            renderHTML: (attributes) => {
              if (!attributes.fontSize) return {};
              return { style: `font-size: ${attributes.fontSize}` };
            },
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      setFontSize:
        (fontSize: string) =>
        ({ chain }) =>
          chain().setMark('textStyle', { fontSize }).run(),

      unsetFontSize:
        () =>
        ({ chain }) =>
          chain().setMark('textStyle', { fontSize: null }).removeEmptyTextStyle().run(),

      stepFontSize:
        (direction: 1 | -1) =>
        ({ editor, chain }) => {
          const base = (editor.storage as unknown as Record<string, unknown>).pfBaseSizePt;
          const currentPt = parseFontSizePt(
            editor.getAttributes('textStyle').fontSize,
            typeof base === 'number' ? base : 11,
          );
          let nextPt: number;
          if (direction > 0) {
            nextPt = FONT_SIZES.find((s) => s > currentPt) ?? FONT_SIZES[FONT_SIZES.length - 1];
          } else {
            const smaller = [...FONT_SIZES].reverse().find((s) => s < currentPt);
            nextPt = smaller ?? FONT_SIZES[0];
          }
          return chain().setMark('textStyle', { fontSize: `${nextPt}pt` }).run();
        },
    };
  },

  addKeyboardShortcuts() {
    return {
      'Mod-]': () => this.editor.commands.stepFontSize(1),
      'Mod-[': () => this.editor.commands.stepFontSize(-1),
    };
  },
});
