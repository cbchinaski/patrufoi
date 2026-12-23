import { Extension } from '@tiptap/core';

/**
 * Din ce paragraf al fișierului .docx vine blocul. Se copiază la Enter și la copiere; la salvare,
 * paragraful neschimbat își păstrează XML-ul original.
 */
export const DocxSourceExtension = Extension.create({
  name: 'docxSource',

  addGlobalAttributes() {
    return [
      {
        types: ['paragraph', 'heading', 'codeBlock', 'horizontalRule', 'pageBreak'],
        attributes: {
          docxFrom: {
            default: null as string | null,
            parseHTML: (element) => element.getAttribute('data-pf-from'),
            renderHTML: (attributes) => (attributes.docxFrom ? { 'data-pf-from': attributes.docxFrom } : {}),
          },
        },
      },
    ];
  },
});
