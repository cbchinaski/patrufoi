import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { createDocument, EditorContent, Node as TipTapNode, useEditor } from '@tiptap/react';
import { TextSelection } from '@tiptap/pm/state';
import StarterKit from '@tiptap/starter-kit';
import Underline from '@tiptap/extension-underline';
import TextAlign from '@tiptap/extension-text-align';
import TextStyle from '@tiptap/extension-text-style';
import Color from '@tiptap/extension-color';
import Highlight from '@tiptap/extension-highlight';
import FontFamily from '@tiptap/extension-font-family';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import Link from '@tiptap/extension-link';
import Placeholder from '@tiptap/extension-placeholder';
import CharacterCount from '@tiptap/extension-character-count';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import { AlertTriangle, ChevronDown, ChevronUp, Redo2, Save, Undo2, X } from 'lucide-react';
import type {
  AppTheme,
  AutosaveSettings,
  PageMargins,
  PageNumberAlign,
  PageNumberFormat,
  PageNumberPosition,
  PageOrientation,
  PageSize,
  ProseMirrorNode,
} from '@shared/types';
import { WordRibbon } from './WordRibbon';
import { PaginationExtension, formatPageNumberLabel } from './PaginationExtension';
import { IndentExtension } from './IndentExtension';
import { ResizableImageExtension } from './ResizableImageExtension';
import { FontSizeExtension } from './FontSizeExtension';
import {
  PlainTextExtension,
  pastePlainText,
  plainTextInput,
  plainTextKeyDown,
  setPlainTextMode,
} from './PlainTextExtension';
import { LineHeightExtension } from './LineHeightExtension';
import { DocxSourceExtension } from './DocxSourceExtension';
import { DocxParagraphExtension } from './DocxParagraphExtension';
import { docStyleCssVars, fontCss, type DocBandStyle, type DocPageSetup, type DocStyle } from '@shared/doc-style';
import { PageBreakNode } from './PageBreakNode';
import { CommentMark } from './CommentMark';
import { CommentsPanel } from './CommentsPanel';
import { useDocComments } from './useDocComments';
import { TableOfContentsExtension } from './TableOfContentsExtension';
import { DocxLayoutExtension, DocxTable, DocxTableRow, DocxTableView, docxCellAttribute } from './DocxLayoutExtension';
import { SearchReplaceExtension, type SearchSummary } from './SearchReplaceExtension';
import { downscaleDataUrl } from './image-downscale';
import { computeInitialImageWidthPx } from './image-sizing';
import { getMarginsPx, getMarginsTwips, getPagePx, getPageTwips, pageChoice } from '@shared/page-setup';
import { MODULE_NAMES } from '@shared/app-info';
import { suggestDocsFileName } from '@shared/file-names';
import { isPlainTextPath } from '@shared/plain-text';
import { useDocumentLifecycle } from '../../hooks/useDocumentLifecycle';
import { useDocCounts } from './useDocCounts';
import { useEditorRedraw } from './useEditorRedraw';
import {
  RO_DIACRITIC_SHORTCUTS,
  fixCedillaDiacritics,
  fixCedillaDiacriticsWithCount,
} from '@shared/diacritics';

interface WordEditorProps {
  initialFilePath?: string;
  initialFileName?: string;
  initialHtml?: string;
  initialContent?: ProseMirrorNode;
  initialWarnings?: string[];
  /** Copia .docx de la deschidere: salvarea pornește din ea. */
  initialOriginalId?: string;
  initialTargetHash?: string;
  initialDocId?: string;
  initialDirty?: boolean;
  initialPageSettings?: AutosaveSettings;
  initialMarkdownFrontmatter?: string;
  theme: AppTheme;
  autoSaveEnabled: boolean;
  spellLanguages: string[];
  onChangeSpellLanguages: (languages: string[]) => void;
  onBackHome: () => void;
  onOpenTemplates?: () => void;
  onToggleTheme: () => void;
  onOpenHelp?: () => void;
  onFileChanged: (filePath: string, fileName: string) => void;
  onNotifySaved?: (message: string, savedPath: string) => void;
  onNotifyError?: (message: string) => void;
  registerLeaveGuard?: (fn: (() => Promise<boolean>) | null) => void;
}

function formatHourMinute(date: Date = new Date()): string {
  return date.toLocaleTimeString('ro-RO', { hour: '2-digit', minute: '2-digit' });
}

const SPELL_LANG_OPTIONS = [
  { code: 'ro', short: 'RO', label: 'Română' },
  { code: 'en-GB', short: 'EN-UK', label: 'English (UK)' },
  { code: 'en-US', short: 'EN-US', label: 'English (US)' },
  { code: 'fr', short: 'FR', label: 'Français' },
];

const TopLevelDocument = TipTapNode.create({
  name: 'doc',
  topNode: true,
  content: '(block | topBlock)+',
});

const SafeTextAlign = TextAlign.extend({
  addCommands() {
    return {
      ...this.parent?.(),
      setTextAlign:
        (alignment: string) =>
        ({ state, tr, dispatch }) => {
          if (!this.options.alignments.includes(alignment)) return false;
          const { from, to, $to } = state.selection;
          const effectiveTo = from < to && $to.parentOffset === 0 ? Math.max(from, to - 1) : to;
          let changed = false;
          state.doc.nodesBetween(from, effectiveTo, (node, pos) => {
            if (this.options.types.includes(node.type.name)) {
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, textAlign: alignment });
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
    };
  },
});

const NON_MD_STYLE_PROPS = new Set([
  'color',
  'background',
  'background-color',
  'font-family',
  'font-size',
  'text-decoration',
  'text-decoration-line',
  'vertical-align',
  'line-height',
  'margin-left',
  'margin-top',
  'margin-bottom',
  'margin-right',
  '--pf-line-factor',
  'padding-left',
  'text-indent',
]);

function stripNonMarkdownFormattingFromHtml(html: string): { html: string; stripped: boolean } {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  let stripped = false;

  const unwrapElement = (el: Element) => {
    const parent = el.parentNode;
    if (!parent) return;
    while (el.firstChild) {
      parent.insertBefore(el.firstChild, el);
    }
    parent.removeChild(el);
  };

  for (const tag of ['u', 'sub', 'sup', 'mark', 'font']) {
    for (const el of Array.from(parsed.body.querySelectorAll(tag))) {
      stripped = true;
      unwrapElement(el);
    }
  }

  for (const el of Array.from(parsed.body.querySelectorAll('*'))) {
    const tag = el.tagName.toUpperCase();
    const isTableCell = tag === 'TH' || tag === 'TD';

    if (!isTableCell && el.hasAttribute('align')) {
      el.removeAttribute('align');
      stripped = true;
    }
    for (const attr of ['data-indent', 'data-line-height', 'data-pf-para', 'data-pf-flow', 'data-pf-cell', 'data-pf-row', 'data-pf-table']) {
      if (el.hasAttribute(attr)) {
        el.removeAttribute(attr);
        stripped = true;
      }
    }

    const rawStyle = el.getAttribute('style');
    if (rawStyle) {
      const kept: string[] = [];
      for (const decl of rawStyle.split(';')) {
        const idx = decl.indexOf(':');
        if (idx === -1) continue;
        const prop = decl.slice(0, idx).trim().toLowerCase();
        if (!prop) continue;
        if (NON_MD_STYLE_PROPS.has(prop) || (prop === 'text-align' && !isTableCell)) {
          stripped = true;
        } else {
          kept.push(decl.trim());
        }
      }
      if (kept.length > 0) {
        el.setAttribute('style', kept.join('; '));
      } else {
        el.removeAttribute('style');
      }
    }

    if (tag === 'SPAN' && el.attributes.length === 0) {
      unwrapElement(el);
    }
  }

  return { html: parsed.body.innerHTML, stripped };
}

const tableCellAlignAttribute = {
  align: {
    default: null as string | null,
    parseHTML: (element: HTMLElement) => {
      const styleAlign = element.style?.textAlign?.trim().toLowerCase();
      if (styleAlign === 'left' || styleAlign === 'center' || styleAlign === 'right') {
        return styleAlign;
      }
      const attrAlign = element.getAttribute('align')?.trim().toLowerCase();
      if (attrAlign === 'left' || attrAlign === 'center' || attrAlign === 'right') {
        return attrAlign;
      }
      return null;
    },
    renderHTML: (attributes: Record<string, unknown>) => {
      const align = attributes.align;
      if (align !== 'left' && align !== 'center' && align !== 'right') {
        return {};
      }
      return { style: `text-align: ${align}` };
    },
  },
};

const AlignedTableHeader = TableHeader.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...tableCellAlignAttribute,
      ...docxCellAttribute,
    };
  },
});

const AlignedTableCell = TableCell.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...tableCellAlignAttribute,
      ...docxCellAttribute,
    };
  },
});

/** Spațiile de la început și cele repetate dintr-un .docx sau .txt sunt text: nu se strâng la citire. */
const htmlParseOptions = (filePath: string | undefined) =>
  /\.(docx|txt)$/i.test(filePath ?? '') ? { preserveWhitespace: 'full' as const } : {};

export const WordEditor: React.FC<WordEditorProps> = ({
  initialFilePath,
  initialFileName,
  initialHtml,
  initialContent,
  initialWarnings,
  initialOriginalId,
  initialTargetHash,
  initialDocId,
  initialDirty,
  initialPageSettings,
  initialMarkdownFrontmatter,
  theme,
  autoSaveEnabled,
  spellLanguages,
  onChangeSpellLanguages,
  onBackHome,
  onOpenTemplates,
  onToggleTheme,
  onOpenHelp,
  onFileChanged,
  onNotifySaved,
  onNotifyError,
  registerLeaveGuard,
}) => {
  const [filePath, setFilePath] = useState<string | undefined>(initialFilePath);
  const [fileName, setFileName] = useState<string>(initialFileName ?? 'Document fără titlu.docx');
  const [isDirty, setIsDirty] = useState<boolean>(Boolean(initialDirty));
  const scheduleAutosaveRef = useRef<() => void>(() => {});
  /** File written in this session: it holds only what the editor holds, so there is nothing to lose. */
  const savedPathRef = useRef<string | undefined>(undefined);
  const [importedFromExternal, setImportedFromExternal] = useState<boolean>(
    Boolean(initialFilePath && !initialDirty),
  );
  const [importWarnings, setImportWarnings] = useState<string[]>(initialWarnings ?? []);
  /** Originalul .docx, hash-ul fișierului și textul din editor imediat după deschidere. */
  const originalRef = useRef<{ id: string; hash?: string; base?: ProseMirrorNode } | null>(null);
  /** Al cui sunt comentariile arătate. */
  const [commentsOf, setCommentsOf] = useState<string | undefined>(undefined);
  const [markdownFrontmatter, setMarkdownFrontmatter] = useState<string | undefined>(
    initialMarkdownFrontmatter,
  );
  const [mdViewMode, setMdViewMode] = useState<'visual' | 'source'>('visual');
  const [mdSourceText, setMdSourceText] = useState<string>('');
  const mdHistoryRef = useRef<{
    past: { text: string; pos: number }[];
    future: { text: string; pos: number }[];
    lastPushAt: number;
  }>({ past: [], future: [], lastPushAt: 0 });
  const [mdHistoryCounts, setMdHistoryCounts] = useState<{ past: number; future: number }>({
    past: 0,
    future: 0,
  });
  const [showWarningDetails, setShowWarningDetails] = useState<boolean>(false);
  const [statusText, setStatusText] = useState<string>(
    initialDirty
      ? initialDocId
        ? 'Document recuperat (nesalvat)'
        : 'Nesalvat'
      : initialFilePath
        ? 'Salvat'
        : 'Nesalvat',
  );
  const [zoom, setZoom] = useState<number>(100);
  const [pageSize, setPageSize] = useState<PageSize>(initialPageSettings?.pageSize ?? 'A4');
  const [orientation, setOrientation] = useState<PageOrientation>(
    initialPageSettings?.orientation ?? 'portrait',
  );
  const [margins, setMargins] = useState<PageMargins>(initialPageSettings?.margins ?? 'normal');
  const [showHeaderFooterBar, setShowHeaderFooterBar] = useState<boolean>(false);
  const [headerText, setHeaderText] = useState<string>(initialPageSettings?.headerText ?? '');
  const [footerText, setFooterText] = useState<string>(initialPageSettings?.footerText ?? '');
  const [showPageNumbers, setShowPageNumbers] = useState<boolean>(
    initialPageSettings?.showPageNumbers ?? true,
  );
  const [pageNumberPosition, setPageNumberPosition] = useState<PageNumberPosition>(
    initialPageSettings?.pageNumberPosition ?? 'footer',
  );
  const [pageNumberFormat, setPageNumberFormat] = useState<PageNumberFormat>(
    initialPageSettings?.pageNumberFormat ?? 'page-n',
  );
  const [pageNumberAlign, setPageNumberAlign] = useState<PageNumberAlign>(
    initialPageSettings?.pageNumberAlign ?? 'center',
  );
  const [hideFirstPageNumber, setHideFirstPageNumber] = useState<boolean>(
    initialPageSettings?.hideFirstPageNumber ?? false,
  );
  const [page, setPage] = useState<DocPageSetup | undefined>(initialPageSettings?.page);
  const [docStyle, setDocStyle] = useState<DocStyle | undefined>(initialPageSettings?.docStyle);
  const [headerStyle, setHeaderStyle] = useState<DocBandStyle | undefined>(initialPageSettings?.headerStyle);
  const [footerStyle, setFooterStyle] = useState<DocBandStyle | undefined>(initialPageSettings?.footerStyle);
  const [showFind, setShowFind] = useState<boolean>(false);
  const [findQuery, setFindQuery] = useState<string>('');
  const [findCaseSensitive, setFindCaseSensitive] = useState<boolean>(false);
  const [replaceQuery, setReplaceQuery] = useState<string>('');
  const [searchSummary, setSearchSummary] = useState<SearchSummary>({ current: 0, total: 0 });
  const findInputRef = useRef<HTMLInputElement | null>(null);
  const canvasRef = useRef<HTMLDivElement | null>(null);
  const mdSourceRef = useRef<HTMLTextAreaElement | null>(null);
  const [showLinkBar, setShowLinkBar] = useState<boolean>(false);
  const [linkUrl, setLinkUrl] = useState<string>('https://');
  const [linkText, setLinkText] = useState<string>('');
  const [pageCount, setPageCount] = useState<number>(1);
  const [showLangMenu, setShowLangMenu] = useState<boolean>(false);
  const langMenuHostRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!showLangMenu) return;
    const onOutside = (e: MouseEvent) => {
      if (langMenuHostRef.current && !langMenuHostRef.current.contains(e.target as Node)) {
        setShowLangMenu(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setShowLangMenu(false);
    };
    window.addEventListener('mousedown', onOutside);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onOutside);
      window.removeEventListener('keydown', onKey);
    };
  }, [showLangMenu]);

  const handleSaveRef = useRef<() => Promise<boolean>>(async () => false);
  const editorRef = useRef<ReturnType<typeof useEditor>>(null);
  const isMarkdownDocRef = useRef<boolean>(false);
  const isPlainTextRef = useRef<boolean>(false);
  const pasteStrippedNoticeRef = useRef<boolean>(false);
  const isDark = theme === 'dark';

  const pageDims = useMemo(() => {
    const size = getPagePx(pageSize, orientation, page);
    const pad = getMarginsPx(margins, page);
    // Distanța antetului și a subsolului de marginea foii.
    const headerTop = page ? Math.round(page.headerTw / 15) : 18;
    const footerBottom = page ? Math.round(page.footerTw / 15) : 18;
    return { width: size.width, minHeight: size.height, pad, headerTop, footerBottom };
  }, [pageSize, orientation, margins, page]);

  const editor = useEditor({
    // Redesenarea barelor o comandă `useEditorRedraw`, ca pe documente lungi să nu stea în calea tastelor.
    shouldRerenderOnTransaction: false,
    extensions: [
      TopLevelDocument,
      StarterKit.configure({ document: false }),
      Underline,
      TextStyle,
      FontSizeExtension,
      Color,
      FontFamily,
      LineHeightExtension,
      PageBreakNode,
      TableOfContentsExtension,
      Highlight.configure({ multicolor: true }),
      Subscript,
      Superscript,
      SafeTextAlign.configure({ types: ['heading', 'paragraph'] }),
      DocxTable.configure({ resizable: true, View: DocxTableView }),
      DocxTableRow,
      AlignedTableHeader,
      AlignedTableCell,
      ResizableImageExtension.configure({ allowBase64: true, inline: true }),
      IndentExtension,
      DocxParagraphExtension,
      DocxSourceExtension,
      DocxLayoutExtension,
      CommentMark,
      PlainTextExtension,
      Link.configure({ openOnClick: false }),
      CharacterCount,
      Placeholder.configure({ placeholder: 'Începe să scrii documentul…' }),
      SearchReplaceExtension.configure({ onChange: setSearchSummary }),
      PaginationExtension.configure({
        pageHeight: pageDims.minHeight,
        marginTop: pageDims.pad.top,
        marginBottom: pageDims.pad.bottom,
        marginLeft: pageDims.pad.left,
        marginRight: pageDims.pad.right,
        gapHeight: 24,
        headerText: '',
        footerText: '',
        showPageNumbers: true,
        pageNumberPosition: 'footer',
        pageNumberFormat: 'page-n',
        pageNumberAlign: 'center',
        hideFirstPageNumber: false,
        onPageCountChange: setPageCount,
      }),
    ],
    // Conținutul îl pune efectul de încărcare de mai jos. Dat și aici, documentul s-ar desena de trei ori.
    content: '<p></p>',
    editorProps: {
      attributes: {
        class: 'pf-doc-editor',
        spellcheck: 'true',
      },
      handleTextInput: (view, from, to, text) =>
        isPlainTextRef.current && plainTextInput(view, from, to, text),
      handleKeyDown: (view, event) => {
        if (isPlainTextRef.current) return plainTextKeyDown(view, event);
        if (!isMarkdownDocRef.current) return false;
        if ((event.ctrlKey || event.metaKey) && !event.altKey) {
          const key = event.key.toLowerCase();
          if (
            key === 'u' ||
            (key === 'h' && event.shiftKey) ||
            key === 'e' ||
            key === 'l' ||
            key === 'r' ||
            key === 'j' ||
            key === ',' ||
            key === '.' ||
            key === '[' ||
            key === ']' ||
            event.key === 'Enter'
          ) {
            event.preventDefault();
            return true;
          }
        }
        if (event.key === 'Tab' && !event.ctrlKey && !event.metaKey && !event.altKey) {
          if (!editorRef.current?.isActive('listItem') && !editorRef.current?.isActive('table')) {
            event.preventDefault();
            return true;
          }
        }
        return false;
      },
      transformPastedText: (text) => fixCedillaDiacritics(text),
      transformPastedHTML: (html) => {
        const fixed = fixCedillaDiacritics(html);
        if (!isMarkdownDocRef.current) return fixed;
        const cleaned = stripNonMarkdownFormattingFromHtml(fixed);
        if (cleaned.stripped) {
          pasteStrippedNoticeRef.current = true;
        }
        return cleaned.html;
      },
    },
    onUpdate: ({ transaction }) => {
      if (transaction.getMeta('pfSilentAttrSync')) return;
      setIsDirty(true);
      scheduleAutosaveRef.current();
      if (pasteStrippedNoticeRef.current) {
        pasteStrippedNoticeRef.current = false;
        setStatusText('Formatările fără echivalent în Markdown au fost eliminate la lipire.');
      } else {
        setStatusText('Nesalvat');
      }
    },
  });

  useEditorRedraw(editor);

  const { docIdRef, syncDocIdForPath, confirmBeforeDiscard, scheduleAutosave } = useDocumentLifecycle({
    kind: 'docs',
    fileName,
    filePath,
    initialDocId,
    isDirty,
    autoSaveEnabled,
    canAutosave: Boolean(editor),
    autosaveDeps: [
      editor,
      mdViewMode,
      mdSourceText,
      headerText,
      footerText,
      showPageNumbers,
      pageNumberPosition,
      pageNumberFormat,
      pageNumberAlign,
      hideFirstPageNumber,
      pageSize,
      orientation,
      margins,
      page,
      docStyle,
      headerStyle,
      footerStyle,
    ],
    serializeAutosave: async () => {
      const ed = editorRef.current;
      if (!ed) return null;
      // În modul „Sursă .md” editorul vizual are încă textul de dinainte.
      const html =
        mdViewMode === 'source'
          ? (await window.patrufoi.docsParseMarkdown(mdSourceText, filePath)).html
          : ed.getHTML();
      return {
        html,
        originalId: originalRef.current?.id,
        targetHash: originalRef.current?.hash,
        headerText: headerText.trim() || undefined,
        footerText: footerText.trim() || undefined,
        showPageNumbers,
        pageNumberPosition,
        pageNumberFormat,
        pageNumberAlign,
        hideFirstPageNumber,
        pageSize,
        orientation,
        margins,
        page,
        docStyle,
        headerStyle,
        footerStyle,
      };
    },
    onSave: () => handleSaveRef.current(),
    onAutoSaved: () => setStatusText(`Auto-salvat local la ${new Date().toLocaleTimeString('ro-RO')}`),
    registerLeaveGuard,
  });
  editorRef.current = editor;
  scheduleAutosaveRef.current = scheduleAutosave;

  const applyPageSettings = useCallback((settings: AutosaveSettings | undefined) => {
    setPage(settings?.page);
    setDocStyle(settings?.docStyle);
    setHeaderStyle(settings?.headerStyle);
    setFooterStyle(settings?.footerStyle);
    if (!settings) return;
    setPageSize(settings.pageSize ?? 'A4');
    setOrientation(settings.orientation ?? 'portrait');
    setMargins(settings.margins ?? 'normal');
    setHeaderText(settings.headerText ?? '');
    setFooterText(settings.footerText ?? '');
    setShowPageNumbers(settings.showPageNumbers ?? true);
    setPageNumberPosition(settings.pageNumberPosition ?? 'footer');
    setPageNumberFormat(settings.pageNumberFormat ?? 'page-n');
    setPageNumberAlign(settings.pageNumberAlign ?? 'center');
    setHideFirstPageNumber(settings.hideFirstPageNumber ?? false);
  }, []);

  /** Ține originalul documentului abia încărcat; după recuperare baza se reface din copie. */
  const trackOriginal = useCallback(
    (id: string | undefined, hash: string | undefined, recovered: boolean) => {
      setCommentsOf(editor ? id : undefined);
      if (!editor || !id) {
        originalRef.current = null;
        return;
      }
      const record: NonNullable<typeof originalRef.current> = { id, hash };
      originalRef.current = record;
      if (!recovered) {
        record.base = editor.getJSON() as ProseMirrorNode;
        return;
      }
      void window.patrufoi.docsReadOriginal(id).then((found) => {
        if (found) {
          record.base = createDocument(found.html, editor.schema, { preserveWhitespace: 'full' }).toJSON() as ProseMirrorNode;
        }
      });
    },
    [editor],
  );

  /** Prima încărcare nu e o modificare: Anulează nu are voie să golească documentul abia deschis. */
  const loadedInto = useRef<typeof editor>(null);

  // Sync external document loads (P1-8)
  useEffect(() => {
    if (!editor) return;
    const load = editor.chain();
    if (loadedInto.current !== editor) load.setMeta('addToHistory', false);
    loadedInto.current = editor;
    setPlainTextMode(editor, isPlainTextPath(initialFilePath));
    if (initialContent !== undefined) {
      load.setContent(initialContent, false).run();
      setIsDirty(Boolean(initialDirty));
    } else if (initialHtml !== undefined) {
      load.setContent(initialHtml, false, htmlParseOptions(initialFilePath)).run();
      setIsDirty(Boolean(initialDirty));
    }
    trackOriginal(initialOriginalId, initialTargetHash, Boolean(initialDirty));
    setFilePath(initialFilePath);
    setFileName(initialFileName ?? 'Document fără titlu.docx');
    savedPathRef.current = undefined;
    setImportedFromExternal(Boolean(initialFilePath && !initialDirty));
    setImportWarnings(initialWarnings ?? []);
    setShowWarningDetails(false);
    applyPageSettings(initialPageSettings);
    if (initialDocId) {
      docIdRef.current = initialDocId;
    } else if (initialFilePath) {
      void syncDocIdForPath(initialFilePath);
    }
  }, [
    editor,
    initialFilePath,
    initialFileName,
    initialHtml,
    initialContent,
    initialWarnings,
    initialDocId,
    initialDirty,
    initialPageSettings,
    initialOriginalId,
    initialTargetHash,
    trackOriginal,
    docIdRef,
    syncDocIdForPath,
  ]);

  const isMarkdownDoc = Boolean(filePath && /\.(md|markdown)$/i.test(filePath));
  const isPlainText = isPlainTextPath(filePath);
  const comments = useDocComments(editor, isMarkdownDoc || isPlainText ? undefined : commentsOf);
  isMarkdownDocRef.current = isMarkdownDoc;
  isPlainTextRef.current = isPlainText;

  // Tot ce intră în fișier în afara textului; se compară la finalul scrierii.
  const saveExtrasKey = JSON.stringify([
    mdViewMode,
    mdSourceText,
    headerText,
    footerText,
    showPageNumbers,
    pageNumberPosition,
    pageNumberFormat,
    pageNumberAlign,
    hideFirstPageNumber,
    pageSize,
    orientation,
    margins,
    page,
    docStyle,
    headerStyle,
    footerStyle,
  ]);
  const saveExtrasKeyRef = useRef(saveExtrasKey);
  saveExtrasKeyRef.current = saveExtrasKey;

  const handleSaveAs = useCallback(async (): Promise<boolean> => {
    if (!editor) return false;
    const savedDoc = editor.state.doc;
    const res = await window.patrufoi.saveDocxAs({
      filePath,
      originalId: originalRef.current?.id,
      targetHash: originalRef.current?.hash,
      baseDoc: originalRef.current?.base,
      doc: editor.getJSON() as ProseMirrorNode,
      html: editor.getHTML(),
      rawMarkdown: mdViewMode === 'source' ? mdSourceText : undefined,
      markdownFrontmatter,
      headerText: headerText.trim() || undefined,
      footerText: footerText.trim() || undefined,
      showPageNumbers,
      pageNumberPosition,
      pageNumberFormat,
      pageNumberAlign,
      hideFirstPageNumber,
      pageSize,
      orientation,
      margins,
      page,
      docStyle,
      headerStyle,
      footerStyle,
    });
    if (res.canceled) {
      setStatusText('Salvare anulată');
      return false;
    }
    if (res.error) {
      setStatusText(`Eroare: ${res.error}`);
      onNotifyError?.(`Nu s-a salvat. ${res.error}`);
      return false;
    }
    if (res.filePath && res.fileName) {
      // Fără `originalId` fișierul a fost scris de la zero (sau e .md): originalul nu mai corespunde.
      originalRef.current =
        res.originalId && originalRef.current ? { ...originalRef.current, hash: res.targetHash } : null;
      setCommentsOf(originalRef.current?.id);
      savedPathRef.current = res.filePath;
      setFilePath(res.filePath);
      setFileName(res.fileName);
      onFileChanged(res.filePath, res.fileName);
      await syncDocIdForPath(res.filePath, true);
    }
    // Ce s-a scris cât a durat salvarea nu e în fișier: documentul rămâne nesalvat.
    const editedMeanwhile =
      !editor.state.doc.eq(savedDoc) || saveExtrasKeyRef.current !== saveExtrasKey;
    if (!editedMeanwhile) setIsDirty(false);
    setImportedFromExternal(false);
    setImportWarnings([]);
    if (res.filePath && !/\.(md|markdown)$/i.test(res.filePath)) {
      setMarkdownFrontmatter(undefined);
    }
    setShowWarningDetails(false);
    if (!editedMeanwhile) void window.patrufoi.clearAutosave(docIdRef.current);
    setStatusText(editedMeanwhile ? 'Nesalvat' : `Salvat la ${formatHourMinute()}`);
    if (res.filePath) {
      onNotifySaved?.(`Salvat: ${res.fileName ?? fileName}`, res.filePath);
    }
    return !editedMeanwhile;
  }, [
    editor,
    filePath,
    fileName,
    markdownFrontmatter,
    mdViewMode,
    mdSourceText,
    headerText,
    footerText,
    showPageNumbers,
    pageNumberPosition,
    pageNumberFormat,
    pageNumberAlign,
    hideFirstPageNumber,
    pageSize,
    orientation,
    margins,
    page,
    docStyle,
    headerStyle,
    footerStyle,
    saveExtrasKey,
    onFileChanged,
    onNotifySaved,
    onNotifyError,
  ]);

  const handleSave = useCallback(async (): Promise<boolean> => {
    if (!editor) return false;
    if ((isMarkdownDoc || isPlainText) && filePath && !isDirty) {
      setStatusText(`Salvat la ${formatHourMinute()}`);
      return true;
    }
    // Cu originalul păstrat salvarea nu rescrie nimic, deci nu are ce întreba; întreabă doar dacă peticul nu merge.
    if (
      !originalRef.current &&
      filePath &&
      !isPlainText &&
      (importedFromExternal || (!isMarkdownDoc && savedPathRef.current !== filePath))
    ) {
      const choice = await window.patrufoi.confirmOverwriteImported(
        fileName,
        filePath,
        importedFromExternal,
      );
      if (choice === 'cancel') {
        setStatusText('Salvare anulată');
        return false;
      }
      if (choice === 'copy') {
        return handleSaveAs();
      }
    }
    setStatusText('Se salvează…');
    const savedDoc = editor.state.doc;
    const res = await window.patrufoi.saveDocx({
      filePath,
      originalId: originalRef.current?.id,
      targetHash: originalRef.current?.hash,
      baseDoc: originalRef.current?.base,
      doc: editor.getJSON() as ProseMirrorNode,
      // HTML-ul îl folosește doar scrierea .md; pentru un .docx ar fi o trecere degeaba prin tot textul.
      html: filePath && /\.docx$/i.test(filePath) ? '' : editor.getHTML(),
      rawMarkdown: mdViewMode === 'source' ? mdSourceText : undefined,
      markdownFrontmatter,
      headerText: headerText.trim() || undefined,
      footerText: footerText.trim() || undefined,
      showPageNumbers,
      pageNumberPosition,
      pageNumberFormat,
      pageNumberAlign,
      hideFirstPageNumber,
      pageSize,
      orientation,
      margins,
      page,
      docStyle,
      headerStyle,
      footerStyle,
    });
    if (res.canceled) {
      setStatusText('Salvare anulată');
      return false;
    }
    if (res.error) {
      setStatusText(`Eroare: ${res.error}`);
      onNotifyError?.(`Nu s-a salvat. ${res.error}`);
      return false;
    }
    if (res.filePath && res.fileName) {
      // Fără `originalId` fișierul a fost scris de la zero (sau e .md): originalul nu mai corespunde.
      originalRef.current =
        res.originalId && originalRef.current ? { ...originalRef.current, hash: res.targetHash } : null;
      setCommentsOf(originalRef.current?.id);
      savedPathRef.current = res.filePath;
      setFilePath(res.filePath);
      setFileName(res.fileName);
      onFileChanged(res.filePath, res.fileName);
      await syncDocIdForPath(res.filePath, true);
    }
    // Ce s-a scris cât a durat salvarea nu e în fișier: documentul rămâne nesalvat.
    const editedMeanwhile =
      !editor.state.doc.eq(savedDoc) || saveExtrasKeyRef.current !== saveExtrasKey;
    if (!editedMeanwhile) setIsDirty(false);
    setImportedFromExternal(false);
    setImportWarnings([]);
    if (res.filePath && !/\.(md|markdown)$/i.test(res.filePath)) {
      setMarkdownFrontmatter(undefined);
    }
    setShowWarningDetails(false);
    if (!editedMeanwhile) void window.patrufoi.clearAutosave(docIdRef.current);
    setStatusText(editedMeanwhile ? 'Nesalvat' : `Salvat la ${formatHourMinute()}`);
    const savedPath = res.filePath ?? filePath;
    if (savedPath) {
      onNotifySaved?.(`Salvat: ${res.fileName ?? fileName}`, savedPath);
    }
    return !editedMeanwhile;
  }, [
    editor,
    isMarkdownDoc,
    isPlainText,
    isDirty,
    importedFromExternal,
    filePath,
    fileName,
    markdownFrontmatter,
    mdViewMode,
    mdSourceText,
    handleSaveAs,
    headerText,
    footerText,
    showPageNumbers,
    pageNumberPosition,
    pageNumberFormat,
    pageNumberAlign,
    hideFirstPageNumber,
    pageSize,
    orientation,
    margins,
    page,
    docStyle,
    headerStyle,
    footerStyle,
    saveExtrasKey,
    onFileChanged,
    onNotifySaved,
    onNotifyError,
  ]);

  handleSaveRef.current = handleSave;

  useEffect(() => {
    if (editor) {
      (editor.storage as unknown as Record<string, unknown>).pfMarkdownMode = isMarkdownDoc;
      setPlainTextMode(editor, isPlainText);
    }
  }, [editor, isMarkdownDoc, isPlainText]);

  const handleSwitchMdMode = useCallback(
    async (nextMode: 'visual' | 'source') => {
      if (!editor || nextMode === mdViewMode) return;
      if (nextMode === 'source') {
        const pos = editor.state.selection.from;
        const docSize = editor.state.doc.content.size;
        const $pos = editor.state.doc.resolve(pos);
        const blockText = $pos.parent.textContent.trim();
        const textBefore = editor.state.doc.textBetween(0, pos, '\n');
        const fullText = editor.state.doc.textBetween(0, docSize, '\n');
        const ratio =
          fullText.length > 0
            ? textBefore.length / fullText.length
            : canvasRef.current
              ? canvasRef.current.scrollTop /
                Math.max(1, canvasRef.current.scrollHeight - canvasRef.current.clientHeight)
              : 0;

        const md = await window.patrufoi.docsPreviewMarkdown(
          editor.getHTML(),
          markdownFrontmatter,
        );

        // Find the occurrence of the current block/phrase closest to proportional offset
        const expectedOffset = Math.round(ratio * md.length);
        let targetIdx = expectedOffset;
        const anchorCandidates = [
          blockText.slice(0, 40).trim(),
          blockText.slice(-40).trim(),
        ].filter((s) => s.length >= 3);

        let bestDist = Infinity;
        for (const needle of anchorCandidates) {
          let searchFrom = 0;
          while (searchFrom < md.length) {
            const idx = md.indexOf(needle, searchFrom);
            if (idx === -1) break;
            const dist = Math.abs(idx - expectedOffset);
            if (dist < bestDist) {
              bestDist = dist;
              targetIdx = idx;
            }
            searchFrom = idx + needle.length;
          }
        }

        setMdSourceText(md);
        mdHistoryRef.current = { past: [], future: [], lastPushAt: 0 };
        setMdHistoryCounts({ past: 0, future: 0 });
        // Caseta sursei trebuie să existe când îi așezăm cursorul.
        flushSync(() => setMdViewMode('source'));
        requestAnimationFrame(() => {
          const ta = mdSourceRef.current;
          if (!ta) return;
          const clamped = Math.max(0, Math.min(md.length, targetIdx));
          ta.focus();
          ta.setSelectionRange(clamped, clamped);
          const totalLines = Math.max(1, md.split('\n').length);
          const lineIdx = md.slice(0, clamped).split('\n').length - 1;
          const targetScroll =
            (lineIdx / totalLines) * ta.scrollHeight - ta.clientHeight * 0.35;
          ta.scrollTop = Math.max(0, targetScroll);
        });
        return;
      }

      // Switching source -> visual: preserve caret/scroll area
      const ta = mdSourceRef.current;
      const selStart = ta ? ta.selectionStart : 0;
      const srcLen = Math.max(1, mdSourceText.length);
      const lineStart = mdSourceText.lastIndexOf('\n', Math.max(0, selStart - 1)) + 1;
      const lineEndIdx = mdSourceText.indexOf('\n', selStart);
      const rawLine = mdSourceText
        .slice(lineStart, lineEndIdx === -1 ? mdSourceText.length : lineEndIdx)
        .replace(/^#{1,6}\s+|^[-*+]\s+|^\d+\.\s+|^>\s+/, '')
        .replace(/[*_`~[\]]/g, '')
        .trim();
      const ratio =
        selStart > 0
          ? selStart / srcLen
          : ta
            ? ta.scrollTop / Math.max(1, ta.scrollHeight - ta.clientHeight)
            : 0;

      const parsed = await window.patrufoi.docsParseMarkdown(mdSourceText, filePath);
      editor.commands.setContent(parsed.html, false);
      setMarkdownFrontmatter(parsed.markdownFrontmatter);
      setImportWarnings(parsed.warnings);
      setMdViewMode('visual');

      requestAnimationFrame(() => {
        const docSize = editor.state.doc.content.size;
        let targetPos = Math.max(1, Math.min(docSize, Math.round(ratio * docSize)));
        if (rawLine.length >= 3) {
          const needle = rawLine.slice(0, 40);
          let bestDist = Infinity;
          editor.state.doc.descendants((node, pos) => {
            if (node.isTextblock && node.textContent.includes(needle)) {
              const dist = Math.abs(pos - targetPos);
              if (dist < bestDist) {
                bestDist = dist;
                targetPos = pos + 1;
              }
            }
            return true;
          });
        }
        try {
          editor.chain().focus().setTextSelection(targetPos).scrollIntoView().run();
        } catch {
          if (canvasRef.current) {
            canvasRef.current.scrollTop =
              ratio * Math.max(0, canvasRef.current.scrollHeight - canvasRef.current.clientHeight);
          }
        }
      });
    },
    [editor, mdViewMode, markdownFrontmatter, mdSourceText, filePath],
  );

  const handleMdSourceUndo = useCallback(() => {
    const { past, future } = mdHistoryRef.current;
    if (past.length === 0) return;
    const prevSnap = past[past.length - 1];
    const nextPast = past.slice(0, -1);
    const curPos = mdSourceRef.current?.selectionStart ?? mdSourceText.length;
    const nextFuture = [...future, { text: mdSourceText, pos: curPos }].slice(-50);
    mdHistoryRef.current = { past: nextPast, future: nextFuture, lastPushAt: 0 };
    setMdHistoryCounts({ past: nextPast.length, future: nextFuture.length });
    setMdSourceText(prevSnap.text);
    setIsDirty(true);
    requestAnimationFrame(() => {
      const ta = mdSourceRef.current;
      if (!ta) return;
      const p = Math.max(0, Math.min(prevSnap.text.length, prevSnap.pos));
      ta.focus();
      ta.setSelectionRange(p, p);
    });
  }, [mdSourceText]);

  const handleMdSourceRedo = useCallback(() => {
    const { past, future } = mdHistoryRef.current;
    if (future.length === 0) return;
    const nextSnap = future[future.length - 1];
    const nextFuture = future.slice(0, -1);
    const curPos = mdSourceRef.current?.selectionStart ?? mdSourceText.length;
    const nextPast = [...past, { text: mdSourceText, pos: curPos }].slice(-50);
    mdHistoryRef.current = { past: nextPast, future: nextFuture, lastPushAt: 0 };
    setMdHistoryCounts({ past: nextPast.length, future: nextFuture.length });
    setMdSourceText(nextSnap.text);
    setIsDirty(true);
    requestAnimationFrame(() => {
      const ta = mdSourceRef.current;
      if (!ta) return;
      const p = Math.max(0, Math.min(nextSnap.text.length, nextSnap.pos));
      ta.focus();
      ta.setSelectionRange(p, p);
    });
  }, [mdSourceText]);

  useEffect(() => {
    const onWheel = (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.deltaY === 0) return;
      e.preventDefault();
      const step = e.deltaY < 0 ? 5 : -5;
      setZoom((prev) => Math.max(70, Math.min(150, prev + step)));
    };
    window.addEventListener('wheel', onWheel, { passive: false });
    return () => window.removeEventListener('wheel', onWheel);
  }, []);

  const handleNew = useCallback(async () => {
    if (!(await confirmBeforeDiscard())) return;
    await syncDocIdForPath();
    if (editor) setPlainTextMode(editor, false);
    editor?.commands.setContent('<p></p>', false);
    originalRef.current = null;
    setCommentsOf(undefined);
    setFilePath(undefined);
    setFileName('Document fără titlu.docx');
    setIsDirty(false);
    setImportedFromExternal(false);
    setImportWarnings([]);
    setMarkdownFrontmatter(undefined);
    setMdViewMode('visual');
    setMdSourceText('');
    setShowWarningDetails(false);
    setDocStyle(undefined);
    setHeaderStyle(undefined);
    setFooterStyle(undefined);
    setStatusText('Nesalvat');
  }, [editor, confirmBeforeDiscard, syncDocIdForPath]);

  const handleOpen = useCallback(async () => {
    if (!(await confirmBeforeDiscard())) return;
    const res = await window.patrufoi.openFileDialog('docs');
    if (res.canceled) return;
    if (res.error) {
      setStatusText(`Eroare: ${res.error}`);
      return;
    }
    if (res.html !== undefined) {
      await syncDocIdForPath(res.filePath);
      if (editor) setPlainTextMode(editor, isPlainTextPath(res.filePath));
      editor?.commands.setContent(res.html, false, htmlParseOptions(res.filePath));
      trackOriginal(res.originalId, res.targetHash, false);
      applyPageSettings(res.pageSettings);
      setFilePath(res.filePath);
      setFileName(res.fileName ?? 'Document.docx');
      setIsDirty(false);
      savedPathRef.current = undefined;
      setImportedFromExternal(Boolean(res.filePath));
      setImportWarnings(res.warnings ?? []);
      setMarkdownFrontmatter(res.markdownFrontmatter);
      setMdViewMode('visual');
      setMdSourceText('');
      setShowWarningDetails(false);
      if (res.filePath && res.fileName) {
        onFileChanged(res.filePath, res.fileName);
      }
      setStatusText(`Deschis: ${res.fileName}`);
    }
  }, [editor, confirmBeforeDiscard, onFileChanged, applyPageSettings, trackOriginal]);

  const handleExportPdf = useCallback(async () => {
    const suggestedName = filePath
      ? fileName
      : suggestDocsFileName(editor?.getJSON() as ProseMirrorNode | undefined, '.pdf');
    const res = await window.patrufoi.exportPdf({
      suggestedName,
      pageSize,
      landscape: orientation === 'landscape',
      margins,
      page,
    });
    if (res.canceled) return;
    if (res.error) {
      setStatusText(`Eroare PDF: ${res.error}`);
      onNotifyError?.(`Nu s-a creat PDF-ul. ${res.error}`);
      return;
    }
    setStatusText(`Exportat PDF: ${res.fileName}`);
    if (res.filePath) {
      onNotifySaved?.(`Exportat PDF: ${res.fileName}`, res.filePath);
    }
  }, [editor, filePath, fileName, pageSize, orientation, margins, page, onNotifySaved, onNotifyError]);

  const handleSendToTeacher = useCallback(async () => {
    const suggestedName = filePath
      ? fileName
      : suggestDocsFileName(editor?.getJSON() as ProseMirrorNode | undefined, '.pdf');
    const res = await window.patrufoi.exportPdf({
      suggestedName,
      pageSize,
      landscape: orientation === 'landscape',
      margins,
      page,
    });
    if (res.canceled || res.error || !res.filePath) {
      if (res.error) {
        setStatusText(`Eroare PDF: ${res.error}`);
        onNotifyError?.(`Nu s-a creat PDF-ul. ${res.error}`);
      }
      return;
    }
    setStatusText(`Pregătit pentru profesor: ${res.fileName}`);
    await window.patrufoi.showItemInFolder(res.filePath);
    onNotifySaved?.(`Pregătit pentru profesor: ${res.fileName}`, res.filePath);
  }, [fileName, pageSize, orientation, margins, page, onNotifySaved, onNotifyError]);

  const handlePrint = useCallback(async () => {
    const res = await window.patrufoi.printDocument({
      pageSize,
      landscape: orientation === 'landscape',
      margins,
      page,
    });
    if (!res.ok && res.error) setStatusText(res.error);
  }, [pageSize, orientation, margins, page]);

  const handleInsertImage = useCallback(async () => {
    if (!editor) return;
    const res = await window.patrufoi.pickImageAsDataUrl();
    if (res.canceled || !res.dataUrl) return;

    const pagePx = getPagePx(pageSize, orientation, page);
    const marginsPx = getMarginsPx(margins, page);
    const columnWidthPx = Math.max(200, pagePx.width - marginsPx.left - marginsPx.right);
    const usablePageHeightPx = Math.max(200, pagePx.height - marginsPx.top - marginsPx.bottom);

    let imgAttrs: Record<string, unknown> = { src: res.dataUrl, wrap: 'inline' };
    try {
      const processed = await downscaleDataUrl(res.dataUrl, 2000);
      const initialWidth = computeInitialImageWidthPx(
        processed.naturalWidth,
        processed.naturalHeight,
        columnWidthPx,
        usablePageHeightPx,
      );
      imgAttrs = {
        src: processed.dataUrl,
        naturalWidth: processed.naturalWidth,
        naturalHeight: processed.naturalHeight,
        width: `${initialWidth}px`,
        wrap: 'inline',
      };
    } catch {
      // Fallback to raw dataUrl without natural dimensions
    }

    const { state } = editor;
    const { schema, selection } = state;
    const imageType = schema.nodes.image;
    const paraType = schema.nodes.paragraph;
    if (!imageType || !paraType) {
      editor.chain().focus().setImage({ src: String(imgAttrs.src) }).run();
      return;
    }

    const imgNode = imageType.create(imgAttrs);
    const imgPara = paraType.create(null, imgNode);
    const emptyPara = paraType.create();
    const $from = selection.$from;
    const tr = state.tr;

    if ($from.parent.type === paraType) {
      const isEmpty = $from.parent.content.size === 0;
      const atStart = $from.parentOffset === 0;
      const atEnd = $from.parentOffset === $from.parent.content.size;

      if (isEmpty) {
        const pStart = $from.before($from.depth);
        const pEnd = $from.after($from.depth);
        tr.replaceWith(pStart, pEnd, [imgPara, emptyPara]);
        tr.setSelection(TextSelection.create(tr.doc, pStart + imgPara.nodeSize + 1));
      } else if (atEnd) {
        const insertPos = $from.after($from.depth);
        tr.insert(insertPos, [imgPara, emptyPara]);
        tr.setSelection(TextSelection.create(tr.doc, insertPos + imgPara.nodeSize + 1));
      } else if (atStart) {
        const insertPos = $from.before($from.depth);
        tr.insert(insertPos, imgPara);
        tr.setSelection(TextSelection.create(tr.doc, insertPos + imgPara.nodeSize + 1));
      } else {
        const splitPos = selection.from;
        tr.split(splitPos);
        const betweenPos = splitPos + 1;
        tr.insert(betweenPos, imgPara);
        tr.setSelection(TextSelection.create(tr.doc, betweenPos + imgPara.nodeSize + 1));
      }
      editor.view.dispatch(tr.scrollIntoView());
      editor.commands.focus();
    } else {
      editor
        .chain()
        .focus()
        .insertContent([
          { type: 'paragraph', content: [{ type: 'image', attrs: imgAttrs }] },
          { type: 'paragraph' },
        ])
        .run();
    }
  }, [editor, pageSize, orientation, margins, page]);

  const handleCopySelection = useCallback(async () => {
    if (!editor) return;
    const { from, to, empty } = editor.state.selection;
    if (empty) {
      setStatusText('Selectează text pentru a copia');
      return;
    }
    const text = editor.state.doc.textBetween(from, to, '\n');
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      await window.patrufoi.copyText(text);
    }
    setStatusText('Copiat în clipboard');
    editor.commands.focus();
  }, [editor]);

  const handlePasteClipboard = useCallback(async () => {
    if (!editor) return;
    try {
      const text = await window.patrufoi.readClipboardText();
      if (!text) {
        setStatusText('Clipboard-ul este gol');
        return;
      }
      if (isPlainText) {
        pastePlainText(editor, text);
        return;
      }
      const fixed = fixCedillaDiacritics(text);
      editor.chain().focus().insertContent(fixed).run();
    } catch {
      setStatusText('Nu am putut citi clipboard-ul (folosește Ctrl+V)');
    }
  }, [editor, isPlainText]);

  const handleFixDiacritics = useCallback(() => {
    if (!editor) return;
    const { state } = editor;
    const tr = state.tr;
    let totalFixed = 0;

    state.doc.descendants((node, pos) => {
      if (node.isText && node.text) {
        const { text: fixed, count } = fixCedillaDiacriticsWithCount(node.text);
        if (count > 0) {
          totalFixed += count;
          tr.replaceWith(pos, pos + node.nodeSize, state.schema.text(fixed, node.marks));
        }
      }
    });

    if (tr.docChanged) {
      editor.view.dispatch(tr);
    }

    const fixedHeader = fixCedillaDiacriticsWithCount(headerText);
    if (fixedHeader.count > 0) {
      totalFixed += fixedHeader.count;
      setHeaderText(fixedHeader.text);
      setIsDirty(true);
    }

    const fixedFooter = fixCedillaDiacriticsWithCount(footerText);
    if (fixedFooter.count > 0) {
      totalFixed += fixedFooter.count;
      setFooterText(fixedFooter.text);
      setIsDirty(true);
    }

    if (totalFixed > 0) {
      setStatusText(
        `Reparate ${totalFixed} ${totalFixed === 1 ? 'diacritică' : 'diacritice'} (sedilă → virgulă)`,
      );
    } else {
      setStatusText('Toate diacriticele sunt deja corecte');
    }
  }, [editor, headerText, footerText]);

  const handleOpenLinkBar = useCallback(() => {
    if (!editor) return;
    const prevHref = (editor.getAttributes('link').href as string | undefined) ?? 'https://';
    const { from, to } = editor.state.selection;
    const selected = editor.state.doc.textBetween(from, to, ' ');
    setLinkUrl(prevHref);
    setLinkText(selected);
    setShowLinkBar((prev) => !prev);
  }, [editor]);

  const handleApplyLink = () => {
    if (!editor) return;
    const cleanUrl = linkUrl.trim();
    if (!cleanUrl) {
      editor.chain().focus().extendMarkRange('link').unsetLink().run();
      setShowLinkBar(false);
      return;
    }
    const normalizedUrl = /^(https?:\/\/|mailto:)/i.test(cleanUrl) ? cleanUrl : `https://${cleanUrl}`;
    const { from, to } = editor.state.selection;
    if (from === to) {
      const label = linkText.trim() || normalizedUrl;
      editor
        .chain()
        .focus()
        .insertContent(`<a href="${normalizedUrl}">${label}</a> `)
        .run();
    } else {
      editor.chain().focus().extendMarkRange('link').setLink({ href: normalizedUrl }).run();
    }
    setShowLinkBar(false);
  };

  const handleRemoveLink = () => {
    if (!editor) return;
    editor.chain().focus().extendMarkRange('link').unsetLink().run();
    setShowLinkBar(false);
  };

  const handleOpenFind = useCallback(() => {
    setShowFind(true);
    if (editor) {
      const { from, to } = editor.state.selection;
      if (from < to) {
        const selected = editor.state.doc.textBetween(from, to, ' ').trim();
        if (selected && !selected.includes('\n')) {
          setFindQuery(selected);
          editor.commands.setSearchQuery(selected, findCaseSensitive);
        }
      } else if (findQuery) {
        editor.commands.setSearchQuery(findQuery, findCaseSensitive);
      }
    }
    requestAnimationFrame(() => {
      findInputRef.current?.focus();
      findInputRef.current?.select();
    });
  }, [editor, findQuery, findCaseSensitive]);

  const handleCloseFind = useCallback(() => {
    setShowFind(false);
    editor?.commands.clearSearch();
    editor?.commands.focus();
  }, [editor]);

  const handleFindQueryChange = (nextQuery: string) => {
    setFindQuery(nextQuery);
    editor?.commands.setSearchQuery(nextQuery, findCaseSensitive);
  };

  const handleToggleCaseSensitive = () => {
    const next = !findCaseSensitive;
    setFindCaseSensitive(next);
    editor?.commands.setSearchCaseSensitive(next);
  };

  const handleReplaceCurrent = () => {
    if (!editor || !findQuery) return;
    if (editor.commands.replaceCurrentMatch(replaceQuery)) {
      setStatusText(`Înlocuit o apariție a „${findQuery}”`);
    } else {
      setStatusText(`Nu s-a găsit „${findQuery}”`);
    }
  };

  const handleReplaceAll = () => {
    if (!editor || !findQuery) return;
    const totalBefore = searchSummary.total;
    if (editor.commands.replaceAllMatches(replaceQuery)) {
      setStatusText(`Înlocuite ${totalBefore} apariții ale „${findQuery}” cu „${replaceQuery}”`);
    } else {
      setStatusText(`Nu s-a găsit „${findQuery}”`);
    }
  };

  // Global keyboard shortcuts
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        if (e.shiftKey) void handleSaveAs();
        else void handleSave();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'o') {
        e.preventDefault();
        void handleOpen();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        handleOpenFind();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'p') {
        e.preventDefault();
        void handlePrint();
      } else if (
        e.altKey &&
        !e.ctrlKey &&
        !e.metaKey &&
        !e.getModifierState('AltGraph') &&
        editor?.isFocused
      ) {
        const entry = RO_DIACRITIC_SHORTCUTS[e.code];
        if (entry) {
          e.preventDefault();
          editor.chain().focus().insertContent(e.shiftKey ? entry.upper : entry.lower).run();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [editor, handleSave, handleSaveAs, handleOpen, handleOpenFind, handlePrint]);

  // Inject dynamic @page rule (size, margins, header/footer/page numbers via CSS margin boxes — K1)
  useEffect(() => {
    const id = 'pf-page-style';
    let styleEl = document.getElementById(id) as HTMLStyleElement | null;
    if (!styleEl) {
      styleEl = document.createElement('style');
      styleEl.id = id;
      document.head.appendChild(styleEl);
    }

    const escCss = (s: string) =>
      s.replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\r?\n/g, ' ');

    const numberExpr: Record<PageNumberFormat, string> = {
      number: 'counter(page)',
      'page-n': '"Pagina " counter(page)',
      'page-n-of-total': '"Pagina " counter(page) " din " counter(pages)',
    };

    const marginBoxStyle =
      'font: 9pt Calibri, "Segoe UI", Arial, sans-serif; color: #64748B; white-space: pre;';

    const bandBox = (style: DocBandStyle | undefined) =>
      style
        ? `font: ${style.sizePt ?? 10}pt ${fontCss(style.font ?? 'Times New Roman')}; color: ${style.color ?? '#000000'}; white-space: pre;`
        : marginBoxStyle;

    const buildBandContent = (text: string, includeNum: boolean): string | null => {
      const clean = text.trim();
      const numPart = includeNum ? numberExpr[pageNumberFormat] : '';
      if (clean && numPart) {
        return `"${escCss(clean)}   \\2014   " ${numPart}`;
      }
      if (clean) return `"${escCss(clean)}"`;
      if (numPart) return numPart;
      return null;
    };

    const headerHasNum = showPageNumbers && pageNumberPosition === 'header';
    const footerHasNum = showPageNumbers && pageNumberPosition === 'footer';
    const headerContent = buildBandContent(headerText, headerHasNum);
    const footerContent = buildBandContent(footerText, footerHasNum);

    const headerSlot = `@top-${headerHasNum ? pageNumberAlign : (headerStyle?.align ?? 'right')}`;
    // Cu foaia din fișier, antetul și subsolul stau la distanța lor de margine.
    const m = getMarginsTwips(margins, page);
    const left = (m.left + (page?.gutterTw ?? 0)) / 20;
    const right = m.right / 20;
    // Marginile laterale le ține textul, nu foaia: ce iese din coloană (tabel lat, retragere negativă) are loc
    // până la marginea hârtiei, ca în Word, în loc să facă Chromium să micșoreze tot documentul.
    const bandSides = `padding-left: ${left}pt; padding-right: ${right}pt;`;
    const headerAt = page ? `vertical-align: top; padding-top: ${page.headerTw / 20}pt;` : 'vertical-align: bottom; padding-bottom: 10px;';
    const footerAt = page ? `vertical-align: bottom; padding-bottom: ${page.footerTw / 20}pt;` : 'vertical-align: top; padding-top: 10px;';
    const footerSlot = `@bottom-${footerHasNum ? pageNumberAlign : (footerStyle?.align ?? 'center')}`;

    const marginBoxes: string[] = [];
    if (headerContent) {
      marginBoxes.push(
        `${headerSlot} { content: ${headerContent}; ${bandBox(headerStyle)} ${headerAt} ${bandSides} }`,
      );
    }
    if (footerContent) {
      marginBoxes.push(
        `${footerSlot} { content: ${footerContent}; ${bandBox(footerStyle)} ${footerAt} ${bandSides} }`,
      );
    }

    const firstPageRule = hideFirstPageNumber
      ? `@page :first { @top-left { content: none; } @top-center { content: none; } @top-right { content: none; } @bottom-left { content: none; } @bottom-center { content: none; } @bottom-right { content: none; } }`
      : '';

    const sheet = getPageTwips(pageSize, page);
    const [w, h] = orientation === 'landscape' ? [sheet.height, sheet.width] : [sheet.width, sheet.height];
    styleEl.textContent = `@page { size: ${w / 20}pt ${h / 20}pt; margin: ${m.top / 20}pt 0 ${m.bottom / 20}pt 0; background: #ffffff; ${marginBoxes.join(' ')} } ${firstPageRule} @media print { .print-page .pf-doc-editor { padding: 0 ${right}pt 0 ${left}pt; } }`;

    return () => {
      document.getElementById(id)?.remove();
    };
  }, [
    pageSize,
    orientation,
    margins,
    page,
    headerText,
    footerText,
    showPageNumbers,
    pageNumberPosition,
    pageNumberFormat,
    pageNumberAlign,
    hideFirstPageNumber,
    headerStyle,
    footerStyle,
  ]);

  // Sync pagination options whenever page size, orientation, margins, or header/footer/page numbers change
  useEffect(() => {
    if (!editor) return;
    const ext = editor.extensionManager.extensions.find((e) => e.name === 'pfPagination');
    if (ext) {
      ext.options.pageHeight = pageDims.minHeight;
      ext.options.marginTop = pageDims.pad.top;
      ext.options.marginBottom = pageDims.pad.bottom;
      ext.options.marginLeft = pageDims.pad.left;
      ext.options.marginRight = pageDims.pad.right;
      ext.options.headerText = headerText.trim();
      ext.options.footerText = footerText.trim();
      ext.options.showPageNumbers = showPageNumbers;
      ext.options.pageNumberPosition = pageNumberPosition;
      ext.options.pageNumberFormat = pageNumberFormat;
      ext.options.pageNumberAlign = pageNumberAlign;
      ext.options.hideFirstPageNumber = hideFirstPageNumber;
      ext.options.headerStyle = headerStyle;
      ext.options.footerStyle = footerStyle;
      ext.options.headerDistance = pageDims.headerTop;
      ext.options.footerDistance = pageDims.footerBottom;
      (editor.storage as unknown as { docxLayout: { lists: object } }).docxLayout.lists = docStyle?.lists ?? {};
      ext.options.collapseMargins = Boolean(docStyle);
      (editor.storage as unknown as Record<string, unknown>).pfBaseSizePt = docStyle?.base.sizePt;
      editor.view.dispatch(editor.state.tr.setMeta('pfPaginationRefresh', true));
    }
  }, [
    editor,
    pageDims,
    headerText,
    footerText,
    showPageNumbers,
    pageNumberPosition,
    pageNumberFormat,
    pageNumberAlign,
    hideFirstPageNumber,
    docStyle,
    headerStyle,
    footerStyle,
  ]);

  const bandTextCss = (style: DocBandStyle | undefined): React.CSSProperties | undefined =>
    style
      ? {
          fontFamily: fontCss(style.font ?? 'Times New Roman'),
          fontSize: `${style.sizePt ?? 10}pt`,
          color: style.color ?? '#000000',
        }
      : undefined;
  const justifyFor = (align: PageNumberAlign) =>
    align === 'left' ? 'flex-start' : align === 'right' ? 'flex-end' : 'center';

  const { words, characters } = useDocCounts(editor);

  const alignJustify =
    pageNumberAlign === 'left'
      ? 'flex-start'
      : pageNumberAlign === 'right'
        ? 'flex-end'
        : 'center';

  const firstPageHeaderDisplay = (() => {
    if (hideFirstPageNumber) return '';
    const showNum = showPageNumbers && pageNumberPosition === 'header';
    const numStr = showNum ? formatPageNumberLabel(1, pageCount, pageNumberFormat) : '';
    if (headerText.trim() && numStr) return `${headerText.trim()}   —   ${numStr}`;
    return headerText.trim() || numStr;
  })();

  const lastPageFooterDisplay = (() => {
    if (hideFirstPageNumber && pageCount === 1) return '';
    const showNum = showPageNumbers && pageNumberPosition === 'footer';
    const numStr = showNum ? formatPageNumberLabel(pageCount, pageCount, pageNumberFormat) : '';
    if (footerText.trim() && numStr) return `${footerText.trim()}   —   ${numStr}`;
    return footerText.trim() || numStr;
  })();

  return (
    <div data-module="docs" className="h-full flex flex-col bg-app text-ink">
      <WordRibbon
        editor={editor}
        fileName={fileName}
        isDirty={isDirty}
        theme={theme}
        documentPage={page ? pageChoice(page) : undefined}
        pageSize={pageSize}
        orientation={orientation}
        margins={margins}
        showHeaderFooterBar={showHeaderFooterBar}
        showPageNumbers={showPageNumbers}
        onBackHome={() => {
          void confirmBeforeDiscard().then((ok) => {
            if (ok) onBackHome();
          });
        }}
        onNew={handleNew}
        onOpenTemplates={onOpenTemplates}
        onOpen={handleOpen}
        onSave={handleSave}
        onSaveAs={handleSaveAs}
        onExportPdf={handleExportPdf}
        onSendToTeacher={handleSendToTeacher}
        onPrint={handlePrint}
        onInsertImage={handleInsertImage}
        onToggleLinkBar={handleOpenLinkBar}
        onToggleFind={() => {
          if (showFind) handleCloseFind();
          else handleOpenFind();
        }}
        onCopy={() => void handleCopySelection()}
        onPaste={() => void handlePasteClipboard()}
        onToggleTheme={onToggleTheme}
        onOpenHelp={onOpenHelp}
        onUndoOverride={mdViewMode === 'source' ? handleMdSourceUndo : undefined}
        onRedoOverride={mdViewMode === 'source' ? handleMdSourceRedo : undefined}
        canUndoOverride={mdHistoryCounts.past > 0}
        canRedoOverride={mdHistoryCounts.future > 0}
        onChangePageSize={setPageSize}
        onChangeOrientation={setOrientation}
        onChangeMargins={setMargins}
        onToggleHeaderFooterBar={() => setShowHeaderFooterBar((prev) => !prev)}
        onTogglePageNumbers={() => {
          setShowPageNumbers((prev) => !prev);
          setIsDirty(true);
          setStatusText('Nesalvat');
        }}
        onFixDiacritics={handleFixDiacritics}
        docStyle={docStyle}
        markdownMode={isMarkdownDoc}
        plainText={isPlainText}
        comments={comments.comments.length > 0 ? { count: comments.comments.length, open: comments.open, onToggle: comments.toggle } : undefined}
      />

      {/* Import warnings banner (P1-5) */}
      {importWarnings.length > 0 && (
        <div
          data-testid="pf-import-warnings"
          className={`no-print px-4 py-2 border-b text-xs ${
            isDark
              ? 'bg-amber-950/60 border-amber-800/80 text-amber-100'
              : 'bg-amber-50 border-amber-200 text-amber-950'
          }`}
        >
          <div className="flex items-center gap-2">
            <AlertTriangle className="w-3.5 h-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
            <span>
              Importul a simplificat {importWarnings.length}{' '}
              {importWarnings.length === 1 ? 'element' : 'elemente'}
            </span>
            <button
              type="button"
              onClick={() => setShowWarningDetails((prev) => !prev)}
              className="underline font-medium hover:opacity-80 cursor-pointer"
            >
              {showWarningDetails ? 'Ascunde detalii' : 'Detalii'}
            </button>
            <button
              type="button"
              onClick={() => {
                setImportWarnings([]);
                setShowWarningDetails(false);
              }}
              className="ml-auto p-0.5 rounded hover:bg-amber-200/60 dark:hover:bg-amber-900/60 cursor-pointer"
              title="Închide"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
          {showWarningDetails && (
            <ul className="mt-1.5 pl-5 list-disc space-y-0.5 max-h-28 overflow-y-auto opacity-90">
              {importWarnings.map((w, idx) => (
                <li key={`${idx}-${w}`}>{w}</li>
              ))}
            </ul>
          )}
        </div>
      )}

      {/* Header, Footer & Page Numbers editor bar */}
      {showHeaderFooterBar && (
        <div
          className={`no-print flex flex-wrap items-center gap-3 px-4 py-2 border-b text-xs ${
            isDark
              ? 'bg-slate-900 border-slate-800 text-slate-100'
              : 'bg-blue-50/70 border-blue-200 text-slate-800'
          }`}
        >
          <label className="flex items-center gap-1.5">
            <span className="font-medium">Antet:</span>
            <input
              type="text"
              value={headerText}
              onChange={(e) => {
                setHeaderText(e.target.value);
                setIsDirty(true);
              }}
              placeholder="Text antet (ex. Titlu document)…"
              className={`px-2 py-1 rounded border w-44 ${
                isDark ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-300'
              }`}
            />
          </label>

          <label className="flex items-center gap-1.5">
            <span className="font-medium">Subsol:</span>
            <input
              type="text"
              value={footerText}
              onChange={(e) => {
                setFooterText(e.target.value);
                setIsDirty(true);
              }}
              placeholder="Text subsol (ex. Nume, clasă)…"
              className={`px-2 py-1 rounded border w-44 ${
                isDark ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-300'
              }`}
            />
          </label>

          <div className="h-4 w-px bg-slate-300 dark:bg-slate-700" />

          <label className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="checkbox"
              checked={showPageNumbers}
              onChange={(e) => {
                setShowPageNumbers(e.target.checked);
                setIsDirty(true);
              }}
              className="accent-blue-600"
            />
            <span>Numere pagină</span>
          </label>

          {showPageNumbers && (
            <>
              <select
                value={pageNumberPosition}
                onChange={(e) => {
                  setPageNumberPosition(e.target.value as PageNumberPosition);
                  setIsDirty(true);
                }}
                className={`px-2 py-1 rounded border ${
                  isDark ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-300'
                }`}
                title="Poziție număr pagină"
              >
                <option value="footer">În subsol</option>
                <option value="header">În antet</option>
              </select>

              <select
                value={pageNumberFormat}
                onChange={(e) => {
                  setPageNumberFormat(e.target.value as PageNumberFormat);
                  setIsDirty(true);
                }}
                className={`px-2 py-1 rounded border ${
                  isDark ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-300'
                }`}
                title="Format număr pagină"
              >
                <option value="number">1, 2, 3</option>
                <option value="page-n">Pagina 1</option>
                <option value="page-n-of-total">Pagina 1 din N</option>
              </select>

              <select
                value={pageNumberAlign}
                onChange={(e) => {
                  setPageNumberAlign(e.target.value as PageNumberAlign);
                  setIsDirty(true);
                }}
                className={`px-2 py-1 rounded border ${
                  isDark ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-300'
                }`}
                title="Aliniere"
              >
                <option value="left">Stânga</option>
                <option value="center">Centrat</option>
                <option value="right">Dreapta</option>
              </select>
            </>
          )}

          <label className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="checkbox"
              checked={hideFirstPageNumber}
              onChange={(e) => {
                setHideFirstPageNumber(e.target.checked);
                setIsDirty(true);
              }}
              className="accent-blue-600"
            />
            <span>Ascunde pe pag. 1</span>
          </label>

          <button
            onClick={() => setShowHeaderFooterBar(false)}
            className="ml-auto p-1 rounded hover:bg-slate-200 dark:hover:bg-slate-800 cursor-pointer"
            title="Închide bara Antet & Subsol"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {/* Inline Link editor bar (replaces unsupported Electron window.prompt) */}
      {showLinkBar && (
        <div
          className={`no-print flex flex-wrap items-center gap-2 px-4 py-2 border-b text-xs ${
            isDark ? 'bg-slate-900 border-slate-800 text-slate-100' : 'bg-blue-50/70 border-blue-200 text-slate-800'
          }`}
        >
          <span className="font-medium">Link URL:</span>
          <input
            type="text"
            value={linkUrl}
            onChange={(e) => setLinkUrl(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') handleApplyLink();
              if (e.key === 'Escape') setShowLinkBar(false);
            }}
            placeholder="https://exemplu.ro"
            autoFocus
            className={`px-2.5 py-1 rounded border w-64 ${
              isDark ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-300'
            }`}
          />
          <span className="font-medium ml-1">Text (opțional):</span>
          <input
            type="text"
            value={linkText}
            onChange={(e) => setLinkText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') handleApplyLink();
              if (e.key === 'Escape') setShowLinkBar(false);
            }}
            placeholder="Text afișat…"
            className={`px-2.5 py-1 rounded border w-44 ${
              isDark ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-300'
            }`}
          />
          <button
            onClick={handleApplyLink}
            className="px-3 py-1 rounded bg-blue-600 hover:bg-blue-700 text-white font-medium cursor-pointer"
          >
            Aplică link
          </button>
          {editor?.isActive('link') && (
            <button
              onClick={handleRemoveLink}
              className="px-2.5 py-1 rounded text-red-600 hover:bg-red-50 dark:hover:bg-red-950/50 cursor-pointer"
            >
              Elimină link
            </button>
          )}
          <button
            onClick={() => setShowLinkBar(false)}
            className="ml-auto p-1 rounded hover:bg-slate-200 dark:hover:bg-slate-800 cursor-pointer"
            title="Închide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {/* Find & Replace bar (ProseMirror SearchReplaceExtension — P1-7) */}
      {showFind && (
        <div
          data-testid="pf-word-find-bar"
          className="no-print flex flex-wrap items-center gap-2 px-4 py-2 border-b text-xs bg-surface-2 border-line text-ink"
        >
          <input
            ref={findInputRef}
            type="text"
            value={findQuery}
            onChange={(e) => handleFindQueryChange(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                if (e.shiftKey) editor?.commands.prevSearchMatch();
                else editor?.commands.nextSearchMatch();
              } else if (e.key === 'Escape') {
                e.preventDefault();
                handleCloseFind();
              }
            }}
            placeholder="Caută text…"
            autoFocus
            className="px-2.5 py-1 rounded border w-48 bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          />

          <span
            data-testid="pf-search-counter"
            className="text-ink-2 min-w-[68px] text-center tabular-nums"
          >
            {findQuery
              ? searchSummary.total > 0
                ? `${searchSummary.current} din ${searchSummary.total}`
                : '0 rezultate'
              : ''}
          </span>

          <button
            type="button"
            onClick={() => editor?.commands.prevSearchMatch()}
            disabled={searchSummary.total === 0}
            className="p-1 rounded text-ink-2 hover:text-ink hover:bg-surface disabled:opacity-35 cursor-pointer"
            title="Rezultatul anterior (Shift+Enter)"
          >
            <ChevronUp className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => editor?.commands.nextSearchMatch()}
            disabled={searchSummary.total === 0}
            className="p-1 rounded text-ink-2 hover:text-ink hover:bg-surface disabled:opacity-35 cursor-pointer"
            title="Rezultatul următor (Enter)"
          >
            <ChevronDown className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={handleToggleCaseSensitive}
            className={`px-2 py-1 rounded border text-xs font-medium cursor-pointer transition ${
              findCaseSensitive
                ? 'bg-accent/12 text-accent border-accent/40'
                : 'border-line-strong text-ink-2 hover:text-ink hover:bg-surface'
            }`}
            title="Sensibil la majuscule"
          >
            Aa
          </button>

          <div className="h-4 w-px bg-line mx-1" />

          <input
            type="text"
            value={replaceQuery}
            onChange={(e) => setReplaceQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                handleReplaceCurrent();
              } else if (e.key === 'Escape') {
                e.preventDefault();
                handleCloseFind();
              }
            }}
            placeholder="Înlocuiește cu…"
            className="px-2.5 py-1 rounded border w-44 bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          />
          <button
            type="button"
            onClick={handleReplaceCurrent}
            disabled={searchSummary.total === 0}
            className="px-2.5 py-1 rounded border border-line-strong bg-surface text-ink hover:bg-surface-2 disabled:opacity-40 font-medium cursor-pointer"
          >
            Înlocuiește
          </button>
          <button
            type="button"
            onClick={handleReplaceAll}
            disabled={searchSummary.total === 0}
            className="px-3 py-1 rounded bg-accent hover:opacity-90 text-white disabled:opacity-40 font-medium cursor-pointer"
          >
            Înlocuiește tot
          </button>
          <button
            type="button"
            onClick={handleCloseFind}
            className="ml-auto p-1 rounded text-ink-2 hover:text-ink hover:bg-surface cursor-pointer"
            title="Închide (Esc)"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {/* Document workspace canvas */}
      <div className="pf-doc-row flex-1 min-h-0 flex">
      {comments.activeCss && <style>{comments.activeCss}</style>}
      <div
        ref={canvasRef}
        className={`print-canvas flex-1 min-w-0 overflow-auto py-8 px-4 flex justify-center items-start ${
          isDark ? 'bg-slate-950 dark-canvas' : 'bg-slate-300/80'
        }`}
      >
        {mdViewMode === 'source' ? (
          <div className="w-full max-w-4xl flex flex-col gap-2">
            <div
              className={`flex items-center justify-between px-3 py-2 rounded border shadow-xs text-xs ${
                isDark
                  ? 'bg-slate-900 border-slate-700 text-slate-200'
                  : 'bg-white border-slate-300 text-slate-700'
              }`}
            >
              <span className="font-medium">Sursă Markdown (.md)</span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  data-testid="pf-md-source-undo-btn"
                  disabled={mdHistoryCounts.past === 0}
                  onClick={handleMdSourceUndo}
                  className={`inline-flex items-center gap-1 px-2 py-1 rounded border cursor-pointer disabled:opacity-35 ${
                    isDark
                      ? 'border-slate-600 hover:bg-slate-800'
                      : 'border-slate-300 hover:bg-slate-100'
                  }`}
                  title="Anulează (Ctrl+Z)"
                >
                  <Undo2 className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  data-testid="pf-md-source-redo-btn"
                  disabled={mdHistoryCounts.future === 0}
                  onClick={handleMdSourceRedo}
                  className={`inline-flex items-center gap-1 px-2 py-1 rounded border cursor-pointer disabled:opacity-35 ${
                    isDark
                      ? 'border-slate-600 hover:bg-slate-800'
                      : 'border-slate-300 hover:bg-slate-100'
                  }`}
                  title="Refă (Ctrl+Y)"
                >
                  <Redo2 className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  data-testid="pf-md-source-save-btn"
                  onClick={() => void handleSave()}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded bg-blue-600 text-white hover:bg-blue-700 font-medium cursor-pointer"
                  title="Salvează fișierul .md (Ctrl+S)"
                >
                  <Save className="w-3.5 h-3.5" />
                  <span>Salvează</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleSaveAs()}
                  className={`px-2.5 py-1 rounded border cursor-pointer ${
                    isDark
                      ? 'border-slate-600 hover:bg-slate-800'
                      : 'border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  Salvează ca…
                </button>
                <button
                  type="button"
                  onClick={() => void handleSwitchMdMode('visual')}
                  className={`px-2.5 py-1 rounded border cursor-pointer ${
                    isDark
                      ? 'border-slate-600 hover:bg-slate-800'
                      : 'border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  Înapoi la Vizual
                </button>
              </div>
            </div>
            <textarea
              ref={mdSourceRef}
              data-testid="pf-md-source-editor"
              value={mdSourceText}
              onKeyDown={(e) => {
                const mod = e.ctrlKey || e.metaKey;
                const key = e.key.toLowerCase();
                if (mod && !e.shiftKey && key === 'z') {
                  e.preventDefault();
                  handleMdSourceUndo();
                } else if (mod && (key === 'y' || (e.shiftKey && key === 'z'))) {
                  e.preventDefault();
                  handleMdSourceRedo();
                }
              }}
              onChange={(e) => {
                const nextText = e.target.value;
                const now = Date.now();
                const hist = mdHistoryRef.current;
                const delta = Math.abs(nextText.length - mdSourceText.length);
                const lastChar = nextText.slice(-1);
                if (
                  hist.past.length === 0 ||
                  now - hist.lastPushAt > 400 ||
                  delta > 1 ||
                  lastChar === ' ' ||
                  lastChar === '\n'
                ) {
                  const prevPos = e.target.selectionStart ?? mdSourceText.length;
                  const nextPast = [...hist.past, { text: mdSourceText, pos: prevPos }].slice(-50);
                  mdHistoryRef.current = { past: nextPast, future: [], lastPushAt: now };
                  setMdHistoryCounts({ past: nextPast.length, future: 0 });
                } else if (hist.future.length > 0) {
                  mdHistoryRef.current = { ...hist, future: [] };
                  setMdHistoryCounts({ past: hist.past.length, future: 0 });
                }
                setMdSourceText(nextText);
                setIsDirty(true);
              }}
              spellCheck={false}
              className={`w-full h-[calc(100vh-225px)] p-6 rounded shadow-md border font-mono text-sm leading-relaxed resize-none focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                isDark
                  ? 'bg-slate-900 text-slate-100 border-slate-700'
                  : 'bg-white text-slate-900 border-slate-300'
              }`}
            />
          </div>
        ) : (
        <div
          className={`print-page bg-white shadow-md border border-slate-300/80 rounded-[2px] flex flex-col shrink-0 h-fit mb-8${docStyle ? ' pf-docx-style' : ''}${isPlainText ? ' pf-plain-text' : ''}`}
          style={{
            ...(docStyle ? (docStyleCssVars(docStyle) as React.CSSProperties) : {}),
            width: `${pageDims.width}px`,
            minHeight: `${pageDims.minHeight}px`,
            paddingTop: 0,
            paddingBottom: 0,
            paddingRight: `${pageDims.pad.right}px`,
            paddingLeft: `${pageDims.pad.left}px`,
            zoom: zoom / 100,
          }}
        >
          {/* Page 1 Header band — same geometry as PaginationExtension headerBand (P1-2) */}
          <div
            onClick={() => setShowHeaderFooterBar(true)}
            title="Click pentru a edita antetul și subsolul"
            className={`pf-page-first-header flex items-start box-border shrink-0 cursor-pointer hover:bg-slate-50/70 transition ${
              showHeaderFooterBar ? 'border-b border-dashed border-blue-300' : ''
            }`}
            style={{
              height: `${pageDims.pad.top}px`,
              marginLeft: `-${pageDims.pad.left}px`,
              marginRight: `-${pageDims.pad.right}px`,
              paddingLeft: `${pageDims.pad.left}px`,
              paddingRight: `${pageDims.pad.right}px`,
              paddingTop: `${pageDims.headerTop}px`,
              justifyContent:
                showPageNumbers && pageNumberPosition === 'header'
                  ? alignJustify
                  : justifyFor(headerStyle?.align ?? 'right'),
            }}
          >
            {(firstPageHeaderDisplay || showHeaderFooterBar) && (
              <div className="pf-page-header-text" style={bandTextCss(headerStyle)}>
                {firstPageHeaderDisplay || 'Antet (gol — scrie în bara de sus)'}
              </div>
            )}
          </div>

          <div className="flex-1">
            <EditorContent editor={editor} />
          </div>

          {/* Last page Footer band — same geometry as PaginationExtension footerBand (P1-2) */}
          <div
            onClick={() => setShowHeaderFooterBar(true)}
            title="Click pentru a edita subsolul și numerele de pagină"
            className={`pf-page-last-footer flex items-end box-border shrink-0 cursor-pointer hover:bg-slate-50/70 transition ${
              showHeaderFooterBar ? 'border-t border-dashed border-blue-300' : ''
            }`}
            style={{
              height: `${pageDims.pad.bottom}px`,
              marginLeft: `-${pageDims.pad.left}px`,
              marginRight: `-${pageDims.pad.right}px`,
              paddingLeft: `${pageDims.pad.left}px`,
              paddingRight: `${pageDims.pad.right}px`,
              paddingBottom: `${pageDims.footerBottom}px`,
              justifyContent:
                showPageNumbers && pageNumberPosition === 'footer'
                  ? alignJustify
                  : justifyFor(footerStyle?.align ?? 'center'),
            }}
          >
            {(lastPageFooterDisplay || showHeaderFooterBar) && (
              <div className="pf-page-footer-text" style={bandTextCss(footerStyle)}>
                {lastPageFooterDisplay || 'Subsol (gol — scrie în bara de sus)'}
              </div>
            )}
          </div>
        </div>
        )}
      </div>
      {comments.open && mdViewMode !== 'source' && (
        <CommentsPanel
          comments={comments.comments}
          present={comments.present}
          active={comments.active}
          onSelect={comments.select}
          onClose={comments.toggle}
        />
      )}
      </div>

      {/* Status bar */}
      <footer
        className={`no-print flex items-center justify-between px-4 py-1.5 border-t text-xs ${
          isDark
            ? 'bg-slate-900 border-slate-800 text-slate-400'
            : 'bg-white border-slate-200 text-slate-600'
        }`}
      >
        <div className="flex items-center gap-4">
          <span className="font-medium">
            {pageCount} {pageCount === 1 ? 'pagină' : 'pagini'}
          </span>
          <span>{words} cuvinte</span>
          <span>{characters} caractere</span>
          <span>
            {pageSize === 'document' ? 'Foaia din document' : pageSize} • {orientation === 'portrait' ? 'Portret' : 'Peisaj'}
          </span>
          <div ref={langMenuHostRef} className="relative">
            <button
              type="button"
              data-testid="pf-spell-lang-btn"
              onClick={() => setShowLangMenu((prev) => !prev)}
              className={`px-2 py-0.5 rounded border text-xs cursor-pointer transition ${
                isDark
                  ? 'border-slate-700 hover:bg-slate-800 text-slate-200'
                  : 'border-slate-300 hover:bg-slate-100 text-slate-700'
              }`}
              title="Limbi corectare ortografică"
            >
              Ortografie:{' '}
              {spellLanguages.length > 0
                ? SPELL_LANG_OPTIONS.filter((o) => spellLanguages.includes(o.code))
                    .map((o) => o.short)
                    .join(', ')
                : 'Oprit'}
            </button>
            {showLangMenu && (
              <div
                data-testid="pf-spell-lang-menu"
                className={`absolute bottom-8 left-0 z-30 w-48 rounded-lg border shadow-lg p-2 space-y-1 ${
                  isDark
                    ? 'bg-slate-900 border-slate-700 text-slate-100'
                    : 'bg-white border-slate-200 text-slate-800'
                }`}
              >
                <div className="text-[11px] font-semibold uppercase tracking-wider opacity-60 px-2 py-1">
                  Dicționare active
                </div>
                {SPELL_LANG_OPTIONS.map((opt) => {
                  const checked = spellLanguages.includes(opt.code);
                  return (
                    <label
                      key={opt.code}
                      className={`flex items-center gap-2 px-2 py-1 rounded cursor-pointer text-xs ${
                        isDark ? 'hover:bg-slate-800' : 'hover:bg-slate-100'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => {
                          const next = checked
                            ? spellLanguages.filter((l) => l !== opt.code)
                            : [...spellLanguages, opt.code];
                          onChangeSpellLanguages(next);
                        }}
                        className="accent-blue-600"
                      />
                      <span>{opt.label}</span>
                    </label>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        <div className="flex items-center gap-4">
          {isMarkdownDoc && (
            <div
              className={`inline-flex rounded border overflow-hidden ${
                isDark ? 'border-slate-700 bg-slate-800' : 'border-slate-300 bg-slate-100'
              }`}
            >
              <button
                type="button"
                data-testid="pf-md-mode-visual"
                onClick={() => void handleSwitchMdMode('visual')}
                className={`px-2 py-0.5 text-xs cursor-pointer ${
                  mdViewMode === 'visual'
                    ? 'bg-blue-600 text-white font-medium'
                    : isDark
                      ? 'text-slate-300 hover:bg-slate-700'
                      : 'text-slate-700 hover:bg-slate-200'
                }`}
              >
                Vizual
              </button>
              <button
                type="button"
                data-testid="pf-md-mode-source"
                onClick={() => void handleSwitchMdMode('source')}
                className={`px-2 py-0.5 text-xs cursor-pointer ${
                  mdViewMode === 'source'
                    ? 'bg-blue-600 text-white font-medium'
                    : isDark
                      ? 'text-slate-300 hover:bg-slate-700'
                      : 'text-slate-700 hover:bg-slate-200'
                }`}
              >
                Sursă .md
              </button>
            </div>
          )}
          <span>{statusText}</span>
          <div className="flex items-center gap-2">
            <input
              type="range"
              min={70}
              max={150}
              step={5}
              value={zoom}
              onChange={(e) => setZoom(Number(e.target.value))}
              className="w-24 accent-blue-600"
            />
            <span className="w-9 text-right">{zoom}%</span>
          </div>
        </div>
      </footer>
    </div>
  );
};
