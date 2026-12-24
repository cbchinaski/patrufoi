import { firstFontName, fontCss, type DocHeadingLevel, type DocStyle } from '@shared/doc-style';
import React, { useEffect, useRef, useState } from 'react';
import type { Editor } from '@tiptap/react';
import { keepEditorFocus } from '../../lib/keep-editor-focus';
import {
  AArrowDown,
  AArrowUp,
  ArrowLeft,
  ArrowUpDown,
  Baseline,
  Bold,
  Check,
  ChevronDown,
  CircleHelp,
  ClipboardPaste,
  Copy,
  Italic,
  Underline,
  Strikethrough,
  Subscript,
  Superscript,
  Highlighter,
  RemoveFormatting,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  List,
  ListOrdered,
  ListTree,
  IndentIncrease,
  IndentDecrease,
  Quote,
  Table,
  Image as ImageIcon,
  Link as LinkIcon,
  Minus,
  SeparatorHorizontal,
  Undo2,
  Redo2,
  Save,
  FileDown,
  Printer,
  FolderOpen,
  Search,
  Columns3,
  Rows3,
  Trash2,
  FilePlus2,
  LayoutTemplate,
  Moon,
  Sun,
  PanelTop,
  PanelLeft,
  Hash,
  TableCellsMerge,
  TableCellsSplit,
} from 'lucide-react';
import type { AppTheme, PageMargins, PageOrientation, PageSize } from '@shared/types';
import { MODULE_NAMES } from '@shared/app-info';
import { MARGIN_LABELS } from '@shared/page-setup';
import { FONT_SIZES, parseFontSizePt } from './FontSizeExtension';
import { LINE_HEIGHT_OPTIONS } from './LineHeightExtension';
import { InstantTooltipHost } from '../../components/InstantTooltipHost';
import { DiacriticsBar } from '../../components/DiacriticsBar';
import iconDocsLight from '../../assets/modules/modul-scriitor.svg';
import iconDocsDark from '../../assets/modules/modul-scriitor-dark.svg';

type RibbonTab = 'home' | 'insert' | 'layout' | 'table';

interface WordRibbonProps {
  editor: Editor | null;
  fileName: string;
  isDirty: boolean;
  theme: AppTheme;
  /** Foaia din fișierul deschis: ce presetare e sau `document`. */
  documentPage?: { pageSize: PageSize; margins: PageMargins };
  pageSize: PageSize;
  orientation: PageOrientation;
  margins: PageMargins;
  showHeaderFooterBar: boolean;
  showPageNumbers: boolean;
  onBackHome: () => void;
  onOpenTemplates?: () => void;
  onNew: () => void;
  onOpen: () => void;
  onSave: () => void;
  onSaveAs: () => void;
  onExportPdf: () => void;
  onSendToTeacher?: () => void;
  onPrint: () => void;
  onInsertImage: () => void;
  onToggleLinkBar: () => void;
  onToggleFind: () => void;
  onCopy: () => void;
  onPaste: () => void;
  onToggleTheme: () => void;
  onOpenHelp?: () => void;
  onChangePageSize: (size: PageSize) => void;
  onChangeOrientation: (orientation: PageOrientation) => void;
  onChangeMargins: (margins: PageMargins) => void;
  onToggleHeaderFooterBar: () => void;
  onTogglePageNumbers: () => void;
  onFixDiacritics: () => void;
  canUndoOverride?: boolean;
  canRedoOverride?: boolean;
  onUndoOverride?: () => void;
  onRedoOverride?: () => void;
  markdownMode?: boolean;
  /** Fișier .txt: rămân doar uneltele care nu formatează. */
  plainText?: boolean;
  /** Stilul unui .docx străin: ce arată listele de font și mărime când textul nu are unul al lui. */
  docStyle?: DocStyle;
  /** Lipsă = documentul n-are comentarii. */
  comments?: { count: number; open: boolean; onToggle: () => void };
}

const MD_DISABLED_TITLE = 'Nu există în Markdown — salvează ca .docx pentru această formatare';

const FONTS = [
  { label: 'Calibri', value: 'Calibri, Segoe UI, Arial, sans-serif' },
  { label: 'Segoe UI', value: 'Segoe UI, sans-serif' },
  { label: 'Arial', value: 'Arial, Helvetica, sans-serif' },
  { label: 'Times New Roman', value: 'Times New Roman, Georgia, serif' },
  { label: 'Georgia', value: 'Georgia, serif' },
  { label: 'Consolas', value: 'Consolas, monospace' },
];

const TEXT_COLOR_PALETTE = [
  { hex: '#1B1F24', label: 'Negru' },
  { hex: '#64748B', label: 'Gri' },
  { hex: '#DC2626', label: 'Roșu' },
  { hex: '#EA580C', label: 'Portocaliu' },
  { hex: '#CA8A04', label: 'Galben' },
  { hex: '#16A34A', label: 'Verde' },
  { hex: '#2563EB', label: 'Albastru' },
  { hex: '#7C3AED', label: 'Mov' },
  { hex: '#DB2777', label: 'Roz' },
  { hex: '#FFFFFF', label: 'Alb' },
] as const;

const RECENT_COLORS_KEY = 'patrufoi:recent-text-colors';

function loadRecentTextColors(): string[] {
  try {
    const raw = window.localStorage.getItem(RECENT_COLORS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter((c): c is string => typeof c === 'string' && /^#[0-9a-fA-F]{6}$/.test(c)).slice(0, 6);
  } catch {
    return [];
  }
}

const HIGHLIGHT_SWATCHES = [
  { hex: '#FEF08A', label: 'Galben' },
  { hex: '#BBF7D0', label: 'Verde' },
  { hex: '#BFDBFE', label: 'Albastru' },
  { hex: '#FBCFE8', label: 'Roz' },
  { hex: '#FED7AA', label: 'Portocaliu' },
] as const;

const SPECIAL_SYMBOLS = [
  { char: '©', label: 'Drept de autor' },
  { char: '°', label: 'Grad' },
  { char: '±', label: 'Plus-minus' },
  { char: '×', label: 'Înmulțire' },
  { char: '÷', label: 'Împărțire' },
  { char: '≤', label: 'Mai mic sau egal' },
  { char: '≥', label: 'Mai mare sau egal' },
  { char: '≠', label: 'Diferit' },
  { char: '√', label: 'Radical' },
  { char: 'π', label: 'Pi' },
  { char: '€', label: 'Euro' },
  { char: '„', label: 'Ghilimele deschidere' },
  { char: '”', label: 'Ghilimele închidere' },
  { char: '–', label: 'Linie de pauză scurtă' },
  { char: '—', label: 'Linie de dialog' },
] as const;

export const WordRibbon: React.FC<WordRibbonProps> = ({
  editor,
  fileName,
  isDirty,
  theme,
  documentPage,
  pageSize,
  orientation,
  margins,
  showHeaderFooterBar,
  showPageNumbers,
  onBackHome,
  onOpenTemplates,
  onNew,
  onOpen,
  onSave,
  onSaveAs,
  onExportPdf,
  onSendToTeacher,
  onPrint,
  onInsertImage,
  onToggleLinkBar,
  onToggleFind,
  onCopy,
  onPaste,
  onToggleTheme,
  onOpenHelp,
  onChangePageSize,
  onChangeOrientation,
  onChangeMargins,
  onToggleHeaderFooterBar,
  onTogglePageNumbers,
  onFixDiacritics,
  canUndoOverride,
  canRedoOverride,
  onUndoOverride,
  onRedoOverride,
  markdownMode = false,
  plainText = false,
  docStyle,
  comments,
}) => {
  const [tab, setTab] = useState<RibbonTab>('home');
  const [lastHighlightColor, setLastHighlightColor] = useState<string>('#FEF08A');
  const [recentTextColors, setRecentTextColors] = useState<string[]>(() => loadRecentTextColors());
  const [draftTextColor, setDraftTextColor] = useState<string>('#1B1F24');
  const [openMenu, setOpenMenu] = useState<'highlight' | 'textColor' | 'lineHeight' | 'symbol' | 'table' | null>(null);
  const [tableHover, setTableHover] = useState<{ rows: number; cols: number }>({ rows: 0, cols: 0 });
  const menuHostRef = useRef<HTMLDivElement | null>(null);

  const applyTextColor = (hex: string) => {
    const normalized = hex.toUpperCase();
    editor?.chain().focus().setColor(normalized).run();
    setRecentTextColors((prev) => {
      const next = [normalized, ...prev.filter((c) => c.toUpperCase() !== normalized)].slice(0, 6);
      try {
        window.localStorage.setItem(RECENT_COLORS_KEY, JSON.stringify(next));
      } catch {
        // ignore storage failures
      }
      return next;
    });
    setOpenMenu(null);
  };

  useEffect(() => {
    if (!openMenu) return;
    const onOutside = (e: MouseEvent) => {
      if (menuHostRef.current && !menuHostRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenMenu(null);
    };
    window.addEventListener('mousedown', onOutside);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onOutside);
      window.removeEventListener('keydown', onKey);
    };
  }, [openMenu]);

  const isDark = theme === 'dark';
  const inTable = Boolean(editor?.isActive('table'));
  const effectiveTab: RibbonTab =
    (tab === 'table' && !inTable) || (tab === 'insert' && plainText) ? 'home' : tab;
  const blockStyle = editor?.isActive('heading')
    ? (docStyle?.headings[String(editor.getAttributes('heading').level) as DocHeadingLevel] ?? docStyle?.base)
    : docStyle?.base;
  const currentFontSizePt = parseFontSizePt(
    editor?.getAttributes('textStyle').fontSize,
    blockStyle?.sizePt ?? 11,
  );
  const markedFont = editor?.getAttributes('textStyle').fontFamily as string | undefined;
  const currentFontName = firstFontName(markedFont ?? blockStyle?.font ?? 'Calibri');
  const knownFont = FONTS.find((f) => firstFontName(f.value).toLowerCase() === currentFontName.toLowerCase());
  const currentFontValue = knownFont?.value ?? fontCss(currentFontName);
  const fontOptions = knownFont ? FONTS : [...FONTS, { label: currentFontName, value: currentFontValue }];
  const sizeOptions = (FONT_SIZES as readonly number[]).includes(currentFontSizePt)
    ? [...FONT_SIZES]
    : [...FONT_SIZES, currentFontSizePt].sort((a, b) => a - b);
  const currentLineHeight =
    (editor?.getAttributes('paragraph').lineHeight as string | undefined) ??
    (editor?.getAttributes('heading').lineHeight as string | undefined) ??
    '1.5';

  const btn = (active = false) =>
    `p-1.5 rounded text-sm inline-flex items-center justify-center gap-1 transition cursor-pointer disabled:opacity-35 disabled:cursor-not-allowed ${
      active
        ? 'bg-accent/12 text-accent font-medium'
        : 'text-ink-2 hover:text-ink hover:bg-surface-2'
    }`;

  const selectCls =
    'text-xs px-2 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent disabled:opacity-45 disabled:cursor-not-allowed';

  return (
    <InstantTooltipHost className="no-print border-b select-none bg-surface border-line text-ink">
      {/* Top title & quick actions bar */}
      <div className="flex items-center justify-between px-3 py-1.5 border-b border-line">
        <div className="flex items-center gap-2 min-w-0">
          <button onClick={onBackHome} className={btn()} title="Înapoi la Home">
            <ArrowLeft className="w-4 h-4" />
          </button>
          <button onClick={onNew} className={btn()} title="Document nou">
            <FilePlus2 className="w-4 h-4" />
          </button>
          <button onClick={onOpenTemplates} className={btn()} title="Nou din șablon" data-testid="pf-docs-templates-btn">
            <LayoutTemplate className="w-4 h-4" />
          </button>
          <button onClick={onOpen} className={btn()} title="Deschide .docx, .md sau .txt (Ctrl+O)">
            <FolderOpen className="w-4 h-4" />
          </button>
          <button onClick={onSave} className={btn()} title="Salvează (Ctrl+S)">
            <Save className="w-4 h-4" />
          </button>
          <div className="h-4 w-px bg-line mx-1" />
          <button
            onMouseDown={keepEditorFocus(editor)}
            onClick={() => (onUndoOverride ? onUndoOverride() : editor?.chain().focus().undo().run())}
            disabled={onUndoOverride ? !canUndoOverride : !editor?.can().undo()}
            className={`${btn()} disabled:opacity-35`}
            title="Anulează (Ctrl+Z)"
          >
            <Undo2 className="w-4 h-4" />
          </button>
          <button
            onMouseDown={keepEditorFocus(editor)}
            onClick={() => (onRedoOverride ? onRedoOverride() : editor?.chain().focus().redo().run())}
            disabled={onRedoOverride ? !canRedoOverride : !editor?.can().redo()}
            className={`${btn()} disabled:opacity-35`}
            title="Refă (Ctrl+Y)"
          >
            <Redo2 className="w-4 h-4" />
          </button>
          <div className="h-4 w-px bg-line mx-1" />
          <img
            src={isDark ? iconDocsDark : iconDocsLight}
            alt={MODULE_NAMES.docs.full}
            title={MODULE_NAMES.docs.full}
            className="w-5 h-5 shrink-0"
          />
          <span className="text-sm font-medium truncate text-ink">
            {fileName}
            {isDirty ? ' •' : ''}
          </span>
        </div>

        {/* Ribbon tab selector */}
        <div onMouseDown={keepEditorFocus(editor)} className="flex items-center gap-1">
          {((plainText ? ['home', 'layout'] : ['home', 'insert', 'layout']) as RibbonTab[]).map((t) => {
            const labels: Record<Exclude<RibbonTab, 'table'>, string> = {
              home: 'Acasă',
              insert: 'Inserare',
              layout: 'Aspect pagină',
            };
            return (
              <button
                key={t}
                onClick={() => setTab(t)}
                className={`px-3 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                  effectiveTab === t
                    ? 'bg-accent text-white'
                    : 'text-ink-2 hover:text-ink hover:bg-surface-2'
                }`}
              >
                {labels[t as Exclude<RibbonTab, 'table'>]}
              </button>
            );
          })}
          {inTable && (
            <button
              onClick={() => setTab('table')}
              className={`px-3 py-1 rounded-md text-xs font-medium transition cursor-pointer inline-flex items-center gap-1 ${
                effectiveTab === 'table'
                  ? 'bg-accent text-white'
                  : 'bg-accent/12 text-accent border border-accent/30 hover:bg-accent/20'
              }`}
            >
              <Table className="w-3.5 h-3.5" />
              Tabel
            </button>
          )}
        </div>

        {/* Right actions */}
        <div className="flex items-center gap-1.5">
          <button onClick={onToggleFind} className={btn()} title="Căutare și înlocuire (Ctrl+F)">
            <Search className="w-4 h-4" />
            <span className="text-xs hidden lg:inline">Caută</span>
          </button>
          {comments && (
            <button
              onClick={comments.onToggle}
              data-testid="pf-comments-toggle"
              aria-pressed={comments.open}
              className={btn(comments.open)}
              title={comments.open ? 'Ascunde comentariile' : 'Arată comentariile'}
            >
              <span className="text-xs px-1">Comentarii ({comments.count})</span>
            </button>
          )}
          <button onClick={onSaveAs} className={btn()} title="Salvează ca… (Ctrl+Shift+S)">
            <span className="text-xs px-1">Salvează ca</span>
          </button>
          <button onClick={onExportPdf} className={btn()} title="Exportă PDF">
            <FileDown className="w-4 h-4" />
            <span className="text-xs hidden lg:inline">PDF</span>
          </button>
          {onSendToTeacher && (
            <button
              onClick={onSendToTeacher}
              data-testid="pf-send-teacher-btn"
              className="inline-flex items-center gap-1 px-2 py-1 rounded text-xs font-medium bg-accent/12 text-accent hover:bg-accent/20 cursor-pointer"
              title="Exportă PDF și deschide folderul pentru predare"
            >
              <span>Trimite profesorului</span>
            </button>
          )}
          <button onClick={onPrint} className={btn()} title="Tipărește (Ctrl+P)">
            <Printer className="w-4 h-4" />
            <span className="text-xs hidden xl:inline">Tipărește</span>
          </button>
          <button onClick={onToggleTheme} className={btn()} title="Schimbă tema">
            {isDark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
          </button>
          {onOpenHelp && (
            <button onClick={onOpenHelp} className={btn()} title="Ajutor (F1)" aria-label="Ajutor">
              <CircleHelp className="w-4 h-4" />
            </button>
          )}
        </div>
      </div>

      {/* Ribbon toolbar strip */}
      <div
        ref={menuHostRef}
        onMouseDown={keepEditorFocus(editor)}
        className="flex flex-wrap items-center gap-1.5 px-3 py-2 min-h-[44px]"
      >
        {effectiveTab === 'home' && editor && (
          <>
            <button
              type="button"
              data-testid="pf-docs-copy-btn"
              onMouseDown={(e) => e.preventDefault()}
              onClick={onCopy}
              className={btn()}
              title="Copiază (Ctrl+C)"
            >
              <Copy className="w-4 h-4" />
            </button>
            <button
              type="button"
              data-testid="pf-docs-paste-btn"
              onMouseDown={(e) => e.preventDefault()}
              onClick={onPaste}
              className={btn()}
              title="Lipește (Ctrl+V)"
            >
              <ClipboardPaste className="w-4 h-4" />
            </button>
            <div className="h-5 w-px bg-line mx-1" />
          </>
        )}

        {effectiveTab === 'home' && editor && plainText && (
          <>
            <DiacriticsBar editor={editor} onFixDiacritics={onFixDiacritics} btnClass={btn} />
            <div className="h-5 w-px bg-line mx-1" />
            <span data-testid="pf-plain-text-hint" className="text-xs text-ink-2">
              Text simplu, fără formatare. Pentru titluri, culori sau tabele, folosește «Salvează ca» și alege Word (.docx).
            </span>
          </>
        )}

        {effectiveTab === 'home' && editor && !plainText && (
          <>
            {/* Block style */}
            <select
              data-testid="pf-docs-style-select"
              value={
                editor.isActive('codeBlock')
                  ? 'codeBlock'
                  : editor.isActive('blockquote')
                    ? 'blockquote'
                    : editor.isActive('heading', { level: 1 })
                      ? 'h1'
                      : editor.isActive('heading', { level: 2 })
                        ? 'h2'
                        : editor.isActive('heading', { level: 3 })
                          ? 'h3'
                          : editor.isActive('heading', { level: 4 })
                            ? 'h4'
                            : editor.isActive('heading', { level: 5 })
                              ? 'h5'
                              : 'p'
              }
              onChange={(e) => {
                const v = e.target.value;
                const chain = editor.chain().focus();
                if (v === 'p') {
                  if (editor.isActive('blockquote')) chain.lift('blockquote').setParagraph().run();
                  else chain.setParagraph().run();
                } else if (v === 'h1' || v === 'h2' || v === 'h3' || v === 'h4' || v === 'h5') {
                  const level = Number(v.slice(1)) as 1 | 2 | 3 | 4 | 5;
                  if (editor.isActive('blockquote')) chain.lift('blockquote').setHeading({ level }).run();
                  else chain.setHeading({ level }).run();
                } else if (v === 'blockquote') {
                  if (!editor.isActive('blockquote')) {
                    chain.setParagraph().toggleBlockquote().run();
                  }
                } else if (v === 'codeBlock') {
                  if (editor.isActive('blockquote')) chain.lift('blockquote').setCodeBlock().run();
                  else chain.setCodeBlock().run();
                }
              }}
              className={selectCls}
              title="Stil paragraf"
            >
              <option value="p">Normal</option>
              <option value="h1">Titlu 1</option>
              <option value="h2">Titlu 2</option>
              <option value="h3">Titlu 3</option>
              <option value="h4">Titlu 4</option>
              <option value="h5">Subtitlu</option>
              <option value="blockquote">Citat</option>
              <option value="codeBlock">Cod</option>
            </select>

            {/* Font family */}
            <select
              value={currentFontValue}
              data-testid="pf-docs-font-select"
              onChange={(e) => editor.chain().focus().setFontFamily(e.target.value).run()}
              disabled={markdownMode}
              className={selectCls}
              title={markdownMode ? MD_DISABLED_TITLE : 'Font'}
            >
              {fontOptions.map((f) => (
                <option key={f.label} value={f.value}>
                  {f.label}
                </option>
              ))}
            </select>

            {/* Font size */}
            <select
              value={String(currentFontSizePt)}
              data-testid="pf-docs-size-select"
              onChange={(e) => editor.chain().focus().setFontSize(`${e.target.value}pt`).run()}
              disabled={markdownMode}
              className={`${selectCls} w-16`}
              title={markdownMode ? MD_DISABLED_TITLE : 'Dimensiune font (pt)'}
            >
              {sizeOptions.map((sz) => (
                <option key={sz} value={String(sz)}>
                  {sz} pt
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => editor.chain().focus().stepFontSize(1).run()}
              disabled={markdownMode}
              className={btn()}
              title={markdownMode ? MD_DISABLED_TITLE : 'Mărește fontul (Ctrl+])'}
            >
              <AArrowUp className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().stepFontSize(-1).run()}
              disabled={markdownMode}
              className={btn()}
              title={markdownMode ? MD_DISABLED_TITLE : 'Micșorează fontul (Ctrl+[)'}
            >
              <AArrowDown className="w-4 h-4" />
            </button>

            <div className="h-5 w-px bg-line mx-1" />

            <button
              onClick={() => editor.chain().focus().toggleBold().run()}
              className={btn(editor.isActive('bold'))}
              title="Aldin (Ctrl+B)"
            >
              <Bold className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().toggleItalic().run()}
              className={btn(editor.isActive('italic'))}
              title="Cursiv (Ctrl+I)"
            >
              <Italic className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().toggleUnderline().run()}
              disabled={markdownMode}
              className={btn(editor.isActive('underline'))}
              title={markdownMode ? MD_DISABLED_TITLE : 'Subliniat (Ctrl+U)'}
            >
              <Underline className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().toggleStrike().run()}
              className={btn(editor.isActive('strike'))}
              title="Tăiat"
            >
              <Strikethrough className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().toggleSubscript().run()}
              disabled={markdownMode}
              className={btn(editor.isActive('subscript'))}
              title={markdownMode ? MD_DISABLED_TITLE : 'Indice'}
            >
              <Subscript className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().toggleSuperscript().run()}
              disabled={markdownMode}
              className={btn(editor.isActive('superscript'))}
              title={markdownMode ? MD_DISABLED_TITLE : 'Exponent'}
            >
              <Superscript className="w-4 h-4" />
            </button>

            <div className="h-5 w-px bg-line mx-1" />

            {/* Highlight color split button */}
            <div className="relative inline-flex items-center">
              <button
                type="button"
                disabled={markdownMode}
                onClick={() =>
                  editor.chain().focus().toggleHighlight({ color: lastHighlightColor }).run()
                }
                className={`${btn(editor.isActive('highlight'))} relative pb-2 rounded-r-none`}
                title={markdownMode ? MD_DISABLED_TITLE : 'Evidențiere'}
              >
                <Highlighter className="w-4 h-4" />
                <span
                  className="absolute left-1.5 right-1.5 bottom-1 h-[3px] rounded-full"
                  style={{ backgroundColor: lastHighlightColor }}
                />
              </button>
              <button
                type="button"
                disabled={markdownMode}
                onClick={() =>
                  setOpenMenu((prev) => (prev === 'highlight' ? null : 'highlight'))
                }
                className={`${btn(openMenu === 'highlight')} px-0.5 rounded-l-none`}
                title={markdownMode ? MD_DISABLED_TITLE : 'Alege culoarea evidențierii'}
              >
                <ChevronDown className="w-3 h-3" />
              </button>
              {openMenu === 'highlight' && (
                <div className="absolute left-0 top-full mt-1 z-30 p-2 rounded-lg border border-line bg-surface shadow-lg flex items-center gap-1.5">
                  {HIGHLIGHT_SWATCHES.map((swatch) => (
                    <button
                      key={swatch.hex}
                      type="button"
                      onClick={() => {
                        setLastHighlightColor(swatch.hex);
                        editor.chain().focus().setHighlight({ color: swatch.hex }).run();
                        setOpenMenu(null);
                      }}
                      style={{ backgroundColor: swatch.hex }}
                      className={`w-5 h-5 rounded-full border cursor-pointer ${
                        lastHighlightColor === swatch.hex
                          ? 'ring-2 ring-accent ring-offset-1 border-white'
                          : 'border-line-strong'
                      }`}
                      title={swatch.label}
                    />
                  ))}
                  <button
                    type="button"
                    onClick={() => {
                      editor.chain().focus().unsetHighlight().run();
                      setOpenMenu(null);
                    }}
                    className="ml-1 px-2 py-0.5 text-xs rounded border border-line-strong text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
                  >
                    Fără
                  </button>
                </div>
              )}
            </div>

            <div className="relative inline-flex items-center">
              <button
                type="button"
                data-testid="pf-text-color-btn"
                disabled={markdownMode}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  const current =
                    (editor.getAttributes('textStyle').color as string | undefined) ?? '#1B1F24';
                  setDraftTextColor(current);
                  setOpenMenu((prev) => (prev === 'textColor' ? null : 'textColor'));
                }}
                className={`${btn(openMenu === 'textColor')} relative pb-2`}
                title={markdownMode ? MD_DISABLED_TITLE : 'Culoare text'}
              >
                <Baseline className="w-4 h-4" />
                <span
                  className="absolute left-1.5 right-1.5 bottom-1 h-[3px] rounded-full"
                  style={{
                    backgroundColor:
                      (editor.getAttributes('textStyle').color as string | undefined) ?? '#1B1F24',
                  }}
                />
              </button>
              {openMenu === 'textColor' && (
                <div
                  data-testid="pf-text-color-popover"
                  className="absolute left-0 top-full mt-1 z-30 p-2.5 rounded-lg border border-line bg-surface shadow-lg w-[236px]"
                >
                  <div className="text-[11px] font-medium text-ink-2 mb-1.5">Paletă culori</div>
                  <div className="grid grid-cols-5 gap-1.5 mb-2">
                    {TEXT_COLOR_PALETTE.map((swatch) => (
                      <button
                        key={swatch.hex}
                        type="button"
                        data-testid={`pf-text-color-swatch-${swatch.hex.slice(1).toLowerCase()}`}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => applyTextColor(swatch.hex)}
                        style={{ backgroundColor: swatch.hex }}
                        className="w-7 h-7 rounded-md border border-line-strong hover:scale-105 transition cursor-pointer"
                        title={swatch.label}
                        aria-label={swatch.label}
                      />
                    ))}
                  </div>
                  {recentTextColors.length > 0 && (
                    <div className="mb-2 pt-1.5 border-t border-line">
                      <div className="text-[11px] font-medium text-ink-2 mb-1">Culori recente</div>
                      <div className="flex items-center gap-1.5">
                        {recentTextColors.map((hex) => (
                          <button
                            key={hex}
                            type="button"
                            onMouseDown={(e) => e.preventDefault()}
                            onClick={() => applyTextColor(hex)}
                            style={{ backgroundColor: hex }}
                            className="w-6 h-6 rounded border border-line-strong hover:scale-105 transition cursor-pointer"
                            title={hex}
                            aria-label={`Culoare recentă ${hex}`}
                          />
                        ))}
                      </div>
                    </div>
                  )}
                  <div className="pt-1.5 border-t border-line flex items-center justify-between gap-1.5">
                    <label className="inline-flex items-center gap-1.5 text-xs text-ink-2 cursor-pointer">
                      <input
                        type="color"
                        data-testid="pf-text-color-custom-input"
                        value={draftTextColor}
                        onChange={(e) => setDraftTextColor(e.target.value)}
                        className="w-6 h-6 rounded border border-line-strong cursor-pointer bg-transparent p-0"
                      />
                      <span>Altă culoare</span>
                    </label>
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        data-testid="pf-text-color-apply-btn"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => applyTextColor(draftTextColor)}
                        className="px-2 py-0.5 text-xs rounded bg-accent text-white hover:opacity-90 cursor-pointer"
                      >
                        Aplică
                      </button>
                      <button
                        type="button"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          editor.chain().focus().unsetColor().run();
                          setOpenMenu(null);
                        }}
                        className="px-1.5 py-0.5 text-xs rounded border border-line-strong text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
                        title="Culoare implicită"
                      >
                        Reset
                      </button>
                    </div>
                  </div>
                </div>
              )}
            </div>

            <button
              type="button"
              onClick={() => editor.chain().focus().unsetAllMarks().clearNodes().run()}
              className={btn()}
              title="Șterge formatarea"
            >
              <RemoveFormatting className="w-4 h-4" />
            </button>

            <div className="h-5 w-px bg-line mx-1" />

            {/* Diacritice românești (F3 + F4) */}
            <DiacriticsBar editor={editor} onFixDiacritics={onFixDiacritics} btnClass={btn} />

            <div className="h-5 w-px bg-line mx-1" />

            <button
              onClick={() => editor.chain().focus().setTextAlign('left').run()}
              disabled={markdownMode}
              className={btn(editor.isActive({ textAlign: 'left' }))}
              title={markdownMode ? MD_DISABLED_TITLE : 'Aliniere stânga'}
            >
              <AlignLeft className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().setTextAlign('center').run()}
              disabled={markdownMode}
              className={btn(editor.isActive({ textAlign: 'center' }))}
              title={markdownMode ? MD_DISABLED_TITLE : 'Centrat'}
            >
              <AlignCenter className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().setTextAlign('right').run()}
              disabled={markdownMode}
              className={btn(editor.isActive({ textAlign: 'right' }))}
              title={markdownMode ? MD_DISABLED_TITLE : 'Aliniere dreapta'}
            >
              <AlignRight className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().setTextAlign('justify').run()}
              disabled={markdownMode}
              className={btn(editor.isActive({ textAlign: 'justify' }))}
              title={markdownMode ? MD_DISABLED_TITLE : 'Aliniere stânga-dreapta'}
            >
              <AlignJustify className="w-4 h-4" />
            </button>

            {/* Line spacing dropdown */}
            <div className="relative">
              <button
                type="button"
                disabled={markdownMode}
                onClick={() =>
                  setOpenMenu((prev) => (prev === 'lineHeight' ? null : 'lineHeight'))
                }
                className={btn(openMenu === 'lineHeight')}
                title={markdownMode ? MD_DISABLED_TITLE : 'Spațiere între rânduri'}
              >
                <ArrowUpDown className="w-4 h-4" />
              </button>
              {openMenu === 'lineHeight' && (
                <div className="absolute left-0 top-full mt-1 z-30 py-1 w-24 rounded-lg border border-line bg-surface shadow-lg">
                  {LINE_HEIGHT_OPTIONS.map((opt) => (
                    <button
                      key={opt.value}
                      type="button"
                      onClick={() => {
                        editor.chain().focus().setLineHeight(opt.value).run();
                        setOpenMenu(null);
                      }}
                      className={`w-full text-left px-3 py-1 text-xs cursor-pointer transition ${
                        currentLineHeight === opt.value
                          ? 'bg-accent/12 text-accent font-medium'
                          : 'text-ink-2 hover:text-ink hover:bg-surface-2'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>
              )}
            </div>

            <div className="h-5 w-px bg-line mx-1" />

            <button
              onClick={() => editor.chain().focus().toggleBulletList().run()}
              className={btn(editor.isActive('bulletList'))}
              title="Listă cu marcatori"
            >
              <List className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().toggleOrderedList().run()}
              className={btn(editor.isActive('orderedList'))}
              title="Listă numerotată"
            >
              <ListOrdered className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().outdent().run()}
              disabled={markdownMode}
              className={btn()}
              title={markdownMode ? MD_DISABLED_TITLE : 'Micșorează indentarea (Shift+Tab)'}
            >
              <IndentDecrease className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().indent().run()}
              disabled={markdownMode}
              className={btn()}
              title={markdownMode ? MD_DISABLED_TITLE : 'Mărește indentarea (Tab)'}
            >
              <IndentIncrease className="w-4 h-4" />
            </button>
            <button
              onClick={() => editor.chain().focus().toggleBlockquote().run()}
              className={btn(editor.isActive('blockquote'))}
              title="Citat"
            >
              <Quote className="w-4 h-4" />
            </button>
          </>
        )}

        {effectiveTab === 'insert' && editor && (
          <>
            <div className="relative">
              <button
                type="button"
                data-testid="pf-table-picker-btn"
                onClick={() => {
                  setTableHover({ rows: 0, cols: 0 });
                  setOpenMenu((prev) => (prev === 'table' ? null : 'table'));
                }}
                className={btn(openMenu === 'table')}
                title="Inserează tabel (alege rânduri și coloane)"
              >
                <Table className="w-4 h-4" />
                <span className="text-xs">Tabel</span>
                <ChevronDown className="w-3 h-3" />
              </button>
              {openMenu === 'table' && (
                <div
                  data-testid="pf-table-picker"
                  onMouseLeave={() => setTableHover({ rows: 0, cols: 0 })}
                  className="absolute left-0 top-full mt-1 z-30 p-2.5 w-max rounded-lg border border-line bg-surface shadow-lg"
                >
                  <div
                    data-testid="pf-table-picker-label"
                    className="text-[11px] font-medium text-ink-2 mb-1.5 text-center"
                  >
                    {tableHover.rows > 0 && tableHover.cols > 0
                      ? `Tabel ${tableHover.rows} × ${tableHover.cols}`
                      : 'Alege dimensiunea tabelului'}
                  </div>
                  <div className="grid grid-cols-10 gap-1">
                    {Array.from({ length: 8 }, (_, rIdx) =>
                      Array.from({ length: 10 }, (_, cIdx) => {
                        const r = rIdx + 1;
                        const c = cIdx + 1;
                        const active = r <= tableHover.rows && c <= tableHover.cols;
                        return (
                          <button
                            key={`${r}x${c}`}
                            type="button"
                            aria-label={`Tabel ${r}×${c}`}
                            onMouseEnter={() => setTableHover({ rows: r, cols: c })}
                            onFocus={() => setTableHover({ rows: r, cols: c })}
                            onClick={() => {
                              editor
                                .chain()
                                .focus()
                                .insertTable({ rows: r, cols: c, withHeaderRow: true })
                                .run();
                              setOpenMenu(null);
                              setTableHover({ rows: 0, cols: 0 });
                              setTab('table');
                            }}
                            className={`w-4 h-4 rounded-[2px] border cursor-pointer transition ${
                              active
                                ? 'bg-accent/25 border-accent'
                                : 'bg-surface-2/40 border-line-strong hover:border-accent'
                            }`}
                          />
                        );
                      }),
                    )}
                  </div>
                </div>
              )}
            </div>
            <div className="h-5 w-px bg-line mx-1" />
            <button onClick={onInsertImage} className={btn()} title="Inserează imagine din calculator">
              <ImageIcon className="w-4 h-4" />
              <span className="text-xs">Imagine</span>
            </button>
            <button onClick={onToggleLinkBar} className={btn(editor.isActive('link'))} title="Inserează sau editează link">
              <LinkIcon className="w-4 h-4" />
              <span className="text-xs">Link</span>
            </button>
            <button
              onClick={() => editor.chain().focus().setHorizontalRule().run()}
              className={btn()}
              title="Linie orizontală"
            >
              <Minus className="w-4 h-4" />
              <span className="text-xs">Separator</span>
            </button>
            <button
              type="button"
              disabled={markdownMode}
              onClick={() => editor.chain().focus().setPageBreak().run()}
              className={btn()}
              title={markdownMode ? MD_DISABLED_TITLE : 'Pagină nouă (Ctrl+Enter)'}
            >
              <SeparatorHorizontal className="w-4 h-4" />
              <span className="text-xs">Pagină nouă</span>
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().insertTableOfContents().run()}
              className={btn()}
              title="Inserează cuprins automat din titlurile H1–H3"
            >
              <ListTree className="w-4 h-4" />
              <span className="text-xs">Cuprins</span>
            </button>
            <div className="relative">
              <button
                type="button"
                onClick={() => setOpenMenu((prev) => (prev === 'symbol' ? null : 'symbol'))}
                className={btn(openMenu === 'symbol')}
                title="Inserează simbol special"
              >
                <span className="font-serif text-sm leading-none px-0.5">Ω</span>
                <span className="text-xs">Simbol</span>
                <ChevronDown className="w-3 h-3" />
              </button>
              {openMenu === 'symbol' && (
                <div
                  data-testid="pf-symbol-menu"
                  className="absolute left-0 top-full mt-1 z-30 p-2 w-56 rounded-lg border border-line bg-surface shadow-lg grid grid-cols-5 gap-1"
                >
                  {SPECIAL_SYMBOLS.map((sym) => (
                    <button
                      key={sym.char}
                      type="button"
                      onClick={() => {
                        editor.chain().focus().insertContent(sym.char).run();
                        setOpenMenu(null);
                      }}
                      title={sym.label}
                      className="h-8 rounded border border-line text-sm font-medium text-ink hover:bg-surface-2 hover:border-accent cursor-pointer flex items-center justify-center transition"
                    >
                      {sym.char}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <div className="h-5 w-px bg-line mx-1" />
            <button
              onClick={onToggleHeaderFooterBar}
              disabled={markdownMode}
              className={btn(showHeaderFooterBar)}
              title={markdownMode ? MD_DISABLED_TITLE : 'Editează antetul, subsolul și numerotarea paginilor'}
            >
              <PanelTop className="w-4 h-4" />
              <span className="text-xs">Antet și subsol</span>
            </button>
            <button
              type="button"
              role="switch"
              aria-checked={showPageNumbers}
              disabled={markdownMode}
              onClick={onTogglePageNumbers}
              className={btn(showPageNumbers)}
              title={
                markdownMode
                  ? MD_DISABLED_TITLE
                  : showPageNumbers
                    ? 'Ascunde numerele de pagină'
                    : 'Afișează numerele de pagină'
              }
            >
              <span
                className={`w-3.5 h-3.5 rounded-[3px] border inline-flex items-center justify-center transition ${
                  showPageNumbers
                    ? 'bg-accent border-accent text-white'
                    : 'border-line-strong bg-surface'
                }`}
              >
                {showPageNumbers && <Check className="w-2.5 h-2.5 stroke-[3]" />}
              </span>
              <Hash className="w-3.5 h-3.5" />
              <span className="text-xs">Numere de pagină</span>
            </button>
          </>
        )}

        {effectiveTab === 'layout' && (
          <div className="flex flex-wrap items-center gap-4 text-xs">
            <label className="flex items-center gap-2">
              <span className="text-ink-2">Dimensiune:</span>
              <select
                value={pageSize}
                disabled={markdownMode}
                title={markdownMode ? MD_DISABLED_TITLE : undefined}
                onChange={(e) => onChangePageSize(e.target.value as PageSize)}
                className={selectCls}
              >
                <option value="A4">A4 (210 × 297 mm)</option>
                <option value="Letter">Letter (8.5 × 11 in)</option>
                {documentPage?.pageSize === 'document' && <option value="document">Din document</option>}
              </select>
            </label>

            <label className="flex items-center gap-2">
              <span className="text-ink-2">Orientare:</span>
              <select
                value={orientation}
                disabled={markdownMode}
                title={markdownMode ? MD_DISABLED_TITLE : undefined}
                onChange={(e) => onChangeOrientation(e.target.value as PageOrientation)}
                className={selectCls}
              >
                <option value="portrait">Portret</option>
                <option value="landscape">Peisaj</option>
              </select>
            </label>

            <label className="flex items-center gap-2">
              <span className="text-ink-2">Margini:</span>
              <select
                value={margins}
                disabled={markdownMode}
                title={markdownMode ? MD_DISABLED_TITLE : undefined}
                onChange={(e) => onChangeMargins(e.target.value as PageMargins)}
                className={selectCls}
              >
                <option value="normal">{MARGIN_LABELS.normal}</option>
                <option value="narrow">{MARGIN_LABELS.narrow}</option>
                <option value="wide">{MARGIN_LABELS.wide}</option>
                {documentPage?.margins === 'document' && <option value="document">{MARGIN_LABELS.document}</option>}
              </select>
            </label>

            <button
              onClick={onToggleHeaderFooterBar}
              disabled={markdownMode}
              className={btn(showHeaderFooterBar)}
              title={markdownMode ? MD_DISABLED_TITLE : 'Editează antetul, subsolul și numerotarea paginilor'}
            >
              <PanelTop className="w-4 h-4" />
              <span>Antet, subsol și numere de pagină</span>
            </button>
          </div>
        )}

        {effectiveTab === 'table' && editor && inTable && (
          <>
            <button
              onClick={() => editor.chain().focus().addRowBefore().run()}
              className={btn()}
              title="Adaugă rând deasupra"
            >
              <Rows3 className="w-4 h-4" />
              <span className="text-xs">+ Rând sus</span>
            </button>
            <button
              onClick={() => editor.chain().focus().addRowAfter().run()}
              className={btn()}
              title="Adaugă rând dedesubt"
            >
              <Rows3 className="w-4 h-4" />
              <span className="text-xs">+ Rând jos</span>
            </button>
            <button
              onClick={() => editor.chain().focus().deleteRow().run()}
              className="p-1.5 rounded text-xs inline-flex items-center gap-1 text-red-600 hover:bg-red-50 dark:hover:bg-red-950/50 cursor-pointer"
              title="Șterge rândul curent"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Șterge rând</span>
            </button>

            <div className="h-5 w-px bg-line mx-1" />

            <button
              onClick={() => editor.chain().focus().addColumnBefore().run()}
              className={btn()}
              title="Adaugă coloană la stânga"
            >
              <Columns3 className="w-4 h-4" />
              <span className="text-xs">+ Col. stânga</span>
            </button>
            <button
              onClick={() => editor.chain().focus().addColumnAfter().run()}
              className={btn()}
              title="Adaugă coloană la dreapta"
            >
              <Columns3 className="w-4 h-4" />
              <span className="text-xs">+ Col. dreapta</span>
            </button>
            <button
              onClick={() => editor.chain().focus().deleteColumn().run()}
              className="p-1.5 rounded text-xs inline-flex items-center gap-1 text-red-600 hover:bg-red-50 dark:hover:bg-red-950/50 cursor-pointer"
              title="Șterge coloana curentă"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Șterge coloană</span>
            </button>

            <div className="h-5 w-px bg-line mx-1" />

            <button
              onClick={() => editor.chain().focus().mergeCells().run()}
              disabled={markdownMode || !editor.can().mergeCells()}
              className={`${btn()} disabled:opacity-35`}
              title={markdownMode ? MD_DISABLED_TITLE : 'Îmbină celulele selectate'}
            >
              <TableCellsMerge className="w-4 h-4" />
              <span className="text-xs">Îmbină</span>
            </button>
            <button
              onClick={() => editor.chain().focus().splitCell().run()}
              disabled={markdownMode || !editor.can().splitCell()}
              className={`${btn()} disabled:opacity-35`}
              title={markdownMode ? MD_DISABLED_TITLE : 'Împarte celula'}
            >
              <TableCellsSplit className="w-4 h-4" />
              <span className="text-xs">Împarte</span>
            </button>
            <button
              onClick={() => editor.chain().focus().toggleHeaderRow().run()}
              className={btn()}
              title="Comută rând antet"
            >
              <PanelTop className="w-4 h-4" />
              <span className="text-xs">Rând antet</span>
            </button>
            <button
              onClick={() => editor.chain().focus().toggleHeaderColumn().run()}
              className={btn()}
              title="Comută coloană antet"
            >
              <PanelLeft className="w-4 h-4" />
              <span className="text-xs">Col. antet</span>
            </button>

            <div className="h-5 w-px bg-line mx-1" />

            <button
              onClick={() => {
                editor.chain().focus().deleteTable().run();
                setTab('home');
              }}
              className="p-1.5 rounded text-xs inline-flex items-center gap-1 text-red-600 hover:bg-red-50 dark:hover:bg-red-950/50 font-medium cursor-pointer"
              title="Șterge întregul tabel"
            >
              <Trash2 className="w-4 h-4" />
              <span>Șterge tabel</span>
            </button>
          </>
        )}
      </div>
    </InstantTooltipHost>
  );
};
