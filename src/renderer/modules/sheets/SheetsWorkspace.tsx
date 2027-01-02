import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  ArrowDownWideNarrow,
  ArrowLeft,
  ArrowUpNarrowWide,
  BarChart3,
  Bold,
  Check,
  ChevronDown,
  CircleHelp,
  ClipboardPaste,
  Copy,
  Filter,
  FolderOpen,
  Grid2x2,
  LayoutTemplate,
  ListChecks,
  Eraser,
  Italic,
  Moon,
  PaintBucket,
  Plus,
  Redo2,
  Save,
  Scissors,
  Sun,
  Table,
  Table2,
  Trash2,
  Underline,
  Undo2,
  WrapText,
  X,
} from 'lucide-react';
import type {
  AppTheme,
  SheetCellAlign,
  SheetCellData,
  SheetCellStyle,
  SheetChart,
  SheetDataValidation,
  SheetNumberFormat,
  SheetTabData,
  SheetWorkbook,
} from '@shared/types';
import { MODULE_NAMES } from '@shared/app-info';
import { useDocumentLifecycle } from '../../hooks/useDocumentLifecycle';
import { buildTransportWorkbook } from './sheet-transport';
import { brokenFormulasMessage, unreadableLosses } from '@shared/sheet-transport';
import { InstantTooltipHost } from '../../components/InstantTooltipHost';
import { SheetChartModal } from './SheetChartModal';
import { SheetChartSvg } from './SheetChartSvg';
import { CfIcon, DataBar, SheetDrawingView, placeDrawing, type GridGeometry } from './SheetDecorations';
import { useSheetExtras } from './useSheetExtras';
import { PivotDialog } from './PivotDialog';
import { PivotPanel } from './PivotPanel';
import {
  PIVOT_LOCKED,
  dropPivots,
  mergeFilePivots,
  pivotsIn,
  rememberPivotStyle,
  usePivot,
} from './usePivot';
import { planPivotSave, type PivotSavePlan } from './sheet-pivot-file';
import { breakPivotSources, pivotBlocksOp, renamePivotSources } from './sheet-pivot-move';
import {
  breakSheetReferencesInCharts,
  renameSheetInCharts,
  resolveChartData,
} from './sheet-charts';
import {
  adoptHidden,
  clipSpans,
  hasFileFilter,
  hiddenLength,
  hideLines,
  inSpans,
  linesToShow,
  nearestVisible,
  showLines,
  spansCount,
  stepVisible,
  visibleLines,
  withFilter,
} from './sheet-hidden';
import { createCellIndexer, patchCells, stringifyWorkbook } from './sheet-cells';
import iconSheetsLight from '../../assets/modules/modul-tabel.svg';
import iconSheetsDark from '../../assets/modules/modul-tabel-dark.svg';
import {
  MAX_GRID_COLS,
  MAX_GRID_ROWS,
  applyStructureChangeToWorkbook,
  breakSheetReferences,
  cellKey,
  cloneCellForCopy,
  colIndexToName,
  createDefaultWorkbook,
  createWorkbookEvaluator,
  type WorkbookEvaluator,
  describeFormulaError,
  excelColWidthToPx,
  findDataEdge,
  findFillDownTargetRow,
  findLastUsedCell,
  formatCellAddress,
  formatCellValue,
  formatRawForRoEdit,
  nextDefaultSheetName,
  normalizeRoNumberInput,
  renameSheetInFormulas,
  shiftFormulaReferences,
  validateSheetName,
  type CellScalar,
  type StructureOp,
} from './sheets-engine';
import { isFormulaErrorValue } from './formula-errors';
import {
  MAX_ROW_HEIGHT,
  MIN_ROW_HEIGHT,
  ROW_HEIGHT,
  buildRowLayout,
  nearestRowAt,
  rowAtIndex,
  rowTop,
  rowsHeight,
  visibleIndexAt,
  visibleIndexOfRow,
} from './sheet-rows';
import {
  BORDER_CHOICES,
  applyBorders,
  applyTableFormat,
  borderCss,
  clampToUsed,
  displayColor,
  expandToDataBlock,
  patchCellStyle,
  type TableOptions,
  type TableStyleId,
} from './sheet-table-format';
import { SheetTableFormatModal } from './SheetTableFormatModal';
import { SheetValidationModal } from './SheetValidationModal';
import {
  findValidationForCell,
  isValidationValueAllowed,
  renameSheetsInValidations,
  resolveValidationOptions,
  setValidationOnArea,
} from './sheet-validation';
import {
  CELL_PAD_X,
  cellFontFamily,
  fontPx,
  lineHeight,
  cellFont,
  canGrowRow,
  createAutoRowHeights,
  createTextMeasurer,
  fitNumberText,
  normalizeNewlines,
  parseTsv,
  quoteTsvField,
  spillExtent,
  textSpace,
} from './sheet-text';

export interface SheetsWorkspaceProps {
  initialFilePath?: string;
  initialFileName?: string;
  initialWorkbook?: SheetWorkbook;
  initialOriginalId?: string;
  initialTargetHash?: string;
  initialDocId?: string;
  initialDirty?: boolean;
  initialWarnings?: string[];
  autoSaveEnabled?: boolean;
  theme: AppTheme;
  onBackHome: () => void;
  onOpenTemplates?: () => void;
  onToggleTheme: () => void;
  onOpenHelp?: () => void;
  onFileChanged?: () => void;
  onNotifySaved?: (message: string, savedPath: string) => void;
  onNotifyError?: (message: string) => void;
  registerLeaveGuard?: (guard: (() => Promise<boolean>) | null) => void;
}

interface SelectionRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

type FilterMode = 'contains' | 'gt' | 'lt' | 'eq';

interface FilterConfig {
  col: number;
  mode: FilterMode;
  query: string;
}

const HEADER_HEIGHT = 28;
const ROW_NUM_WIDTH = 48;
const ALL_COLS = Array.from({ length: MAX_GRID_COLS }, (_, c) => c);
const NOTHING_HIDDEN: [number, number][] = [];
/** Câte bucăți de rânduri vizibile se șterg cel mult dintr-odată într-o zonă filtrată. */
const MAX_FILTERED_DELETES = 200;
/** Mărimile din Excel la zoom 100%, după care se micșorează graficele peste ce e ascuns. */
const EXCEL_COL_PX = 64;
const EXCEL_ROW_PX = 20;

/** Afișează liniile date (crescătoare), dacă sunt ascunse: o mărime nouă le scoate la vedere, ca în Excel. */
function showAmong(sheet: SheetTabData, axis: 'row' | 'col', lines: number[] = []): SheetTabData {
  const spans = axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols;
  if (!lines.length || !spans?.length) return sheet;
  return lines.length === lines[lines.length - 1] - lines[0] + 1
    ? showLines(sheet, axis, lines[0], lines[lines.length - 1])
    : lines.reduce((s, at) => (inSpans(axis === 'row' ? s.hiddenRows : s.hiddenCols, at) ? showLines(s, axis, at, at) : s), sheet);
}

const DEFAULT_COL_WIDTH = 104;
const OVERSCAN_ROWS = 4;
const SCROLL_STEP_PX = 200;
const COL_MARGIN_PX = 200;

const VERTICAL_ALIGNS = [
  { valign: 'top', title: 'Aliniere sus', Icon: AlignVerticalJustifyStart },
  { valign: 'center', title: 'Aliniere la mijloc', Icon: AlignVerticalJustifyCenter },
  { valign: 'bottom', title: 'Aliniere jos', Icon: AlignVerticalJustifyEnd },
] as const;

const BG_PALETTE = [
  { hex: '', label: 'Fără culoare' },
  { hex: '#FEF08A', label: 'Galben' },
  { hex: '#BBF7D0', label: 'Verde' },
  { hex: '#BFDBFE', label: 'Albastru' },
  { hex: '#FECACA', label: 'Roșu deschis' },
  { hex: '#E9D5FF', label: 'Mov' },
] as const;

const FONT_CHOICES = ['Calibri', 'Arial', 'Times New Roman', 'Verdana', 'Courier New', 'Segoe UI'];
const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];

const NUM_FMT_OPTIONS: { value: SheetNumberFormat; label: string }[] = [
  { value: 'general', label: 'General' },
  { value: 'number', label: 'Număr (0.00)' },
  { value: 'percent', label: 'Procent (%)' },
  { value: 'currency', label: 'Monedă (lei)' },
];

function normalizeRange(r: SelectionRange) {
  return {
    minRow: Math.min(r.startRow, r.endRow),
    maxRow: Math.max(r.startRow, r.endRow),
    minCol: Math.min(r.startCol, r.endCol),
    maxCol: Math.max(r.startCol, r.endCol),
  };
}

function compareCellScalars(a: CellScalar | undefined, b: CellScalar | undefined): number {
  const emptyA = a === undefined || a === null || a === '';
  const emptyB = b === undefined || b === null || b === '';
  if (emptyA && emptyB) return 0;
  if (emptyA) return 1;
  if (emptyB) return -1;
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  const numA = typeof a === 'number' ? a : Number(String(a).trim());
  const numB = typeof b === 'number' ? b : Number(String(b).trim());
  if (Number.isFinite(numA) && Number.isFinite(numB) && String(a).trim() !== '' && String(b).trim() !== '') {
    return numA - numB;
  }
  return String(a).localeCompare(String(b), 'ro-RO', { numeric: true, sensitivity: 'base' });
}

function matchesFilter(val: CellScalar | undefined, cfg: FilterConfig): boolean {
  const q = cfg.query.trim();
  if (!q) return true;
  if (cfg.mode === 'contains') {
    const text = val === undefined || val === null ? '' : String(val);
    return text.toLowerCase().includes(q.toLowerCase());
  }
  const targetNum = Number(q.replace(',', '.'));
  const cellNum =
    typeof val === 'number'
      ? val
      : val !== undefined && val !== null && String(val).trim() !== ''
        ? Number(String(val).replace(',', '.'))
        : NaN;

  if (cfg.mode === 'gt') return Number.isFinite(cellNum) && Number.isFinite(targetNum) && cellNum > targetNum;
  if (cfg.mode === 'lt') return Number.isFinite(cellNum) && Number.isFinite(targetNum) && cellNum < targetNum;

  // 'eq'
  if (Number.isFinite(cellNum) && Number.isFinite(targetNum)) {
    return cellNum === targetNum;
  }
  const text = val === undefined || val === null ? '' : String(val);
  return text.toLowerCase() === q.toLowerCase();
}

/** What the editor shows for a cell; confirming it unchanged must not alter the cell. */
function cellEditText(cell: SheetCellData | undefined): string {
  const raw = cell?.raw ?? '';
  return cell?.isText ? raw : formatRawForRoEdit(raw);
}

/** Un text scris pe mai multe rânduri activează încadrarea, ca în Excel. */
function styleForRaw(style: SheetCellStyle | undefined, raw: string): SheetCellStyle | undefined {
  return raw.includes('\n') && !raw.startsWith('=') ? { ...style, wrap: true } : style;
}

/** Inserează un rând nou la cursor (Alt+Enter) și întoarce textul rezultat. */
function insertNewline(el: HTMLTextAreaElement): string {
  el.setRangeText('\n', el.selectionStart, el.selectionEnd, 'end');
  return el.value;
}

/** Câte celule dintr-un interval se citesc ca să verificăm o valoare; meniul arată mai puține. */
const MAX_CHECKED_CELLS = 200_000;

export const SheetsWorkspace: React.FC<SheetsWorkspaceProps> = ({
  initialFilePath,
  initialFileName,
  initialWorkbook,
  initialOriginalId,
  initialTargetHash,
  initialDocId,
  initialDirty,
  initialWarnings,
  autoSaveEnabled = true,
  theme,
  onBackHome,
  onOpenTemplates,
  onToggleTheme,
  onOpenHelp,
  onFileChanged,
  onNotifySaved,
  onNotifyError,
  registerLeaveGuard,
}) => {
  const [workbook, setWorkbook] = useState<SheetWorkbook>(
    () => initialWorkbook ?? createDefaultWorkbook(),
  );
  const [filePath, setFilePath] = useState<string | undefined>(initialFilePath);
  const [fileName, setFileName] = useState<string>(
    initialFileName ?? initialWorkbook?.title ?? 'Tabel fără titlu.xlsx',
  );
  const [activeSheetIdx, setActiveSheetIdx] = useState<number>(0);
  const [selectedCell, setSelectedCell] = useState<{ row: number; col: number }>({
    row: 0,
    col: 0,
  });
  const [selectionRange, setSelectionRange] = useState<SelectionRange>({
    startRow: 0,
    startCol: 0,
    endRow: 0,
    endCol: 0,
  });
  const [editingCell, setEditingCell] = useState<{ row: number; col: number } | null>(null);
  const [editDraft, setEditDraft] = useState<string>('');
  const [formulaInput, setFormulaInput] = useState<string>('');
  /** Țin sincron editarea activă (inline sau din bara de formule) ca un clic în altă celulă să nu o piardă. */
  const inlineEditRef = useRef<{ row: number; col: number; value: string } | null>(null);
  const formulaEditRef = useRef<{ row: number; col: number; value: string } | null>(null);
  const [isDirty, setIsDirty] = useState<boolean>(Boolean(initialDirty));
  const [bgMenuOpen, setBgMenuOpen] = useState<boolean>(false);
  const [bordersMenuOpen, setBordersMenuOpen] = useState<boolean>(false);
  const [tableModalOpen, setTableModalOpen] = useState<boolean>(false);
  const [validationModalOpen, setValidationModalOpen] = useState<boolean>(false);
  const [dropdownMenu, setDropdownMenu] = useState<{
    row: number;
    col: number;
    x: number;
    y: number;
    width: number;
    options: string[];
    /** Opțiunile vin dintr-o formulă pe care nu o putem citi. */
    unreadable: boolean;
    highlight: number;
  } | null>(null);
  const dropdownMenuRef = useRef<HTMLDivElement>(null);
  const [rcMenuOpen, setRcMenuOpen] = useState<boolean>(false);
  const [structureNotice, setStructureNotice] = useState<string | null>(null);
  const [deleteSheetNotice, setDeleteSheetNotice] = useState<string | null>(null);

  useEffect(() => {
    if (!deleteSheetNotice) return;
    const timer = window.setTimeout(() => setDeleteSheetNotice(null), 8000);
    return () => window.clearTimeout(timer);
  }, [deleteSheetNotice]);

  const [filterBarOpen, setFilterBarOpen] = useState<boolean>(false);
  const [filterDraftMode, setFilterDraftMode] = useState<FilterMode>('contains');
  const [filterDraftQuery, setFilterDraftQuery] = useState<string>('');
  const [activeFilter, setActiveFilter] = useState<FilterConfig | null>(null);
  const [contextMenu, setContextMenu] = useState<{
    placed?: boolean;
    x: number;
    y: number;
    /** 'row' / 'col' = meniu deschis pe antet: doar acțiunile pentru rânduri / coloane. */
    scope?: 'row' | 'col';
  } | null>(null);
  const [chartModalOpen, setChartModalOpen] = useState<boolean>(false);
  const [editingChart, setEditingChart] = useState<SheetChart | null>(null);
  const [selectedChartId, setSelectedChartId] = useState<string | null>(null);
  const [chartDragPreview, setChartDragPreview] = useState<{ id: string; dx: number; dy: number } | null>(null);
  const [chartResizePreview, setChartResizePreview] = useState<{
    id: string;
    widthPx: number;
    heightPx: number;
  } | null>(null);
  const [importWarnings, setImportWarnings] = useState<string[]>(initialWarnings ?? []);
  /** File written in this session: it holds only what the grid holds, so there is nothing to lose. */
  const savedPathRef = useRef<string | undefined>(undefined);
  /** Copia .xlsx de la deschidere (salvarea o peticește) și hash-ul fișierului curent. */
  const originalIdRef = useRef<string | undefined>(initialOriginalId);
  const targetHashRef = useRef<string | undefined>(initialTargetHash);
  const [hasOriginal, setHasOriginal] = useState<boolean>(Boolean(initialOriginalId));
  /** Modelul de la deschidere; la recuperare se recitește din original. */
  const atOpenRef = useRef<SheetWorkbook | null>(
    initialOriginalId && !initialDirty ? (initialWorkbook ?? null) : null,
  );
  const atOpenLoadRef = useRef<Promise<void> | null>(null);
  const [saveMenuOpen, setSaveMenuOpen] = useState<boolean>(false);
  const saveMenuRef = useRef<HTMLDivElement | null>(null);

  /** Tabelele pivot din fișier se citesc separat; se adaugă fără pas de Anulează. */
  const loadFilePivots = useCallback(async (id: string | undefined) => {
    if (!id) return;
    const found = await window.patrufoi.sheetsReadPivots(id).catch(() => []);
    if (originalIdRef.current !== id || !found.length) return;
    historyRef.current.past = historyRef.current.past.map((h) => ({ ...h, workbook: mergeFilePivots(h.workbook, found) }));
    setWorkbook((prev) => mergeFilePivots(prev, found));
  }, []);

  useEffect(() => {
    // O copie de recuperare are deja tabelele în ea.
    if (!initialDirty) void loadFilePivots(originalIdRef.current);
  }, []);

  useEffect(() => {
    const id = originalIdRef.current;
    if (!id || atOpenRef.current) return;
    atOpenLoadRef.current = window.patrufoi
      .sheetsReadOriginal(id)
      .catch(() => null)
      .then((model) => {
        if (originalIdRef.current !== id) return;
        if (model) {
          atOpenRef.current = model;
          setWorkbook((prev) => adoptHidden(prev, model));
        } else {
          // Copia s-a pierdut: documentul se salvează ca unul fără original.
          originalIdRef.current = undefined;
          setHasOriginal(false);
        }
      });
  }, []);

  useEffect(() => {
    if (!saveMenuOpen) return;
    const onOutside = (e: MouseEvent) => {
      if (saveMenuRef.current && !saveMenuRef.current.contains(e.target as Node)) setSaveMenuOpen(false);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSaveMenuOpen(false);
    };
    window.addEventListener('mousedown', onOutside);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onOutside);
      window.removeEventListener('keydown', onKey);
    };
  }, [saveMenuOpen]);
  const [colWidthModalOpen, setColWidthModalOpen] = useState<boolean>(false);
  const [colWidthDraft, setColWidthDraft] = useState<string>('104');
  const [csvConfirmOpen, setCsvConfirmOpen] = useState<boolean>(false);
  const measureText = useMemo(() => createTextMeasurer(), []);
  const autoRowHeightsFor = useMemo(() => createAutoRowHeights(measureText), [measureText]);
  const [fontFamily, setFontFamily] = useState<string>('system-ui, sans-serif');
  const [fillTarget, setFillTarget] = useState<{
    minRow: number;
    maxRow: number;
    minCol: number;
    maxCol: number;
  } | null>(null);

  const [scrollTop, setScrollTop] = useState<number>(0);
  const [viewportH, setViewportH] = useState<number>(560);
  const [viewportW, setViewportW] = useState<number>(1600);
  /** Derularea pe orizontală în trepte: grila se redesenează doar când intră coloane noi. */
  const [scrollStep, setScrollStep] = useState(0);

  const historyRef = useRef<{
    past: { workbook: SheetWorkbook; activeSheetIdx: number }[];
    future: { workbook: SheetWorkbook; activeSheetIdx: number }[];
  }>({ past: [], future: [] });
  const [historyCounts, setHistoryCounts] = useState<{ past: number; future: number }>({
    past: 0,
    future: 0,
  });

  const gridScrollRef = useRef<HTMLDivElement | null>(null);
  const inlineInputRef = useRef<HTMLTextAreaElement | null>(null);
  const formulaInputRef = useRef<HTMLTextAreaElement | null>(null);
  const bgMenuRef = useRef<HTMLDivElement | null>(null);
  const bordersMenuRef = useRef<HTMLDivElement | null>(null);
  const textColorRef = useRef<HTMLInputElement | null>(null);
  const rcMenuRef = useRef<HTMLDivElement | null>(null);
  const contextMenuRef = useRef<HTMLDivElement | null>(null);
  const isDraggingRef = useRef<boolean>(false);
  const fillDragRef = useRef<{
    srcMinRow: number;
    srcMaxRow: number;
    srcMinCol: number;
    srcMaxCol: number;
    targetRow: number;
    targetCol: number;
  } | null>(null);
  const clipboardMatrixRef = useRef<(SheetCellData | null)[][] | null>(null);
  /** De unde s-a copiat; `rows` = rândurile luate, când cele filtrate au fost sărite. */
  const clipboardOriginRef = useRef<{ row: number; col: number; rows?: number[] } | null>(null);
  const clipboardTextRef = useRef<string>('');
  const tabRunStartColRef = useRef<number | null>(null);

  const isDark = theme === 'dark';
  const activeSheet: SheetTabData =
    workbook.sheets[activeSheetIdx] ?? workbook.sheets[0] ?? createDefaultWorkbook().sheets[0];

  // Același calcul pentru celule și pentru regulile de formatare condiționată.
  // La o schimbare se recalculează doar celulele care depind de ea.
  const evaluatorRef = useRef<{ sheets: SheetTabData[]; evaluator: WorkbookEvaluator } | null>(null);
  const evaluatorFor = useCallback((wb: SheetWorkbook): WorkbookEvaluator => {
    const last = evaluatorRef.current;
    if (last?.sheets === wb.sheets) return last.evaluator;
    const evaluator = last ? last.evaluator.next(wb.sheets) : createWorkbookEvaluator(wb.sheets);
    evaluatorRef.current = { sheets: wb.sheets, evaluator };
    return evaluator;
  }, []);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const evaluator = useMemo(() => evaluatorFor(workbook), [workbook.sheets]);
  const baseMap = useMemo(() => evaluator(activeSheetIdx), [evaluator, activeSheetIdx]);

  const indexCells = useMemo(() => createCellIndexer(canGrowRow), []);
  const cellIndex = useMemo(() => indexCells(activeSheet.cells), [indexCells, activeSheet.cells]);
  const maxUsedRow = cellIndex.maxUsedRow;
  const gridRowCount = Math.max(MAX_GRID_ROWS, maxUsedRow + 50);

  /** Rândurile lăsate de filtrul pus aici; `null` = fără filtru. */
  const filteredRows = useMemo(() => {
    if (!activeFilter || maxUsedRow < 0) return null;
    const rows: number[] = [];
    // Keep row 0 as header if it contains text (non-numeric)
    const row0Cell = baseMap[cellKey(0, activeFilter.col)];
    const hasHeader = typeof row0Cell === 'string' && row0Cell.trim() !== '' && !Number.isFinite(Number(row0Cell));
    for (let r = 0; r < gridRowCount; r++) {
      if (r === 0 && hasHeader) {
        rows.push(r);
      } else if (r <= maxUsedRow) {
        if (matchesFilter(baseMap[cellKey(r, activeFilter.col)], activeFilter)) {
          rows.push(r);
        }
      } else {
        rows.push(r);
      }
    }
    return rows;
  }, [activeFilter, baseMap, maxUsedRow, gridRowCount]);

  // Ce nu se vede: ascunse în foaie, plus ce lasă pe dinafară filtrul pus aici.
  const hiddenRows = useMemo(
    () =>
      filteredRows
        ? withFilter(activeSheet.hiddenRows, filteredRows, gridRowCount)
        : (activeSheet.hiddenRows ?? NOTHING_HIDDEN),
    [filteredRows, activeSheet.hiddenRows, gridRowCount],
  );
  const hiddenCols = activeSheet.hiddenCols ?? NOTHING_HIDDEN;
  const rowHidden = useCallback((row: number) => inSpans(hiddenRows, row), [hiddenRows]);
  const colHidden = useCallback((col: number) => inSpans(hiddenCols, col), [hiddenCols]);
  const visibleRowIndices = useMemo(() => visibleLines(hiddenRows, gridRowCount), [hiddenRows, gridRowCount]);
  /** Cu un filtru activ, comenzile sar peste rândurile ascunse, ca în Excel; ascunse de mână, le cuprind. */
  const filtering = activeFilter !== null || hasFileFilter(activeSheet);
  const skipRow = useMemo(() => (filtering ? rowHidden : undefined), [filtering, rowHidden]);

  // Pentru SUBTOTAL și grafice, filtrul pus aici ascunde rânduri la fel ca unul din fișier. În fișier nu
  // ajunge, deci la salvare rămân valorile fără el.
  const shownSheets = useMemo(
    () =>
      filteredRows
        ? workbook.sheets.map((s, i) =>
            i === activeSheetIdx ? { ...s, hiddenRows, filterRows: [[0, maxUsedRow] as [number, number]] } : s,
          )
        : workbook.sheets,
    [workbook.sheets, filteredRows, hiddenRows, activeSheetIdx, maxUsedRow],
  );
  const filteredEvaluatorRef = useRef<WorkbookEvaluator | null>(null);
  const shownEvaluator = useMemo(() => {
    if (shownSheets === workbook.sheets || !evaluator.hasSubtotals()) {
      filteredEvaluatorRef.current = null;
      return evaluator;
    }
    const next = filteredEvaluatorRef.current?.next(shownSheets) ?? createWorkbookEvaluator(shownSheets);
    return (filteredEvaluatorRef.current = next);
  }, [shownSheets, workbook.sheets, evaluator, baseMap]);
  const evaluatedMap = useMemo(
    () => (shownEvaluator === evaluator ? baseMap : shownEvaluator(activeSheetIdx)),
    [shownEvaluator, evaluator, baseMap, activeSheetIdx],
  );
  const getEvaluatedMap: (sheetIdx: number) => Record<string, CellScalar> = shownEvaluator;
  const mergeInfoMap = useMemo(() => {
    const map = new Map<string, { isMaster: boolean; masterRow: number; masterCol: number; rowSpan: number; colSpan: number; endCol: number }>();
    for (const m of activeSheet.merges ?? []) {
      for (let r = m.startRow; r <= m.endRow; r++) {
        for (let c = m.startCol; c <= m.endCol; c++) {
          map.set(cellKey(r, c), {
            isMaster: r === m.startRow && c === m.startCol,
            masterRow: m.startRow,
            masterCol: m.startCol,
            rowSpan: m.endRow - m.startRow + 1,
            colSpan: m.endCol - m.startCol + 1,
            endCol: m.endCol,
          });
        }
      }
    }
    return map;
  }, [activeSheet.merges]);
  const normRange = useMemo(() => normalizeRange(selectionRange), [selectionRange]);

  const activeKey = cellKey(selectedCell.row, selectedCell.col);
  const activeCellData = activeSheet.cells[activeKey];
  const activeStyle = activeCellData?.style;

  // Înainte de desenare: altfel un Enter rapid ar scrie în celula nouă textul celei dinainte.
  useLayoutEffect(() => {
    setFormulaInput(cellEditText(activeCellData));
  }, [activeKey, activeCellData?.raw, activeCellData?.isText]);

  const workbookRef = useRef(workbook);
  workbookRef.current = workbook;
  const handleSaveRef = useRef<() => Promise<boolean>>(async () => false);
  const hasPendingEdit =
    editingCell !== null &&
    normalizeRoNumberInput(editDraft) !==
      (activeSheet.cells[cellKey(editingCell.row, editingCell.col)]?.raw ?? '');

  const { docIdRef, syncDocIdForPath, confirmBeforeDiscard, scheduleAutosave } = useDocumentLifecycle({
    kind: 'sheets',
    fileName,
    filePath,
    initialDocId,
    isDirty: isDirty || hasPendingEdit,
    autoSaveEnabled,
    autosaveDeps: [workbook],
    serializeAutosave: async () => ({
      data: await stringifyWorkbook(workbookRef.current),
      originalId: originalIdRef.current,
      targetHash: targetHashRef.current,
    }),
    onSave: () => handleSaveRef.current(),
    registerLeaveGuard,
  });

  useEffect(() => {
    const el = gridScrollRef.current;
    if (!el) return;
    const updateH = () => {
      setViewportH(el.clientHeight || 560);
      setViewportW(el.clientWidth || 1600);
    };
    updateH();
    const obs = new ResizeObserver(updateH);
    obs.observe(el);
    return () => obs.disconnect();
  }, []);

  useEffect(() => {
    const el = inlineInputRef.current;
    if (editingCell && el) {
      el.focus();
      el.setSelectionRange(el.value.length, el.value.length);
    }
  }, [editingCell]);

  // Editorul din celulă crește odată cu textul.
  useLayoutEffect(() => {
    const el = inlineInputRef.current;
    if (!editingCell || !el) return;
    el.style.height = 'auto';
    el.style.height = `${el.scrollHeight}px`;
  }, [editingCell, editDraft]);


  useLayoutEffect(() => {
    const el = gridScrollRef.current;
    if (el) setFontFamily(getComputedStyle(el).fontFamily);
  }, []);

  useEffect(() => {
    if (!bgMenuOpen) return;
    const onOutside = (e: MouseEvent) => {
      if (bgMenuRef.current && !bgMenuRef.current.contains(e.target as Node)) {
        setBgMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', onOutside);
    return () => window.removeEventListener('mousedown', onOutside);
  }, [bgMenuOpen]);

  useEffect(() => {
    if (!bordersMenuOpen) return;
    const onOutside = (e: MouseEvent) => {
      if (bordersMenuRef.current && !bordersMenuRef.current.contains(e.target as Node)) {
        setBordersMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', onOutside);
    return () => window.removeEventListener('mousedown', onOutside);
  }, [bordersMenuOpen]);

  useEffect(() => {
    if (!rcMenuOpen) return;
    const onOutside = (e: MouseEvent) => {
      if (rcMenuRef.current && !rcMenuRef.current.contains(e.target as Node)) {
        setRcMenuOpen(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setRcMenuOpen(false);
    };
    window.addEventListener('mousedown', onOutside);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onOutside);
      window.removeEventListener('keydown', onKey);
    };
  }, [rcMenuOpen]);

  useEffect(() => {
    if (!contextMenu) return;
    const onOutside = (e: MouseEvent) => {
      if (contextMenuRef.current && !contextMenuRef.current.contains(e.target as Node)) {
        setContextMenu(null);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setContextMenu(null);
    };
    window.addEventListener('mousedown', onOutside);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onOutside);
      window.removeEventListener('keydown', onKey);
    };
  }, [contextMenu]);

  // Meniul are înălțimi diferite după context, așa că se măsoară și se trage înapoi în fereastră.
  useLayoutEffect(() => {
    const menu = contextMenuRef.current;
    if (!contextMenu || contextMenu.placed || !menu) return;
    const { width, height } = menu.getBoundingClientRect();
    const x = Math.max(8, Math.min(contextMenu.x, window.innerWidth - width - 8));
    const y = Math.max(8, Math.min(contextMenu.y, window.innerHeight - height - 8));
    setContextMenu({ ...contextMenu, x, y, placed: true });
  }, [contextMenu]);

  const selectionStats = useMemo(() => {
    const rowsCount = normRange.maxRow - normRange.minRow + 1;
    const colsCount = normRange.maxCol - normRange.minCol + 1;
    const totalSelected = rowsCount * colsCount;
    let numericCount = 0;
    let sum = 0;
    // Doar ce se vede, ca în bara de stare din Excel.
    const visibleSelected =
      (rowsCount - spansCount(clipSpans(hiddenRows, normRange.minRow, normRange.maxRow))) *
      (colsCount - spansCount(clipSpans(hiddenCols, normRange.minCol, normRange.maxCol)));
    if (totalSelected > 1) {
      for (let r = normRange.minRow; r <= Math.min(normRange.maxRow, maxUsedRow); r++) {
        if (rowHidden(r)) continue;
        for (let c = normRange.minCol; c <= normRange.maxCol; c++) {
          if (colHidden(c)) continue;
          const val = evaluatedMap[cellKey(r, c)];
          if (typeof val === 'number' && Number.isFinite(val)) {
            numericCount += 1;
            sum += val;
          }
        }
      }
    }
    return {
      totalSelected,
      visibleSelected,
      numericCount,
      sum: Number(sum.toPrecision(12)),
    };
  }, [normRange, evaluatedMap, hiddenRows, hiddenCols, rowHidden, colHidden, maxUsedRow]);

  // Registrul nu se modifică niciodată pe loc, deci un pas de istoric e doar o referință la versiunea veche.
  const pushHistory = useCallback((snapWb: SheetWorkbook, snapIdx: number) => {
    const nextPast = [
      ...historyRef.current.past,
      { workbook: snapWb, activeSheetIdx: snapIdx },
    ].slice(-25);
    historyRef.current = { past: nextPast, future: [] };
    setHistoryCounts({ past: nextPast.length, future: 0 });
  }, []);

  const applyFillDrag = useCallback(
    (drag: {
      srcMinRow: number;
      srcMaxRow: number;
      srcMinCol: number;
      srcMaxCol: number;
      targetRow: number;
      targetCol: number;
    }) => {
      const drDown = drag.targetRow - drag.srcMaxRow;
      const dcRight = drag.targetCol - drag.srcMaxCol;
      if (drDown <= 0 && dcRight <= 0) return;

      const srcRows = drag.srcMaxRow - drag.srcMinRow + 1;
      const srcCols = drag.srcMaxCol - drag.srcMinCol + 1;
      const fillVertical = drDown >= dcRight;

      const filled = {
        minRow: fillVertical ? drag.srcMaxRow + 1 : drag.srcMinRow,
        maxRow: fillVertical ? drag.targetRow : drag.srcMaxRow,
        minCol: fillVertical ? drag.srcMinCol : drag.srcMaxCol + 1,
        maxCol: fillVertical ? drag.srcMaxCol : drag.targetCol,
      };
      if (pivotsIn(workbook.sheets[activeSheetIdx], filled).hit.length) {
        setStructureNotice(PIVOT_LOCKED);
        return;
      }

      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => {
        const sheets = prev.sheets.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextCells = { ...s.cells };
          if (fillVertical && drDown > 0) {
            for (let c = drag.srcMinCol; c <= drag.srcMaxCol; c++) {
              const srcNums: number[] = [];
              let allNum = true;
              for (let r = drag.srcMinRow; r <= drag.srcMaxRow; r++) {
                const cell = s.cells[cellKey(r, c)];
                const raw = cell?.raw ?? '';
                if (cell?.isText || raw.startsWith('=') || raw.trim() === '' || !Number.isFinite(Number(raw))) {
                  allNum = false;
                  break;
                }
                srcNums.push(Number(raw));
              }
              const hasSeries = allNum && srcNums.length >= 2;
              const step = hasSeries ? srcNums[srcNums.length - 1] - srcNums[srcNums.length - 2] : 0;
              let filledRows = 0;
              for (let rr = drag.srcMaxRow + 1; rr <= drag.targetRow; rr++) {
                if (skipRow?.(rr)) continue;
                filledRows += 1;
                const k = cellKey(rr, c);
                if (hasSeries) {
                  const val = srcNums[srcNums.length - 1] + step * filledRows;
                  const style = s.cells[cellKey(drag.srcMaxRow, c)]?.style;
                  nextCells[k] = { raw: String(val), value: val, style };
                } else {
                  const srcR = drag.srcMinRow + ((rr - drag.srcMinRow) % srcRows);
                  const srcCell = s.cells[cellKey(srcR, c)];
                  if (!srcCell) continue;
                  nextCells[k] = cloneCellForCopy(srcCell, rr - srcR, 0);
                }
              }
            }
          } else if (!fillVertical && dcRight > 0) {
            for (let r = drag.srcMinRow; r <= drag.srcMaxRow; r++) {
              if (skipRow?.(r)) continue;
              const srcNums: number[] = [];
              let allNum = true;
              for (let c = drag.srcMinCol; c <= drag.srcMaxCol; c++) {
                const cell = s.cells[cellKey(r, c)];
                const raw = cell?.raw ?? '';
                if (cell?.isText || raw.startsWith('=') || raw.trim() === '' || !Number.isFinite(Number(raw))) {
                  allNum = false;
                  break;
                }
                srcNums.push(Number(raw));
              }
              const hasSeries = allNum && srcNums.length >= 2;
              const step = hasSeries ? srcNums[srcNums.length - 1] - srcNums[srcNums.length - 2] : 0;
              for (let cc = drag.srcMaxCol + 1; cc <= drag.targetCol; cc++) {
                const k = cellKey(r, cc);
                if (hasSeries) {
                  const val = srcNums[srcNums.length - 1] + step * (cc - drag.srcMaxCol);
                  const style = s.cells[cellKey(r, drag.srcMaxCol)]?.style;
                  nextCells[k] = { raw: String(val), value: val, style };
                } else {
                  const srcC = drag.srcMinCol + ((cc - drag.srcMinCol) % srcCols);
                  const srcCell = s.cells[cellKey(r, srcC)];
                  if (!srcCell) continue;
                  nextCells[k] = cloneCellForCopy(srcCell, 0, cc - srcC);
                }
              }
            }
          }
          return { ...s, cells: nextCells };
        });
        return { ...prev, sheets };
      });
      setSelectionRange({
        startRow: drag.srcMinRow,
        startCol: drag.srcMinCol,
        endRow: fillVertical ? Math.max(drag.srcMaxRow, drag.targetRow) : drag.srcMaxRow,
        endCol: !fillVertical ? Math.max(drag.srcMaxCol, drag.targetCol) : drag.srcMaxCol,
      });
      setIsDirty(true);
    },
    [activeSheetIdx, pushHistory, workbook, skipRow],
  );

  useEffect(() => {
    const onGlobalMouseUp = () => {
      isDraggingRef.current = false;
      if (fillDragRef.current) {
        const drag = fillDragRef.current;
        fillDragRef.current = null;
        setFillTarget(null);
        applyFillDrag(drag);
      }
    };
    window.addEventListener('mouseup', onGlobalMouseUp);
    return () => window.removeEventListener('mouseup', onGlobalMouseUp);
  }, [applyFillDrag]);

  const handleUndo = useCallback(() => {
    const { past, future } = historyRef.current;
    if (past.length === 0) return;
    const prevSnap = past[past.length - 1];
    const nextPast = past.slice(0, -1);
    const nextFuture = [
      ...future,
      { workbook, activeSheetIdx },
    ].slice(-25);
    historyRef.current = { past: nextPast, future: nextFuture };
    setHistoryCounts({ past: nextPast.length, future: nextFuture.length });
    setWorkbook(prevSnap.workbook);
    setActiveSheetIdx(
      Math.max(0, Math.min(prevSnap.activeSheetIdx, prevSnap.workbook.sheets.length - 1)),
    );
    inlineEditRef.current = null;
    formulaEditRef.current = null;
    setEditingCell(null);
    setSelectedChartId(null);
    setDeleteSheetNotice(null);
    setStructureNotice(null);
    setIsDirty(true);
  }, [workbook, activeSheetIdx]);

  const handleRedo = useCallback(() => {
    const { past, future } = historyRef.current;
    if (future.length === 0) return;
    const nextSnap = future[future.length - 1];
    const nextFuture = future.slice(0, -1);
    const nextPast = [
      ...past,
      { workbook, activeSheetIdx },
    ].slice(-25);
    historyRef.current = { past: nextPast, future: nextFuture };
    setHistoryCounts({ past: nextPast.length, future: nextFuture.length });
    setWorkbook(nextSnap.workbook);
    setActiveSheetIdx(
      Math.max(0, Math.min(nextSnap.activeSheetIdx, nextSnap.workbook.sheets.length - 1)),
    );
    inlineEditRef.current = null;
    formulaEditRef.current = null;
    setEditingCell(null);
    setSelectedChartId(null);
    setDeleteSheetNotice(null);
    setIsDirty(true);
  }, [workbook, activeSheetIdx]);

  const handleSaveChart = useCallback(
    (chart: SheetChart, isEdit: boolean) => {
      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const prevCharts = s.charts ?? [];
          const nextCharts = isEdit
            ? prevCharts.map((c) => (c.id === chart.id ? chart : c))
            : [...prevCharts, chart];
          return { ...s, charts: nextCharts };
        }),
      }));
      setSelectedChartId(chart.id);
      setChartModalOpen(false);
      setEditingChart(null);
      setIsDirty(true);
    },
    [activeSheetIdx, pushHistory, workbook],
  );

  const handleDeleteChart = useCallback(
    (chartId: string) => {
      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          return { ...s, charts: (s.charts ?? []).filter((c) => c.id !== chartId) };
        }),
      }));
      setSelectedChartId(null);
      setIsDirty(true);
    },
    [activeSheetIdx, pushHistory, workbook],
  );

  const commitCellRaw = useCallback(
    (row: number, col: number, nextRaw: string) => {
      const k = cellKey(row, col);
      const current = activeSheet.cells[k];
      const normalized = normalizeRoNumberInput(nextRaw);
      if (nextRaw === cellEditText(current) || (current?.raw ?? '') === normalized) return;
      if (pivotsIn(activeSheet, { minRow: row, maxRow: row, minCol: col, maxCol: col }).hit.length) {
        setStructureNotice(PIVOT_LOCKED);
        setFormulaInput(cellEditText(current));
        return;
      }
      const dv = findValidationForCell(activeSheet.validations, row, col);
      if (dv) {
        const options = resolveValidationOptions(dv, workbook, activeSheetIdx, shownEvaluator, MAX_CHECKED_CELLS);
        if (!isValidationValueAllowed(normalized, dv, options)) {
          // Enter sau clicul mută și selecția, iar mutarea ar șterge mesajul înainte să se vadă.
          keepNoticeOnceRef.current = true;
          setStructureNotice(
            'Valoarea nu este în listă. Alege una dintre opțiunile din lista derulantă.',
          );
          setFormulaInput(cellEditText(current));
          return;
        }
      }

      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const next =
            normalized === '' && !current?.style
              ? undefined
              : { raw: normalized, style: styleForRaw(current?.style, normalized) };
          return { ...s, cells: patchCells(s.cells, [[k, next]]) };
        }),
      }));
      setIsDirty(true);
    },
    [activeSheet.cells, activeSheet.validations, activeSheetIdx, pushHistory, workbook, shownEvaluator],
  );

  const commitFormulaBarEdit = useCallback(() => {
    const pending = formulaEditRef.current;
    if (!pending) return;
    formulaEditRef.current = null;
    commitCellRaw(pending.row, pending.col, pending.value);
  }, [commitCellRaw]);

  const commitInlineEdit = useCallback(() => {
    const pending = inlineEditRef.current;
    if (!pending) return;
    inlineEditRef.current = null;
    commitCellRaw(pending.row, pending.col, pending.value);
    setEditingCell(null);
  }, [commitCellRaw]);

  const commitActiveEdit = useCallback(() => {
    commitInlineEdit();
    commitFormulaBarEdit();
  }, [commitInlineEdit, commitFormulaBarEdit]);

  const clearSelectedRange = useCallback(() => {
    // Ca în Excel: un tabel pivot selectat cu totul se șterge; pe bucăți, nu.
    const pivots = pivotsIn(workbook.sheets[activeSheetIdx], normRange);
    if (!pivots.covered) {
      setStructureNotice(PIVOT_LOCKED);
      return;
    }
    const gone = new Set(pivots.hit.map((p) => p.id));
    pushHistory(workbook, activeSheetIdx);
    setWorkbook((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s, idx) => {
        if (idx !== activeSheetIdx) return s;
        const changes: [string, SheetCellData | undefined][] = [];
        for (let r = normRange.minRow; r <= normRange.maxRow; r++) {
          if (skipRow?.(r)) continue;
          for (let c = normRange.minCol; c <= normRange.maxCol; c++) {
            const k = cellKey(r, c);
            const cur = s.cells[k];
            if (cur) changes.push([k, cur.style ? { raw: '', style: cur.style } : undefined]);
          }
        }
        const nextCells = patchCells(s.cells, changes);
        return { ...s, cells: nextCells, ...(gone.size ? { pivots: dropPivots(s, gone) } : {}) };
      }),
    }));
    setIsDirty(true);
  }, [normRange, activeSheetIdx, pushHistory, workbook, skipRow]);

  /** O schimbare de aspect pe foaia activă: un singur pas de Anulează. */
  const replaceCells = useCallback(
    (change: (cells: Record<string, SheetCellData>) => Record<string, SheetCellData>) => {
      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) =>
          idx !== activeSheetIdx ? s : { ...s, cells: change(s.cells) },
        ),
      }));
      setIsDirty(true);
    },
    [activeSheetIdx, pushHistory, workbook],
  );

  const styleArea = useCallback(
    () =>
      clampToUsed(
        activeSheet.cells,
        normRange,
        Math.max(MAX_GRID_ROWS, maxUsedRow + 50),
        MAX_GRID_COLS,
      ),
    [activeSheet.cells, normRange, maxUsedRow],
  );

  const updateCellStyle = useCallback(
    (patch: Partial<SheetCellStyle>) => {
      const area = styleArea();
      replaceCells((cells) => patchCellStyle(cells, area, patch, skipRow));
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const pivots = rememberPivotStyle(s, area, patch);
          return pivots === s.pivots ? s : { ...s, pivots };
        }),
      }));
    },
    [styleArea, replaceCells, activeSheetIdx, skipRow],
  );

  const applyTable = useCallback(
    (styleId: TableStyleId, options: TableOptions) => {
      const single = normRange.minRow === normRange.maxRow && normRange.minCol === normRange.maxCol;
      const area = single
        ? expandToDataBlock(activeSheet.cells, normRange.minRow, normRange.minCol)
        : styleArea();
      replaceCells((cells) => applyTableFormat(cells, area, styleId, options));
      setTableModalOpen(false);
    },
    [activeSheet.cells, normRange, styleArea, replaceCells],
  );
  const closeTableModal = useCallback(() => setTableModalOpen(false), []);

  const activeCellValidation = useMemo(
    () => findValidationForCell(activeSheet.validations, selectedCell.row, selectedCell.col),
    [activeSheet.validations, selectedCell.row, selectedCell.col],
  );

  const openCellDropdown = useCallback(
    (row: number, col: number, rect: DOMRect) => {
      const dv = findValidationForCell(activeSheet.validations, row, col);
      if (!dv) return;
      const found = resolveValidationOptions(dv, workbook, activeSheetIdx, shownEvaluator);
      const options = found ?? [];
      const currentRaw = (activeSheet.cells[cellKey(row, col)]?.raw ?? '').trim().toLowerCase();
      const matchIdx = options.findIndex((opt) => opt.trim().toLowerCase() === currentRaw);
      const menuWidth = Math.max(rect.width, 150);
      const estHeight = Math.min(Math.max(options.length, 1) * 28 + 12, 224);
      const x = Math.max(8, Math.min(rect.left, window.innerWidth - menuWidth - 8));
      const y =
        rect.bottom + estHeight <= window.innerHeight - 8
          ? rect.bottom + 2
          : Math.max(8, rect.top - estHeight - 2);
      setDropdownMenu({
        row,
        col,
        x,
        y,
        width: menuWidth,
        options,
        unreadable: found === null,
        highlight: matchIdx >= 0 ? matchIdx : 0,
      });
    },
    [activeSheet.cells, activeSheet.validations, activeSheetIdx, workbook, shownEvaluator],
  );

  const applyValidation = useCallback(
    (rule: Omit<SheetDataValidation, 'ranges'>) => {
      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) =>
          idx !== activeSheetIdx
            ? s
            : {
                ...s,
                validations: setValidationOnArea(s.validations, normRange, rule),
                validationsEdited: true,
              },
        ),
      }));
      setIsDirty(true);
      setValidationModalOpen(false);
    },
    [activeSheetIdx, normRange, pushHistory, workbook],
  );

  const removeValidation = useCallback(() => {
    pushHistory(workbook, activeSheetIdx);
    setWorkbook((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s, idx) =>
        idx !== activeSheetIdx
          ? s
          : {
              ...s,
              validations: setValidationOnArea(s.validations, normRange, null),
              validationsEdited: true,
            },
      ),
    }));
    setIsDirty(true);
    setValidationModalOpen(false);
    setDropdownMenu(null);
  }, [activeSheetIdx, normRange, pushHistory, workbook]);

  useEffect(() => {
    setDropdownMenu(null);
  }, [selectedCell.row, selectedCell.col, activeSheetIdx, editingCell]);

  useEffect(() => {
    if (!dropdownMenu) return;
    const onDown = (ev: MouseEvent) => {
      if (dropdownMenuRef.current?.contains(ev.target as Node)) return;
      setDropdownMenu(null);
    };
    window.addEventListener('mousedown', onDown, true);
    return () => window.removeEventListener('mousedown', onDown, true);
  }, [dropdownMenu]);

  // Culoarea textului se aplică la alegerea finală („change”), nu la fiecare mișcare din selector.
  const updateCellStyleRef = useRef(updateCellStyle);
  updateCellStyleRef.current = updateCellStyle;
  useEffect(() => {
    const el = textColorRef.current;
    if (!el) return;
    const onPick = () => {
      updateCellStyleRef.current({ color: el.value });
      el.blur(); // scurtăturile grilei (Ctrl+Z) merg imediat
    };
    el.addEventListener('change', onPick);
    return () => el.removeEventListener('change', onPick);
  }, []);
  useEffect(() => {
    if (textColorRef.current) textColorRef.current.value = activeStyle?.color ?? '#c00000';
  }, [activeKey, activeStyle?.color]);

  const handleCopySelection = useCallback(async () => {
    const matrix: (SheetCellData | null)[][] = [];
    const tsvRows: string[] = [];
    const rows: number[] = [];
    // Toată foaia: doar până unde sunt date.
    const area = normRange.minRow === 0 && normRange.minCol === 0 && normRange.maxCol === MAX_GRID_COLS - 1
      ? styleArea()
      : normRange;
    for (let r = area.minRow; r <= area.maxRow; r++) {
      if (skipRow?.(r)) continue;
      rows.push(r);
      const rowItems: (SheetCellData | null)[] = [];
      const tsvCols: string[] = [];
      for (let c = area.minCol; c <= area.maxCol; c++) {
        const cell = activeSheet.cells[cellKey(r, c)];
        rowItems.push(cell ? structuredClone(cell) : null);
        const val = evaluatedMap[cellKey(r, c)];
        tsvCols.push(
          cell ? quoteTsvField(val !== undefined && val !== null ? String(val) : cell.raw) : '',
        );
      }
      matrix.push(rowItems);
      tsvRows.push(tsvCols.join('\t'));
    }
    if (rows.length === 0) return;
    clipboardMatrixRef.current = matrix;
    clipboardOriginRef.current = { row: normRange.minRow, col: normRange.minCol, ...(skipRow ? { rows } : {}) };
    const tsv = tsvRows.join('\n');
    clipboardTextRef.current = normalizeNewlines(tsv);
    try {
      await navigator.clipboard.writeText(tsv);
    } catch {
      await window.patrufoi.copyText(tsv);
    }
  }, [normRange, activeSheet.cells, evaluatedMap, styleArea, skipRow]);

  const handleCutSelection = useCallback(async () => {
    await handleCopySelection();
    clearSelectedRange();
  }, [handleCopySelection, clearSelectedRange]);

  const handlePasteSelection = useCallback(async () => {
    let matrix = clipboardMatrixRef.current;
    let useInternalShift = true;
    try {
      const clipText = await window.patrufoi.readClipboardText();
      // Ce am copiat noi se lipește din memorie, cu stiluri și formule.
      if (clipText && !(matrix && normalizeNewlines(clipText) === clipboardTextRef.current)) {
        const parsed: (SheetCellData | null)[][] = parseTsv(clipText).map((line) =>
          line.map((raw) =>
            raw === '' ? null : raw.includes('\n') ? { raw, style: { wrap: true } } : { raw },
          ),
        );
        // Prefer internal matrix with styles/formulas if dimensions match the clipboard text
        const internalMatches =
          matrix &&
          matrix.length === parsed.length &&
          matrix[0]?.length === parsed[0]?.length;
        if (!internalMatches) {
          matrix = parsed;
          useInternalShift = false;
        }
      }
    } catch {
      // Fallback to internal clipboardMatrixRef
    }
    if (!matrix || matrix.length === 0) return;

    const origin = useInternalShift ? clipboardOriginRef.current : null;
    const srcRows = matrix.length;
    const srcCols = matrix[0]?.length ?? 0;
    const selRows = normRange.maxRow - normRange.minRow + 1;
    const selCols = normRange.maxCol - normRange.minCol + 1;
    const tileAcrossSelection =
      srcRows > 0 &&
      srcCols > 0 &&
      (selRows > srcRows || selCols > srcCols) &&
      selRows % srcRows === 0 &&
      selCols % srcCols === 0;

    const targetStartRow = tileAcrossSelection ? normRange.minRow : selectedCell.row;
    const targetStartCol = tileAcrossSelection ? normRange.minCol : selectedCell.col;
    const pasteRows = tileAcrossSelection ? selRows : srcRows;
    const pasteCols = tileAcrossSelection ? selCols : srcCols;

    const target = {
      minRow: targetStartRow,
      maxRow: targetStartRow + pasteRows - 1,
      minCol: targetStartCol,
      maxCol: targetStartCol + pasteCols - 1,
    };
    if (pivotsIn(workbook.sheets[activeSheetIdx], target).hit.length) {
      setStructureNotice(PIVOT_LOCKED);
      return;
    }

    pushHistory(workbook, activeSheetIdx);
    setWorkbook((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s, idx) => {
        if (idx !== activeSheetIdx) return s;
        const nextCells = { ...s.cells };
        for (let dr = 0; dr < pasteRows; dr++) {
          for (let dc = 0; dc < pasteCols; dc++) {
            const targetR = targetStartRow + dr;
            const targetC = targetStartCol + dc;
            // Un rând lipit peste o selecție filtrată ajunge doar în ce se vede.
            if (tileAcrossSelection && srcRows === 1 && skipRow?.(targetR)) continue;
            if (targetR >= MAX_GRID_ROWS || targetC >= MAX_GRID_COLS) continue;
            const srcR = dr % srcRows;
            const srcC = dc % srcCols;
            const item = matrix[srcR]?.[srcC] ?? null;
            const k = cellKey(targetR, targetC);
            if (!item || (item.raw === '' && !item.style)) {
              delete nextCells[k];
            } else {
              const shiftR = origin ? targetR - (origin.rows?.[srcR] ?? origin.row + srcR) : dr - srcR;
              const shiftC = origin ? targetC - (origin.col + srcC) : dc - srcC;
              nextCells[k] = cloneCellForCopy(item, shiftR, shiftC);
            }
          }
        }
        return { ...s, cells: nextCells };
      }),
    }));
    setIsDirty(true);
  }, [selectedCell, normRange, activeSheetIdx, pushHistory, workbook, skipRow]);

  const sortActiveColumn = useCallback(
    (direction: 'asc' | 'desc') => {
      if (maxUsedRow < 0) return;
      let startSortRow = 0;
      let endSortRow = maxUsedRow;

      if (normRange.maxRow > normRange.minRow) {
        startSortRow = normRange.minRow;
        endSortRow = normRange.maxRow;
      } else {
        const row0Val = evaluatedMap[cellKey(0, selectedCell.col)];
        const row0IsHeader =
          typeof row0Val === 'string' && row0Val.trim() !== '' && !Number.isFinite(Number(row0Val));
        if (row0IsHeader && maxUsedRow >= 1) {
          startSortRow = 1;
        }
      }
      if (endSortRow <= startSortRow) return;
      const sorted = { minRow: startSortRow, maxRow: endSortRow, minCol: 0, maxCol: MAX_GRID_COLS - 1 };
      if (pivotsIn(activeSheet, sorted).hit.length) {
        setStructureNotice('Rândurile atinse conțin un tabel pivot. Sortează din panoul lui.');
        return;
      }

      const sortCol = selectedCell.col;
      // Rândurile ascunse rămân pe loc: se ordonează între ele doar cele vizibile, ca în Excel.
      const places: number[] = [];
      const rowSnapshots: {
        origRow: number;
        sortVal: CellScalar | undefined;
        cols: Record<number, SheetCellData>;
      }[] = [];

      for (let r = startSortRow; r <= endSortRow; r++) {
        if (rowHidden(r)) continue;
        places.push(r);
        const cols: Record<number, SheetCellData> = {};
        for (let c = 0; c < MAX_GRID_COLS; c++) {
          const cell = activeSheet.cells[cellKey(r, c)];
          if (cell) cols[c] = structuredClone(cell);
        }
        rowSnapshots.push({
          origRow: r,
          sortVal: evaluatedMap[cellKey(r, sortCol)],
          cols,
        });
      }

      rowSnapshots.sort((a, b) => {
        const emptyA = a.sortVal === undefined || a.sortVal === null || a.sortVal === '';
        const emptyB = b.sortVal === undefined || b.sortVal === null || b.sortVal === '';
        if (emptyA && emptyB) return a.origRow - b.origRow;
        if (emptyA) return 1;
        if (emptyB) return -1;
        const cmp = compareCellScalars(a.sortVal, b.sortVal);
        return direction === 'asc' ? cmp : -cmp;
      });

      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextCells = { ...s.cells };
          for (const r of places) {
            for (let c = 0; c < MAX_GRID_COLS; c++) {
              delete nextCells[cellKey(r, c)];
            }
          }
          rowSnapshots.forEach((snap, offset) => {
            const targetR = places[offset];
            const deltaR = targetR - snap.origRow;
            for (const [cStr, cell] of Object.entries(snap.cols)) {
              // Formula se mută odată cu rândul ei (ca în Excel): referințele relative se decalează.
              nextCells[cellKey(targetR, Number(cStr))] =
                deltaR !== 0 && !cell.isText && cell.raw.startsWith('=')
                  ? { ...cell, raw: shiftFormulaReferences(cell.raw, deltaR, 0) }
                  : cell;
            }
          });
          return { ...s, cells: nextCells };
        }),
      }));
      setIsDirty(true);
    },
    [
      maxUsedRow,
      normRange,
      evaluatedMap,
      selectedCell.col,
      activeSheet.cells,
      activeSheetIdx,
      pushHistory,
      workbook,
      rowHidden,
    ],
  );

  const applyPendingEdit = useCallback((): SheetWorkbook => {
    const pending = inlineEditRef.current ?? formulaEditRef.current ?? (editingCell ? { row: editingCell.row, col: editingCell.col, value: editDraft } : null);
    inlineEditRef.current = null;
    formulaEditRef.current = null;
    setEditingCell(null);
    if (!pending) return workbook;
    const k = cellKey(pending.row, pending.col);
    const current = activeSheet.cells[k];
    const normalized = normalizeRoNumberInput(pending.value);
    if (pending.value === cellEditText(current) || (current?.raw ?? '') === normalized) {
      return workbook;
    }
    const dv = findValidationForCell(activeSheet.validations, pending.row, pending.col);
    if (dv) {
      const options = resolveValidationOptions(dv, workbook, activeSheetIdx, shownEvaluator, MAX_CHECKED_CELLS);
      if (!isValidationValueAllowed(normalized, dv, options)) {
        setStructureNotice(
          'Valoarea nu este în listă. Alege una dintre opțiunile din lista derulantă.',
        );
        setFormulaInput(cellEditText(current));
        return workbook;
      }
    }
    pushHistory(workbook, activeSheetIdx);
    const nextWorkbook: SheetWorkbook = {
      ...workbook,
      sheets: workbook.sheets.map((s, idx) => {
        if (idx !== activeSheetIdx) return s;
        const next =
          normalized === '' && !current?.style
            ? undefined
            : { raw: normalized, style: styleForRaw(current?.style, normalized) };
        return { ...s, cells: patchCells(s.cells, [[k, next]]) };
      }),
    };
    setWorkbook(nextWorkbook);
    setIsDirty(true);
    return nextWorkbook;
  }, [editingCell, workbook, activeSheet.cells, activeSheet.validations, editDraft, pushHistory, activeSheetIdx, shownEvaluator]);

  const keepNoticeOnceRef = useRef(false);

  useEffect(() => {
    if (keepNoticeOnceRef.current) {
      keepNoticeOnceRef.current = false;
      return;
    }
    setStructureNotice(null);
  }, [
    selectedCell.row,
    selectedCell.col,
    selectionRange.startRow,
    selectionRange.startCol,
    selectionRange.endRow,
    selectionRange.endCol,
    activeSheetIdx,
  ]);

  const runStructureOp = useCallback(
    (op: StructureOp) => {
      if (activeFilter !== null) return;
      if (op.kind === 'insert') {
        if (op.axis === 'row' && op.index >= gridRowCount) return;
        if (op.axis === 'col' && op.index >= MAX_GRID_COLS) return;
      }
      if (op.kind === 'delete') {
        if (op.axis === 'row' && op.count >= gridRowCount) return;
        if (op.axis === 'col' && op.count >= MAX_GRID_COLS) return;
      }

      const baseWorkbook = applyPendingEdit();
      const baseSheet =
        baseWorkbook.sheets[activeSheetIdx] ??
        baseWorkbook.sheets[0] ??
        createDefaultWorkbook().sheets[0];

      // Refuz doar când datele încap acum în grilă și inserarea le-ar scoate din ea. Un fișier care
      // depășește deja grila le are oricum în model: nimic nu se pierde.
      if (op.kind === 'insert') {
        const gridLimit = op.axis === 'row' ? MAX_GRID_ROWS : MAX_GRID_COLS;
        let lastUsed = -1;
        for (const [k, cell] of Object.entries(baseSheet.cells)) {
          if ((cell.raw ?? '') === '') continue;
          lastUsed = Math.max(lastUsed, Number(k.split(',')[op.axis === 'row' ? 0 : 1]));
        }
        if (lastUsed >= gridLimit - op.count && lastUsed < gridLimit) {
          setStructureNotice(
            op.axis === 'row'
              ? 'Nu mai e loc: foaia are cel mult 2000 de rânduri.'
              : 'Nu mai e loc: foaia are cel mult 52 de coloane.',
          );
          return;
        }
      }

      if (pivotBlocksOp(baseSheet, op)) {
        setStructureNotice('Nu se pot insera sau șterge rânduri ori coloane prin mijlocul unui tabel pivot.');
        return;
      }

      // Cu filtrul fișierului activ se șterg doar rândurile vizibile, de jos în sus.
      let ops = [op];
      if (op.kind === 'delete' && op.axis === 'row' && skipRow) {
        const last = op.index + op.count - 1;
        const gone = clipSpans(baseSheet.hiddenRows, op.index, last);
        ops = [];
        let end = last;
        for (const [a, b] of [...gone.reverse(), [op.index - 1, op.index - 1]]) {
          if (end > b) ops.push({ ...op, index: b + 1, count: end - b });
          end = a - 1;
        }
        if (ops.length > MAX_FILTERED_DELETES) {
          setStructureNotice('Sunt prea multe rânduri risipite între cele filtrate. Selectează mai puține.');
          return;
        }
      }

      setStructureNotice(null);
      pushHistory(baseWorkbook, activeSheetIdx);
      const nextWorkbook: SheetWorkbook = {
        ...baseWorkbook,
        sheets: ops.reduce(
          (sheets, one) => applyStructureChangeToWorkbook(sheets, activeSheetIdx, one),
          baseWorkbook.sheets,
        ),
      };
      setWorkbook(nextWorkbook);
      setIsDirty(true);
      clipboardMatrixRef.current = null;
      clipboardOriginRef.current = null;

      if (op.kind === 'insert') {
        if (op.axis === 'row') {
          setSelectedCell({ row: op.index, col: normRange.minCol });
          setSelectionRange({
            startRow: op.index,
            startCol: normRange.minCol,
            endRow: op.index + op.count - 1,
            endCol: normRange.maxCol,
          });
        } else {
          setSelectedCell({ row: normRange.minRow, col: op.index });
          setSelectionRange({
            startRow: normRange.minRow,
            startCol: op.index,
            endRow: normRange.maxRow,
            endCol: op.index + op.count - 1,
          });
        }
      } else {
        if (op.axis === 'row') {
          const targetRow = Math.min(op.index, gridRowCount - 1);
          setSelectedCell({ row: targetRow, col: normRange.minCol });
          setSelectionRange({
            startRow: targetRow,
            startCol: normRange.minCol,
            endRow: targetRow,
            endCol: normRange.minCol,
          });
        } else {
          const targetCol = Math.min(op.index, MAX_GRID_COLS - 1);
          setSelectedCell({ row: normRange.minRow, col: targetCol });
          setSelectionRange({
            startRow: normRange.minRow,
            startCol: targetCol,
            endRow: normRange.minRow,
            endCol: targetCol,
          });
        }
      }
    },
    [activeFilter, applyPendingEdit, activeSheetIdx, pushHistory, normRange, gridRowCount, skipRow],
  );

  /** Ascunde selecția sau afișează ce e ascuns în ea; `span` = exact intervalul acesta. */
  const setLinesHidden = useCallback(
    (axis: 'row' | 'col', hide: boolean, span?: [number, number]) => {
      const base = applyPendingEdit();
      const sheet = base.sheets[activeSheetIdx];
      if (!sheet) return;
      const size = axis === 'row' ? gridRowCount : MAX_GRID_COLS;
      const [from, to] = axis === 'row' ? [normRange.minRow, normRange.maxRow] : [normRange.minCol, normRange.maxCol];
      let next: SheetTabData | null;
      if (hide) {
        next = hideLines(sheet, axis, from, to, size);
        if (!next) {
          setStructureNotice(
            axis === 'row' ? 'Cel puțin un rând trebuie să rămână vizibil.' : 'Cel puțin o coloană trebuie să rămână vizibilă.',
          );
          return;
        }
      } else {
        const shown = span ?? linesToShow(sheet, axis, from, to, size);
        if (!shown) return;
        next = showLines(sheet, axis, shown[0], shown[1]);
      }
      const field = axis === 'row' ? 'hiddenRows' : 'hiddenCols';
      if (JSON.stringify(next[field]) === JSON.stringify(sheet[field])) return;
      pushHistory(base, activeSheetIdx);
      const changed = next;
      setWorkbook({ ...base, sheets: base.sheets.map((s, i) => (i === activeSheetIdx ? changed : s)) });
      setIsDirty(true);
      setStructureNotice(null);
    },
    [applyPendingEdit, activeSheetIdx, gridRowCount, normRange, pushHistory],
  );

  const pivot = usePivot({
    workbook,
    evaluatorFor,
    activeSheetIdx,
    selectedCell,
    normRange,
    currentWorkbook: applyPendingEdit,
    commit: (base, next, select) => {
      pushHistory(base, activeSheetIdx);
      setWorkbook(next);
      setIsDirty(true);
      setStructureNotice(null);
      if (!select) return;
      keepNoticeOnceRef.current = false;
      setActiveSheetIdx(select.sheet);
      setSelectedCell({ row: select.row, col: select.col });
      setSelectionRange({ startRow: select.row, startCol: select.col, endRow: select.row, endCol: select.col });
      setActiveFilter(null);
      if (select.sheet !== activeSheetIdx) {
        if (gridScrollRef.current) {
          gridScrollRef.current.scrollTop = 0;
          gridScrollRef.current.scrollLeft = 0;
        }
        setScrollTop(0);
      }
    },
    notify: setStructureNotice,
  });

  const selRowCount = normRange.maxRow - normRange.minRow + 1;
  const selColCount = normRange.maxCol - normRange.minCol + 1;
  const filterDisabledReason = activeFilter
    ? 'Șterge filtrul înainte să inserezi sau să ștergi rânduri.'
    : undefined;
  const structureActions: Array<{
    id: string;
    label: string;
    op: StructureOp;
    disabled: boolean;
    title?: string;
  }> = [
    {
      id: 'insert-row-above',
      label:
        selRowCount === 1
          ? 'Inserează rând deasupra'
          : `Inserează ${selRowCount} rânduri deasupra`,
      op: { axis: 'row', kind: 'insert', index: normRange.minRow, count: selRowCount },
      disabled: Boolean(filterDisabledReason),
      title: filterDisabledReason,
    },
    {
      id: 'insert-row-below',
      label:
        selRowCount === 1
          ? 'Inserează rând dedesubt'
          : `Inserează ${selRowCount} rânduri dedesubt`,
      op: { axis: 'row', kind: 'insert', index: normRange.maxRow + 1, count: selRowCount },
      disabled: Boolean(filterDisabledReason) || normRange.maxRow + 1 >= gridRowCount,
      title:
        filterDisabledReason ??
        (normRange.maxRow + 1 >= gridRowCount
          ? 'Nu se poate insera după ultimul rând al foii.'
          : undefined),
    },
    {
      id: 'insert-col-left',
      label:
        selColCount === 1
          ? 'Inserează coloană la stânga'
          : `Inserează ${selColCount} coloane la stânga`,
      op: { axis: 'col', kind: 'insert', index: normRange.minCol, count: selColCount },
      disabled: Boolean(filterDisabledReason),
      title: filterDisabledReason,
    },
    {
      id: 'insert-col-right',
      label:
        selColCount === 1
          ? 'Inserează coloană la dreapta'
          : `Inserează ${selColCount} coloane la dreapta`,
      op: { axis: 'col', kind: 'insert', index: normRange.maxCol + 1, count: selColCount },
      disabled: Boolean(filterDisabledReason) || normRange.maxCol + 1 >= MAX_GRID_COLS,
      title:
        filterDisabledReason ??
        (normRange.maxCol + 1 >= MAX_GRID_COLS
          ? 'Nu se poate insera după ultima coloană a foii.'
          : undefined),
    },
    {
      id: 'delete-rows',
      label:
        selRowCount === 1
          ? 'Șterge rândul'
          : `Șterge rândurile ${normRange.minRow + 1}–${normRange.maxRow + 1}`,
      op: { axis: 'row', kind: 'delete', index: normRange.minRow, count: selRowCount },
      disabled: Boolean(filterDisabledReason) || selRowCount >= gridRowCount,
      title:
        filterDisabledReason ??
        (selRowCount >= gridRowCount
          ? 'Nu poți șterge toate rândurile din foaie.'
          : undefined),
    },
    {
      id: 'delete-cols',
      label:
        selColCount === 1
          ? 'Șterge coloana'
          : `Șterge coloanele ${colIndexToName(normRange.minCol)}–${colIndexToName(normRange.maxCol)}`,
      op: { axis: 'col', kind: 'delete', index: normRange.minCol, count: selColCount },
      disabled: Boolean(filterDisabledReason) || selColCount >= MAX_GRID_COLS,
      title:
        filterDisabledReason ??
        (selColCount >= MAX_GRID_COLS
          ? 'Nu poți șterge toate coloanele din foaie.'
          : undefined),
    },
  ];

  const manyRows = normRange.maxRow > normRange.minRow;
  const manyCols = normRange.maxCol > normRange.minCol;
  const visibilityActions = [
    {
      id: 'hide-rows',
      axis: 'row' as const,
      hide: true,
      label: manyRows ? 'Ascunde rândurile' : 'Ascunde rândul',
      keys: 'Ctrl+9',
      disabled: false,
    },
    {
      id: 'show-rows',
      axis: 'row' as const,
      hide: false,
      label: 'Afișează rândurile ascunse',
      keys: 'Ctrl+Shift+9',
      disabled: !linesToShow(activeSheet, 'row', normRange.minRow, normRange.maxRow, gridRowCount),
    },
    {
      id: 'hide-cols',
      axis: 'col' as const,
      hide: true,
      label: manyCols ? 'Ascunde coloanele' : 'Ascunde coloana',
      keys: 'Ctrl+0',
      disabled: false,
    },
    {
      id: 'show-cols',
      axis: 'col' as const,
      hide: false,
      label: 'Afișează coloanele ascunse',
      keys: 'Ctrl+Shift+0',
      disabled: !linesToShow(activeSheet, 'col', normRange.minCol, normRange.maxCol, MAX_GRID_COLS),
    },
  ];
  const visibilityButtons = (prefix: string, axis: 'row' | 'col' | undefined, close: () => void) =>
    visibilityActions
      .filter((act) => !axis || act.axis === axis)
      .map((act) => (
        <button
          key={act.id}
          type="button"
          data-testid={`${prefix}-${act.id}`}
          disabled={act.disabled}
          onClick={() => {
            close();
            setLinesHidden(act.axis, act.hide);
          }}
          className="w-full px-3 py-1.5 flex items-center justify-between gap-4 text-left hover:bg-surface-2 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
        >
          <span>{act.label}</span>
          <span className="text-[11px] text-ink-3 whitespace-nowrap">{act.keys}</span>
        </button>
      ));

  const savingSourceRef = useRef<SheetWorkbook | null>(null);
  const pivotPlanRef = useRef<PivotSavePlan | null>(null);
  const buildWorkbookForSave = useCallback((): SheetWorkbook => {
    const pending = applyPendingEdit();
    // Tabelele pivot rămase în urma sursei se recalculează înainte de scriere.
    const plan = planPivotSave(pending, evaluatorFor(pending));
    pivotPlanRef.current = plan;
    const rawWorkbook = plan.workbook;
    if (rawWorkbook !== pending) setWorkbook(rawWorkbook);
    savingSourceRef.current = rawWorkbook;
    return buildTransportWorkbook(
      rawWorkbook,
      originalIdRef.current ? atOpenRef.current : null,
      evaluatorFor(rawWorkbook),
    );
  }, [applyPendingEdit, evaluatorFor]);

  const performSave = useCallback(
    async (saveAsRequested: boolean, rebuild: boolean): Promise<boolean> => {
      if (originalIdRef.current && !atOpenRef.current) await atOpenLoadRef.current;
      const workbookToSave = buildWorkbookForSave();
      const savedSource = savingSourceRef.current;
      let saveAs = saveAsRequested;
      // Cu original nu se pierde nimic pe tăcute: procesul principal întreabă doar când trebuie refăcut.
      if (
        !saveAs &&
        !originalIdRef.current &&
        filePath &&
        /\.xls[xm]$/i.test(filePath) &&
        savedPathRef.current !== filePath
      ) {
        const choice = await window.patrufoi.confirmOverwriteImported(
          fileName,
          filePath,
          false,
          unreadableLosses(workbookToSave.sheets),
        );
        if (choice === 'cancel') return false;
        if (choice === 'copy') saveAs = true;
      }
      const payload = {
        filePath,
        workbook: workbookToSave,
        activeSheetIdx,
        originalId: originalIdRef.current,
        targetHash: targetHashRef.current,
        pivots: pivotPlanRef.current?.job,
      };
      const res = saveAs
        ? await window.patrufoi.sheetsSaveAs({ ...payload, rebuild })
        : await window.patrufoi.sheetsSave(payload);
      if (res.canceled) return false;
      if (res.error || !res.filePath) {
        onNotifyError?.(`Nu s-a salvat. ${res.error ?? 'Eroare necunoscută.'}`);
        return false;
      }
      let editedMeanwhile = false;
      const savedIsCsv = res.filePath.toLowerCase().endsWith('.csv');
      const currentIsXlsx = Boolean(filePath && filePath.toLowerCase().endsWith('.xlsx'));
      if (!(saveAs && savedIsCsv && currentIsXlsx)) {
        savedPathRef.current = res.filePath;
        // După o rescriere acceptată nu mai vine id: se renunță la original.
        originalIdRef.current = res.originalId;
        targetHashRef.current = res.targetHash;
        setHasOriginal(Boolean(res.originalId));
        setImportWarnings([]);
        setFilePath(res.filePath);
        setFileName(res.fileName ?? res.filePath.split(/[\\/]/).pop() ?? fileName);
        // Ce s-a modificat cât a durat scrierea nu e în fișier: tabelul rămâne nesalvat.
        editedMeanwhile = workbookRef.current !== savedSource;
        if (!editedMeanwhile) setIsDirty(false);
        await syncDocIdForPath(res.filePath, true);
        if (!editedMeanwhile) void window.patrufoi.clearAutosave(docIdRef.current);
        // Copia de recuperare trebuie să știe hash-ul nou al fișierului.
        else scheduleAutosave();
      }
      onFileChanged?.();
      const broken = brokenFormulasMessage(
        res.brokenFormulas,
        res.brokenFormulaCount,
        savedSource?.sheets[activeSheetIdx]?.name ?? '',
      );
      const saved = broken ?? `Salvat: ${res.fileName ?? 'Tabel.xlsx'}`;
      const pivotNotes = savedIsCsv
        ? []
        : [...(pivotPlanRef.current?.notes ?? []), ...(res.pivotError ? [res.pivotError] : [])];
      onNotifySaved?.([saved, ...pivotNotes].join(' '), res.filePath);
      return !editedMeanwhile;
    },
    [
      buildWorkbookForSave,
      filePath,
      fileName,
      activeSheetIdx,
      onFileChanged,
      onNotifySaved,
      onNotifyError,
      syncDocIdForPath,
      docIdRef,
      scheduleAutosave,
    ],
  );

  /** O singură salvare o dată: a doua ar compara fișierul cu un hash pe care prima tocmai îl schimbă. */
  const savingRef = useRef<Promise<boolean> | null>(null);
  const latestSaveRef = useRef<(saveAs: boolean, rebuild: boolean) => Promise<boolean>>(
    async () => false,
  );
  const handleSave = useCallback(
    async (saveAs = false, rebuild = false): Promise<boolean> => {
      if (savingRef.current) {
        await savingRef.current.catch(() => false);
        await new Promise((resolve) => window.setTimeout(resolve, 0));
        return latestSaveRef.current(saveAs, rebuild);
      }
      const run = performSave(saveAs, rebuild);
      savingRef.current = run;
      try {
        return await run;
      } finally {
        savingRef.current = null;
      }
    },
    [performSave],
  );
  latestSaveRef.current = handleSave;
  handleSaveRef.current = () => handleSave(false);

  const handleExportCsv = useCallback(async (): Promise<boolean> => {
    const workbookToSave = buildWorkbookForSave();
    const res = await window.patrufoi.sheetsSaveAs({
      filePath,
      workbook: workbookToSave,
      activeSheetIdx,
      csvOnly: true,
    });
    if (res.canceled) return false;
    if (res.error || !res.filePath) {
      onNotifyError?.(`Nu s-a exportat CSV-ul. ${res.error ?? 'Eroare necunoscută.'}`);
      return false;
    }
    onFileChanged?.();
    onNotifySaved?.(`Exportat CSV: ${res.fileName ?? 'Tabel.csv'}`, res.filePath);
    return true;
  }, [buildWorkbookForSave, filePath, activeSheetIdx, onFileChanged, onNotifySaved, onNotifyError]);

  const handleOpen = useCallback(async () => {
    if (!(await confirmBeforeDiscard())) return;
    const res = await window.patrufoi.openFileDialog('sheets');
    if (res.canceled || res.error || !res.workbook) {
      if (res.error) onNotifyError?.(res.error);
      return;
    }
    await syncDocIdForPath(res.filePath);
    setWorkbook(res.workbook);
    setFilePath(res.filePath);
    setFileName(res.fileName ?? res.workbook.title ?? 'Tabel.xlsx');
    setActiveSheetIdx(0);
    setSelectedCell({ row: 0, col: 0 });
    setSelectionRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    if (gridScrollRef.current) {
      gridScrollRef.current.scrollTop = 0;
      gridScrollRef.current.scrollLeft = 0;
    }
    setScrollTop(0);
    setActiveFilter(null);
    setEditingCell(null);
    setSelectedChartId(null);
    setImportWarnings(res.warnings ?? []);
    savedPathRef.current = undefined;
    originalIdRef.current = res.originalId;
    targetHashRef.current = res.targetHash;
    atOpenRef.current = res.originalId ? res.workbook : null;
    atOpenLoadRef.current = null;
    setHasOriginal(Boolean(res.originalId));
    historyRef.current = { past: [], future: [] };
    setHistoryCounts({ past: 0, future: 0 });
    setIsDirty(false);
    void loadFilePivots(res.originalId);
    onFileChanged?.();
  }, [loadFilePivots, confirmBeforeDiscard, syncDocIdForPath, onFileChanged, onNotifyError]);

  const handleReturnHome = async () => {
    if (!(await confirmBeforeDiscard())) return;
    onBackHome();
  };

  /** Lățimea coloanei când e afișată; `getColWidth` = cât ocupă acum. */
  const fullColWidth = useCallback(
    (col: number) => activeSheet.colWidths?.[col] ?? DEFAULT_COL_WIDTH,
    [activeSheet.colWidths],
  );
  const getColWidth = useCallback((col: number) => (colHidden(col) ? 0 : fullColWidth(col)), [colHidden, fullColWidth]);

  const colOffsets = useMemo(() => {
    const offsets: number[] = [0];
    for (let c = 0; c < MAX_GRID_COLS; c++) {
      offsets.push(offsets[c] + getColWidth(c));
    }
    return offsets;
  }, [getColWidth]);

  const autoRowHeights = useMemo(
    () =>
      autoRowHeightsFor(
        activeSheet.cells,
        activeSheet.merges,
        fullColWidth,
        (key, cell) => {
          const value = evaluatedMap[key] !== undefined ? evaluatedMap[key] : (cell.value ?? null);
          return typeof value === 'string' ? formatCellValue(value, cell.style) : null;
        },
        fontFamily,
        cellIndex.tall,
      ),
    [autoRowHeightsFor, cellIndex, activeSheet.cells, activeSheet.merges, fullColWidth, evaluatedMap, fontFamily],
  );
  const getRowHeight = useCallback(
    (row: number) => activeSheet.rowHeights?.[row] ?? autoRowHeights.get(row) ?? ROW_HEIGHT,
    [activeSheet.rowHeights, autoRowHeights],
  );
  const rowLayout = useMemo(
    () => buildRowLayout(gridRowCount, visibleRowIndices, getRowHeight),
    [gridRowCount, visibleRowIndices, getRowHeight],
  );

  const {
    decorate,
    drawings,
    urls: mediaUrls,
    openGrid,
    loadedId: extrasId,
  } = useSheetExtras(
    hasOriginal ? originalIdRef.current : undefined,
    workbook,
    activeSheet,
    activeSheetIdx,
    evaluatedMap,
    shownEvaluator,
  );
  const [scrollLeft, setScrollLeft] = useState(0);
  const gridGeometry: GridGeometry = {
    left: (col) => ROW_NUM_WIDTH + colOffsets[Math.min(col, MAX_GRID_COLS)],
    top: (row) => HEADER_HEIGHT + rowTop(rowLayout, row),
  };
  /** Grila de la deschidere, față de care se măsoară redimensionarea imaginilor; `full` = fără nimic ascuns. */
  const openGeometry = useMemo((): { geo: GridGeometry; full: GridGeometry } => {
    // Rândurile cu text pe mai multe linii sunt mai înalte de la deschidere, nu de la o redimensionare.
    const heights = new Map(autoRowHeights);
    for (const [r, h] of Object.entries(openGrid?.rowHeights ?? {})) heights.set(Number(r), h);
    const build = (hidden: boolean): GridGeometry => {
      const lefts = [ROW_NUM_WIDTH];
      for (let c = 0; c < MAX_GRID_COLS; c++) {
        const width = openGrid?.colWidths[c];
        const px = width === undefined ? DEFAULT_COL_WIDTH : excelColWidthToPx(width);
        lefts.push(lefts[c] + (hidden && inSpans(openGrid?.hiddenCols, c) ? 0 : px));
      }
      const tops = [HEADER_HEIGHT];
      const top = (row: number) => {
        for (let r = tops.length - 1; r < row; r++) {
          tops.push(tops[r] + (hidden && inSpans(openGrid?.hiddenRows, r) ? 0 : (heights.get(r) ?? ROW_HEIGHT)));
        }
        return tops[row];
      };
      return { left: (col) => lefts[Math.min(col, MAX_GRID_COLS)], top };
    };
    return { geo: build(true), full: build(false) };
    // Se ia o singură dată pe foaie și fișier: apoi imaginile urmează redimensionările față de ea.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openGrid, extrasId, activeSheet.id]);

  const scrollCellIntoView = useCallback(
    (row: number, col: number) => {
      const el = gridScrollRef.current;
      if (!el) return;
      const cellTop = rowTop(rowLayout, row);
      const cellBottom = cellTop + getRowHeight(row);
      const visibleTop = el.scrollTop;
      const visibleBottom = visibleTop + el.clientHeight - HEADER_HEIGHT;
      let nextScrollTop = el.scrollTop;
      if (cellTop < visibleTop) {
        nextScrollTop = cellTop;
      } else if (cellBottom > visibleBottom) {
        // Un rând mai înalt decât fereastra se arată de sus.
        nextScrollTop = Math.max(0, Math.min(cellTop, cellBottom - (el.clientHeight - HEADER_HEIGHT)));
      }
      if (nextScrollTop !== el.scrollTop) {
        el.scrollTop = nextScrollTop;
        setScrollTop(nextScrollTop);
      }
      const cellLeft = colOffsets[col] ?? col * DEFAULT_COL_WIDTH;
      const cellRight = cellLeft + getColWidth(col);
      const visibleLeft = el.scrollLeft;
      const visibleRight = visibleLeft + el.clientWidth - ROW_NUM_WIDTH;
      if (cellLeft < visibleLeft) {
        el.scrollLeft = cellLeft;
      } else if (cellRight > visibleRight) {
        el.scrollLeft = Math.max(0, cellRight - (el.clientWidth - ROW_NUM_WIDTH));
      }
      setScrollStep(Math.floor(el.scrollLeft / SCROLL_STEP_PX));
    },
    [colOffsets, getColWidth, rowLayout, getRowHeight],
  );

  const jumpSelectionTo = useCallback(
    (targetRow: number, targetCol: number, extend = false, dir: 1 | -1 = -1) => {
      // O țintă ascunsă dă înapoi, spre `dir`, până la ce se vede.
      const nextRow = nearestVisible(rowHidden, Math.max(0, Math.min(gridRowCount - 1, targetRow)), dir, gridRowCount);
      const nextCol = nearestVisible(colHidden, Math.max(0, Math.min(MAX_GRID_COLS - 1, targetCol)), dir, MAX_GRID_COLS);
      scrollCellIntoView(nextRow, nextCol);
      if (extend) {
        setSelectionRange((prev) => ({ ...prev, endRow: nextRow, endCol: nextCol }));
        return;
      }
      setSelectedCell({ row: nextRow, col: nextCol });
      setSelectionRange({
        startRow: nextRow,
        startCol: nextCol,
        endRow: nextRow,
        endCol: nextCol,
      });
    },
    [gridRowCount, scrollCellIntoView, rowHidden, colHidden],
  );

  const moveSelection = useCallback(
    (dRow: number, dCol: number, extend = false) => {
      if (extend) {
        setSelectionRange((prev) => {
          const nextRow = stepVisible(rowHidden, prev.endRow, dRow, gridRowCount);
          const nextCol = stepVisible(colHidden, prev.endCol, dCol, MAX_GRID_COLS);
          scrollCellIntoView(nextRow, nextCol);
          return { ...prev, endRow: nextRow, endCol: nextCol };
        });
        return;
      }
      setSelectedCell((prev) => {
        const nextRow = stepVisible(rowHidden, prev.row, dRow, gridRowCount);
        const nextCol = stepVisible(colHidden, prev.col, dCol, MAX_GRID_COLS);
        scrollCellIntoView(nextRow, nextCol);
        setSelectionRange({
          startRow: nextRow,
          startCol: nextCol,
          endRow: nextRow,
          endCol: nextCol,
        });
        return { row: nextRow, col: nextCol };
      });
    },
    [gridRowCount, scrollCellIntoView, rowHidden, colHidden],
  );

  const selectAll = useCallback(() => {
    setContextMenu(null);
    setSelectedChartId(null);
    tabRunStartColRef.current = null;
    setSelectionRange({ startRow: 0, startCol: 0, endRow: gridRowCount - 1, endCol: MAX_GRID_COLS - 1 });
  }, [gridRowCount]);

  /** O fereastră în jos sau în sus, dintr-odată: derularea lină a browserului ar trece peste Ctrl+Home. */
  const scrollPage = useCallback((dir: 1 | -1) => {
    const el = gridScrollRef.current;
    if (!el) return;
    el.scrollTop += dir * Math.max(ROW_HEIGHT, el.clientHeight - HEADER_HEIGHT - ROW_HEIGHT);
    setScrollTop(el.scrollTop);
  }, []);

  const startEditingAt = useCallback(
    (row: number, col: number, initialChar?: string) => {
      const cell = activeSheet.cells[cellKey(row, col)];
      setSelectedCell({ row, col });
      setSelectionRange({ startRow: row, startCol: col, endRow: row, endCol: col });
      if (pivotsIn(activeSheet, { minRow: row, maxRow: row, minCol: col, maxCol: col }).hit.length) {
        setStructureNotice(PIVOT_LOCKED);
        return;
      }
      // Celula ascunsă nu are unde să arate editorul: se scrie în bara de formule, ca în Excel.
      if ((rowHidden(row) || colHidden(col)) && !mergeInfoMap.has(cellKey(row, col))) {
        const nextVal = initialChar !== undefined ? initialChar : cellEditText(cell);
        if (initialChar !== undefined) setFormulaInput(initialChar);
        // După focus: onFocus pune în ref textul vechi al barei și ar pierde primul caracter.
        formulaInputRef.current?.focus();
        formulaEditRef.current = { row, col, value: nextVal };
        return;
      }
      const nextDraft = initialChar ?? cellEditText(cell);
      inlineEditRef.current = { row, col, value: nextDraft };
      setEditingCell({ row, col });
      setEditDraft(nextDraft);
    },
    [activeSheet.cells, rowHidden, colHidden, mergeInfoMap],
  );

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();

      if (mod && key === 's') {
        e.preventDefault();
        void handleSave(e.shiftKey);
        return;
      }
      if (mod && key === 'o') {
        e.preventDefault();
        void handleOpen();
        return;
      }

      const target = e.target as HTMLElement | null;
      // Tastele din panoul tabelului pivot nu ajung la grilă.
      if (target?.closest?.('[data-pivot-ui]')) return;
      const inInput =
        target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT');
      if (inInput) return;

      if (!mod && !e.altKey && (key === 'pagedown' || key === 'pageup')) {
        e.preventDefault();
        scrollPage(key === 'pagedown' ? 1 : -1);
        return;
      }
      if (mod && !e.shiftKey && key === 'z') {
        e.preventDefault();
        handleUndo();
        return;
      }
      if (mod && (key === 'y' || (e.shiftKey && key === 'z'))) {
        e.preventDefault();
        handleRedo();
        return;
      }
      if (mod && !e.altKey && (e.code === 'Digit9' || e.code === 'Digit0')) {
        e.preventDefault();
        setLinesHidden(e.code === 'Digit9' ? 'row' : 'col', !e.shiftKey);
        return;
      }
      if (mod && !e.shiftKey && key === 'a') {
        e.preventDefault();
        selectAll();
        return;
      }
      if (mod && key === 'b') {
        e.preventDefault();
        updateCellStyle({ bold: !activeStyle?.bold });
        return;
      }
      if (mod && key === 'i') {
        e.preventDefault();
        updateCellStyle({ italic: !activeStyle?.italic });
        return;
      }
      if (mod && key === 'u') {
        e.preventDefault();
        updateCellStyle({ underline: !activeStyle?.underline });
        return;
      }
      if (mod && key === 'c') {
        e.preventDefault();
        void handleCopySelection();
        return;
      }
      if (mod && key === 'x') {
        e.preventDefault();
        void handleCutSelection();
        return;
      }
      if (mod && key === 'v') {
        e.preventDefault();
        void handlePasteSelection();
        return;
      }
      if (mod && key === 'd') {
        e.preventDefault();
        if (normRange.maxRow > normRange.minRow) {
          applyFillDrag({
            srcMinRow: normRange.minRow,
            srcMaxRow: normRange.minRow,
            srcMinCol: normRange.minCol,
            srcMaxCol: normRange.maxCol,
            targetRow: normRange.maxRow,
            targetCol: normRange.maxCol,
          });
        } else if (normRange.minRow > 0) {
          applyFillDrag({
            srcMinRow: normRange.minRow - 1,
            srcMaxRow: normRange.minRow - 1,
            srcMinCol: normRange.minCol,
            srcMaxCol: normRange.maxCol,
            targetRow: normRange.minRow,
            targetCol: normRange.maxCol,
          });
        }
        return;
      }
      if (mod && key === 'r') {
        e.preventDefault();
        if (normRange.maxCol > normRange.minCol) {
          applyFillDrag({
            srcMinRow: normRange.minRow,
            srcMaxRow: normRange.maxRow,
            srcMinCol: normRange.minCol,
            srcMaxCol: normRange.minCol,
            targetRow: normRange.maxRow,
            targetCol: normRange.maxCol,
          });
        } else if (normRange.minCol > 0) {
          applyFillDrag({
            srcMinRow: normRange.minRow,
            srcMaxRow: normRange.maxRow,
            srcMinCol: normRange.minCol - 1,
            srcMaxCol: normRange.minCol - 1,
            targetRow: normRange.maxRow,
            targetCol: normRange.minCol,
          });
        }
        return;
      }

      if (selectedChartId && (e.key === 'Delete' || e.key === 'Backspace')) {
        e.preventDefault();
        handleDeleteChart(selectedChartId);
        return;
      }
      if (selectedChartId && e.key === 'Escape') {
        e.preventDefault();
        setSelectedChartId(null);
        return;
      }

      if (mod && e.key === 'Home') {
        e.preventDefault();
        tabRunStartColRef.current = null;
        jumpSelectionTo(0, 0, e.shiftKey, 1);
        return;
      }
      if (mod && e.key === 'End') {
        e.preventDefault();
        tabRunStartColRef.current = null;
        const last = findLastUsedCell(activeSheet.cells);
        jumpSelectionTo(last.row, last.col, e.shiftKey);
        return;
      }

      if (dropdownMenu) {
        if (e.key === 'Escape') {
          e.preventDefault();
          setDropdownMenu(null);
          return;
        }
        if (e.key === 'ArrowDown') {
          e.preventDefault();
          setDropdownMenu((m) =>
            m && m.options.length > 0 ? { ...m, highlight: (m.highlight + 1) % m.options.length } : m,
          );
          return;
        }
        if (e.key === 'ArrowUp') {
          e.preventDefault();
          setDropdownMenu((m) =>
            m && m.options.length > 0
              ? { ...m, highlight: (m.highlight - 1 + m.options.length) % m.options.length }
              : m,
          );
          return;
        }
        if (e.key === 'Enter') {
          e.preventDefault();
          const chosen = dropdownMenu.options[dropdownMenu.highlight];
          if (chosen !== undefined) {
            commitCellRaw(dropdownMenu.row, dropdownMenu.col, chosen);
          }
          setDropdownMenu(null);
          return;
        }
      }

      if (e.altKey && e.key === 'ArrowDown' && activeCellValidation) {
        e.preventDefault();
        const el = document.querySelector(
          `[data-testid="pf-sheet-cell-${selectedCell.row}-${selectedCell.col}"]`,
        );
        if (el) openCellDropdown(selectedCell.row, selectedCell.col, el.getBoundingClientRect());
        return;
      }

      if (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
        e.preventDefault();
        tabRunStartColRef.current = null;
        const dRow = e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0;
        const dCol = e.key === 'ArrowLeft' ? -1 : e.key === 'ArrowRight' ? 1 : 0;
        if (mod) {
          const anchor = e.shiftKey
            ? { row: selectionRange.endRow, col: selectionRange.endCol }
            : selectedCell;
          const target = findDataEdge(
            activeSheet.cells,
            anchor.row,
            anchor.col,
            dRow,
            dCol,
            gridRowCount,
            MAX_GRID_COLS,
            dRow !== 0 ? rowHidden : colHidden,
          );
          jumpSelectionTo(target.row, target.col, e.shiftKey, dRow + dCol > 0 ? -1 : 1);
        } else {
          moveSelection(dRow, dCol, e.shiftKey);
        }
      } else if (e.key === 'Tab') {
        e.preventDefault();
        if (tabRunStartColRef.current === null) {
          tabRunStartColRef.current = selectedCell.col;
        }
        moveSelection(0, e.shiftKey ? -1 : 1, false);
      } else if (e.key === 'Enter' || e.key === 'F2') {
        e.preventDefault();
        startEditingAt(selectedCell.row, selectedCell.col);
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        clearSelectedRange();
      } else if (!mod && !e.altKey && e.key.length === 1) {
        e.preventDefault();
        startEditingAt(selectedCell.row, selectedCell.col, e.key);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    handleSave,
    handleOpen,
    handleUndo,
    handleRedo,
    updateCellStyle,
    activeStyle?.bold,
    activeStyle?.italic,
    activeStyle?.underline,
    handleCopySelection,
    handleCutSelection,
    handlePasteSelection,
    applyFillDrag,
    normRange,
    clearSelectedRange,
    selectedChartId,
    handleDeleteChart,
    selectedCell,
    selectionRange.endRow,
    selectionRange.endCol,
    activeSheet.cells,
    gridRowCount,
    jumpSelectionTo,
    moveSelection,
    scrollPage,
    startEditingAt,
    setLinesHidden,
    selectAll,
    rowHidden,
    colHidden,
    dropdownMenu,
    activeCellValidation,
    openCellDropdown,
    commitCellRaw,
  ]);

  const startResizeCol = (col: number, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const origW = getColWidth(col);
    const snapWb = workbookRef.current;
    let lastW = origW;
    const onMove = (ev: MouseEvent) => {
      const nextW = Math.round(Math.max(48, Math.min(420, origW + (ev.clientX - startX))));
      lastW = nextW;
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) =>
          idx !== activeSheetIdx
            ? s
            : { ...s, colWidths: { ...(s.colWidths ?? {}), [col]: nextW } },
        ),
      }));
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      if (lastW !== origW) {
        pushHistory(snapWb, activeSheetIdx);
        setIsDirty(true);
      }
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  /**
   * Rândurile atinse de redimensionare: tot blocul, dacă sunt selectate mai multe rânduri întregi. Cele
   * ascunse din el se afișează, ca în Excel, dacă nu le-a ascuns un filtru.
   */
  const rowsToResize = (row: number): number[] => {
    const inBlock =
      normRange.minCol === 0 &&
      normRange.maxCol === MAX_GRID_COLS - 1 &&
      normRange.maxRow > normRange.minRow &&
      row >= normRange.minRow &&
      row <= normRange.maxRow;
    if (!inBlock) return [row];
    const rows: number[] = [];
    for (let r = normRange.minRow; r <= normRange.maxRow; r++) if (!skipRow?.(r)) rows.push(r);
    return rows;
  };

  const setRowHeights = (heights: Record<number, number> | undefined, shown?: number[]) => {
    setWorkbook((prev) => ({
      ...prev,
      sheets: prev.sheets.map((s, idx) =>
        idx !== activeSheetIdx ? s : showAmong({ ...s, rowHeights: heights }, 'row', shown),
      ),
    }));
  };

  const startResizeRow = (row: number, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.button !== 0) return;
    setContextMenu(null);
    const startY = e.clientY;
    const origH = getRowHeight(row);
    const rows = rowsToResize(row);
    const snapWb = applyPendingEdit();
    const snapHeights = snapWb.sheets[activeSheetIdx]?.rowHeights;
    let lastH = origH;
    const onMove = (ev: MouseEvent) => {
      const delta = ev.clientY - startY;
      const nextH =
        delta === 0
          ? origH
          : Math.round(Math.max(MIN_ROW_HEIGHT, Math.min(MAX_ROW_HEIGHT, origH + delta)));
      if (nextH === lastH) return;
      lastH = nextH;
      // Revenit la înălțimea de pornire: rândul rămâne cum era (și automat, dacă era).
      if (nextH === origH) {
        setWorkbook(snapWb);
        return;
      }
      const next = { ...(snapHeights ?? {}) };
      for (const r of rows) next[r] = nextH;
      setRowHeights(next, rows);
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      if (lastH !== origH) {
        pushHistory(snapWb, activeSheetIdx);
        setIsDirty(true);
      }
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const autoFitRows = (row: number) => {
    const rows = rowsToResize(row).filter((r) => activeSheet.rowHeights?.[r] !== undefined || rowHidden(r));
    if (rows.length === 0) return;
    pushHistory(workbook, activeSheetIdx);
    const next = { ...(activeSheet.rowHeights ?? {}) };
    for (const r of rows) delete next[r];
    setRowHeights(next, rows);
    setIsDirty(true);
  };

  const autoFitColumns = useCallback(
    (cols: number[]) => {
      if (cols.length === 0) return;
      // Textul cu rânduri noi se potrivește după cel mai lung rând.
      const measureTextPx = (text: string, style: SheetCellStyle | undefined): number =>
        Math.max(...text.split('\n').map((line) => measureText(line, cellFont(style, fontFamily))));

      const nextWidths: Record<number, number> = { ...(activeSheet.colWidths ?? {}) };
      let anyChanged = false;

      for (const col of cols) {
        let maxTextW = measureTextPx(colIndexToName(col), { bold: true });
        for (const [k, cell] of Object.entries(activeSheet.cells)) {
          const parts = k.split(',');
          const c = Number(parts[1]);
          if (c !== col) continue;
          const evalVal =
            evaluatedMap[k] !== undefined
              ? evaluatedMap[k]
              : cell.value !== undefined
                ? cell.value
                : null;
          const display = formatCellValue(evalVal, cell.style);
          if (!display) continue;
          const w = measureTextPx(display, cell.style);
          if (w > maxTextW) maxTextW = w;
        }
        const computed = Math.round(Math.max(48, Math.min(420, maxTextW + 16)));
        if ((nextWidths[col] ?? DEFAULT_COL_WIDTH) !== computed || colHidden(col)) {
          nextWidths[col] = computed;
          anyChanged = true;
        }
      }

      if (!anyChanged) return;
      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) =>
          idx !== activeSheetIdx ? s : showAmong({ ...s, colWidths: nextWidths }, 'col', cols),
        ),
      }));
      setIsDirty(true);
    },
    [
      activeSheet.cells,
      activeSheet.colWidths,
      activeSheetIdx,
      evaluatedMap,
      pushHistory,
      workbook,
      measureText,
      fontFamily,
      colHidden,
    ],
  );

  const applyManualColWidth = useCallback(
    (px: number) => {
      const clamped = Math.round(Math.max(48, Math.min(420, px)));
      const cols: number[] = [];
      for (let c = normRange.minCol; c <= normRange.maxCol; c++) cols.push(c);
      if (cols.length === 0) return;
      pushHistory(workbook, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) => {
          if (idx !== activeSheetIdx) return s;
          const nextWidths = { ...(s.colWidths ?? {}) };
          for (const c of cols) nextWidths[c] = clamped;
          return showAmong({ ...s, colWidths: nextWidths }, 'col', cols);
        }),
      }));
      setIsDirty(true);
    },
    [activeSheetIdx, normRange.maxCol, normRange.minCol, pushHistory, workbook],
  );

  const [renamingSheetIdx, setRenamingSheetIdx] = useState<number | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const renameInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (renamingSheetIdx !== null) {
      renameInputRef.current?.focus();
      renameInputRef.current?.select();
    }
  }, [renamingSheetIdx]);

  const startRenameSheet = (idx: number) => {
    const sheet = workbook.sheets[idx];
    if (!sheet) return;
    setRenamingSheetIdx(idx);
    setRenameDraft(sheet.name);
  };

  const commitRenameSheet = () => {
    if (renamingSheetIdx === null) return;
    const idx = renamingSheetIdx;
    setRenamingSheetIdx(null);
    const oldName = workbook.sheets[idx]?.name;
    if (!oldName) return;
    const trimmed = renameDraft.trim();
    if (trimmed === oldName) return;
    const err = validateSheetName(
      renameDraft,
      workbook.sheets.map((s) => s.name),
      oldName,
    );
    if (err) {
      setStructureNotice(err);
      return;
    }
    const baseWorkbook = applyPendingEdit();
    setStructureNotice(null);
    pushHistory(baseWorkbook, activeSheetIdx);
    const nextSheets = baseWorkbook.sheets.map((s, i) => {
      let anyChanged = false;
      const nextCells: Record<string, SheetCellData> = {};
      for (const [k, cell] of Object.entries(s.cells)) {
        if (!cell.isText && cell.raw.startsWith('=')) {
          const nextRaw = renameSheetInFormulas(cell.raw, oldName, trimmed);
          if (nextRaw !== cell.raw) anyChanged = true;
          nextCells[k] = nextRaw !== cell.raw ? { ...cell, raw: nextRaw } : cell;
        } else {
          nextCells[k] = cell;
        }
      }
      const nextCharts = renameSheetInCharts(s.charts, oldName, trimmed);
      const chartsChanged = nextCharts !== s.charts;
      const nextValidations = renameSheetsInValidations(
        s.validations,
        new Map([[oldName.toLowerCase(), trimmed]]),
      );
      const validationsChanged = nextValidations !== s.validations;
      const pivots = renamePivotSources(s.pivots, oldName, trimmed);
      if (pivots !== s.pivots) s = { ...s, pivots };
      if (i === idx) {
        return {
          ...s,
          name: trimmed,
          cells: anyChanged ? nextCells : s.cells,
          ...(chartsChanged ? { charts: nextCharts } : {}),
          ...(validationsChanged ? { validations: nextValidations } : {}),
        };
      }
      return anyChanged || chartsChanged || validationsChanged
        ? {
            ...s,
            cells: anyChanged ? nextCells : s.cells,
            ...(chartsChanged ? { charts: nextCharts } : {}),
            ...(validationsChanged ? { validations: nextValidations } : {}),
          }
        : s;
    });
    setWorkbook({ ...baseWorkbook, sheets: nextSheets });
    setIsDirty(true);
  };

  const handleAddSheet = () => {
    pushHistory(workbook, activeSheetIdx);
    const newSheet: SheetTabData = {
      id: `sheet-${Date.now()}`,
      name: nextDefaultSheetName(workbook.sheets.map((s) => s.name)),
      cells: {},
      colWidths: {},
    };
    setWorkbook((prev) => ({ ...prev, sheets: [...prev.sheets, newSheet] }));
    setActiveSheetIdx(workbook.sheets.length);
    setSelectedCell({ row: 0, col: 0 });
    setSelectionRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    if (gridScrollRef.current) {
      gridScrollRef.current.scrollTop = 0;
      gridScrollRef.current.scrollLeft = 0;
    }
    setScrollTop(0);
    setActiveFilter(null);
    setEditingCell(null);
    setIsDirty(true);
  };

  const handleDeleteSheet = (idx: number) => {
    if (workbook.sheets.length <= 1) return;
    const baseWorkbook = applyPendingEdit();
    const deletedName = baseWorkbook.sheets[idx]?.name;
    if (!deletedName) return;
    pushHistory(baseWorkbook, activeSheetIdx);
    let anyBroken = false;
    const nextSheets = baseWorkbook.sheets
      .filter((_, i) => i !== idx)
      .map((original) => {
        let s = original;
        let sheetChanged = false;
        const nextCells: Record<string, SheetCellData> = {};
        for (const [k, cell] of Object.entries(s.cells)) {
          if (!cell.isText && cell.raw.startsWith('=')) {
            const nextRaw = breakSheetReferences(cell.raw, deletedName);
            if (nextRaw !== cell.raw) {
              anyBroken = true;
              sheetChanged = true;
              nextCells[k] = { ...cell, raw: nextRaw };
              continue;
            }
          }
          nextCells[k] = cell;
        }
        const nextCharts = breakSheetReferencesInCharts(s.charts, deletedName);
        const chartsChanged = nextCharts !== s.charts;
        const pivots = breakPivotSources(s.pivots, deletedName);
        if (pivots !== s.pivots) s = { ...s, pivots };
        return sheetChanged || chartsChanged
          ? {
              ...s,
              cells: sheetChanged ? nextCells : s.cells,
              ...(chartsChanged ? { charts: nextCharts } : {}),
            }
          : s;
      });
    const nextIdx = Math.max(0, activeSheetIdx >= idx ? activeSheetIdx - 1 : activeSheetIdx);
    if (anyBroken && nextIdx !== activeSheetIdx) {
      keepNoticeOnceRef.current = true;
    }
    setWorkbook({ ...baseWorkbook, sheets: nextSheets });
    setStructureNotice(
      anyBroken
        ? `Formulele care foloseau foaia „${deletedName}” arată acum #REF!.`
        : null,
    );
    setDeleteSheetNotice(`Foaia „${deletedName}” a fost ștearsă.`);
    setActiveSheetIdx(nextIdx);
    setActiveFilter(null);
    setEditingCell(null);
    setIsDirty(true);
  };

  const totalVisibleRows = rowLayout.count;
  const startVisIdx = Math.max(0, visibleIndexAt(rowLayout, scrollTop) - OVERSCAN_ROWS);
  const endVisIdx = Math.min(
    totalVisibleRows - 1,
    visibleIndexAt(rowLayout, scrollTop + viewportH) + OVERSCAN_ROWS,
  );

  // Rândurile ieșite din fereastră își dau elementele celor care intră: la o pagină se schimbă doar textul.
  const rowSlots = Math.ceil((endVisIdx - startVisIdx + 1) / 16) * 16 || 16;

  // Coloanele din fereastră, cu o margine de fiecare parte.
  const gridLeft = scrollStep * SCROLL_STEP_PX - COL_MARGIN_PX;
  const gridRight = (scrollStep + 1) * SCROLL_STEP_PX + viewportW + COL_MARGIN_PX;
  let firstVisCol = 0;
  while (firstVisCol < MAX_GRID_COLS - 1 && colOffsets[firstVisCol + 1] < gridLeft) firstVisCol++;
  let lastVisCol = firstVisCol;
  while (lastVisCol < MAX_GRID_COLS - 1 && colOffsets[lastVisCol + 1] < gridRight) lastVisCol++;
  /** Coloanele de desenat pe un rând: cele din fereastră plus ce ajunge în ea din afară. */
  const columnsOfRow = (r: number): { from: number; to: number } => {
    let from = firstVisCol;
    let to = lastVisCol;
    const isText = (c: number) => {
      const value = evaluatedMap[cellKey(r, c)] ?? activeSheet.cells[cellKey(r, c)]?.value;
      return typeof value === 'string' && value !== '';
    };
    // Un text lung curge peste vecinele goale: se caută prima celulă cu conținut de fiecare parte.
    let c = from;
    while (c > 0 && !activeSheet.cells[cellKey(r, c)]?.raw) c--;
    if (c < from && isText(c)) from = c;
    c = to;
    while (c < MAX_GRID_COLS - 1 && !activeSheet.cells[cellKey(r, c)]?.raw) c++;
    const align = c > to ? activeSheet.cells[cellKey(r, c)]?.style?.align : undefined;
    if ((align === 'right' || align === 'center') && isText(c)) to = c;
    if (editingCell?.row === r) {
      from = Math.min(from, editingCell.col);
      to = Math.max(to, editingCell.col);
    }
    from = Math.min(from, mergeInfoMap.get(cellKey(r, from))?.masterCol ?? from);
    to = Math.max(to, mergeInfoMap.get(cellKey(r, to))?.endCol ?? to);
    return { from, to };
  };

  // Clic pe antet: selectează toată coloana / tot rândul (Shift extinde de la
  // celula activă). Clic dreapta în afara selecției face același lucru, apoi
  // deschide meniul doar cu acțiunile pentru coloane / rânduri.
  const handleHeaderMouseDown = (
    axis: 'row' | 'col',
    idx: number,
    ev: React.MouseEvent,
  ) => {
    setContextMenu(null);
    setSelectedChartId(null);
    tabRunStartColRef.current = null;
    commitActiveEdit();
    const fullCols = normRange.minCol === 0 && normRange.maxCol === MAX_GRID_COLS - 1;
    const fullRows = normRange.minRow === 0 && normRange.maxRow >= gridRowCount - 1;
    if (ev.button === 2) {
      const alreadySelected =
        axis === 'col'
          ? fullRows && idx >= normRange.minCol && idx <= normRange.maxCol
          : fullCols && idx >= normRange.minRow && idx <= normRange.maxRow;
      if (alreadySelected) return;
    }
    if (axis === 'col') {
      const fromCol = ev.shiftKey && ev.button !== 2 ? selectedCell.col : idx;
      if (!(ev.shiftKey && ev.button !== 2)) {
        const topRow = rowAtIndex(rowLayout, visibleIndexAt(rowLayout, scrollTop)) ?? 0;
        setSelectedCell({ row: topRow, col: idx });
      }
      setSelectionRange({
        startRow: 0,
        startCol: fromCol,
        endRow: gridRowCount - 1,
        endCol: idx,
      });
    } else {
      const fromRow = ev.shiftKey && ev.button !== 2 ? selectedCell.row : idx;
      if (!(ev.shiftKey && ev.button !== 2)) {
        const leftCol = Math.max(
          0,
          colOffsets.findIndex((off, c) => c < MAX_GRID_COLS && off + getColWidth(c) > (gridScrollRef.current?.scrollLeft ?? 0)),
        );
        setSelectedCell({ row: idx, col: leftCol });
      }
      setSelectionRange({
        startRow: fromRow,
        startCol: 0,
        endRow: idx,
        endCol: MAX_GRID_COLS - 1,
      });
    }
  };

  const openHeaderContextMenu = (axis: 'row' | 'col', ev: React.MouseEvent) => {
    ev.preventDefault();
    setContextMenu({ x: ev.clientX, y: ev.clientY, scope: axis });
  };

  const visibleCols = visibleLines(hiddenCols, MAX_GRID_COLS) ?? ALL_COLS;
  /**
   * Linia dublă din antet, în locul unde lipsesc rânduri sau coloane: între `prev` (vizibil) și `at`; fără
   * `prev`, după `at`, la capătul foii. Dublu-clic le afișează.
   */
  const hiddenMark = (axis: 'row' | 'col', at: number, prev?: number) => {
    const tail = prev === undefined;
    const from = tail ? at + 1 : prev + 1;
    const to = tail ? Number.MAX_SAFE_INTEGER : at - 1;
    const gone = clipSpans(axis === 'row' ? activeSheet.hiddenRows : activeSheet.hiddenCols, from, to);
    if (to < from || gone.length === 0) return null;
    const [first, last] = [gone[0][0], gone[gone.length - 1][1]];
    const name = (i: number) => (axis === 'row' ? String(i + 1) : colIndexToName(i));
    const what =
      first === last
        ? `${axis === 'row' ? 'Rândul' : 'Coloana'} ${name(first)}`
        : `${axis === 'row' ? 'Rândurile' : 'Coloanele'} ${name(first)}–${name(last)}`;
    const byFilter = axis === 'row' && gone.every(([a, b]) => spansCount(clipSpans(activeSheet.filterRows, a, b)) === b - a + 1);
    const side = axis === 'row' ? (tail ? 'bottom-0' : 'top-0') : tail ? 'right-0' : 'left-0';
    return (
      <span
        data-testid={`pf-hidden-${axis}s-${at}${tail ? '-tail' : ''}`}
        title={`${what}: ${first !== last ? 'ascunse' : axis === 'row' ? 'ascuns' : 'ascunsă'}${byFilter ? ' de filtru' : ''}. Dublu-clic pentru afișare.`}
        onMouseDown={(ev) => {
          ev.preventDefault();
          ev.stopPropagation();
        }}
        onDoubleClick={(ev) => {
          ev.preventDefault();
          ev.stopPropagation();
          setLinesHidden(axis, false, [first, last]);
        }}
        className={`absolute z-[11] cursor-pointer ${side} ${
          axis === 'row'
            ? `left-0 right-0 h-[5px] ${tail ? 'border-b-[3px]' : 'border-t-[3px]'}`
            : `top-0 bottom-0 w-[6px] ${tail ? 'border-r-[3px]' : 'border-l-[3px]'}`
        } border-double border-ink-2 hover:border-accent`}
      />
    );
  };

  const totalGridWidth = ROW_NUM_WIDTH + colOffsets[MAX_GRID_COLS];
  const totalGridHeight = HEADER_HEIGHT + rowLayout.offsets[totalVisibleRows];

  const startDragChart = (chart: SheetChart, ev: React.MouseEvent) => {
    if (ev.button !== 0) return;
    ev.stopPropagation();
    ev.preventDefault();
    setSelectedChartId(chart.id);
    const startX = ev.clientX;
    const startY = ev.clientY;
    const origLeft = ROW_NUM_WIDTH + colOffsets[Math.min(chart.anchor.col, MAX_GRID_COLS)];
    const origTop = HEADER_HEIGHT + rowTop(rowLayout, chart.anchor.row);
    let lastDx = 0;
    let lastDy = 0;

    const onMove = (mv: MouseEvent) => {
      lastDx = mv.clientX - startX;
      lastDy = mv.clientY - startY;
      setChartDragPreview({ id: chart.id, dx: lastDx, dy: lastDy });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      setChartDragPreview(null);
      if (Math.abs(lastDx) < 2 && Math.abs(lastDy) < 2) return;
      const nextLeft = Math.max(ROW_NUM_WIDTH, origLeft + lastDx);
      const nextTop = Math.max(HEADER_HEIGHT, origTop + lastDy);
      let nextCol = 0;
      for (let c = 0; c < MAX_GRID_COLS; c++) {
        const colCenter = ROW_NUM_WIDTH + colOffsets[c] + getColWidth(c) / 2;
        if (nextLeft < colCenter) {
          nextCol = c;
          break;
        }
        nextCol = c;
      }
      const nextRow = Math.min(MAX_GRID_ROWS - 1, nearestRowAt(rowLayout, nextTop - HEADER_HEIGHT));
      if (nextRow === chart.anchor.row && nextCol === chart.anchor.col) return;
      pushHistory(workbookRef.current, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) =>
          idx !== activeSheetIdx
            ? s
            : {
                ...s,
                charts: (s.charts ?? []).map((ch) =>
                  ch.id === chart.id ? { ...ch, anchor: { row: nextRow, col: nextCol } } : ch,
                ),
              },
        ),
      }));
      setIsDirty(true);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startResizeChart = (chart: SheetChart, ev: React.MouseEvent) => {
    if (ev.button !== 0) return;
    ev.stopPropagation();
    ev.preventDefault();
    setSelectedChartId(chart.id);
    const startX = ev.clientX;
    const startY = ev.clientY;
    const origW = chart.widthPx;
    const origH = chart.heightPx;
    let lastW = origW;
    let lastH = origH;

    const onMove = (mv: MouseEvent) => {
      lastW = Math.round(Math.max(240, Math.min(1200, origW + (mv.clientX - startX))));
      lastH = Math.round(Math.max(160, Math.min(800, origH + (mv.clientY - startY))));
      setChartResizePreview({ id: chart.id, widthPx: lastW, heightPx: lastH });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      setChartResizePreview(null);
      if (lastW === origW && lastH === origH) return;
      pushHistory(workbookRef.current, activeSheetIdx);
      setWorkbook((prev) => ({
        ...prev,
        sheets: prev.sheets.map((s, idx) =>
          idx !== activeSheetIdx
            ? s
            : {
                ...s,
                charts: (s.charts ?? []).map((ch) =>
                  ch.id === chart.id ? { ...ch, widthPx: lastW, heightPx: lastH } : ch,
                ),
              },
        ),
      }));
      setIsDirty(true);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  /** Colțul cu mânerul de umplere: ultima celulă vizibilă din selecție. */
  const fillCorner = {
    row: rowHidden(normRange.maxRow) ? nearestVisible(rowHidden, normRange.maxRow, -1, gridRowCount) : normRange.maxRow,
    col: colHidden(normRange.maxCol) ? nearestVisible(colHidden, normRange.maxCol, -1, MAX_GRID_COLS) : normRange.maxCol,
  };

  const btnCls = (active = false) =>
    `px-2 py-1.5 rounded text-xs inline-flex items-center gap-1.5 cursor-pointer transition ${
      active
        ? 'bg-accent/12 text-accent font-medium'
        : 'text-ink-2 hover:text-ink hover:bg-surface-2'
    }`;

  const nonEmptyCount = cellIndex.filled;

  return (
    <div
      data-module="sheets"
      data-testid="pf-sheets-workspace"
      className="h-full flex flex-col bg-app text-ink"
    >
      {/* Top toolbar (2 rows so controls never overlap) */}
      <InstantTooltipHost className="no-print flex flex-col border-b border-line bg-surface">
        <div className="flex items-center justify-between gap-2 px-3 py-1.5 border-b border-line">
          <div className="flex items-center gap-1.5 min-w-0">
            <button
              type="button"
              onClick={() => void handleReturnHome()}
              className={btnCls()}
              title="Înapoi la Home"
            >
              <ArrowLeft className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={onOpenTemplates}
              data-testid="pf-sheet-templates-btn"
              className={btnCls()}
              title="Nou din șablon"
              aria-label="Nou din șablon"
            >
              <LayoutTemplate className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => void handleOpen()}
              data-testid="pf-sheet-open-btn"
              className={btnCls()}
              title="Deschide tabel (.xlsx / .csv)"
            >
              <FolderOpen className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => void handleSave(false)}
              data-testid="pf-sheet-save-btn"
              className={btnCls()}
              title="Salvează (Ctrl+S)"
            >
              <Save className="w-4 h-4" />
            </button>
            <button
              type="button"
              data-testid="pf-sheet-undo-btn"
              disabled={historyCounts.past === 0}
              onClick={handleUndo}
              className={`${btnCls()} disabled:opacity-35`}
              title="Anulează (Ctrl+Z)"
            >
              <Undo2 className="w-4 h-4" />
            </button>
            <button
              type="button"
              data-testid="pf-sheet-redo-btn"
              disabled={historyCounts.future === 0}
              onClick={handleRedo}
              className={`${btnCls()} disabled:opacity-35`}
              title="Refă (Ctrl+Y)"
            >
              <Redo2 className="w-4 h-4" />
            </button>
            <img
              src={isDark ? iconSheetsDark : iconSheetsLight}
              alt={MODULE_NAMES.sheets.full}
              title={MODULE_NAMES.sheets.full}
              className="w-5 h-5 shrink-0"
            />
            <span className="text-sm font-medium truncate max-w-[220px]" title={filePath ?? fileName}>
              {fileName}
            </span>
            {isDirty && (
              <span className="text-[11px] font-medium text-amber-600 dark:text-amber-400 shrink-0">
                • Nesalvat
              </span>
            )}
          </div>

          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={() => void handleSave(true)}
              className={btnCls()}
              title="Salvează ca… (Ctrl+Shift+S)"
            >
              <span className="text-xs px-1">Salvează ca</span>
            </button>
            {hasOriginal && (
              <div ref={saveMenuRef} className="relative">
                <button
                  type="button"
                  data-testid="pf-sheet-saveas-menu-btn"
                  aria-label="Mai multe opțiuni de salvare"
                  aria-expanded={saveMenuOpen}
                  onClick={() => setSaveMenuOpen((open) => !open)}
                  className={btnCls()}
                  title="Mai multe opțiuni de salvare"
                >
                  <span className="text-xs px-0.5">▾</span>
                </button>
                {saveMenuOpen && (
                  <div
                    role="menu"
                    className="absolute right-0 top-full mt-1 z-40 w-max flex flex-col rounded-lg border shadow-lg py-1 bg-white border-slate-200 text-slate-900 dark:bg-slate-800 dark:border-slate-700 dark:text-slate-100"
                  >
                    <button
                      type="button"
                      role="menuitem"
                      data-testid="pf-sheet-saveas-keep"
                      onClick={() => {
                        setSaveMenuOpen(false);
                        void handleSave(true);
                      }}
                      className="px-3 py-1.5 text-xs text-left cursor-pointer hover:bg-slate-100 dark:hover:bg-slate-700"
                    >
                      Salvează ca… (păstrează tot din original)
                    </button>
                    <button
                      type="button"
                      role="menuitem"
                      data-testid="pf-sheet-saveas-rebuild"
                      onClick={() => {
                        setSaveMenuOpen(false);
                        void handleSave(true, true);
                      }}
                      className="px-3 py-1.5 text-xs text-left cursor-pointer hover:bg-slate-100 dark:hover:bg-slate-700"
                    >
                      Salvează ca fișier refăcut… (doar ce cunoaște PatruFoi)
                    </button>
                  </div>
                )}
              </div>
            )}
            <button
              type="button"
              data-testid="pf-sheet-export-csv-btn"
              onClick={() => setCsvConfirmOpen(true)}
              className={btnCls()}
              title="Exportă foaia activă ca fișier CSV (doar valori)"
            >
              <span className="text-xs px-1">Exportă CSV</span>
            </button>
            <button
              type="button"
              onClick={onToggleTheme}
              className={btnCls()}
              title="Schimbă tema"
            >
              {isDark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
            </button>
            {onOpenHelp && (
              <button
                type="button"
                onClick={onOpenHelp}
                className={btnCls()}
                title="Ajutor (F1)"
              >
                <CircleHelp className="w-4 h-4" />
              </button>
            )}
          </div>
        </div>

        {/* Formatting, Copy/Paste, Sort & Filter row */}
        <div className="flex items-center gap-1 flex-wrap px-3 py-1">
          <button
            type="button"
            data-testid="pf-sheet-copy-btn"
            onClick={() => void handleCopySelection()}
            className={btnCls()}
            title="Copiază selecția (Ctrl+C)"
          >
            <Copy className="w-4 h-4" />
          </button>
          <button
            type="button"
            data-testid="pf-sheet-paste-btn"
            onClick={() => void handlePasteSelection()}
            className={btnCls()}
            title="Lipește (Ctrl+V)"
          >
            <ClipboardPaste className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-1" />

          <button
            type="button"
            onClick={() => updateCellStyle({ bold: !activeStyle?.bold })}
            className={btnCls(Boolean(activeStyle?.bold))}
            title="Aldin (Ctrl+B)"
          >
            <Bold className="w-4 h-4" />
          </button>
          <button
            type="button"
            data-testid="pf-sheet-italic-btn"
            aria-pressed={Boolean(activeStyle?.italic)}
            onClick={() => updateCellStyle({ italic: !activeStyle?.italic })}
            className={btnCls(Boolean(activeStyle?.italic))}
            title="Cursiv (Ctrl+I)"
          >
            <Italic className="w-4 h-4" />
          </button>
          <button
            type="button"
            data-testid="pf-sheet-underline-btn"
            aria-pressed={Boolean(activeStyle?.underline)}
            onClick={() => updateCellStyle({ underline: !activeStyle?.underline })}
            className={btnCls(Boolean(activeStyle?.underline))}
            title="Subliniat (Ctrl+U)"
          >
            <Underline className="w-4 h-4" />
          </button>
          <label className={btnCls(Boolean(activeStyle?.color))} title="Culoare text">
            <span className="font-semibold">A</span>
            <input
              ref={textColorRef}
              type="color"
              defaultValue="#c00000"
              data-testid="pf-sheet-textcolor-input"
              aria-label="Culoare text"
              className="w-5 h-4 p-0 border-0 bg-transparent cursor-pointer"
            />
          </label>
          {/* Mereu prezent: dacă ar apărea doar pe celulele colorate, bara și foaia ar sări. */}
          <button
            type="button"
            data-testid="pf-sheet-textcolor-auto"
            aria-label="Culoare automată a textului"
            disabled={!activeStyle?.color}
            onClick={() => updateCellStyle({ color: undefined })}
            className={`${btnCls()} disabled:opacity-40`}
            title="Revino la culoarea obișnuită a textului"
          >
            <Eraser className="w-4 h-4" />
          </button>
          <select
            aria-label="Font"
            data-testid="pf-sheet-font-select"
            value={activeStyle?.fontName ?? 'Calibri'}
            onChange={(e) => updateCellStyle({ fontName: e.target.value })}
            className="w-24 text-xs px-1 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          >
            {(activeStyle?.fontName && !FONT_CHOICES.includes(activeStyle.fontName)
              ? [...FONT_CHOICES, activeStyle.fontName]
              : FONT_CHOICES
            ).map((name) => (
              <option key={name} value={name}>
                {name}
              </option>
            ))}
          </select>
          <select
            aria-label="Mărime font"
            data-testid="pf-sheet-fontsize-select"
            value={activeStyle?.fontSize ?? 11}
            onChange={(e) => updateCellStyle({ fontSize: Number(e.target.value) })}
            className="text-xs px-1 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          >
            {(activeStyle?.fontSize && !FONT_SIZES.includes(activeStyle.fontSize)
              ? [...FONT_SIZES, activeStyle.fontSize].sort((a, b) => a - b)
              : FONT_SIZES
            ).map((size) => (
              <option key={size} value={size}>
                {size}
              </option>
            ))}
          </select>

          {(['left', 'center', 'right'] as SheetCellAlign[]).map((align) => (
            <button
              key={align}
              type="button"
              onClick={() => updateCellStyle({ align })}
              className={btnCls(activeStyle?.align === align)}
              title={
                align === 'left'
                  ? 'Aliniere stânga'
                  : align === 'center'
                    ? 'Aliniere centru'
                    : 'Aliniere dreapta'
              }
            >
              {align === 'left' ? (
                <AlignLeft className="w-4 h-4" />
              ) : align === 'center' ? (
                <AlignCenter className="w-4 h-4" />
              ) : (
                <AlignRight className="w-4 h-4" />
              )}
            </button>
          ))}

          {VERTICAL_ALIGNS.map(({ valign, title, Icon }) => (
            <button
              key={valign}
              type="button"
              data-testid={`pf-sheet-valign-${valign}`}
              aria-pressed={activeStyle?.valign === valign}
              onClick={() => updateCellStyle({ valign })}
              className={btnCls(activeStyle?.valign === valign)}
              title={title}
            >
              <Icon className="w-4 h-4" />
            </button>
          ))}

          <button
            type="button"
            data-testid="pf-sheet-wrap-btn"
            aria-pressed={Boolean(activeStyle?.wrap)}
            onClick={() => updateCellStyle({ wrap: !activeStyle?.wrap })}
            className={btnCls(Boolean(activeStyle?.wrap))}
            title="Încadrează textul"
          >
            <WrapText className="w-4 h-4" />
          </button>

          <div className="relative" ref={bgMenuRef}>
            <button
              type="button"
              onClick={() => setBgMenuOpen((v) => !v)}
              className={btnCls(Boolean(activeStyle?.bg))}
              title="Culoare fundal celulă"
            >
              <PaintBucket className="w-4 h-4" />
            </button>
            {bgMenuOpen && (
              <div className="absolute left-0 top-full mt-1 z-30 p-2 rounded-lg border border-line bg-surface shadow-lg flex items-center gap-1.5">
                {BG_PALETTE.map((c) => (
                  <button
                    key={c.hex || 'none'}
                    type="button"
                    title={c.label}
                    onClick={() => {
                      updateCellStyle({ bg: c.hex || undefined });
                      setBgMenuOpen(false);
                    }}
                    style={{ backgroundColor: c.hex || 'transparent' }}
                    className="w-5 h-5 rounded border border-line-strong cursor-pointer text-[10px] flex items-center justify-center"
                  >
                    {!c.hex ? '∅' : ''}
                  </button>
                ))}
              </div>
            )}
          </div>

          <div className="relative" ref={bordersMenuRef}>
            <button
              type="button"
              data-testid="pf-sheet-borders-btn"
              onClick={() => setBordersMenuOpen((v) => !v)}
              className={btnCls(bordersMenuOpen || Boolean(activeStyle?.borders))}
              title="Chenare"
            >
              <Grid2x2 className="w-4 h-4" />
              <ChevronDown className="w-3.5 h-3.5" />
            </button>
            {bordersMenuOpen && (
              <div className="absolute left-0 top-full mt-1 z-30 min-w-[170px] py-1 rounded-lg border border-line bg-surface shadow-xl text-xs text-ink">
                {BORDER_CHOICES.map((choice) => (
                  <button
                    key={choice.id}
                    type="button"
                    data-testid={`pf-sheet-borders-${choice.id}`}
                    onClick={() => {
                      setBordersMenuOpen(false);
                      const area = styleArea();
                      replaceCells((cells) => applyBorders(cells, area, choice.id, skipRow));
                    }}
                    className="w-full px-3 py-1.5 text-left hover:bg-surface-2 cursor-pointer"
                  >
                    {choice.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            data-testid="pf-sheet-table-format-btn"
            onClick={() => setTableModalOpen(true)}
            className={btnCls(tableModalOpen)}
            title="Formatează ca tabel"
          >
            <Table className="w-4 h-4" />
            <span>Formatează ca tabel</span>
          </button>

          <button
            type="button"
            data-testid="pf-sheet-validation-btn"
            onClick={() => setValidationModalOpen(true)}
            className={btnCls(validationModalOpen || Boolean(activeCellValidation))}
            title="Listă derulantă în celulele selectate"
          >
            <ListChecks className="w-4 h-4" />
            <span>Listă</span>
          </button>

          <select
            aria-label="Format număr"
            value={activeStyle?.numFmt ?? 'general'}
            onChange={(e) =>
              updateCellStyle({ numFmt: e.target.value as SheetNumberFormat })
            }
            className="text-xs px-2 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          >
            {NUM_FMT_OPTIONS.map((opt) => (
              <option key={opt.value} value={opt.value}>
                {opt.label}
              </option>
            ))}
          </select>

          <div className="h-4 w-px bg-line mx-1" />

          <button
            type="button"
            data-testid="pf-sheet-sort-asc-btn"
            onClick={() => sortActiveColumn('asc')}
            className={btnCls()}
            title={`Sortează crescător coloana ${colIndexToName(selectedCell.col)} (0→9 / A→Z)`}
          >
            <ArrowUpNarrowWide className="w-4 h-4" />
            <span>Sortează A–Z</span>
          </button>
          <button
            type="button"
            data-testid="pf-sheet-sort-desc-btn"
            onClick={() => sortActiveColumn('desc')}
            className={btnCls()}
            title={`Sortează descrescător coloana ${colIndexToName(selectedCell.col)} (9→0 / Z→A)`}
          >
            <ArrowDownWideNarrow className="w-4 h-4" />
            <span>Z–A</span>
          </button>
          <button
            type="button"
            data-testid="pf-sheet-filter-btn"
            onClick={() => setFilterBarOpen((v) => !v)}
            className={btnCls(filterBarOpen || activeFilter !== null)}
            title={`Filtrează coloana ${colIndexToName(selectedCell.col)}`}
          >
            <Filter className="w-4 h-4" />
            <span>{activeFilter ? `Filtru (${colIndexToName(activeFilter.col)})` : 'Filtrează'}</span>
          </button>
          <div className="relative" ref={rcMenuRef}>
            <button
              type="button"
              data-testid="pf-sheet-rc-btn"
              onClick={() => setRcMenuOpen((v) => !v)}
              className={btnCls(rcMenuOpen)}
              title="Inserează sau șterge rânduri și coloane"
            >
              <span>Rânduri și coloane</span>
              <ChevronDown className="w-3.5 h-3.5" />
            </button>
            {rcMenuOpen && (
              <div className="absolute left-0 top-full mt-1 z-30 min-w-[230px] py-1 rounded-lg border border-line bg-surface shadow-xl text-xs text-ink">
                {structureActions.map((act) => (
                  <button
                    key={act.id}
                    type="button"
                    data-testid={`pf-sheet-rc-${act.id}`}
                    disabled={act.disabled}
                    title={act.title}
                    onClick={() => {
                      setRcMenuOpen(false);
                      runStructureOp(act.op);
                    }}
                    className="w-full px-3 py-1.5 text-left hover:bg-surface-2 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
                  >
                    {act.label}
                  </button>
                ))}
                <div className="my-1 border-t border-line" />
                {visibilityButtons('pf-sheet-rc', undefined, () => setRcMenuOpen(false))}
                <div className="my-1 border-t border-line" />
                <button
                  type="button"
                  data-testid="pf-sheet-rc-autofit-col"
                  onClick={() => {
                    setRcMenuOpen(false);
                    const cols: number[] = [];
                    for (let c = normRange.minCol; c <= normRange.maxCol; c++) cols.push(c);
                    autoFitColumns(cols);
                  }}
                  className="w-full px-3 py-1.5 text-left hover:bg-surface-2 cursor-pointer"
                >
                  Potrivește lățimea coloanelor
                </button>
                <button
                  type="button"
                  data-testid="pf-sheet-rc-col-width"
                  onClick={() => {
                    setRcMenuOpen(false);
                    setColWidthDraft(String(fullColWidth(selectedCell.col)));
                    setColWidthModalOpen(true);
                  }}
                  className="w-full px-3 py-1.5 text-left hover:bg-surface-2 cursor-pointer"
                >
                  Lățime coloană…
                </button>
              </div>
            )}
          </div>
          <button
            type="button"
            data-testid="pf-sheet-chart-btn"
            onClick={() => {
              setEditingChart(null);
              setChartModalOpen(true);
            }}
            className={btnCls(chartModalOpen)}
            title="Inserează grafic din selecție"
          >
            <BarChart3 className="w-4 h-4" />
            <span>Grafic</span>
          </button>
          <button
            type="button"
            data-testid="pf-sheet-pivot-btn"
            onClick={pivot.open}
            className={btnCls(Boolean(pivot.pivot))}
            title="Tabel pivot din selecție"
          >
            <Table2 className="w-4 h-4" />
            <span>Tabel pivot</span>
          </button>
          <button
            type="button"
            data-testid="pf-send-teacher-btn"
            onClick={() => {
              void (async () => {
                const res = await window.patrufoi.exportPdf({
                  suggestedName: fileName,
                  landscape: true,
                });
                if (res.error) onNotifyError?.(`Nu s-a creat PDF-ul. ${res.error}`);
                if (res.canceled || res.error || !res.filePath) return;
                await window.patrufoi.showItemInFolder(res.filePath);
                onNotifySaved?.(`Pregătit pentru profesor: ${res.fileName ?? 'Tabel.pdf'}`, res.filePath);
              })();
            }}
            className="px-2.5 py-1 rounded text-xs font-medium bg-accent/12 text-accent hover:bg-accent/20 inline-flex items-center gap-1 cursor-pointer"
            title="Exportă PDF și deschide folderul pentru predare"
          >
            <span>Trimite profesorului</span>
          </button>
        </div>
      </InstantTooltipHost>

      {/* Optional Filter Bar */}
      {filterBarOpen && (
        <div
          data-testid="pf-sheet-filter-bar"
          className="flex items-center gap-2 px-3 py-1.5 border-b border-line bg-surface-2 text-xs"
        >
          <span className="font-medium text-ink-2">
            Filtrează coloana {colIndexToName(selectedCell.col)}:
          </span>
          <select
            data-testid="pf-sheet-filter-mode"
            value={filterDraftMode}
            onChange={(e) => setFilterDraftMode(e.target.value as FilterMode)}
            className="px-2 py-1 rounded border bg-surface border-line-strong text-ink"
          >
            <option value="contains">Conține</option>
            <option value="gt">Mai mare decât (&gt;)</option>
            <option value="lt">Mai mic decât (&lt;)</option>
            <option value="eq">Egal cu (=)</option>
          </select>
          <input
            type="text"
            data-testid="pf-sheet-filter-input"
            value={filterDraftQuery}
            onChange={(e) => setFilterDraftQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                setActiveFilter(
                  filterDraftQuery.trim()
                    ? { col: selectedCell.col, mode: filterDraftMode, query: filterDraftQuery }
                    : null,
                );
              }
            }}
            placeholder="Valoare sau text…"
            className="w-48 px-2 py-1 rounded bg-surface border border-line-strong text-ink focus:outline-none focus:border-accent"
          />
          <button
            type="button"
            data-testid="pf-sheet-filter-apply-btn"
            onClick={() =>
              setActiveFilter(
                filterDraftQuery.trim()
                  ? { col: selectedCell.col, mode: filterDraftMode, query: filterDraftQuery }
                  : null,
              )
            }
            className="px-2.5 py-1 rounded bg-accent text-white font-medium cursor-pointer"
          >
            Aplică
          </button>
          {activeFilter && (
            <button
              type="button"
              data-testid="pf-sheet-filter-clear-btn"
              onClick={() => {
                setActiveFilter(null);
                setFilterDraftQuery('');
              }}
              className="px-2 py-1 rounded border border-line-strong bg-surface text-ink-2 hover:text-ink cursor-pointer"
            >
              Șterge filtrul
            </button>
          )}
          <button
            type="button"
            onClick={() => setFilterBarOpen(false)}
            className="ml-auto p-1 rounded text-ink-2 hover:text-ink cursor-pointer"
            title="Închide bara de filtrare"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Formula bar */}
      <div className="flex items-center gap-2 px-3 py-1 border-b border-line bg-surface-2 text-xs">
        <span
          data-testid="pf-cell-address"
          className="w-16 text-center font-mono font-semibold px-1.5 py-0.5 rounded bg-surface border border-line text-ink"
        >
          {selectionStats.totalSelected > 1
            ? `${formatCellAddress(normRange.minRow, normRange.minCol)}:${formatCellAddress(normRange.maxRow, normRange.maxCol)}`
            : formatCellAddress(selectedCell.row, selectedCell.col)}
        </span>
        <span className="font-serif italic font-semibold text-ink-2 select-none">fx</span>
        <textarea
          ref={formulaInputRef}
          rows={1}
          data-testid="pf-formula-input"
          value={formulaInput}
          onFocus={() => {
            formulaEditRef.current = {
              row: selectedCell.row,
              col: selectedCell.col,
              value: formulaInput,
            };
          }}
          onChange={(e) => {
            const val = e.target.value;
            setFormulaInput(val);
            formulaEditRef.current = {
              row: selectedCell.row,
              col: selectedCell.col,
              value: val,
            };
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && e.altKey) {
              e.preventDefault();
              const nextVal = insertNewline(e.currentTarget);
              setFormulaInput(nextVal);
              formulaEditRef.current = {
                row: selectedCell.row,
                col: selectedCell.col,
                value: nextVal,
              };
            } else if (e.key === 'Enter') {
              e.preventDefault();
              const pending = formulaEditRef.current;
              formulaEditRef.current = null;
              commitCellRaw(
                pending?.row ?? selectedCell.row,
                pending?.col ?? selectedCell.col,
                pending?.value ?? formulaInput,
              );
              const tabStart = tabRunStartColRef.current;
              tabRunStartColRef.current = null;
              if (tabStart !== null) {
                moveSelection(1, tabStart - selectedCell.col);
              } else {
                moveSelection(1, 0);
              }
              e.currentTarget.blur();
            } else if (e.key === 'Tab') {
              e.preventDefault();
              const pending = formulaEditRef.current;
              formulaEditRef.current = null;
              commitCellRaw(
                pending?.row ?? selectedCell.row,
                pending?.col ?? selectedCell.col,
                pending?.value ?? formulaInput,
              );
              if (tabRunStartColRef.current === null) {
                tabRunStartColRef.current = selectedCell.col;
              }
              moveSelection(0, e.shiftKey ? -1 : 1);
              e.currentTarget.blur();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              tabRunStartColRef.current = null;
              formulaEditRef.current = null;
              setFormulaInput(cellEditText(activeCellData));
              e.currentTarget.blur();
            }
          }}
          onBlur={() => {
            commitFormulaBarEdit();
          }}
          placeholder="Scrie o valoare sau o formulă (ex: =SUM(A1:A5))"
          className="block flex-1 resize-none overflow-hidden whitespace-pre leading-4 px-2 py-1 rounded bg-surface border border-line text-ink font-mono text-xs focus:outline-none focus:border-accent"
        />
      </div>
      {(() => {
        const activeErrorHint = describeFormulaError(
          evaluatedMap[activeKey],
          activeCellData?.raw,
          formatCellAddress(selectedCell.row, selectedCell.col),
        );
        if (!activeErrorHint) return null;
        return (
          <div
            data-testid="pf-formula-error-hint"
            className="px-3 py-1 border-b border-red-200 dark:border-red-900 bg-red-50/80 dark:bg-red-950/40 text-[11px] text-red-700 dark:text-red-300"
          >
            {activeErrorHint}
          </div>
        );
      })()}

      {/* What a save would drop from the opened file */}
      {importWarnings.length > 0 && (
        <div className="flex items-center justify-between gap-2 px-3 py-1.5 border-b border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/50 text-xs text-amber-900 dark:text-amber-200">
          <span data-testid="pf-sheet-import-warnings">{importWarnings.join(' ')}</span>
          <button
            type="button"
            onClick={() => setImportWarnings([])}
            className="p-0.5 rounded hover:bg-amber-200/60 dark:hover:bg-amber-800/50 cursor-pointer"
            title="Închide avertismentul"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Virtualized Grid */}
      <div className="flex-1 min-h-0 flex">
      <div
        ref={gridScrollRef}
        onScroll={(e) => {
          setScrollTop(e.currentTarget.scrollTop);
          setScrollStep(Math.floor(e.currentTarget.scrollLeft / SCROLL_STEP_PX));
          if (drawings.length > 0) setScrollLeft(e.currentTarget.scrollLeft);
        }}
        className="flex-1 min-w-0 min-h-0 overflow-auto relative bg-app select-none"
      >
        <div
          style={{ width: `${totalGridWidth}px`, height: `${totalGridHeight}px` }}
          className="relative"
        >
          {/* Sticky Column Headers */}
          <div
            style={{ height: `${HEADER_HEIGHT}px`, width: `${totalGridWidth}px` }}
            className="sticky top-0 z-20 flex bg-surface-2 border-b border-line-strong"
          >
            <div
              data-testid="pf-sheet-select-all"
              title="Selectează toată foaia"
              onMouseDown={(ev) => {
                if (ev.button !== 0) return;
                commitActiveEdit();
                selectAll();
              }}
              style={{ width: `${ROW_NUM_WIDTH}px` }}
              className="sticky left-0 z-30 shrink-0 bg-surface-2 border-r border-line-strong cursor-pointer flex items-end justify-end p-1"
            >
              <span aria-hidden="true" className="border-l-[8px] border-l-transparent border-b-[8px] border-b-line-strong" />
            </div>
            {visibleCols.map((c, at) => {
              const w = getColWidth(c);
              const isColSelected = c >= normRange.minCol && c <= normRange.maxCol;
              return (
                <div
                  key={c}
                  data-testid={`pf-sheet-col-header-${c}`}
                  style={{ width: `${w}px` }}
                  onMouseDown={(ev) => handleHeaderMouseDown('col', c, ev)}
                  onContextMenu={(ev) => openHeaderContextMenu('col', ev)}
                  className={`relative shrink-0 h-full flex items-center justify-center text-xs font-medium border-r border-line cursor-pointer ${
                    isColSelected ? 'bg-accent/15 text-accent font-semibold' : 'text-ink-2'
                  }`}
                >
                  {colIndexToName(c)}
                  {hiddenMark('col', c, visibleCols[at - 1] ?? -1)}
                  {at === visibleCols.length - 1 && hiddenMark('col', c)}
                  <span
                    data-testid={`pf-col-resize-${c}`}
                    onMouseDown={(ev) => {
                      ev.stopPropagation();
                      startResizeCol(c, ev);
                    }}
                    onContextMenu={(ev) => ev.stopPropagation()}
                    onDoubleClick={(ev) => {
                      ev.preventDefault();
                      ev.stopPropagation();
                      const inMultiCol =
                        normRange.minCol < normRange.maxCol &&
                        c >= normRange.minCol &&
                        c <= normRange.maxCol;
                      if (inMultiCol) {
                        const cols: number[] = [];
                        for (let col = normRange.minCol; col <= normRange.maxCol; col++) {
                          cols.push(col);
                        }
                        autoFitColumns(cols);
                      } else {
                        autoFitColumns([c]);
                      }
                    }}
                    title="Trage pentru redimensionare sau dublu-clic pentru potrivire automată"
                    className="absolute -right-1 top-0 bottom-0 w-2 z-10 cursor-col-resize hover:bg-accent/50"
                  />
                </div>
              );
            })}
          </div>

          {/* Visible Rows Only */}
          {Array.from({ length: Math.max(0, endVisIdx - startVisIdx + 1) }, (_, i) => {
            const visIdx = startVisIdx + i;
            const r = visibleRowIndices ? visibleRowIndices[visIdx] : visIdx;
            if (r === undefined) return null;
            const top = HEADER_HEIGHT + rowLayout.offsets[visIdx];
            const rowHeight = rowLayout.offsets[visIdx + 1] - rowLayout.offsets[visIdx];
            const isRowSelected = r >= normRange.minRow && r <= normRange.maxRow;
            const { from: fromCol, to: toCol } = columnsOfRow(r);
            const here = r;

            return (
              <div
                key={visIdx % rowSlots}
                style={{
                  position: 'absolute',
                  top: `${top}px`,
                  left: 0,
                  height: `${rowHeight}px`,
                  width: `${totalGridWidth}px`,
                }}
                className="flex border-b border-line"
              >
                {/* Sticky Row Number */}
                <div
                  data-testid={`pf-sheet-row-header-${r}`}
                  style={{ width: `${ROW_NUM_WIDTH}px` }}
                  onMouseDown={(ev) => handleHeaderMouseDown('row', r, ev)}
                  onContextMenu={(ev) => openHeaderContextMenu('row', ev)}
                  className={`sticky left-0 z-[13] shrink-0 h-full flex items-center justify-center text-[11px] border-r border-line-strong cursor-pointer ${
                    isRowSelected
                      ? 'bg-accent/15 text-accent font-semibold'
                      : 'bg-surface-2 text-ink-2'
                  }`}
                >
                  {r + 1}
                  {visibleRowIndices && hiddenMark('row', r, visibleRowIndices[visIdx - 1] ?? -1)}
                  {visibleRowIndices && visIdx === totalVisibleRows - 1 && hiddenMark('row', r)}
                  <span
                    data-testid={`pf-row-resize-${r}`}
                    onMouseDown={(ev) => startResizeRow(r, ev)}
                    onContextMenu={(ev) => ev.stopPropagation()}
                    onDoubleClick={(ev) => {
                      ev.preventDefault();
                      ev.stopPropagation();
                      autoFitRows(r);
                    }}
                    title="Trage pentru redimensionare sau dublu-clic pentru înălțime automată"
                    className="absolute left-0 right-0 bottom-0 h-1.5 cursor-row-resize hover:bg-accent/50"
                  />
                </div>

                {/* Cells */}
                {fromCol > 0 && (
                  <div className="shrink-0" style={{ width: `${colOffsets[fromCol]}px` }} aria-hidden="true" />
                )}
                {Array.from({ length: toCol - fromCol + 1 }, (_, i) => {
                  const c = fromCol + i;
                  const w = getColWidth(c);
                  const hereKey = cellKey(here, c);
                  const merge = mergeInfoMap.get(hereKey);
                  if (!merge && w === 0) return null;
                  // Celula unită se desenează din primul ei rând vizibil, cu conținutul celei din colț.
                  const r = merge ? merge.masterRow : here;
                  const k = merge ? cellKey(r, c) : hereKey;
                  const mergeMeta = merge && mergeInfoMap.get(k);
                  if (merge && mergeMeta && (here !== r || !mergeMeta.isMaster)) {
                    const lead = rowHidden(r) ? nearestVisible(rowHidden, r, 1, r + merge.rowSpan) : r;
                    if (here === lead && !mergeMeta.isMaster) return null;
                    if (here !== lead) return w === 0 ? null : (
                      <div
                        key={c}
                        style={{ width: `${w}px` }}
                        className="shrink-0 pointer-events-none"
                        aria-hidden="true"
                      />
                    );
                  }
                  let cellWidth = w;
                  let cellHeight: number | undefined;
                  let borders = activeSheet.cells[k]?.style?.borders;
                  if (mergeMeta?.isMaster) {
                    // Conturul unei celule unite vine din celulele de pe margine.
                    const right = activeSheet.cells[cellKey(r, mergeMeta.endCol)]?.style?.borders?.right;
                    const bottom =
                      activeSheet.cells[cellKey(r + mergeMeta.rowSpan - 1, c)]?.style?.borders?.bottom;
                    if (right || bottom) {
                      borders = {
                        ...borders,
                        ...(right ? { right } : {}),
                        ...(bottom ? { bottom } : {}),
                      };
                    }
                  }
                  if (mergeMeta?.isMaster) {
                    let totalW = 0;
                    for (let mc = c; mc <= mergeMeta.endCol; mc++) {
                      totalW += getColWidth(mc);
                    }
                    if (totalW === 0) return null;
                    cellWidth = totalW;
                    if (mergeMeta.rowSpan > 1) {
                      cellHeight = rowsHeight(rowLayout, r, r + mergeMeta.rowSpan - 1);
                    }
                  }
                  const cell = activeSheet.cells[k];
                  const deco = decorate?.(r, c);
                  const isActive = selectedCell.row === r && selectedCell.col === c;
                  const inSelection =
                    r >= normRange.minRow &&
                    r <= normRange.maxRow &&
                    c >= normRange.minCol &&
                    c <= normRange.maxCol;
                  const isEdit = editingCell?.row === r && editingCell?.col === c;
                  // Stilul tabelului dedesubt, formatul celulei peste, regula de formatare deasupra.
                  let style = cell?.style;
                  if (deco?.table || deco?.cf) {
                    const { table, cf } = deco;
                    style = {
                      ...style,
                      bg: cf?.fill ?? style?.bg ?? table?.fill,
                      color: cf?.color ?? style?.color ?? table?.color,
                      bold: cf?.bold ?? (style?.bold || table?.bold),
                      italic: cf?.italic ?? (style?.italic || table?.italic),
                      underline: cf?.underline ?? (style?.underline || table?.underline),
                      strike: cf?.strike ?? (style?.strike || table?.strike),
                      ...(cf?.numFmtCode ? { numFmtCode: cf.numFmtCode } : {}),
                    };
                    if (table?.borders || borders || cf?.borders) {
                      borders = { ...table?.borders, ...borders, ...cf?.borders };
                    }
                  }

                  const evalVal =
                    evaluatedMap[k] !== undefined
                      ? evaluatedMap[k]
                      : cell?.value !== undefined
                        ? cell.value
                        : null;
                  const display = formatCellValue(evalVal, style);
                  const cellErrorHint = describeFormulaError(
                    evalVal,
                    cell?.raw,
                    formatCellAddress(r, c),
                  );
                  const autoAlign =
                    style?.align ?? (typeof evalVal === 'number' ? 'right' : 'left');
                  const wraps = Boolean(style?.wrap) && typeof evalVal === 'string';
                  let shown = display;
                  let tight = false;
                  let spill = { left: 0, right: 0 };
                  if (deco?.cf?.hideValue && !isEdit) shown = '';
                  else if (display && !isEdit) {
                    const font = cellFont(style, fontFamily);
                    if (typeof evalVal === 'number') {
                      const general = !style?.numFmtCode && (style?.numFmt ?? 'general') === 'general';
                      ({ text: shown, tight } = fitNumberText(
                        display,
                        evalVal,
                        general,
                        cellWidth - (deco?.cf?.icon ? 15 : 0),
                        font,
                        measureText,
                      ));
                    } else if (
                      typeof evalVal === 'string' &&
                      !wraps &&
                      !mergeMeta &&
                      !isFormulaErrorValue(evalVal)
                    ) {
                      spill = spillExtent(
                        c,
                        autoAlign,
                        measureText(display, font) - textSpace(cellWidth),
                        (other) => {
                          const key = cellKey(r, other);
                          return !mergeInfoMap.has(key) && !activeSheet.cells[key]?.raw;
                        },
                        getColWidth,
                        MAX_GRID_COLS,
                      );
                    }
                  }
                  const justify =
                    autoAlign === 'right'
                      ? 'justify-end'
                      : autoAlign === 'center'
                        ? 'justify-center'
                        : 'justify-start';
                  const vAlign =
                    style?.valign === 'top'
                      ? 'items-start'
                      : style?.valign === 'bottom'
                        ? 'items-end'
                        : 'items-center';
                  const isError = isFormulaErrorValue(evalVal);
                  const ink = isError ? undefined : displayColor(style?.color, style?.bg, isDark);
                  // Cu o culoare proprie, textul o moștenește de la celulă.
                  const textColor = isError
                    ? 'text-red-600 dark:text-red-400 font-medium'
                    : ink
                      ? ''
                      : 'text-ink';
                  const decoration =
                    [style?.underline && 'underline', style?.strike && 'line-through']
                      .filter(Boolean)
                      .join(' ') || undefined;
                  const edgeCss = (edge: NonNullable<typeof borders>['top']) =>
                    edge &&
                    borderCss(
                      edge.style,
                      displayColor(edge.color, style?.bg, isDark) ?? 'var(--pf-text)',
                    );

                  return (
                    <div
                      key={c}
                      data-testid={`pf-sheet-cell-${r}-${c}`}
                      data-selected={inSelection ? 'true' : 'false'}
                      title={cellErrorHint ?? (shown !== display ? display : undefined)}
                      style={{
                        width: `${cellWidth}px`,
                        height: cellHeight ? `${cellHeight}px` : undefined,
                        zIndex: mergeMeta?.isMaster ? 5 : undefined,
                        backgroundColor: style?.bg || undefined,
                        // Peste un fundal propriu, selecția rămâne vizibilă.
                        backgroundImage:
                          style?.bg && inSelection && !isActive
                            ? 'linear-gradient(color-mix(in srgb, var(--pf-accent) 25%, transparent), color-mix(in srgb, var(--pf-accent) 25%, transparent))'
                            : undefined,
                        color: ink,
                        fontStyle: style?.italic ? 'italic' : undefined,
                        fontFamily: style?.fontName ? cellFontFamily(style, fontFamily) : undefined,
                        fontSize: style?.fontSize ? `${fontPx(style)}px` : undefined,
                        lineHeight: style?.fontSize ? `${lineHeight(style)}px` : undefined,
                      }}
                      onMouseDown={(ev) => {
                        setContextMenu(null);
                        setSelectedChartId(null);
                        tabRunStartColRef.current = null;
                        commitFormulaBarEdit();
                        if (
                          editingCell &&
                          (editingCell.row !== r || editingCell.col !== c)
                        ) {
                          commitInlineEdit();
                        }
                        if (ev.button === 2) {
                          if (!inSelection) {
                            setSelectedCell({ row: r, col: c });
                            setSelectionRange({
                              startRow: r,
                              startCol: c,
                              endRow: r,
                              endCol: c,
                            });
                          }
                          return;
                        }
                        if (ev.shiftKey) {
                          setSelectionRange({
                            startRow: selectedCell.row,
                            startCol: selectedCell.col,
                            endRow: r,
                            endCol: c,
                          });
                        } else {
                          setSelectedCell({ row: r, col: c });
                          setSelectionRange({
                            startRow: r,
                            startCol: c,
                            endRow: r,
                            endCol: c,
                          });
                          isDraggingRef.current = true;
                          pivot.reopen(r, c);
                        }
                      }}
                      onContextMenu={(ev) => {
                        if (isEdit) return;
                        ev.preventDefault();
                        if (!inSelection) {
                          setSelectedCell({ row: r, col: c });
                          setSelectionRange({
                            startRow: r,
                            startCol: c,
                            endRow: r,
                            endCol: c,
                          });
                        }
                        setContextMenu({ x: ev.clientX, y: ev.clientY });
                      }}
                      onMouseEnter={() => {
                        if (fillDragRef.current) {
                          const drag = fillDragRef.current;
                          drag.targetRow = r;
                          drag.targetCol = c;
                          const drDown = r - drag.srcMaxRow;
                          const dcRight = c - drag.srcMaxCol;
                          const fillVert = drDown >= dcRight;
                          setFillTarget({
                            minRow: drag.srcMinRow,
                            maxRow: fillVert ? Math.max(drag.srcMaxRow, r) : drag.srcMaxRow,
                            minCol: drag.srcMinCol,
                            maxCol: !fillVert ? Math.max(drag.srcMaxCol, c) : drag.srcMaxCol,
                          });
                        } else if (isDraggingRef.current) {
                          setSelectionRange((prev) => ({
                            ...prev,
                            endRow: r,
                            endCol: c,
                          }));
                        }
                      }}
                      onDoubleClick={() => {
                        if (!pivot.doubleClick(r, c)) startEditingAt(r, c);
                      }}
                      className={`relative shrink-0 h-full ${tight ? 'px-px' : 'px-[3px]'} flex ${vAlign} text-xs leading-4 border-r border-line whitespace-nowrap ${
                        isActive
                          ? `ring-2 ring-inset ring-accent ${isEdit ? 'z-[12]' : 'z-10'} bg-surface`
                          : inSelection
                            ? 'bg-accent/12'
                            : fillTarget &&
                                r >= fillTarget.minRow &&
                                r <= fillTarget.maxRow &&
                                c >= fillTarget.minCol &&
                                c <= fillTarget.maxCol
                              ? 'bg-accent/8 ring-1 ring-dashed ring-accent'
                              : 'bg-surface/60'
                      } ${style?.bold ? 'font-bold' : ''} ${
                        autoAlign === 'right'
                          ? 'justify-end text-right'
                          : autoAlign === 'center'
                            ? 'justify-center text-center'
                            : 'justify-start text-left'
                      }`}
                    >
                      {deco?.cf?.bar && !isEdit && <DataBar bar={deco.cf.bar} />}
                      {deco?.cf?.icon && !isEdit && (
                        <span
                          className={`relative z-[1] mr-0.5 flex shrink-0 ${style?.valign === 'top' ? 'self-start' : 'self-end mb-[5px]'} ${deco.cf.hideValue ? 'mx-auto' : ''}`}
                        >
                          <CfIcon {...deco.cf.icon} />
                        </span>
                      )}
                      {isEdit ? (
                        <textarea
                          ref={inlineInputRef}
                          rows={1}
                          data-testid="pf-cell-inline-input"
                          value={editDraft}
                          onChange={(ev) => {
                            const val = ev.target.value;
                            setEditDraft(val);
                            inlineEditRef.current = { row: r, col: c, value: val };
                          }}
                          onKeyDown={(ev) => {
                            if (ev.key === 'Enter' && ev.altKey) {
                              ev.preventDefault();
                              const nextVal = insertNewline(ev.currentTarget);
                              setEditDraft(nextVal);
                              inlineEditRef.current = { row: r, col: c, value: nextVal };
                            } else if (ev.key === 'Enter') {
                              ev.preventDefault();
                              commitInlineEdit();
                              const tabStart = tabRunStartColRef.current;
                              tabRunStartColRef.current = null;
                              if (tabStart !== null) {
                                moveSelection(1, tabStart - c);
                              } else {
                                moveSelection(1, 0);
                              }
                            } else if (ev.key === 'Tab') {
                              ev.preventDefault();
                              commitInlineEdit();
                              if (tabRunStartColRef.current === null) {
                                tabRunStartColRef.current = c;
                              }
                              moveSelection(0, ev.shiftKey ? -1 : 1);
                            } else if (ev.key === 'Escape') {
                              ev.preventDefault();
                              tabRunStartColRef.current = null;
                              inlineEditRef.current = null;
                              setEditingCell(null);
                            }
                          }}
                          onBlur={() => {
                            commitInlineEdit();
                          }}
                          style={{
                            minHeight: '100%',
                            ...(style?.fontSize
                              ? { fontSize: `${fontPx(style)}px`, lineHeight: `${lineHeight(style)}px` }
                              : {}),
                          }}
                          className={`absolute left-0 top-0 w-full resize-none overflow-hidden px-[3px] py-1 leading-4 bg-surface text-ink outline-none text-xs font-mono ${
                            style?.wrap || editDraft.includes('\n')
                              ? 'whitespace-pre-wrap [overflow-wrap:anywhere]'
                              : 'whitespace-pre'
                          }`}
                        />
                      ) : wraps ? (
                        <span
                          className={`w-full max-h-full overflow-hidden whitespace-pre-wrap [overflow-wrap:anywhere] ${textColor}`}
                          style={{ textDecorationLine: decoration }}
                        >
                          {shown}
                        </span>
                      ) : spill.left || spill.right ? (
                        // Textul curge peste vecinele goale fără să le blocheze clicul.
                        <span
                          data-testid={`pf-sheet-spill-${r}-${c}`}
                          className="absolute top-0 bottom-0 z-[11] overflow-hidden pointer-events-none"
                          style={{ left: `${-spill.left}px`, right: `${-spill.right}px` }}
                        >
                          <span
                            className={`absolute top-0 bottom-0 flex ${vAlign} ${justify} ${textColor}`}
                            style={{
                              left: `${spill.left}px`,
                              width: `${cellWidth - 1}px`,
                              paddingLeft: `${CELL_PAD_X}px`,
                              paddingRight: `${CELL_PAD_X}px`,
                              textDecorationLine: decoration,
                            }}
                          >
                            {shown}
                          </span>
                        </span>
                      ) : (
                        <span
                          className={`w-full flex overflow-hidden ${deco?.cf?.bar ? 'relative ' : ''}${justify} ${textColor}`}
                          style={{ textDecorationLine: decoration }}
                        >
                          {shown}
                        </span>
                      )}
                      {borders && (
                        <span
                          aria-hidden="true"
                          data-testid={`pf-sheet-border-${r}-${c}`}
                          className="absolute -inset-px z-[1] pointer-events-none"
                          style={{
                            borderTop: edgeCss(borders.top),
                            borderRight: edgeCss(borders.right),
                            borderBottom: edgeCss(borders.bottom),
                            borderLeft: edgeCss(borders.left),
                          }}
                        />
                      )}
                      {isActive && !isEdit && activeCellValidation && (
                        <button
                          type="button"
                          data-testid="pf-cell-dropdown-btn"
                          aria-label="Deschide lista derulantă"
                          title="Alege din listă (Alt+↓)"
                          onMouseDown={(ev) => {
                            ev.stopPropagation();
                            ev.preventDefault();
                            if (dropdownMenu && dropdownMenu.row === r && dropdownMenu.col === c) {
                              setDropdownMenu(null);
                              return;
                            }
                            const cellEl = ev.currentTarget.parentElement;
                            if (cellEl) openCellDropdown(r, c, cellEl.getBoundingClientRect());
                          }}
                          className="absolute right-0.5 top-1/2 -translate-y-1/2 z-[15] w-4 h-4 rounded-sm bg-surface-2 hover:bg-accent hover:text-white border border-line-strong text-ink-2 flex items-center justify-center cursor-pointer shadow-xs"
                        >
                          <ChevronDown className="w-3 h-3" />
                        </button>
                      )}
                      {r === fillCorner.row && c === fillCorner.col && !isEdit && (
                        <div
                          data-testid="pf-sheet-fill-handle"
                          title="Trage sau dublu-clic pentru completare automată"
                          onDoubleClick={(ev) => {
                            ev.stopPropagation();
                            ev.preventDefault();
                            fillDragRef.current = null;
                            setFillTarget(null);
                            const targetRow = findFillDownTargetRow(
                              activeSheet.cells,
                              normRange.maxRow,
                              normRange.minCol,
                              normRange.maxCol,
                              gridRowCount,
                            );
                            if (targetRow !== null && targetRow > normRange.maxRow) {
                              applyFillDrag({
                                srcMinRow: normRange.minRow,
                                srcMaxRow: normRange.maxRow,
                                srcMinCol: normRange.minCol,
                                srcMaxCol: normRange.maxCol,
                                targetRow,
                                targetCol: normRange.maxCol,
                              });
                            }
                          }}
                          onMouseDown={(ev) => {
                            ev.stopPropagation();
                            ev.preventDefault();
                            fillDragRef.current = {
                              srcMinRow: normRange.minRow,
                              srcMaxRow: normRange.maxRow,
                              srcMinCol: normRange.minCol,
                              srcMaxCol: normRange.maxCol,
                              targetRow: r,
                              targetCol: c,
                            };
                            setFillTarget({
                              minRow: normRange.minRow,
                              maxRow: normRange.maxRow,
                              minCol: normRange.minCol,
                              maxCol: normRange.maxCol,
                            });
                          }}
                          className="absolute -bottom-1 -right-1 w-2.5 h-2.5 bg-accent border border-white rounded-[1px] cursor-crosshair z-20"
                        />
                      )}
                    </div>
                  );
                })}
              </div>
            );
          })}
          {/* Imagini și forme din fișier: se văd, dar clicul trece la celulă. */}
          {drawings.map(({ now, open }) => {
            const place = placeDrawing(now.anchor, gridGeometry, { anchor: open.anchor, ...openGeometry });
            const viewRight = scrollLeft + (gridScrollRef.current?.clientWidth || 2000);
            const visible =
              place.width > 0 &&
              place.height > 0 &&
              place.top < scrollTop + viewportH + 200 &&
              place.top + place.height > scrollTop - 200 &&
              place.left < viewRight + 200 &&
              place.left + place.width > scrollLeft - 200;
            return visible ? <SheetDrawingView key={now.id} drawing={now} place={place} urls={mediaUrls} /> : null;
          })}
          {/* Floating Charts Overlay */}
          {(activeSheet.charts ?? []).map((chart) => {
            const isSelected = selectedChartId === chart.id;
            const dragDx = chartDragPreview?.id === chart.id ? chartDragPreview.dx : 0;
            const dragDy = chartDragPreview?.id === chart.id ? chartDragPreview.dy : 0;
            const w = chartResizePreview?.id === chart.id ? chartResizePreview.widthPx : chart.widthPx;
            const h = chartResizePreview?.id === chart.id ? chartResizePreview.heightPx : chart.heightPx;
            const left = ROW_NUM_WIDTH + colOffsets[Math.min(chart.anchor.col, MAX_GRID_COLS)] + dragDx;
            const top = HEADER_HEIGHT + rowTop(rowLayout, chart.anchor.row) + dragDy;
            const chartData = resolveChartData(chart, shownSheets, getEvaluatedMap);
            // Ancorat pe două celule: pierde exact cât e ascuns sub el, ca în Excel.
            const gone = (axis: 'row' | 'col', length: number) =>
              chart.fixedSize
                ? 0
                : axis === 'col'
                  ? hiddenLength(chart.anchor.col, length, hiddenCols, (i) => activeSheet.colWidths?.[i] ?? EXCEL_COL_PX)
                  : hiddenLength(chart.anchor.row, length, hiddenRows, (i) => activeSheet.rowHeights?.[i] ?? EXCEL_ROW_PX);
            const shownW = w - gone('col', w);
            const shownH = h - gone('row', h);
            if (shownW < 1 || shownH < 1) return null;

            return (
              <div
                key={chart.id}
                data-testid="pf-sheet-chart"
                data-chart-id={chart.id}
                data-selected={isSelected ? 'true' : 'false'}
                style={{
                  position: 'absolute',
                  left: `${left}px`,
                  top: `${top}px`,
                  width: `${shownW}px`,
                  height: `${shownH}px`,
                  overflow: 'hidden',
                  zIndex: isSelected ? 18 : 15,
                }}
                onMouseDown={(ev) => startDragChart(chart, ev)}
                onDoubleClick={(ev) => {
                  ev.stopPropagation();
                  setEditingChart(chart);
                  setChartModalOpen(true);
                }}
                className={`rounded-lg bg-white dark:bg-slate-900 shadow-md border p-1.5 cursor-move select-none ${
                  isSelected
                    ? 'border-accent ring-2 ring-accent/50'
                    : 'border-line-strong hover:border-accent/60'
                }`}
              >
                <SheetChartSvg
                  kind={chart.kind}
                  title={chart.title}
                  options={chart}
                  data={chartData}
                  width={Math.max(w === shownW ? 220 : 40, shownW - 12)}
                  height={Math.max(h === shownH ? 120 : 30, shownH - 42)}
                />
                <div
                  data-testid="pf-sheet-chart-resize-handle"
                  title="Trage pentru redimensionare"
                  onMouseDown={(ev) => startResizeChart(chart, ev)}
                  className="absolute right-0 bottom-0 w-3.5 h-3.5 cursor-nwse-resize flex items-end justify-end p-0.5"
                >
                  <span className="w-2 h-2 border-r-2 border-b-2 border-ink-3" />
                </div>
              </div>
            );
          })}
        </div>
      </div>
      {pivot.pivot && (
        <PivotPanel
          key={pivot.pivot.id}
          workbook={workbook}
          pivot={pivot.pivot}
          evaluatorFor={evaluatorFor}
          onChange={pivot.apply}
          onRemove={pivot.remove}
          onClose={pivot.closePanel}
        />
      )}
      </div>

      {/* Sheet tabs + Status bar */}
      <div className="flex items-center justify-between px-3 py-1 border-t border-line bg-surface text-xs">
        <div className="flex items-center gap-1 overflow-x-auto">
          {workbook.sheets.map((s, idx) => (
            <div
              key={s.id}
              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded border text-xs ${
                idx === activeSheetIdx
                  ? 'bg-accent/12 border-accent/40 text-accent font-medium'
                  : 'bg-surface-2 border-line text-ink-2 hover:text-ink'
              }`}
            >
              {renamingSheetIdx === idx ? (
                <input
                  ref={renameInputRef}
                  type="text"
                  data-testid="pf-sheet-tab-rename-input"
                  value={renameDraft}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  onBlur={commitRenameSheet}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      commitRenameSheet();
                    } else if (e.key === 'Escape') {
                      e.preventDefault();
                      setRenamingSheetIdx(null);
                    }
                  }}
                  className="w-28 px-1 py-0 text-xs bg-surface border border-accent rounded text-ink outline-none"
                />
              ) : (
                <button
                  type="button"
                  onClick={() => {
                    commitActiveEdit();
                    setActiveSheetIdx(idx);
                    setSelectedCell({ row: 0, col: 0 });
                    setSelectionRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
                    setActiveFilter(null);
                    setSelectedChartId(null);
                  }}
                  onDoubleClick={() => startRenameSheet(idx)}
                  className="cursor-pointer"
                >
                  {s.name}
                </button>
              )}
              {workbook.sheets.length > 1 && (
                <button
                  type="button"
                  onClick={() => handleDeleteSheet(idx)}
                  title="Șterge foaia"
                  className="text-ink-3 hover:text-red-600 cursor-pointer"
                >
                  <Trash2 className="w-3 h-3" />
                </button>
              )}
            </div>
          ))}
          <button
            type="button"
            data-testid="pf-add-sheet-btn"
            onClick={handleAddSheet}
            title="Adaugă foaie nouă"
            className="px-2 py-1 rounded hover:bg-surface-2 text-ink-2 hover:text-ink inline-flex items-center gap-1 cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>Foaie</span>
          </button>
        </div>

        <div data-testid="pf-sheet-status-summary" className="text-ink-2 shrink-0 font-medium flex items-center gap-3">
          {deleteSheetNotice && historyCounts.past > 0 && (
            <span
              data-testid="pf-sheet-delete-undo-bar"
              className="inline-flex items-center gap-2 text-ink"
            >
              <span>{deleteSheetNotice}</span>
              <button
                type="button"
                data-testid="pf-sheet-delete-undo-btn"
                onClick={handleUndo}
                className="underline font-medium text-accent hover:opacity-80 cursor-pointer"
              >
                Anulează
              </button>
            </span>
          )}
          {structureNotice && (
            <span data-testid="pf-sheet-structure-notice" className="text-amber-700 dark:text-amber-300">
              {structureNotice}
            </span>
          )}
          <span>
            {selectionStats.totalSelected > 1 ? (
              <>
                Selectate: {selectionStats.visibleSelected} celule
                {selectionStats.numericCount > 0 ? ` · Sumă: ${selectionStats.sum}` : ''}
              </>
            ) : (
              <>
                Celula {formatCellAddress(selectedCell.row, selectedCell.col)} · {nonEmptyCount}{' '}
                {nonEmptyCount === 1 ? 'celulă completată' : 'celule completate'}
              </>
            )}
          </span>
        </div>
      </div>

      {contextMenu && (
        <div
          ref={contextMenuRef}
          data-testid="pf-sheet-context-menu"
          style={{ left: `${contextMenu.x}px`, top: `${contextMenu.y}px` }}
          data-scope={contextMenu.scope ?? 'cell'}
          className="fixed z-50 w-max min-w-[200px] max-w-[320px] max-h-[calc(100vh-16px)] overflow-y-auto py-1 rounded-lg border border-line bg-surface shadow-xl text-xs text-ink"
        >
          {!contextMenu.scope && (<>
          <button
            type="button"
            data-testid="pf-sheet-ctx-cut"
            onClick={() => {
              setContextMenu(null);
              void handleCutSelection();
            }}
            className="w-full px-3 py-1.5 flex items-center justify-between hover:bg-surface-2 cursor-pointer text-left"
          >
            <span className="inline-flex items-center gap-2">
              <Scissors className="w-3.5 h-3.5 text-ink-2" />
              <span>Decupează</span>
            </span>
            <span className="text-[11px] text-ink-3">Ctrl+X</span>
          </button>
          <button
            type="button"
            data-testid="pf-sheet-ctx-copy"
            onClick={() => {
              setContextMenu(null);
              void handleCopySelection();
            }}
            className="w-full px-3 py-1.5 flex items-center justify-between hover:bg-surface-2 cursor-pointer text-left"
          >
            <span className="inline-flex items-center gap-2">
              <Copy className="w-3.5 h-3.5 text-ink-2" />
              <span>Copiază</span>
            </span>
            <span className="text-[11px] text-ink-3">Ctrl+C</span>
          </button>
          <button
            type="button"
            data-testid="pf-sheet-ctx-paste"
            onClick={() => {
              setContextMenu(null);
              void handlePasteSelection();
            }}
            className="w-full px-3 py-1.5 flex items-center justify-between hover:bg-surface-2 cursor-pointer text-left"
          >
            <span className="inline-flex items-center gap-2">
              <ClipboardPaste className="w-3.5 h-3.5 text-ink-2" />
              <span>Lipește</span>
            </span>
            <span className="text-[11px] text-ink-3">Ctrl+V</span>
          </button>
          <div className="my-1 border-t border-line" />
          </>)}
          {structureActions
            .filter((act) =>
              !contextMenu.scope
                ? true
                : contextMenu.scope === 'row'
                  ? act.op.axis === 'row'
                  : act.op.axis === 'col',
            )
            .map((act) => (
            <button
              key={act.id}
              type="button"
              data-testid={`pf-sheet-${act.id}`}
              disabled={act.disabled}
              title={act.title}
              onClick={() => {
                setContextMenu(null);
                runStructureOp(act.op);
              }}
              className="w-full px-3 py-1.5 text-left hover:bg-surface-2 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
            >
              {act.label}
            </button>
          ))}
          {contextMenu.scope && (
            <>
              <div className="my-1 border-t border-line" />
              {visibilityButtons('pf-sheet', contextMenu.scope, () => setContextMenu(null))}
            </>
          )}
          {!contextMenu.scope && (
            <button
              type="button"
              data-testid="pf-sheet-ctx-pivot"
              onClick={() => {
                setContextMenu(null);
                pivot.open();
              }}
              className="w-full px-3 py-1.5 flex items-center gap-2 hover:bg-surface-2 cursor-pointer text-left"
            >
              <Table2 className="w-3.5 h-3.5 text-ink-2" />
              <span>Tabel pivot…</span>
            </button>
          )}
          {contextMenu.scope !== 'row' && (<>
          <div className="my-1 border-t border-line" />
          <button
            type="button"
            data-testid="pf-sheet-ctx-filter"
            onClick={() => {
              setContextMenu(null);
              setFilterBarOpen(true);
            }}
            className="w-full px-3 py-1.5 flex items-center gap-2 hover:bg-surface-2 cursor-pointer text-left"
          >
            <Filter className="w-3.5 h-3.5 text-ink-2" />
            <span>Filtrează coloana {colIndexToName(selectedCell.col)}</span>
          </button>
          {activeFilter && (
            <button
              type="button"
              data-testid="pf-sheet-ctx-clear-filter"
              onClick={() => {
                setContextMenu(null);
                setActiveFilter(null);
                setFilterDraftQuery('');
              }}
              className="w-full px-3 py-1.5 flex items-center gap-2 hover:bg-surface-2 cursor-pointer text-left text-amber-700 dark:text-amber-300"
            >
              <X className="w-3.5 h-3.5" />
              <span>Șterge filtrul activ</span>
            </button>
          )}
          </>)}
        </div>
      )}

      {pivot.dialog && (
        <PivotDialog source={pivot.dialog.source} onCreate={pivot.create} onClose={pivot.closeDialog} />
      )}

      {tableModalOpen && (
        <SheetTableFormatModal onClose={closeTableModal} onApply={applyTable} />
      )}

      {validationModalOpen && (
        <SheetValidationModal
          area={normRange}
          existing={activeCellValidation}
          workbook={workbook}
          activeSheetIdx={activeSheetIdx}
          evaluator={shownEvaluator}
          onApply={applyValidation}
          onRemove={removeValidation}
          onClose={() => setValidationModalOpen(false)}
        />
      )}

      {dropdownMenu && (
        <div
          ref={dropdownMenuRef}
          role="listbox"
          data-testid="pf-cell-dropdown-menu"
          style={{
            left: `${dropdownMenu.x}px`,
            top: `${dropdownMenu.y}px`,
            minWidth: `${dropdownMenu.width}px`,
          }}
          className="fixed z-50 max-w-xs max-h-56 overflow-y-auto rounded-lg border border-line-strong bg-surface shadow-xl py-1"
        >
          {dropdownMenu.options.length === 0 ? (
            <div className="px-3 py-2 text-xs text-ink-3">
              {dropdownMenu.unreadable
                ? 'Opțiunile vin dintr-o formulă pe care PatruFoi nu o poate citi. Poți scrie orice valoare.'
                : 'Lista nu are opțiuni.'}
            </div>
          ) : (
            dropdownMenu.options.map((opt, idx) => {
              const currentVal = (
                activeSheet.cells[cellKey(dropdownMenu.row, dropdownMenu.col)]?.raw ?? ''
              )
                .trim()
                .toLowerCase();
              const isChosen = currentVal !== '' && opt.trim().toLowerCase() === currentVal;
              return (
                <button
                  key={`${opt}-${idx}`}
                  type="button"
                  role="option"
                  aria-selected={isChosen}
                  data-testid={`pf-cell-dropdown-option-${idx}`}
                  onMouseEnter={() =>
                    setDropdownMenu((m) => (m ? { ...m, highlight: idx } : m))
                  }
                  onMouseDown={(ev) => {
                    ev.preventDefault();
                    ev.stopPropagation();
                    commitCellRaw(dropdownMenu.row, dropdownMenu.col, opt);
                    setDropdownMenu(null);
                  }}
                  className={`w-full px-2.5 py-1.5 text-left text-xs flex items-center justify-between gap-2 cursor-pointer ${
                    dropdownMenu.highlight === idx
                      ? 'bg-accent/15 text-ink'
                      : 'text-ink hover:bg-surface-2'
                  }`}
                >
                  <span className="truncate">{opt}</span>
                  {isChosen && <Check className="w-3.5 h-3.5 text-accent shrink-0" />}
                </button>
              );
            })
          )}
        </div>
      )}

      <SheetChartModal
        open={chartModalOpen}
        onClose={() => {
          setChartModalOpen(false);
          setEditingChart(null);
        }}
        sheets={shownSheets}
        activeSheetIdx={activeSheetIdx}
        getEvaluatedMap={getEvaluatedMap}
        range={normRange}
        editingChart={editingChart}
        onSaveChart={handleSaveChart}
      />

      {csvConfirmOpen && (
        <div
          data-testid="pf-csv-confirm-modal"
          className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4"
          onMouseDown={() => setCsvConfirmOpen(false)}
        >
          <div
            onMouseDown={(e) => e.stopPropagation()}
            className="w-full max-w-md rounded-xl border border-line-strong bg-surface shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-line">
              <span className="font-semibold text-sm text-ink">Export CSV</span>
              <button
                type="button"
                onClick={() => setCsvConfirmOpen(false)}
                className="p-1 rounded hover:bg-surface-2 text-ink-2 hover:text-ink cursor-pointer"
                title="Închide"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 text-xs text-ink leading-relaxed">
              {workbook.sheets.length > 1
                ? `CSV păstrează doar foaia activă („${activeSheet.name}”) și valorile (fără formule și formatare). Continui?`
                : 'CSV păstrează doar foaia activă și valorile (fără formule și formatare). Continui?'}
            </div>
            <div className="px-4 py-3 border-t border-line bg-surface-2/40 flex justify-end gap-2">
              <button
                type="button"
                data-testid="pf-csv-confirm-cancel"
                onClick={() => setCsvConfirmOpen(false)}
                className="px-3 py-1.5 rounded text-xs border border-line-strong bg-surface text-ink hover:bg-surface-2 cursor-pointer"
              >
                Anulează
              </button>
              <button
                type="button"
                data-testid="pf-csv-confirm-ok"
                onClick={() => {
                  setCsvConfirmOpen(false);
                  void handleExportCsv();
                }}
                className="px-3.5 py-1.5 rounded text-xs font-medium bg-accent text-white hover:bg-accent/90 cursor-pointer"
              >
                Continuă
              </button>
            </div>
          </div>
        </div>
      )}

      {colWidthModalOpen && (
        <div
          data-testid="pf-col-width-modal"
          className="fixed inset-0 z-50 bg-black/45 flex items-center justify-center p-4"
          onMouseDown={() => setColWidthModalOpen(false)}
        >
          <div
            onMouseDown={(e) => e.stopPropagation()}
            className="w-full max-w-xs rounded-xl border border-line-strong bg-surface shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-4 py-3 border-b border-line">
              <span className="font-semibold text-sm text-ink">Lățime coloană</span>
              <button
                type="button"
                onClick={() => setColWidthModalOpen(false)}
                className="p-1 rounded hover:bg-surface-2 text-ink-2 hover:text-ink cursor-pointer"
                title="Închide"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                const parsed = Number(colWidthDraft);
                if (Number.isFinite(parsed)) {
                  applyManualColWidth(parsed);
                }
                setColWidthModalOpen(false);
              }}
              className="p-4 flex flex-col gap-3"
            >
              <label className="text-xs text-ink-2 flex flex-col gap-1.5">
                <span>Lățime în pixeli (48–420):</span>
                <input
                  type="number"
                  min={48}
                  max={420}
                  autoFocus
                  data-testid="pf-col-width-input"
                  value={colWidthDraft}
                  onChange={(e) => setColWidthDraft(e.target.value)}
                  className="px-2.5 py-1.5 rounded border border-line-strong bg-surface text-xs text-ink focus:outline-none focus:border-accent"
                />
              </label>
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setColWidthModalOpen(false)}
                  className="px-3 py-1.5 rounded text-xs border border-line-strong bg-surface text-ink hover:bg-surface-2 cursor-pointer"
                >
                  Anulează
                </button>
                <button
                  type="submit"
                  data-testid="pf-col-width-apply-btn"
                  className="px-3 py-1.5 rounded text-xs font-medium bg-accent text-white hover:bg-accent/90 cursor-pointer"
                >
                  Aplică
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
