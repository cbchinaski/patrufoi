import React, { useCallback, useEffect, useRef, useState } from 'react';
import type { Editor } from '@tiptap/react';
import { keepEditorFocus } from '../../lib/keep-editor-focus';
import {
  AlertTriangle,
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  Bold,
  ChevronLeft,
  ChevronRight,
  Circle,
  CircleHelp,
  Copy,
  Download,
  FolderOpen,
  Image as ImageIcon,
  Italic,
  List,
  Minus,
  Moon,
  Play,
  Plus,
  Redo2,
  Save,
  Square,
  StickyNote,
  Sun,
  Trash2,
  Type,
  Underline as UnderlineIcon,
  Undo2,
  X,
  LayoutTemplate,
} from 'lucide-react';
import type {
  AppTheme,
  SlideBox,
  SlideDeck,
  SlideItem,
  SlideLayoutKind,
  SlideShapeKind,
  SlideThemeId,
  SlideTransitionKind,
} from '@shared/types';
import { MODULE_NAMES } from '@shared/app-info';
import { useDocumentLifecycle } from '../../hooks/useDocumentLifecycle';
import { downscaleDataUrl } from '../docs/image-downscale';
import { RO_DIACRITIC_SHORTCUTS, fixCedillaDiacriticsWithCount } from '@shared/diacritics';
import { isSlideTextEmpty, slideHtmlForDisplay } from '@shared/slide-text';
import { InstantTooltipHost } from '../../components/InstantTooltipHost';
import { DiacriticsBar } from '../../components/DiacriticsBar';
import iconSlidesLight from '../../assets/modules/modul-prezentari.svg';
import iconSlidesDark from '../../assets/modules/modul-prezentari-dark.svg';
import {
  SLIDE_HEIGHT,
  SLIDE_LAYOUT_LABELS,
  SLIDE_THEMES,
  SLIDE_WIDTH,
  createDefaultDeck,
  createImageBox,
  createShapeBox,
  createSlideFromLayout,
  createTextBox,
  duplicateSlideItem,
  findFreeShapePosition,
  fitImageBoxDimensions,
  pickBackdropForNewSlide,
} from './slides-model';
import {
  SlideBoardBox,
  HEAVY_SLIDE_BOXES,
  SlideShapeSvg,
  textBoxLookStyle,
  textBoxPadding,
  textBoxTypeStyle,
  textBoxWrapClass,
} from './SlideBoxItem';
import { SlideImageView, SlideObject, boxTransform } from './SlideObjectView';
import { ArtBackground, ArtShape } from './ShapeArt';
import { moveLimits } from './slide-geometry';

const IMG_REF_PREFIX = 'pf-img://';
const NOTES_VISIBLE_KEY = 'pf.slides.notesVisible';
/** O pauză mai lungă începe un pas nou de Undo pentru note. */
const NOTES_UNDO_PAUSE_MS = 1500;

function stripBoxImages(boxes: SlideBox[], imageMap: Map<string, string>): SlideBox[] {
  return boxes.map((b) => {
    if (b.kind !== 'image' || b.src.startsWith(IMG_REF_PREFIX)) return b;
    const imgId = b.id;
    imageMap.set(imgId, b.src);
    return { ...b, src: `${IMG_REF_PREFIX}${imgId}` };
  });
}

function hydrateBoxImages(boxes: SlideBox[], imageMap: Map<string, string>): SlideBox[] {
  return boxes.map((b) => {
    if (b.kind !== 'image' || !b.src.startsWith(IMG_REF_PREFIX)) return b;
    const imgId = b.src.slice(IMG_REF_PREFIX.length);
    const realSrc = imageMap.get(imgId);
    return realSrc ? { ...b, src: realSrc } : b;
  });
}

function stripDeckImages(deck: SlideDeck, imageMap: Map<string, string>): SlideDeck {
  return {
    ...deck,
    slides: deck.slides.map((sl) => {
      let bgImg = sl.backgroundImage;
      if (bgImg && !bgImg.startsWith(IMG_REF_PREFIX)) {
        const bgId = `bg-${sl.id}`;
        imageMap.set(bgId, bgImg);
        bgImg = `${IMG_REF_PREFIX}${bgId}`;
      }
      return {
        ...sl,
        ...(bgImg !== undefined ? { backgroundImage: bgImg } : {}),
        ...(sl.backdrop ? { backdrop: stripBoxImages(sl.backdrop, imageMap) } : {}),
        boxes: stripBoxImages(sl.boxes, imageMap),
      };
    }),
  };
}

function hydrateDeckImages(deck: SlideDeck, imageMap: Map<string, string>): SlideDeck {
  return {
    ...deck,
    slides: deck.slides.map((sl) => {
      let bgImg = sl.backgroundImage;
      if (bgImg && bgImg.startsWith(IMG_REF_PREFIX)) {
        const realBg = imageMap.get(bgImg.slice(IMG_REF_PREFIX.length));
        if (realBg) bgImg = realBg;
      }
      return {
        ...sl,
        ...(bgImg !== undefined ? { backgroundImage: bgImg } : {}),
        ...(sl.backdrop ? { backdrop: hydrateBoxImages(sl.backdrop, imageMap) } : {}),
        boxes: hydrateBoxImages(sl.boxes, imageMap),
      };
    }),
  };
}

async function downscaleBoxes(
  boxes: SlideBox[],
  imageMap: Map<string, string>,
  onChanged: () => void,
): Promise<SlideBox[]> {
  return Promise.all(
    boxes.map(async (b) => {
      if (b.kind !== 'image' || !b.src.startsWith('data:image/')) return b;
      imageMap.set(b.id, b.src);
      if (b.src.length < 150_000) return b;
      try {
        const { dataUrl } = await downscaleDataUrl(b.src, 1920);
        if (dataUrl !== b.src) {
          onChanged();
          imageMap.set(b.id, dataUrl);
          return { ...b, src: dataUrl };
        }
      } catch {
        // Keep original if image cannot be decoded
      }
      return b;
    }),
  );
}

async function downscaleDeckImages(
  targetDeck: SlideDeck,
  imageMap: Map<string, string>,
): Promise<SlideDeck | null> {
  let changed = false;
  const markChanged = () => {
    changed = true;
  };
  const nextSlides = await Promise.all(
    targetDeck.slides.map(async (sl) => {
      const nextBoxes = await downscaleBoxes(sl.boxes, imageMap, markChanged);
      const nextBackdrop = sl.backdrop
        ? await downscaleBoxes(sl.backdrop, imageMap, markChanged)
        : undefined;
      return {
        ...sl,
        ...(nextBackdrop ? { backdrop: nextBackdrop } : {}),
        boxes: nextBoxes,
      };
    }),
  );
  return changed ? { ...targetDeck, slides: nextSlides } : null;
}

/** Token PowerPoint keeps for the slide-number field (see SLIDE_NUMBER_TOKEN in pptx-io). */
const SLIDE_NUMBER_TOKEN = '‹#›';

const SlideBackdropLayer: React.FC<{
  slide: SlideItem;
  /** 1-based position of the slide in the deck, shown in place of the slide-number token. */
  slideNumber: number;
  themeSpec: { titleColor: string; textColor: string; fontFamily: string };
  slideHeight: number;
  testId?: string;
}> = ({ slide, slideNumber, themeSpec, slideHeight, testId }) => {
  const hasItems = Boolean(slide.backdrop && slide.backdrop.length > 0);
  const fill = slide.backgroundFill && slide.backgroundFill.was === slide.backgroundColor ? slide.backgroundFill : undefined;
  if (!slide.backgroundImage && !fill && !hasItems) return null;
  return (
    <div
      data-testid={testId}
      aria-hidden="true"
      className="absolute inset-0 pointer-events-none select-none overflow-hidden"
    >
      {fill && <ArtBackground paint={fill.paint} width={SLIDE_WIDTH} height={slideHeight} />}
      {slide.backgroundImage && (
        <img
          src={slide.backgroundImage}
          alt=""
          draggable={false}
          className="absolute inset-0 w-full h-full object-cover pointer-events-none select-none"
        />
      )}
      {slide.backdrop?.map((b) => (
        <div
          key={b.id}
          className={b.kind === 'text' ? textBoxWrapClass(b).trim() || undefined : undefined}
          style={{
            position: 'absolute',
            left: `${b.x}px`,
            top: `${b.y}px`,
            width: `${b.w}px`,
            height: `${b.h}px`,
            transform: boxTransform(b),
            padding:
              b.kind === 'text'
                ? b.insets
                  ? `${b.insets[0]}px ${b.insets[1]}px ${b.insets[2]}px ${b.insets[3]}px`
                  : '6px 13px'
                : undefined,
            ...(b.kind === 'text' ? textBoxLookStyle(b) : {}),
            color:
              b.kind === 'text' && b.role === 'title'
                ? themeSpec.titleColor
                : themeSpec.textColor,
            fontSize:
              b.kind === 'text' && b.role === 'title'
                ? '42px'
                : b.kind === 'text' && b.role === 'subtitle'
                  ? '26px'
                  : '24px',
            fontWeight: b.kind === 'text' && b.role === 'title' && !b.plainTitle ? 700 : 400,
            lineHeight: 1.35,
            fontFamily: themeSpec.fontFamily,
            overflow: 'visible',
            ...(b.kind === 'text' && (b.valign === 'middle' || b.valign === 'bottom')
              ? {
                  display: 'flex',
                  flexDirection: 'column' as const,
                  justifyContent: b.valign === 'bottom' ? 'flex-end' : 'center',
                }
              : {}),
          }}
        >
          {b.kind === 'text' && b.art ? <ArtShape box={b} /> : null}
          {b.kind === 'text' ? (
            <div
              className="pf-slide-html"
              dangerouslySetInnerHTML={{
                __html: slideHtmlForDisplay(b.html.split(SLIDE_NUMBER_TOKEN).join(String(slideNumber))),
              }}
            />
          ) : b.kind === 'shape' ? (
            <SlideShapeSvg box={b} />
          ) : b.kind === 'image' ? (
            <SlideImageView box={b} className="w-full h-full object-contain pointer-events-none select-none" />
          ) : (
            <SlideObject box={b} />
          )}
        </div>
      ))}
    </div>
  );
};

type ShapeStylePatch = { fillColor?: string; strokeColor?: string; strokeWidth?: number };

export interface SlidesWorkspaceProps {
  initialFilePath?: string;
  initialFileName?: string;
  initialDeck?: SlideDeck;
  initialWarnings?: string[];
  initialDocId?: string;
  initialDirty?: boolean;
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

/** Miniatura unui slide. Se redesenează doar când se schimbă slide-ul ei, nu la fiecare trecere între slide-uri. */
const ThumbContent = React.memo(function ThumbContent({
  slide,
  number,
  themeSpec,
  slideHeight,
  scale,
}: {
  slide: SlideDeck['slides'][number];
  number: number;
  themeSpec: (typeof SLIDE_THEMES)[keyof typeof SLIDE_THEMES];
  slideHeight: number;
  scale: number;
}) {
  return (
      <div
        style={{
          width: `${SLIDE_WIDTH}px`,
          height: `${slideHeight}px`,
          transform: `scale(${scale})`,
          transformOrigin: 'top left',
          pointerEvents: 'none',
          position: 'relative',
        }}
      >
        <SlideBackdropLayer slide={slide} slideNumber={number} themeSpec={themeSpec} slideHeight={slideHeight} />
        {slide.boxes
          .filter((b) => b.kind !== 'text' || b.fillColor || b.strokeColor || b.art || !isSlideTextEmpty(b.html))
          .map((b) => (
          <div
            key={b.id}
            className={b.kind === 'text' ? textBoxWrapClass(b).trim() || undefined : undefined}
            style={{
              position: 'absolute',
              left: `${b.x}px`,
              top: `${b.y}px`,
              width: `${b.w}px`,
              height: `${b.h}px`,
              transform: boxTransform(b),
              color: b.kind === 'text' && b.role === 'title' ? themeSpec.titleColor : themeSpec.textColor,
              fontSize: b.kind === 'text' && b.role === 'title' ? '40px' : '24px',
              overflow: b.kind === 'text' && b.showOverflow ? 'visible' : 'hidden',
              ...(b.kind === 'text'
                ? { padding: textBoxPadding(b), ...textBoxLookStyle(b), ...textBoxTypeStyle(b) }
                : {}),
              ...(b.kind === 'text' && (b.valign === 'middle' || b.valign === 'bottom')
                ? {
                    display: 'flex',
                    flexDirection: 'column' as const,
                    justifyContent: b.valign === 'bottom' ? 'flex-end' : 'center',
                  }
                : {}),
            }}
          >
            {b.kind === 'text' && b.art ? <ArtShape box={b} /> : null}
            {b.kind === 'text' ? (
              <div className="pf-slide-html" dangerouslySetInnerHTML={{ __html: slideHtmlForDisplay(b.html) }} />
            ) : b.kind === 'shape' ? (
              <SlideShapeSvg box={b} />
            ) : (
              <SlideObject box={b} />
            )}
          </div>
        ))}
      </div>
  );
});

export const SlidesWorkspace: React.FC<SlidesWorkspaceProps> = ({
  initialFilePath,
  initialFileName,
  initialDeck,
  initialWarnings,
  initialDocId,
  initialDirty,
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
  const [deck, setDeck] = useState<SlideDeck>(() => initialDeck ?? createDefaultDeck());
  const [filePath, setFilePath] = useState<string | undefined>(initialFilePath);
  const [fileName, setFileName] = useState<string>(
    initialFileName ?? initialDeck?.title ?? 'Prezentare fără titlu.pptx',
  );
  const [warnings, setWarnings] = useState<string[]>(initialWarnings ?? []);
  /** File written in this session: it holds only what the deck holds, so there is nothing to lose. */
  const savedPathRef = useRef<string | undefined>(undefined);
  const [importedWithWarnings, setImportedWithWarnings] = useState<boolean>(
    Boolean(initialFilePath && !initialDirty && (initialWarnings?.length ?? 0) > 0),
  );
  const [activeIndex, setActiveIndex] = useState<number>(0);
  const [selectedBoxId, setSelectedBoxId] = useState<string | null>(null);
  const [activeEditor, setActiveEditor] = useState<Editor | null>(null);
  const [isDirty, setIsDirty] = useState<boolean>(Boolean(initialDirty));
  const [boardScale, setBoardScale] = useState<number>(0.65);
  const [dragSlideIdx, setDragSlideIdx] = useState<number | null>(null);
  const [presenting, setPresenting] = useState<boolean>(false);
  const [presentDirection, setPresentDirection] = useState<'init' | 'forward' | 'backward'>('init');
  const [presentScale, setPresentScale] = useState<number>(1);
  const [prevPresentIndex, setPrevPresentIndex] = useState<number | null>(null);
  const [presentEnded, setPresentEnded] = useState<boolean>(false);
  const [deleteUndoNotice, setDeleteUndoNotice] = useState<string | null>(null);
  const [printingPdf, setPrintingPdf] = useState<boolean>(false);
  const [notesVisible, setNotesVisible] = useState<boolean>(
    () => window.localStorage.getItem(NOTES_VISIBLE_KEY) !== '0',
  );
  const [presentNotes, setPresentNotes] = useState<boolean>(false);
  const [presentNotesPx, setPresentNotesPx] = useState<number>(0);
  const notesSessionRef = useRef<{ slideId: string; at: number; depth: number } | null>(null);
  const imageMapRef = useRef<Map<string, string>>(new Map());
  const colorSessionRef = useRef<string | null>(null);
  const nudgeRef = useRef<{ id: string; at: number; depth: number } | null>(null);
  const savedDeckKeyRef = useRef<string | null | undefined>(undefined);
  if (savedDeckKeyRef.current === undefined) {
    savedDeckKeyRef.current = initialDirty
      ? null
      : JSON.stringify(stripDeckImages(deck, imageMapRef.current));
  }
  const thumbRefs = useRef<Map<string, HTMLDivElement>>(new Map());
  const historyRef = useRef<{
    past: { deck: SlideDeck; activeIndex: number }[];
    future: { deck: SlideDeck; activeIndex: number }[];
  }>({ past: [], future: [] });
  const [historyCounts, setHistoryCounts] = useState<{ past: number; future: number }>({
    past: 0,
    future: 0,
  });

  const stageRef = useRef<HTMLDivElement | null>(null);
  const isDark = theme === 'dark';
  const themeSpec = SLIDE_THEMES[deck.themeId] ?? SLIDE_THEMES['classic-blue'];
  const currentSlide: SlideItem | undefined = deck.slides[activeIndex] ?? deck.slides[0];
  // Lățimea e mereu 1280; înălțimea urmează fișierul (720 la 16:9, 960 la 4:3).
  const slideH = deck.size?.h ?? SLIDE_HEIGHT;
  // Miniatura are 172 px lățime; un slide mai înalt decât lat se încadrează în 172 px înălțime.
  const thumbScale = slideH > SLIDE_WIDTH ? 172 / slideH : 0.134;

  const deckRef = useRef(deck);
  deckRef.current = deck;
  const handleSaveRef = useRef<() => Promise<boolean>>(async () => false);

  const { docIdRef, syncDocIdForPath, confirmBeforeDiscard } = useDocumentLifecycle({
    kind: 'slides',
    fileName,
    filePath,
    initialDocId,
    isDirty,
    autoSaveEnabled,
    autosaveDeps: [deck],
    serializeAutosave: () => ({ data: JSON.stringify(deckRef.current) }),
    onSave: () => handleSaveRef.current(),
    registerLeaveGuard,
  });

  const handleSave = useCallback(
    async (saveAs = false): Promise<boolean> => {
      if (!saveAs && filePath && savedPathRef.current !== filePath) {
        const choice = await window.patrufoi.confirmOverwriteImported(
          fileName,
          filePath,
          importedWithWarnings,
        );
        if (choice === 'cancel') return false;
        if (choice === 'copy') return handleSave(true);
      }
      const res = saveAs
        ? await window.patrufoi.slidesSaveAs({ filePath, deck })
        : await window.patrufoi.slidesSave({ filePath, deck });
      if (res.canceled) return false;
      if (res.error || !res.filePath) {
        onNotifyError?.(`Nu s-a salvat. ${res.error ?? 'Eroare necunoscută.'}`);
        return false;
      }
      setFilePath(res.filePath);
      setFileName(res.fileName ?? res.filePath.split(/[\\/]/).pop() ?? fileName);
      savedDeckKeyRef.current = JSON.stringify(stripDeckImages(deck, imageMapRef.current));
      // Ce s-a modificat cât a durat scrierea nu e în fișier: prezentarea rămâne nesalvată.
      const editedMeanwhile = deckRef.current !== deck;
      if (!editedMeanwhile) setIsDirty(false);
      savedPathRef.current = res.filePath;
      setImportedWithWarnings(false);
      setWarnings([]);
      await syncDocIdForPath(res.filePath, true);
      if (!editedMeanwhile) void window.patrufoi.clearAutosave(docIdRef.current);
      onFileChanged?.();
      onNotifySaved?.(`Salvat: ${res.fileName ?? 'Prezentare.pptx'}`, res.filePath);
      return !editedMeanwhile;
    },
    [
      importedWithWarnings,
      filePath,
      deck,
      fileName,
      onFileChanged,
      onNotifySaved,
      onNotifyError,
      syncDocIdForPath,
      docIdRef,
    ],
  );
  handleSaveRef.current = () => handleSave(false);

  const handleOpen = useCallback(async () => {
    if (!(await confirmBeforeDiscard())) return;
    const res = await window.patrufoi.openFileDialog('slides');
    if (res.error) onNotifyError?.(res.error);
    if (res.canceled || res.error || !res.deck) return;
    await syncDocIdForPath(res.filePath);
    setDeck(res.deck);
    setFilePath(res.filePath);
    setFileName(res.fileName ?? res.deck.title ?? 'Prezentare.pptx');
    const nextWarnings = res.warnings ?? [];
    setWarnings(nextWarnings);
    savedPathRef.current = undefined;
    setImportedWithWarnings(Boolean(res.filePath && nextWarnings.length > 0));
    savedDeckKeyRef.current = JSON.stringify(stripDeckImages(res.deck, imageMapRef.current));
    void downscaleDeckImages(res.deck, imageMapRef.current).then((optimized) => {
      if (optimized) {
        savedDeckKeyRef.current = JSON.stringify(stripDeckImages(optimized, imageMapRef.current));
        setDeck(optimized);
      }
    });
    setActiveIndex(0);
    setSelectedBoxId(null);
    setActiveEditor(null);
    historyRef.current = { past: [], future: [] };
    setHistoryCounts({ past: 0, future: 0 });
    setIsDirty(false);
    onFileChanged?.();
  }, [isDirty, fileName, handleSave, onFileChanged]);

  useEffect(() => {
    if (!deleteUndoNotice) return;
    const timer = window.setTimeout(() => setDeleteUndoNotice(null), 8000);
    return () => window.clearTimeout(timer);
  }, [deleteUndoNotice]);

  const pushHistorySnapshot = useCallback(
    (snapshotDeck: SlideDeck, snapshotIdx: number) => {
      setDeleteUndoNotice(null);
      const stripped = stripDeckImages(structuredClone(snapshotDeck), imageMapRef.current);
      const nextPast = [
        ...historyRef.current.past,
        { deck: stripped, activeIndex: snapshotIdx },
      ].slice(-25);
      historyRef.current = { past: nextPast, future: [] };
      setHistoryCounts({ past: nextPast.length, future: 0 });
    },
    [],
  );

  const handleUndo = useCallback(() => {
    const { past, future } = historyRef.current;
    if (past.length === 0) return;
    const prevSnap = past[past.length - 1];
    const nextPast = past.slice(0, -1);
    const nextFuture = [
      ...future,
      { deck: stripDeckImages(structuredClone(deck), imageMapRef.current), activeIndex },
    ].slice(-25);
    historyRef.current = { past: nextPast, future: nextFuture };
    setHistoryCounts({ past: nextPast.length, future: nextFuture.length });
    const restoredDeck = hydrateDeckImages(prevSnap.deck, imageMapRef.current);
    setDeck(restoredDeck);
    setActiveIndex(Math.max(0, Math.min(prevSnap.activeIndex, restoredDeck.slides.length - 1)));
    setSelectedBoxId(null);
    setActiveEditor(null);
    setDeleteUndoNotice(null);
    const restoredKey = JSON.stringify(prevSnap.deck);
    setIsDirty(!savedDeckKeyRef.current || restoredKey !== savedDeckKeyRef.current);
  }, [deck, activeIndex]);

  const handleRedo = useCallback(() => {
    const { past, future } = historyRef.current;
    if (future.length === 0) return;
    const nextSnap = future[future.length - 1];
    const nextFuture = future.slice(0, -1);
    const nextPast = [
      ...past,
      { deck: stripDeckImages(structuredClone(deck), imageMapRef.current), activeIndex },
    ].slice(-25);
    historyRef.current = { past: nextPast, future: nextFuture };
    setHistoryCounts({ past: nextPast.length, future: nextFuture.length });
    const restoredDeck = hydrateDeckImages(nextSnap.deck, imageMapRef.current);
    setDeck(restoredDeck);
    setActiveIndex(Math.max(0, Math.min(nextSnap.activeIndex, restoredDeck.slides.length - 1)));
    setSelectedBoxId(null);
    setActiveEditor(null);
    setDeleteUndoNotice(null);
    const restoredKey = JSON.stringify(nextSnap.deck);
    setIsDirty(!savedDeckKeyRef.current || restoredKey !== savedDeckKeyRef.current);
  }, [deck, activeIndex]);

  const updateSlideBoxes = useCallback(
    (updater: (boxes: SlideBox[]) => SlideBox[]) => {
      setDeck((prev) => {
        const slides = prev.slides.map((sl, idx) =>
          idx === activeIndex ? { ...sl, boxes: updater(sl.boxes) } : sl,
        );
        return { ...prev, slides };
      });
      setIsDirty(true);
    },
    [activeIndex],
  );

  // Ștergerea unei casete (buton sau Delete) e un pas de Undo.
  const deleteBox = useCallback(
    (id: string) => {
      pushHistorySnapshot(deck, activeIndex);
      updateSlideBoxes((boxes) => boxes.filter((b) => b.id !== id));
      setSelectedBoxId(null);
      setActiveEditor(null);
    },
    [deck, activeIndex, pushHistorySnapshot, updateSlideBoxes],
  );

  useEffect(() => {
    const onShortcut = (e: KeyboardEvent) => {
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
      if (
        e.altKey &&
        !e.ctrlKey &&
        !e.metaKey &&
        !e.getModifierState('AltGraph') &&
        activeEditor?.isFocused
      ) {
        const entry = RO_DIACRITIC_SHORTCUTS[e.code];
        if (entry) {
          e.preventDefault();
          activeEditor.chain().focus().insertContent(e.shiftKey ? entry.upper : entry.lower).run();
          return;
        }
      }
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.isContentEditable)
      ) {
        return;
      }
      if (mod && !e.shiftKey && key === 'z') {
        e.preventDefault();
        handleUndo();
      } else if (mod && (key === 'y' || (e.shiftKey && key === 'z'))) {
        e.preventDefault();
        handleRedo();
      } else if (!mod && !presenting && selectedBoxId) {
        if (e.key === 'Delete' || e.key === 'Backspace') {
          e.preventDefault();
          deleteBox(selectedBoxId);
        } else if (
          e.key === 'ArrowLeft' ||
          e.key === 'ArrowRight' ||
          e.key === 'ArrowUp' ||
          e.key === 'ArrowDown'
        ) {
          e.preventDefault();
          // Apăsările una după alta sunt un singur pas de Undo.
          const last = nudgeRef.current;
          const now = Date.now();
          const depth = historyRef.current.past.length;
          if (!last || last.id !== selectedBoxId || last.depth !== depth || now - last.at > 1000) {
            pushHistorySnapshot(deck, activeIndex);
          }
          nudgeRef.current = { id: selectedBoxId, at: now, depth: historyRef.current.past.length };
          const step = e.shiftKey ? 1 : 8;
          const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
          const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
          updateSlideBoxes((boxes) =>
            boxes.map((b) => {
              if (b.id !== selectedBoxId) return b;
              const limits = moveLimits(b, SLIDE_WIDTH, slideH);
              return {
                ...b,
                x: Math.max(limits.minX, Math.min(limits.maxX, b.x + dx)),
                y: Math.max(limits.minY, Math.min(limits.maxY, b.y + dy)),
              };
            }),
          );
        }
      }
    };
    window.addEventListener('keydown', onShortcut);
    return () => window.removeEventListener('keydown', onShortcut);
  }, [handleSave, handleOpen, handleUndo, handleRedo, activeEditor, presenting, selectedBoxId, updateSlideBoxes, deleteBox, slideH]);

  useEffect(() => {
    const el = stageRef.current;
    if (!el) return;
    const updateScale = () => {
      const availW = Math.max(240, el.clientWidth - 48);
      const availH = Math.max(180, el.clientHeight - 68);
      const next = Math.min(availW / SLIDE_WIDTH, availH / slideH, 1.15);
      // Pragul de jos nu lasă un slide înalt să iasă din fereastră.
      setBoardScale(Math.max(Math.min(0.2, 144 / slideH), next));
    };
    updateScale();
    const ro = new ResizeObserver(updateScale);
    ro.observe(el);
    return () => ro.disconnect();
  }, [slideH]);

  const handleAddSlide = () => {
    pushHistorySnapshot(deck, activeIndex);
    const inherited = pickBackdropForNewSlide(deck, activeIndex);
    const nextSlide = inherited
      ? { ...createSlideFromLayout('title-body', slideH), ...inherited }
      : createSlideFromLayout('title-body', slideH);
    setDeck((prev) => {
      const copy = [...prev.slides];
      copy.splice(activeIndex + 1, 0, nextSlide);
      return { ...prev, slides: copy };
    });
    setActiveIndex((idx) => idx + 1);
    setSelectedBoxId(null);
    setActiveEditor(null);
    setIsDirty(true);
  };

  const handleDeleteSlide = (idx: number) => {
    if (deck.slides.length <= 1) return;
    pushHistorySnapshot(deck, activeIndex);
    setDeck((prev) => ({
      ...prev,
      slides: prev.slides.filter((_, i) => i !== idx),
    }));
    setActiveIndex((cur) => Math.max(0, Math.min(cur, deck.slides.length - 2)));
    setSelectedBoxId(null);
    setActiveEditor(null);
    setDeleteUndoNotice(`Slide-ul ${idx + 1} a fost șters.`);
    setIsDirty(true);
  };

  const handleDuplicateSlide = (idx: number) => {
    const source = deck.slides[idx];
    if (!source) return;
    pushHistorySnapshot(deck, activeIndex);
    const copy = duplicateSlideItem(source);
    setDeck((prev) => {
      const next = [...prev.slides];
      next.splice(idx + 1, 0, copy);
      return { ...prev, slides: next };
    });
    setActiveIndex(idx + 1);
    setSelectedBoxId(null);
    setActiveEditor(null);
    setIsDirty(true);
  };

  const handleMoveSlide = (fromIdx: number, toIdx: number) => {
    if (toIdx < 0 || toIdx >= deck.slides.length || fromIdx === toIdx) return;
    pushHistorySnapshot(deck, activeIndex);
    setDeck((prev) => {
      const next = [...prev.slides];
      const [moved] = next.splice(fromIdx, 1);
      next.splice(toIdx, 0, moved);
      return { ...prev, slides: next };
    });
    setActiveIndex(toIdx);
    setSelectedBoxId(null);
    setActiveEditor(null);
    setIsDirty(true);
  };

  const handleChangeLayout = (layout: SlideLayoutKind) => {
    pushHistorySnapshot(deck, activeIndex);
    const templateSlide = createSlideFromLayout(layout, slideH);
    setDeck((prev) => ({
      ...prev,
      slides: prev.slides.map((sl, idx) =>
        idx === activeIndex
          ? {
              ...templateSlide,
              id: sl.id,
              ...(sl.transition ? { transition: sl.transition } : {}),
              ...(sl.notes ? { notes: sl.notes } : {}),
            }
          : sl,
      ),
    }));
    setSelectedBoxId(null);
    setActiveEditor(null);
    setIsDirty(true);
  };

  const handleChangeTheme = (themeId: SlideThemeId) => {
    pushHistorySnapshot(deck, activeIndex);
    setDeck((prev) => ({ ...prev, themeId }));
    setIsDirty(true);
  };

  useEffect(() => {
    window.getSelection()?.removeAllRanges();
    const id = deck.slides[activeIndex]?.id;
    if (id) {
      thumbRefs.current.get(id)?.scrollIntoView({ block: 'nearest', behavior: 'auto' });
    }
  }, [activeIndex, deck.slides.length]);

  const handleChangeTransition = (transition: SlideTransitionKind) => {
    pushHistorySnapshot(deck, activeIndex);
    setDeck((prev) => ({
      ...prev,
      slides: prev.slides.map((sl, idx) => {
        if (idx !== activeIndex) return sl;
        if (transition === 'none') {
          const { transition: _removed, transitionDuration: _dur, ...rest } = sl;
          return rest;
        }
        return { ...sl, transition, transitionDuration: sl.transitionDuration ?? 0.7 };
      }),
    }));
    setIsDirty(true);
  };

  const handleChangeTransitionDuration = (duration: number) => {
    pushHistorySnapshot(deck, activeIndex);
    setDeck((prev) => ({
      ...prev,
      slides: prev.slides.map((sl, idx) =>
        idx === activeIndex ? { ...sl, transitionDuration: duration } : sl,
      ),
    }));
    setIsDirty(true);
  };

  const handleApplyTransitionToAll = () => {
    if (deck.slides.length <= 1) return;
    pushHistorySnapshot(deck, activeIndex);
    const curTransition = currentSlide?.transition ?? 'none';
    const curDur = currentSlide?.transitionDuration ?? 0.7;
    setDeck((prev) => ({
      ...prev,
      slides: prev.slides.map((sl) => {
        if (curTransition === 'none') {
          const { transition: _removed, transitionDuration: _dur, ...rest } = sl;
          return rest;
        }
        return { ...sl, transition: curTransition, transitionDuration: curDur };
      }),
    }));
    setIsDirty(true);
  };

  const exitPresentation = useCallback(() => {
    setPresenting(false);
    setPresentEnded(false);
    setPrevPresentIndex(null);
    void window.patrufoi.setFullScreen(false);
  }, []);

  const enterPresentation = useCallback((fromStart = false) => {
    setSelectedBoxId(null);
    setActiveEditor(null);
    if (fromStart) setActiveIndex(0);
    setPresentDirection('init');
    setPresentEnded(false);
    setPrevPresentIndex(null);
    setPresentNotes(false);
    setPresenting(true);
    void window.patrufoi.setFullScreen(true);
  }, []);

  const goPresentNext = useCallback(() => {
    if (presentEnded) {
      exitPresentation();
      return;
    }
    if (activeIndex >= deck.slides.length - 1) {
      setPrevPresentIndex(null);
      setPresentEnded(true);
      return;
    }
    setPrevPresentIndex(activeIndex);
    setPresentDirection('forward');
    setActiveIndex(activeIndex + 1);
  }, [presentEnded, exitPresentation, activeIndex, deck.slides.length]);

  const goPresentPrev = useCallback(() => {
    if (presentEnded) {
      setPresentEnded(false);
      setPrevPresentIndex(null);
      setPresentDirection('backward');
      return;
    }
    if (activeIndex <= 0) return;
    setPrevPresentIndex(null);
    setPresentDirection('backward');
    setActiveIndex(activeIndex - 1);
  }, [presentEnded, activeIndex]);

  useEffect(() => {
    if (prevPresentIndex === null) return;
    const durMs = Math.round(((deck.slides[activeIndex]?.transitionDuration ?? 0.7) * 1000)) + 150;
    const timer = window.setTimeout(() => setPrevPresentIndex(null), durMs);
    return () => window.clearTimeout(timer);
  }, [prevPresentIndex, activeIndex, deck.slides]);

  useEffect(() => {
    if (!presenting) return;
    const syncScale = () => {
      // Banda notelor ia din înălțime, ca să nu acopere slide-ul.
      const band = presentNotes ? Math.round(window.innerHeight * 0.24) : 0;
      setPresentNotesPx(band);
      setPresentScale(Math.min(window.innerWidth / SLIDE_WIDTH, (window.innerHeight - band) / slideH));
    };
    syncScale();
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        exitPresentation();
      } else if ((e.key === 'n' || e.key === 'N') && !e.ctrlKey && !e.metaKey && !e.altKey) {
        e.preventDefault();
        setPresentNotes((v) => !v);
      } else if (
        e.key === 'ArrowRight' ||
        e.key === 'ArrowDown' ||
        e.key === 'PageDown' ||
        e.key === ' ' ||
        e.key === 'Enter'
      ) {
        e.preventDefault();
        goPresentNext();
      } else if (
        e.key === 'ArrowLeft' ||
        e.key === 'ArrowUp' ||
        e.key === 'PageUp' ||
        e.key === 'Backspace' ||
        e.key === 'p' ||
        e.key === 'P'
      ) {
        e.preventDefault();
        goPresentPrev();
      } else if (e.key === 'Home') {
        e.preventDefault();
        setPresentEnded(false);
        setPrevPresentIndex(null);
        setPresentDirection('backward');
        setActiveIndex(0);
      } else if (e.key === 'End') {
        e.preventDefault();
        setPresentEnded(false);
        setPrevPresentIndex(null);
        setPresentDirection('forward');
        setActiveIndex(Math.max(0, deck.slides.length - 1));
      }
    };
    let lastWheelAt = 0;
    const onWheel = (e: WheelEvent) => {
      // Rotița peste note le derulează.
      if ((e.target as Element | null)?.closest?.('[data-pf-notes-band]')) return;
      e.preventDefault();
      const now = Date.now();
      if (now - lastWheelAt < 300 || Math.abs(e.deltaY) < 1) return;
      lastWheelAt = now;
      if (e.deltaY > 0) goPresentNext();
      else goPresentPrev();
    };
    window.addEventListener('resize', syncScale);
    window.addEventListener('keydown', onKey);
    window.addEventListener('wheel', onWheel, { passive: false });
    return () => {
      window.removeEventListener('resize', syncScale);
      window.removeEventListener('keydown', onKey);
      window.removeEventListener('wheel', onWheel);
    };
  }, [presenting, presentNotes, goPresentNext, goPresentPrev, exitPresentation, deck.slides.length, slideH]);

  useEffect(() => {
    if (presenting) return;
    const onPresentShortcut = (e: KeyboardEvent) => {
      if (e.key !== 'F5' || e.ctrlKey || e.metaKey || e.altKey) return;
      e.preventDefault();
      enterPresentation(!e.shiftKey);
    };
    window.addEventListener('keydown', onPresentShortcut);
    return () => window.removeEventListener('keydown', onPresentShortcut);
  }, [presenting, enterPresentation]);

  const handleExportPdf = async () => {
    setPrintingPdf(true);
    await new Promise<void>((resolve) =>
      requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
    );
    try {
      const res = await window.patrufoi.slidesExportPdf(fileName);
      if (res.error) onNotifyError?.(`Nu s-a creat PDF-ul. ${res.error}`);
      if (res.canceled || res.error || !res.filePath) return;
      onNotifySaved?.(`PDF salvat: ${res.fileName ?? 'Prezentare.pdf'}`, res.filePath);
    } finally {
      setPrintingPdf(false);
    }
  };

  const handleSendToTeacher = async () => {
    setPrintingPdf(true);
    await new Promise<void>((resolve) =>
      requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
    );
    try {
      const res = await window.patrufoi.slidesExportPdf(fileName);
      if (res.error) onNotifyError?.(`Nu s-a creat PDF-ul. ${res.error}`);
      if (res.canceled || res.error || !res.filePath) return;
      await window.patrufoi.showItemInFolder(res.filePath);
      onNotifySaved?.(`Pregătit pentru profesor: ${res.fileName ?? 'Prezentare.pdf'}`, res.filePath);
    } finally {
      setPrintingPdf(false);
    }
  };

  const toggleNotes = () => {
    window.localStorage.setItem(NOTES_VISIBLE_KEY, notesVisible ? '0' : '1');
    setNotesVisible(!notesVisible);
  };

  const handleChangeNotes = (value: string) => {
    if (!currentSlide) return;
    const session = notesSessionRef.current;
    const now = Date.now();
    // Un pas de Undo pe o repriză de tastare, nu pe literă.
    if (
      !session ||
      session.slideId !== currentSlide.id ||
      session.depth !== historyRef.current.past.length ||
      now - session.at > NOTES_UNDO_PAUSE_MS
    ) {
      pushHistorySnapshot(deck, activeIndex);
    }
    notesSessionRef.current = { slideId: currentSlide.id, at: now, depth: historyRef.current.past.length };
    setDeck((prev) => ({
      ...prev,
      slides: prev.slides.map((sl) => {
        if (sl.id !== currentSlide.id) return sl;
        if (value) return { ...sl, notes: value };
        const { notes: _removed, ...rest } = sl;
        return rest;
      }),
    }));
    setIsDirty(true);
  };

  const handleNotesKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    const key = e.key.toLowerCase();
    if ((e.ctrlKey || e.metaKey) && (key === 'z' || key === 'y')) {
      e.preventDefault();
      notesSessionRef.current = null;
      if (key === 'y' || e.shiftKey) handleRedo();
      else handleUndo();
      return;
    }
    if (e.altKey && !e.ctrlKey && !e.metaKey && !e.getModifierState('AltGraph')) {
      const entry = RO_DIACRITIC_SHORTCUTS[e.code];
      if (entry) {
        e.preventDefault();
        document.execCommand('insertText', false, e.shiftKey ? entry.upper : entry.lower);
      }
    }
  };

  const handleAddTextBox = () => {
    pushHistorySnapshot(deck, activeIndex);
    const box = createTextBox({
      x: 160 + (currentSlide?.boxes.length ?? 0) * 24,
      y: 220 + (currentSlide?.boxes.length ?? 0) * 20,
      w: 520,
      h: 160,
    });
    updateSlideBoxes((boxes) => [...boxes, box]);
    setSelectedBoxId(box.id);
  };

  const handleAddImage = async (targetSlotId?: string) => {
    const res = await window.patrufoi.pickImageAsDataUrl();
    if (res.canceled || !res.dataUrl) return;
    const processed = await downscaleDataUrl(res.dataUrl, 1920);
    pushHistorySnapshot(deck, activeIndex);

    const existingBoxes = currentSlide?.boxes ?? [];
    const freeSlot = targetSlotId
      ? existingBoxes.find((b) => b.id === targetSlotId && b.kind === 'image')
      : existingBoxes.find((b) => b.kind === 'image' && !b.src);

    if (freeSlot && freeSlot.kind === 'image') {
      const fitted = fitImageBoxDimensions(processed.naturalWidth, processed.naturalHeight, {
        x: freeSlot.x,
        y: freeSlot.y,
        w: freeSlot.w,
        h: freeSlot.h,
      });
      imageMapRef.current.set(freeSlot.id, processed.dataUrl);
      updateSlideBoxes((boxes) =>
        boxes.map((b) =>
          b.id === freeSlot.id
            ? { ...b, src: processed.dataUrl, ...fitted }
            : b,
        ),
      );
      setSelectedBoxId(freeSlot.id);
      setActiveEditor(null);
      return;
    }

    const maxW = Math.round(SLIDE_WIDTH * 0.6);
    const maxH = Math.round(slideH * 0.7);
    const fitted = fitImageBoxDimensions(processed.naturalWidth, processed.naturalHeight, {
      x: Math.round((SLIDE_WIDTH - maxW) / 2),
      y: Math.round((slideH - maxH) / 2),
      w: maxW,
      h: maxH,
    });
    const box = createImageBox(processed.dataUrl, fitted);
    imageMapRef.current.set(box.id, processed.dataUrl);
    updateSlideBoxes((boxes) => [...boxes, box]);
    setSelectedBoxId(box.id);
    setActiveEditor(null);
  };

  const handleAddShape = (shape: SlideShapeKind) => {
    pushHistorySnapshot(deck, activeIndex);
    const w = shape === 'line' || shape === 'arrow' ? 320 : 240;
    const h = shape === 'line' || shape === 'arrow' ? 60 : 180;
    const pos = findFreeShapePosition(currentSlide?.boxes ?? [], w, h, slideH);
    const box = createShapeBox(shape, themeSpec.accentColor || '#0b57d0', pos);
    updateSlideBoxes((boxes) => [...boxes, box]);
    setSelectedBoxId(box.id);
    setActiveEditor(null);
  };

  const handleReturnHome = async () => {
    if (!(await confirmBeforeDiscard())) return;
    onBackHome();
  };

  const handleFixDiacritics = useCallback(() => {
    let totalFixed = 0;
    const fixNotes = (notes: string) => {
      const { text, count } = fixCedillaDiacriticsWithCount(notes);
      totalFixed += count;
      return text;
    };
    const nextSlides = deck.slides.map((slide) => ({
      ...slide,
      ...(slide.notes ? { notes: fixNotes(slide.notes) } : {}),
      boxes: slide.boxes.map((box) => {
        if (box.kind === 'table') {
          let found = 0;
          const rows = box.rows.map((row) => ({
            ...row,
            cells: row.cells.map((cell) => {
              const { text, count } = fixCedillaDiacriticsWithCount(cell.html);
              found += count;
              return count > 0 ? { ...cell, html: text } : cell;
            }),
          }));
          totalFixed += found;
          return found > 0 ? { ...box, rows } : box;
        }
        if (box.kind !== 'text') return box;
        const { text, count } = fixCedillaDiacriticsWithCount(box.html);
        if (count > 0) {
          totalFixed += count;
          return { ...box, html: text };
        }
        return box;
      }),
    }));
    if (totalFixed > 0) {
      pushHistorySnapshot(deck, activeIndex);
      setDeck((prev) => ({ ...prev, slides: nextSlides }));
      setIsDirty(true);
      onNotifySaved?.(
        `Reparate ${totalFixed} ${totalFixed === 1 ? 'diacritică' : 'diacritice'} (sedilă → virgulă).`,
        '',
      );
    } else {
      onNotifySaved?.('Toate diacriticele sunt deja corecte.', '');
    }
  }, [deck, activeIndex, pushHistorySnapshot, onNotifySaved]);

  const btnCls = (active = false) =>
    `p-1.5 rounded text-xs inline-flex items-center gap-1 transition cursor-pointer ${
      active
        ? 'bg-accent/12 text-accent font-medium'
        : 'text-ink-2 hover:text-ink hover:bg-surface-2'
    }`;

  return (
    <div data-module="slides" className="h-full flex flex-col bg-app text-ink">
      {/* Top toolbar (2 clean rows so controls never overlap) */}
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
              data-testid="pf-slide-templates-btn"
              className={btnCls()}
              title="Nou din șablon"
              aria-label="Nou din șablon"
            >
              <LayoutTemplate className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => void handleOpen()}
              data-testid="pf-slide-open-btn"
              className={btnCls()}
              title="Deschide prezentare (.pptx)"
            >
              <FolderOpen className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => void handleSave(false)}
              data-testid="pf-slide-save-btn"
              className={btnCls()}
              title="Salvează .pptx (Ctrl+S)"
            >
              <Save className="w-4 h-4" />
            </button>
            <button
              type="button"
              data-testid="pf-slide-undo-btn"
              disabled={historyCounts.past === 0}
              onClick={handleUndo}
              className={`${btnCls()} disabled:opacity-35`}
              title="Anulează (Ctrl+Z)"
            >
              <Undo2 className="w-4 h-4" />
            </button>
            <button
              type="button"
              data-testid="pf-slide-redo-btn"
              disabled={historyCounts.future === 0}
              onClick={handleRedo}
              className={`${btnCls()} disabled:opacity-35`}
              title="Refă (Ctrl+Y)"
            >
              <Redo2 className="w-4 h-4" />
            </button>
            <img
              src={isDark ? iconSlidesDark : iconSlidesLight}
              alt={MODULE_NAMES.slides.full}
              title={MODULE_NAMES.slides.full}
              className="w-5 h-5 shrink-0"
            />
            <span className="text-sm font-medium truncate max-w-[220px]" title={filePath ?? fileName}>
              {fileName}
            </span>
            {isDirty && (
              <span className="text-[11px] font-medium text-amber-600 dark:text-amber-400 shrink-0">
                ● Nesalvat
              </span>
            )}
          </div>

          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={() => enterPresentation(false)}
              data-testid="pf-slide-present-btn"
              className="px-2.5 py-1 rounded text-xs font-medium bg-accent text-white hover:opacity-95 inline-flex items-center gap-1 cursor-pointer"
              title="Pornește prezentarea de la slide-ul curent (F5: de la început)"
            >
              <Play className="w-3.5 h-3.5" />
              <span>Prezintă</span>
            </button>
            <button
              type="button"
              onClick={() => void handleExportPdf()}
              data-testid="pf-slide-export-pdf-btn"
              className={btnCls()}
              title="Exportă prezentarea ca PDF (1 slide pe pagină)"
            >
              <Download className="w-4 h-4" />
              <span className="hidden xl:inline">Exportă PDF</span>
            </button>
            <button
              type="button"
              onClick={() => void handleSendToTeacher()}
              data-testid="pf-send-teacher-btn"
              className="px-2.5 py-1 rounded text-xs font-medium bg-accent/12 text-accent hover:bg-accent/20 inline-flex items-center gap-1 cursor-pointer"
              title="Exportă PDF și deschide folderul pentru predare"
            >
              <span>Trimite profesorului</span>
            </button>
            {onOpenHelp && (
              <button type="button" onClick={onOpenHelp} className={btnCls()} title="Ajutor rapid (F1)">
                <CircleHelp className="w-4 h-4" />
              </button>
            )}
            <button type="button" onClick={onToggleTheme} className={btnCls()} title="Schimbă tema">
              {isDark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
            </button>
          </div>
        </div>

        {/* Slide & box actions + formatting */}
        <div className="flex items-center gap-1 flex-wrap px-3 py-1">
          <button
            type="button"
            onClick={handleAddSlide}
            data-testid="pf-add-slide-btn"
            className={btnCls()}
            title="Adaugă slide nou"
          >
            <Plus className="w-4 h-4" />
            <span>Slide nou</span>
          </button>
          <button
            type="button"
            onClick={handleAddTextBox}
            data-testid="pf-add-textbox-btn"
            className={btnCls()}
            title="Inserează casetă de text"
          >
            <Type className="w-4 h-4" />
            <span>Casetă text</span>
          </button>
          <button
            type="button"
            onClick={() => void handleAddImage()}
            data-testid="pf-add-slide-image-btn"
            className={btnCls()}
            title="Inserează imagine din calculator"
          >
            <ImageIcon className="w-4 h-4" />
            <span>Imagine</span>
          </button>
          <button
            type="button"
            onClick={() => handleAddShape('rect')}
            data-testid="pf-add-shape-rect-btn"
            className={btnCls()}
            title="Inserează dreptunghi"
          >
            <Square className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => handleAddShape('circle')}
            data-testid="pf-add-shape-circle-btn"
            className={btnCls()}
            title="Inserează cerc"
          >
            <Circle className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => handleAddShape('arrow')}
            data-testid="pf-add-shape-arrow-btn"
            className={btnCls()}
            title="Inserează săgeată"
          >
            <ArrowRight className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => handleAddShape('line')}
            data-testid="pf-add-shape-line-btn"
            className={btnCls()}
            title="Inserează linie"
          >
            <Minus className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-1" />

          <select
            data-testid="pf-slide-layout-select"
            value={currentSlide?.layout ?? 'title-body'}
            onChange={(e) => handleChangeLayout(e.target.value as SlideLayoutKind)}
            title="Layout slide curent"
            className="text-xs px-2 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          >
            {(Object.keys(SLIDE_LAYOUT_LABELS) as SlideLayoutKind[]).map((key) => (
              <option key={key} value={key}>
                {SLIDE_LAYOUT_LABELS[key]}
              </option>
            ))}
          </select>

          <select
            data-testid="pf-slide-theme-select"
            value={deck.themeId}
            onChange={(e) => handleChangeTheme(e.target.value as SlideThemeId)}
            title="Temă prezentare"
            className="text-xs px-2 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          >
            {Object.values(SLIDE_THEMES).map((t) => (
              <option key={t.id} value={t.id}>
                {t.name}
              </option>
            ))}
          </select>

          <select
            data-testid="pf-slide-transition-select"
            value={currentSlide?.transition ?? 'none'}
            onChange={(e) => handleChangeTransition(e.target.value as SlideTransitionKind)}
            title="Tranziție la intrarea în slide"
            className="text-xs px-2 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
          >
            <option value="none">Fără tranziție</option>
            <option value="fade">Estompare</option>
            <option value="push">Împingere</option>
            <option value="wipe">Ștergere</option>
            <option value="cover">Acoperire</option>
          </select>

          {(currentSlide?.transition ?? 'none') !== 'none' && (
            <select
              data-testid="pf-slide-transition-dur"
              value={String(currentSlide?.transitionDuration ?? 0.7)}
              onChange={(e) => handleChangeTransitionDuration(Number(e.target.value))}
              title="Durată tranziție"
              className="text-xs px-1.5 py-1 rounded border bg-surface border-line-strong text-ink focus:outline-none focus:border-accent"
            >
              <option value="0.3">0,3 s</option>
              <option value="0.7">0,7 s</option>
              <option value="1.5">1,5 s</option>
            </select>
          )}

          <button
            type="button"
            data-testid="pf-slide-transition-all"
            disabled={deck.slides.length <= 1}
            onClick={handleApplyTransitionToAll}
            title="Folosește aceeași tranziție la toate slide-urile"
            className="text-xs px-2 py-1 rounded border border-line-strong bg-surface hover:bg-surface-2 text-ink cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
          >
            Aplică la toate
          </button>

          <div className="h-4 w-px bg-line mx-1" />

          <button
            type="button"
            disabled={!activeEditor}
            onMouseDown={keepEditorFocus(activeEditor)}
            onClick={() => activeEditor?.chain().focus().toggleBold().run()}
            className={`${btnCls(Boolean(activeEditor?.isActive('bold')))} disabled:opacity-35`}
            title="Aldin (Ctrl+B)"
          >
            <Bold className="w-4 h-4" />
          </button>
          <button
            type="button"
            disabled={!activeEditor}
            onMouseDown={keepEditorFocus(activeEditor)}
            onClick={() => activeEditor?.chain().focus().toggleItalic().run()}
            className={`${btnCls(Boolean(activeEditor?.isActive('italic')))} disabled:opacity-35`}
            title="Cursiv (Ctrl+I)"
          >
            <Italic className="w-4 h-4" />
          </button>
          <button
            type="button"
            disabled={!activeEditor}
            onMouseDown={keepEditorFocus(activeEditor)}
            onClick={() => activeEditor?.chain().focus().toggleUnderline().run()}
            className={`${btnCls(Boolean(activeEditor?.isActive('underline')))} disabled:opacity-35`}
            title="Subliniat (Ctrl+U)"
          >
            <UnderlineIcon className="w-4 h-4" />
          </button>
          <button
            type="button"
            disabled={!activeEditor}
            onMouseDown={keepEditorFocus(activeEditor)}
            onClick={() => activeEditor?.chain().focus().toggleBulletList().run()}
            className={`${btnCls(Boolean(activeEditor?.isActive('bulletList')))} disabled:opacity-35`}
            title="Listă cu puncte"
          >
            <List className="w-4 h-4" />
          </button>
          <select
            data-testid="pf-slide-fontsize-select"
            disabled={!activeEditor}
            value={
              ((activeEditor?.getAttributes('textStyle')?.fontSize as string | undefined) ?? '24px').replace(
                'px',
                '',
              )
            }
            onChange={(e) => {
              const px = `${e.target.value}px`;
              activeEditor?.chain().focus().setFontSize(px).run();
            }}
            title="Dimensiune font"
            className="h-7 px-1.5 rounded border border-line bg-surface text-xs text-ink disabled:opacity-35 cursor-pointer"
          >
            {['14', '18', '20', '24', '28', '32', '36', '42', '48', '60', '72'].map((sz) => (
              <option key={sz} value={sz}>
                {sz} px
              </option>
            ))}
          </select>
          <label
            title="Culoare text"
            className={`inline-flex items-center px-1.5 h-7 rounded border border-line bg-surface ${
              activeEditor ? 'cursor-pointer' : 'opacity-35 pointer-events-none'
            }`}
          >
            <span className="text-xs font-bold text-ink mr-1">A</span>
            <input
              type="color"
              data-testid="pf-slide-color-input"
              disabled={!activeEditor}
              value={(activeEditor?.getAttributes('textStyle')?.color as string | undefined) ?? '#1e293b'}
              onChange={(e) => activeEditor?.chain().focus().setColor(e.target.value).run()}
              className="w-4 h-4 p-0 border-0 bg-transparent cursor-pointer"
            />
          </label>
          <button
            type="button"
            disabled={!activeEditor}
            onMouseDown={keepEditorFocus(activeEditor)}
            onClick={() => activeEditor?.chain().focus().setTextAlign('left').run()}
            className={`${btnCls(Boolean(activeEditor?.isActive({ textAlign: 'left' })))} disabled:opacity-35`}
            title="Aliniere stânga"
          >
            <AlignLeft className="w-4 h-4" />
          </button>
          <button
            type="button"
            disabled={!activeEditor}
            onMouseDown={keepEditorFocus(activeEditor)}
            onClick={() => activeEditor?.chain().focus().setTextAlign('center').run()}
            className={`${btnCls(Boolean(activeEditor?.isActive({ textAlign: 'center' })))} disabled:opacity-35`}
            title="Aliniere centru"
          >
            <AlignCenter className="w-4 h-4" />
          </button>
          <button
            type="button"
            disabled={!activeEditor}
            onMouseDown={keepEditorFocus(activeEditor)}
            onClick={() => activeEditor?.chain().focus().setTextAlign('right').run()}
            className={`${btnCls(Boolean(activeEditor?.isActive({ textAlign: 'right' })))} disabled:opacity-35`}
            title="Aliniere dreapta"
          >
            <AlignRight className="w-4 h-4" />
          </button>

          <div className="h-4 w-px bg-line mx-1" />

          <DiacriticsBar
            editor={activeEditor}
            disabled={!activeEditor}
            onFixDiacritics={handleFixDiacritics}
            btnClass={btnCls}
          />
        </div>
      </InstantTooltipHost>

      {warnings.length > 0 && (
        <div className="no-print px-4 py-2 bg-amber-50 dark:bg-amber-950/40 border-b border-amber-200 dark:border-amber-800 flex items-center justify-between gap-3 text-xs text-amber-900 dark:text-amber-200">
          <div className="flex items-center gap-2 min-w-0">
            <AlertTriangle className="w-4 h-4 shrink-0" />
            <span data-testid="pf-slides-import-warnings">{warnings.join(' ')}</span>
          </div>
          <button
            type="button"
            onClick={() => setWarnings([])}
            className="p-0.5 rounded hover:bg-amber-200/50 cursor-pointer shrink-0"
            title="Închide"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Main workspace: left slide thumbnails + right scaled 1280x720 board */}
      <div className="no-print flex-1 min-h-0 flex">
        <aside className="no-print w-56 shrink-0 border-r border-line bg-surface flex flex-col">
          <div className="px-3 py-2 border-b border-line flex items-center justify-between text-xs font-medium text-ink-2">
            <span>Slide-uri ({deck.slides.length})</span>
            <button
              type="button"
              onClick={handleAddSlide}
              className="p-1 rounded hover:bg-surface-2 text-ink cursor-pointer"
              title="Adaugă slide nou"
            >
              <Plus className="w-3.5 h-3.5" />
            </button>
          </div>
          <div className="flex-1 overflow-y-auto p-2.5 space-y-2.5">
            {deck.slides.map((sl, idx) => {
              const active = idx === activeIndex;
              return (
                <div
                  key={sl.id}
                  ref={(el) => {
                    if (el) thumbRefs.current.set(sl.id, el);
                    else thumbRefs.current.delete(sl.id);
                  }}
                  data-testid="pf-slide-thumb"
                  draggable
                  onDragStart={() => setDragSlideIdx(idx)}
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => {
                    e.preventDefault();
                    if (dragSlideIdx !== null && dragSlideIdx !== idx) {
                      handleMoveSlide(dragSlideIdx, idx);
                    }
                    setDragSlideIdx(null);
                  }}
                  onDragEnd={() => setDragSlideIdx(null)}
                  onClick={() => {
                    setActiveIndex(idx);
                    setSelectedBoxId(null);
                    setActiveEditor(null);
                  }}
                  className={`group relative rounded-lg border p-1.5 cursor-pointer transition ${
                    active
                      ? 'border-accent bg-accent/8 ring-1 ring-accent'
                      : 'border-line hover:border-line-strong bg-surface-2/30'
                  }`}
                >
                  <div className="flex items-center justify-between text-[11px] text-ink-2 mb-1 px-0.5">
                    <span className="font-medium inline-flex items-center gap-1">
                      {idx + 1}
                      {sl.notes && (
                        <span data-testid="pf-slide-thumb-notes" title="Are note">
                          <StickyNote className="w-3 h-3" />
                        </span>
                      )}
                    </span>
                    <div className="flex items-center gap-0.5 opacity-0 group-hover:opacity-100 transition-opacity">
                      <button
                        type="button"
                        disabled={idx === 0}
                        onClick={(e) => {
                          e.stopPropagation();
                          handleMoveSlide(idx, idx - 1);
                        }}
                        className="p-0.5 rounded hover:bg-surface-2 disabled:opacity-30 cursor-pointer"
                        title="Mută slide-ul mai sus"
                      >
                        <ArrowUp className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        disabled={idx === deck.slides.length - 1}
                        onClick={(e) => {
                          e.stopPropagation();
                          handleMoveSlide(idx, idx + 1);
                        }}
                        className="p-0.5 rounded hover:bg-surface-2 disabled:opacity-30 cursor-pointer"
                        title="Mută slide-ul mai jos"
                      >
                        <ArrowDown className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleDuplicateSlide(idx);
                        }}
                        className="p-0.5 rounded hover:bg-surface-2 cursor-pointer"
                        title="Duplică slide"
                      >
                        <Copy className="w-3 h-3" />
                      </button>
                      {deck.slides.length > 1 && (
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            handleDeleteSlide(idx);
                          }}
                          className="p-0.5 rounded text-red-500 hover:bg-red-500/10 cursor-pointer"
                          title="Șterge slide"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      )}
                    </div>
                  </div>
                  <div
                    className="relative overflow-hidden rounded border border-line"
                    style={{
                      width: `${slideH > SLIDE_WIDTH ? Math.round(SLIDE_WIDTH * thumbScale) : 172}px`,
                      height: `${Math.round((slideH * (slideH > SLIDE_WIDTH ? thumbScale : 172 / SLIDE_WIDTH)))}px`,
                      backgroundColor: sl.backgroundColor ?? themeSpec.bg,
                    }}
                  >
                    {sl.transition && sl.transition !== 'none' && (
                      <span
                        data-testid="pf-slide-thumb-transition"
                        title={sl.transition === 'fade' ? 'Estompare' : 'Împingere'}
                        className="no-print absolute bottom-1 right-1 z-10 p-0.5 rounded bg-slate-900/75 text-white pointer-events-none"
                      >
                        <Play className="w-2.5 h-2.5" />
                      </span>
                    )}
                    <ThumbContent
                      slide={sl}
                      number={idx + 1}
                      themeSpec={themeSpec}
                      slideHeight={slideH}
                      scale={thumbScale}
                    />
                  </div>
                </div>
              );
            })}
          </div>
        </aside>

        <div className="flex-1 min-w-0 min-h-0 flex flex-col">
        <div className="relative flex-1 min-h-0 flex">
        {/* Scaled 1280 x 720 slide board */}
        <div
          ref={stageRef}
          onMouseDown={() => {
            setSelectedBoxId(null);
            setActiveEditor(null);
          }}
          className="flex-1 min-w-0 min-h-0 flex items-center justify-center overflow-hidden bg-surface-2/60 px-6 pt-6 pb-11"
        >
          {currentSlide && (
            <div
              style={{
                width: `${Math.round(SLIDE_WIDTH * boardScale)}px`,
                height: `${Math.round(slideH * boardScale)}px`,
              }}
              className="relative shrink-0"
            >
              <div
                data-testid="pf-slide-board"
                style={{
                  width: `${SLIDE_WIDTH}px`,
                  height: `${slideH}px`,
                  transform: `scale(${boardScale})`,
                  transformOrigin: 'top left',
                  backgroundColor: currentSlide.backgroundColor ?? themeSpec.bg,
                }}
                className="relative rounded-md shadow-xl border border-line-strong overflow-hidden"
              >
                <SlideBackdropLayer
                  slide={currentSlide}
                  slideNumber={activeIndex + 1}
                  themeSpec={themeSpec}
                  slideHeight={slideH}
                  testId="pf-slide-backdrop"
                />
                {currentSlide.boxes.map((box) => (
                  <SlideBoardBox
                    key={box.id}
                    lazy={currentSlide.boxes.length > HEAVY_SLIDE_BOXES}
                    box={box}
                    themeSpec={themeSpec}
                    scale={boardScale}
                    slideHeight={slideH}
                    selected={box.id === selectedBoxId}
                    onSelect={() => setSelectedBoxId(box.id)}
                    onActiveEditor={setActiveEditor}
                    onChangeBox={(patch) =>
                      updateSlideBoxes((boxes) =>
                        boxes.map((b) => (b.id === box.id ? ({ ...b, ...patch } as SlideBox) : b)),
                      )
                    }
                    onGestureStart={() => pushHistorySnapshot(deck, activeIndex)}
                    onDelete={() => deleteBox(box.id)}
                    onPickImageForSlot={(slotId) => void handleAddImage(slotId)}
                  />
                ))}
              </div>
            </div>
          )}
        </div>
        {/* Plutitoare, ca bara de sus să nu-și schimbe înălțimea la selectare. */}
          {(() => {
            // Formele și casetele cu text care au umplere sau contur au aceleași controale.
            const selShape = currentSlide?.boxes.find(
              (b) => b.id === selectedBoxId && (b.kind === 'shape' || (b.kind === 'text' && Boolean(b.fillColor || b.strokeColor || b.art))),
            );
            if (!selShape || (selShape.kind !== 'shape' && selShape.kind !== 'text')) return null;
            const isShape = selShape.kind === 'shape';
            const hasFill = !isShape || selShape.shape === 'rect' || selShape.shape === 'circle';
            // Un pas de Undo pe schimbare; cât se trage în selectorul de culoare e aceeași schimbare.
            const updateShape = (patch: ShapeStylePatch, session?: 'fill' | 'stroke') => {
              const key = session ? `${selShape.id}:${session}` : null;
              if (!key || colorSessionRef.current !== key) pushHistorySnapshot(deck, activeIndex);
              colorSessionRef.current = key;
              updateSlideBoxes((boxes) =>
                boxes.map((b) => {
                  if (b.id !== selShape.id) return b;
                  const next = { ...b, ...patch } as SlideBox;
                  // La casetele cu text „Fără” scoate câmpul.
                  for (const [name, value] of Object.entries(patch)) {
                    if (value === undefined) delete (next as unknown as Record<string, unknown>)[name];
                  }
                  return next;
                }),
              );
            };
            const startColorSession = () => {
              colorSessionRef.current = null;
            };
            return (
              <div
                data-testid="pf-shape-style-bar"
                className="no-print absolute bottom-1 left-1/2 -translate-x-1/2 z-30 flex items-center gap-1.5 px-2 h-9 whitespace-nowrap rounded-lg border border-line-strong bg-surface shadow-md text-xs"
              >
                {hasFill && (
                  <span className="inline-flex items-center gap-1">
                    <label
                      title="Culoare formă"
                      className="inline-flex items-center px-1.5 h-7 rounded border border-line bg-surface cursor-pointer"
                    >
                      <span className="text-[11px] text-ink-2 mr-1">Formă</span>
                      <input
                        type="color"
                        data-testid="pf-shape-fill-input"
                        value={
                          selShape.fillColor && selShape.fillColor.startsWith('#')
                            ? selShape.fillColor.slice(0, 7)
                            : '#dbeafe'
                        }
                        onClick={startColorSession}
                        onChange={(e) => updateShape({ fillColor: e.target.value }, 'fill')}
                        className="w-4 h-4 p-0 border-0 bg-transparent cursor-pointer"
                      />
                    </label>
                    <button
                      type="button"
                      onClick={() => updateShape({ fillColor: isShape ? 'none' : undefined })}
                      className="px-1.5 h-7 rounded border border-line bg-surface text-[11px] text-ink-2 hover:text-ink cursor-pointer"
                      title="Fără culoare de umplere"
                    >
                      Fără
                    </button>
                  </span>
                )}
                <span className="inline-flex items-center gap-1">
                  <label
                    title="Culoare contur"
                    className="inline-flex items-center px-1.5 h-7 rounded border border-line bg-surface cursor-pointer"
                  >
                    <span className="text-[11px] text-ink-2 mr-1">Contur</span>
                    <input
                      type="color"
                      data-testid="pf-shape-stroke-input"
                      value={
                        selShape.strokeColor && selShape.strokeColor.startsWith('#')
                          ? selShape.strokeColor.slice(0, 7)
                          : '#0b57d0'
                      }
                      onClick={startColorSession}
                      onChange={(e) => updateShape({ strokeColor: e.target.value }, 'stroke')}
                      className="w-4 h-4 p-0 border-0 bg-transparent cursor-pointer"
                    />
                  </label>
                  {hasFill && (
                    <button
                      type="button"
                      onClick={() =>
                        updateShape(isShape ? { strokeColor: 'none' } : { strokeColor: undefined, strokeWidth: undefined })
                      }
                      className="px-1.5 h-7 rounded border border-line bg-surface text-[11px] text-ink-2 hover:text-ink cursor-pointer"
                      title="Fără contur"
                    >
                      Fără
                    </button>
                  )}
                </span>
                <select
                  data-testid="pf-shape-stroke-width"
                  aria-label="Grosime contur"
                  title="Grosime contur (pt)"
                  value={String(selShape.strokeWidth ?? (isShape ? 3 : 1))}
                  onChange={(e) => updateShape({ strokeWidth: Number(e.target.value) })}
                  className="h-7 px-1.5 rounded border border-line bg-surface text-xs text-ink cursor-pointer"
                >
                  {[1, 2, 3, 4, 6, 8].map((pt) => (
                    <option key={pt} value={String(pt)}>
                      {pt} pt
                    </option>
                  ))}
                </select>
              </div>
            );
          })()}
        </div>
        {notesVisible && currentSlide && (
          <div className="no-print shrink-0 border-t border-line bg-surface px-3 py-1.5">
            <textarea
              key={currentSlide.id}
              data-testid="pf-slide-notes"
              aria-label={`Notele vorbitorului la slide-ul ${activeIndex + 1}`}
              placeholder="Notele vorbitorului (nu se văd pe slide)"
              value={currentSlide.notes ?? ''}
              rows={3}
              spellCheck
              onChange={(e) => handleChangeNotes(e.target.value)}
              onKeyDown={handleNotesKeyDown}
              onFocus={() => {
                setSelectedBoxId(null);
                setActiveEditor(null);
              }}
              onBlur={() => {
                notesSessionRef.current = null;
              }}
              className="block w-full resize-none rounded border border-line bg-surface px-2 py-1 text-sm text-ink focus:outline-none focus:border-accent"
            />
          </div>
        )}
        </div>
      </div>

      {/* Status bar */}
      <footer className="no-print px-4 py-0.5 border-t border-line bg-surface flex items-center justify-between text-xs text-ink-2">
        <span className="inline-flex items-center gap-2">
          <span>
            Slide {activeIndex + 1} din {deck.slides.length} · 1280 × {slideH}
          </span>
          <button
            type="button"
            data-testid="pf-slide-notes-toggle"
            aria-pressed={notesVisible}
            onClick={toggleNotes}
            className={btnCls(notesVisible)}
            title={notesVisible ? 'Ascunde notele vorbitorului' : 'Arată notele vorbitorului'}
          >
            <StickyNote className="w-3.5 h-3.5" />
            <span>Note{currentSlide?.notes ? ' •' : ''}</span>
          </button>
        </span>
        <div className="flex items-center gap-3">
          {deleteUndoNotice && historyCounts.past > 0 && (
            <span
              data-testid="pf-slide-delete-undo-bar"
              className="inline-flex items-center gap-2 text-ink"
            >
              <span>{deleteUndoNotice}</span>
              <button
                type="button"
                data-testid="pf-slide-delete-undo-btn"
                onClick={handleUndo}
                className="underline font-medium text-accent hover:opacity-80 cursor-pointer"
              >
                Anulează
              </button>
            </span>
          )}
          <span>{isDirty ? 'Nesalvat' : 'Gata'}</span>
        </div>
      </footer>

      {/* Print-only deck: mounted only during PDF export (R7) */}
      <style>{`@media print { @page { size: 1280px ${slideH}px; margin: 0; } }`}</style>
      {printingPdf && (
        <div className="hidden print:block">
          {deck.slides.map((sl, idx) => (
            <div
              key={sl.id}
              style={{
                width: `${SLIDE_WIDTH}px`,
                height: `${slideH}px`,
                backgroundColor: sl.backgroundColor ?? themeSpec.bg,
                pageBreakAfter: idx < deck.slides.length - 1 ? 'always' : 'auto',
                breakAfter: idx < deck.slides.length - 1 ? 'page' : 'auto',
                position: 'relative',
                overflow: 'hidden',
                fontFamily: themeSpec.fontFamily,
              }}
            >
              <SlideBackdropLayer slide={sl} slideNumber={idx + 1} themeSpec={themeSpec} slideHeight={slideH} />
              {sl.boxes
                .filter((b) => (b.kind !== 'text' || b.fillColor || b.strokeColor || b.art || !isSlideTextEmpty(b.html)) && (b.kind !== 'image' || Boolean(b.src)))
                .map((b) => (
                <div
                  key={b.id}
                  className={b.kind === 'text' ? textBoxWrapClass(b).trim() || undefined : undefined}
                  style={{
                    position: 'absolute',
                    left: `${b.x}px`,
                    top: `${b.y}px`,
                    width: `${b.w}px`,
                    height: `${b.h}px`,
                    transform: boxTransform(b),
                    padding: b.kind === 'text' ? (textBoxPadding(b) ?? '8px 12px') : undefined,
                    ...(b.kind === 'text' ? textBoxLookStyle(b) : {}),
                    color:
                      b.kind === 'text' && b.role === 'title'
                        ? themeSpec.titleColor
                        : themeSpec.textColor,
                    fontSize:
                      b.kind === 'text' && b.role === 'title'
                        ? '42px'
                        : b.kind === 'text' && b.role === 'subtitle'
                          ? '26px'
                          : '24px',
                    fontWeight: b.kind === 'text' && b.role === 'title' && !b.plainTitle ? 700 : 400,
                    lineHeight: 1.35,
                    ...(b.kind === 'text' ? textBoxTypeStyle(b) : {}),
                    ...(b.kind === 'text' && (b.valign === 'middle' || b.valign === 'bottom')
                      ? {
                          display: 'flex',
                          flexDirection: 'column' as const,
                          justifyContent: b.valign === 'bottom' ? 'flex-end' : 'center',
                        }
                      : {}),
                  }}
                >
                  {b.kind === 'text' && b.art ? <ArtShape box={b} /> : null}
                  {b.kind === 'text' ? (
                    <div className="pf-slide-html" dangerouslySetInnerHTML={{ __html: slideHtmlForDisplay(b.html) }} />
                  ) : b.kind === 'shape' ? (
                    <SlideShapeSvg box={b} />
                  ) : (
                    <SlideObject box={b} />
                  )}
                </div>
              ))}
            </div>
          ))}
        </div>
      )}

      {/* Fullscreen presentation overlay (S5-4) */}
      {presenting && currentSlide && (() => {
        const prefersReducedMotion =
          typeof window !== 'undefined' &&
          Boolean(window.matchMedia?.('(prefers-reduced-motion: reduce)').matches);
        const rawTransition = currentSlide.transition ?? 'none';
        const activeTransition: SlideTransitionKind =
          !presentEnded && presentDirection === 'forward' && !prefersReducedMotion && rawTransition !== 'none'
            ? rawTransition
            : 'none';
        const animClass =
          activeTransition === 'fade'
            ? 'pf-slide-anim-fade'
            : activeTransition === 'push'
              ? 'pf-slide-anim-push'
              : activeTransition === 'wipe'
                ? 'pf-slide-anim-wipe'
                : activeTransition === 'cover'
                  ? 'pf-slide-anim-cover'
                  : '';
        const durMs = Math.round((currentSlide.transitionDuration ?? 0.7) * 1000);
        const prevPresentSlide =
          !presentEnded &&
          activeTransition !== 'none' &&
          prevPresentIndex !== null &&
          prevPresentIndex !== activeIndex
            ? deck.slides[prevPresentIndex]
            : undefined;

        const renderSlideContent = (sl: SlideItem, backdropTestId?: string) => (
          <>
            <SlideBackdropLayer
              slide={sl}
              slideNumber={deck.slides.indexOf(sl) + 1}
              themeSpec={themeSpec}
              slideHeight={slideH}
              testId={backdropTestId}
            />
            {sl.boxes
              .filter((b) => b.kind !== 'text' || b.fillColor || b.strokeColor || b.art || !isSlideTextEmpty(b.html))
              .map((b) => (
                <div
                  key={b.id}
                  className={b.kind === 'text' ? textBoxWrapClass(b).trim() || undefined : undefined}
                  style={{
                    position: 'absolute',
                    left: `${b.x}px`,
                    top: `${b.y}px`,
                    width: `${b.w}px`,
                    height: `${b.h}px`,
                    transform: boxTransform(b),
                    padding: b.kind === 'text' ? (textBoxPadding(b) ?? '8px 12px') : undefined,
                    ...(b.kind === 'text' ? textBoxLookStyle(b) : {}),
                    color:
                      b.kind === 'text' && b.role === 'title'
                        ? themeSpec.titleColor
                        : themeSpec.textColor,
                    fontSize:
                      b.kind === 'text' && b.role === 'title'
                        ? '42px'
                        : b.kind === 'text' && b.role === 'subtitle'
                          ? '26px'
                          : '24px',
                    fontWeight: b.kind === 'text' && b.role === 'title' && !b.plainTitle ? 700 : 400,
                    lineHeight: 1.35,
                    ...(b.kind === 'text' ? textBoxTypeStyle(b) : {}),
                    ...(b.kind === 'text' && (b.valign === 'middle' || b.valign === 'bottom')
                      ? {
                          display: 'flex',
                          flexDirection: 'column' as const,
                          justifyContent: b.valign === 'bottom' ? 'flex-end' : 'center',
                        }
                      : {}),
                  }}
                >
                  {b.kind === 'text' && b.art ? <ArtShape box={b} /> : null}
                  {b.kind === 'text' ? (
                    <div className="pf-slide-html" dangerouslySetInnerHTML={{ __html: slideHtmlForDisplay(b.html) }} />
                  ) : b.kind === 'shape' ? (
                    <SlideShapeSvg box={b} />
                  ) : (
                    <SlideObject box={b} />
                  )}
                </div>
              ))}
          </>
        );

        return (
        <div
          data-testid="pf-slide-presenter"
          onClick={(e) => {
            if (presentEnded) {
              exitPresentation();
              return;
            }
            if (e.clientX < window.innerWidth / 2) {
              goPresentPrev();
            } else {
              goPresentNext();
            }
          }}
          className="no-print fixed inset-0 z-50 bg-black flex items-center justify-center select-none cursor-pointer"
          style={{ paddingBottom: presentNotesPx }}
        >
          <button
            type="button"
            data-testid="pf-slide-present-prev"
            disabled={!presentEnded && activeIndex === 0}
            onClick={(e) => {
              e.stopPropagation();
              goPresentPrev();
            }}
            title="Slide anterior"
            style={{ bottom: presentNotesPx }}
            className="fixed left-0 top-0 bottom-0 w-1/5 z-10 flex items-center justify-start pl-4 opacity-0 hover:opacity-100 transition-opacity disabled:pointer-events-none cursor-pointer"
          >
            <span className="p-2.5 rounded-full bg-slate-900/70 text-white border border-white/15">
              <ChevronLeft className="w-6 h-6" />
            </span>
          </button>
          <button
            type="button"
            data-testid="pf-slide-present-next"
            onClick={(e) => {
              e.stopPropagation();
              goPresentNext();
            }}
            title={presentEnded ? 'Ieși din prezentare' : 'Slide următor'}
            style={{ bottom: presentNotesPx }}
            className="fixed right-0 top-0 bottom-0 w-1/5 z-10 flex items-center justify-end pr-4 opacity-0 hover:opacity-100 transition-opacity disabled:pointer-events-none cursor-pointer"
          >
            <span className="p-2.5 rounded-full bg-slate-900/70 text-white border border-white/15">
              <ChevronRight className="w-6 h-6" />
            </span>
          </button>

          {presentEnded ? (
            <div
              data-testid="pf-slide-present-end"
              className="flex flex-col items-center justify-center text-center px-8 text-white/90"
            >
              <p className="text-xl font-medium">
                Sfârșitul prezentării. Clic sau Esc pentru ieșire.
              </p>
            </div>
          ) : (
            <div
              style={{
                width: `${Math.round(SLIDE_WIDTH * presentScale)}px`,
                height: `${Math.round(slideH * presentScale)}px`,
              }}
              className="relative overflow-hidden"
            >
              {prevPresentSlide && (
                <div
                  data-testid="pf-slide-present-prev-layer"
                  className="absolute inset-0 w-full h-full pointer-events-none"
                >
                  <div
                    style={{
                      width: `${SLIDE_WIDTH}px`,
                      height: `${slideH}px`,
                      transform: `scale(${presentScale})`,
                      transformOrigin: 'top left',
                      backgroundColor: prevPresentSlide.backgroundColor ?? themeSpec.bg,
                      fontFamily: themeSpec.fontFamily,
                    }}
                    className="relative overflow-hidden shadow-2xl"
                  >
                    {renderSlideContent(prevPresentSlide)}
                  </div>
                </div>
              )}
              <div
                key={activeIndex}
                className={`relative z-10 w-full h-full ${animClass}`}
                style={{ ['--pf-tr-dur' as string]: `${durMs}ms` }}
                onAnimationEnd={() => setPrevPresentIndex(null)}
              >
                <div
                  data-transition={activeTransition}
                  style={{
                    width: `${SLIDE_WIDTH}px`,
                    height: `${slideH}px`,
                    transform: `scale(${presentScale})`,
                    transformOrigin: 'top left',
                    backgroundColor: currentSlide.backgroundColor ?? themeSpec.bg,
                    fontFamily: themeSpec.fontFamily,
                  }}
                  className="relative overflow-hidden shadow-2xl"
                >
                  {renderSlideContent(currentSlide, 'pf-slide-present-backdrop')}
                </div>
              </div>
            </div>
          )}

          <div
            onClick={(e) => e.stopPropagation()}
            style={{ bottom: presentNotesPx + 16 }}
            className="fixed right-4 z-20 flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-slate-900/80 text-white text-xs border border-white/15"
          >
            <button
              type="button"
              disabled={!presentEnded && activeIndex === 0}
              onClick={goPresentPrev}
              className="p-1 rounded hover:bg-white/15 disabled:opacity-30 cursor-pointer"
              title="Slide anterior"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <span className="px-1 tabular-nums">
              {activeIndex + 1} / {deck.slides.length}
            </span>
            <button
              type="button"
              onClick={goPresentNext}
              className="p-1 rounded hover:bg-white/15 disabled:opacity-30 cursor-pointer"
              title={presentEnded ? 'Ieși din prezentare' : 'Slide următor'}
            >
              <ChevronRight className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => setPresentNotes((v) => !v)}
              data-testid="pf-slide-present-notes-btn"
              aria-pressed={presentNotes}
              className={`p-1 rounded hover:bg-white/15 cursor-pointer ${presentNotes ? 'bg-white/20' : ''}`}
              title="Note (N)"
            >
              <StickyNote className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={exitPresentation}
              data-testid="pf-slide-exit-present-btn"
              className="ml-1 inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white/15 hover:bg-white/25 cursor-pointer"
              title="Ieși din prezentare (Esc)"
            >
              <X className="w-3.5 h-3.5" />
              <span>Ieși</span>
            </button>
          </div>

          {presentNotes && (
            <div
              data-pf-notes-band
              data-testid="pf-slide-present-notes"
              onClick={(e) => e.stopPropagation()}
              style={{ height: presentNotesPx }}
              className="absolute left-0 right-0 bottom-0 overflow-y-auto bg-slate-900 text-slate-100 border-t border-white/15 px-8 py-4 text-xl leading-relaxed whitespace-pre-wrap break-words select-text cursor-auto"
            >
              {presentEnded ? '' : (currentSlide.notes ?? <span className="text-slate-400">Fără note la acest slide.</span>)}
            </div>
          )}
        </div>
        );
      })()}
    </div>
  );
};
