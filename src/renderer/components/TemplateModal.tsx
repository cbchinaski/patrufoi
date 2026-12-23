import React, { useEffect, useMemo, useRef, useState } from 'react';
import { LayoutTemplate, Search, X } from 'lucide-react';
import type { SlideThemeId } from '@shared/types';
import { MODULE_NAMES } from '@shared/app-info';
import { SLIDE_THEMES } from '../modules/slides/slides-model';
import {
  galleryItems,
  matchesSearch,
  type GalleryItem,
  type TemplateModule,
  type TemplateResult,
} from '../templates/gallery';
import { DocPreview, SheetPreview, SlidePreview } from '../templates/previews';

interface TemplateModalProps {
  /** Modulul din care s-a deschis galeria; lipsă = toate. */
  module?: TemplateModule;
  onClose: () => void;
  onCreate: (result: TemplateResult) => void;
}

interface Filter {
  module?: TemplateModule;
  category?: string;
}

const FILTERS: { id: string; label: string; filter: Filter; sub?: boolean }[] = [
  { id: 'all', label: 'Toate', filter: {} },
  { id: 'docs', label: MODULE_NAMES.docs.short, filter: { module: 'docs' } },
  { id: 'sheets', label: MODULE_NAMES.sheets.short, filter: { module: 'sheets' } },
  { id: 'buget', label: 'Buget', filter: { module: 'sheets', category: 'Buget' }, sub: true },
  { id: 'tabele', label: 'Tabele', filter: { module: 'sheets', category: 'Tabele' }, sub: true },
  { id: 'grafice', label: 'Grafice', filter: { module: 'sheets', category: 'Grafice' }, sub: true },
  { id: 'slides', label: MODULE_NAMES.slides.short, filter: { module: 'slides' } },
];

const THUMB_W = 180;
const THUMB_H = 124;
const PREVIEW_W = 320;

const Thumb = React.memo(({ item }: { item: GalleryItem }) => {
  const result = useMemo(() => item.build({}), [item]);
  if (result.kind === 'docs') return <DocPreview content={result.content} width={140} height={THUMB_H} />;
  if (result.kind === 'sheets') return <SheetPreview workbook={result.workbook} width={THUMB_W} height={THUMB_H} />;
  return <SlidePreview deck={result.deck} slide={result.deck.slides[0]!} width={THUMB_W} />;
});

const Preview: React.FC<{ item: GalleryItem; values: Record<string, string>; themeId?: SlideThemeId }> = ({
  item,
  values,
  themeId,
}) => {
  const result = useMemo(() => item.build(values, themeId), [item, values, themeId]);
  if (result.kind === 'docs') return <DocPreview content={result.content} width={PREVIEW_W} />;
  if (result.kind === 'sheets') return <SheetPreview workbook={result.workbook} width={PREVIEW_W} height={250} />;
  return (
    <div className="grid grid-cols-2 gap-2">
      {result.deck.slides.map((slide, i) => (
        <div key={slide.id} className={i === 0 ? 'col-span-2' : ''}>
          <SlidePreview deck={result.deck} slide={slide} width={i === 0 ? PREVIEW_W : 156} />
        </div>
      ))}
    </div>
  );
};

const inputCls =
  'w-full px-2.5 py-1.5 rounded-md border border-line-strong bg-surface text-ink text-xs focus:outline-none focus:border-accent';

export const TemplateModal: React.FC<TemplateModalProps> = ({ module, onClose, onCreate }) => {
  const items = useMemo(() => galleryItems(), []);
  const [filterId, setFilterId] = useState<string>(module ?? 'all');
  const [query, setQuery] = useState('');
  const [selectedId, setSelectedId] = useState<string>(
    () => (items.find((i) => !module || i.module === module) ?? items[0]!).id,
  );
  const [values, setValues] = useState<Record<string, string>>({});
  const [themeId, setThemeId] = useState<SlideThemeId | undefined>(undefined);
  const dialogRef = useRef<HTMLDivElement>(null);
  const searchRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const before = document.activeElement as HTMLElement | null;
    searchRef.current?.focus();
    return () => before?.focus?.();
  }, []);

  const filter = FILTERS.find((f) => f.id === filterId)!.filter;
  const shown = items.filter(
    (i) =>
      (!filter.module || i.module === filter.module) &&
      (!filter.category || i.category === filter.category) &&
      matchesSearch(i, query),
  );
  const selected = shown.find((i) => i.id === selectedId) ?? shown[0];

  const select = (item: GalleryItem) => {
    if (item.id !== selected?.id) setThemeId(undefined);
    setSelectedId(item.id);
  };
  const create = (item: GalleryItem) => onCreate(item.build(values, item.id === selected?.id ? themeId : undefined));

  /** Tastele rămân în fereastră: Esc o închide, Tab nu trece în documentul de dedesubt. */
  const onKeyDown = (e: React.KeyboardEvent) => {
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      onClose();
      return;
    }
    if (e.key !== 'Tab') return;
    const focusable = dialogRef.current!.querySelectorAll<HTMLElement>('button, input, select');
    const first = focusable[0]!;
    const last = focusable[focusable.length - 1]!;
    if (e.shiftKey && document.activeElement === first) {
      e.preventDefault();
      last.focus();
    } else if (!e.shiftKey && document.activeElement === last) {
      e.preventDefault();
      first.focus();
    }
  };

  return (
    <div
      ref={dialogRef}
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Nou din șablon"
      data-testid="pf-template-modal"
      onKeyDown={onKeyDown}
    >
      <div className="w-full max-w-6xl h-[90vh] rounded-xl border border-line bg-surface text-ink shadow-xl overflow-hidden flex flex-col">
        <div className="flex items-center gap-3 px-5 py-3 border-b border-line">
          <LayoutTemplate className="w-4 h-4 text-accent shrink-0" />
          <h2 className="text-base font-semibold shrink-0">Nou din șablon</h2>
          <label className="relative flex-1 max-w-sm ml-auto">
            <Search className="w-3.5 h-3.5 absolute left-2.5 top-2 text-ink-2" />
            <input
              ref={searchRef}
              type="search"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Caută: buget, cerere, lecție…"
              aria-label="Caută în șabloane"
              data-testid="pf-tpl-search"
              className={`${inputCls} pl-8`}
            />
          </label>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded-md text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
            aria-label="Închide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 min-h-0 flex">
          <nav aria-label="Categorii" className="w-32 shrink-0 border-r border-line p-2 space-y-0.5 overflow-y-auto">
            {FILTERS.map((f) => (
              <button
                key={f.id}
                type="button"
                onClick={() => setFilterId(f.id)}
                aria-pressed={filterId === f.id}
                data-testid={`pf-tpl-cat-${f.id}`}
                className={`w-full text-left rounded-md px-2.5 py-1.5 text-xs cursor-pointer ${f.sub ? 'pl-5' : 'font-medium'} ${
                  filterId === f.id ? 'bg-accent/12 text-accent' : 'text-ink-2 hover:text-ink hover:bg-surface-2'
                }`}
              >
                {f.label}
              </button>
            ))}
          </nav>

          <div className="flex-1 min-w-0 overflow-y-auto p-4">
            {shown.length === 0 && <p className="text-sm text-ink-2">Niciun șablon nu se potrivește căutării.</p>}
            <div className="grid grid-cols-[repeat(auto-fill,minmax(196px,1fr))] gap-3 content-start">
              {shown.map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => select(item)}
                  onDoubleClick={() => create(item)}
                  aria-pressed={item.id === selected?.id}
                  data-testid={`pf-tpl-${item.id}`}
                  style={{ contentVisibility: 'auto', containIntrinsicSize: '200px 204px' }}
                  className={`min-w-0 flex flex-col justify-start text-left p-2 rounded-lg border transition cursor-pointer ${
                    item.id === selected?.id ? 'border-accent ring-1 ring-accent bg-accent/8' : 'border-line hover:bg-surface-2'
                  }`}
                >
                  <div className="flex justify-center items-center rounded bg-surface-2" style={{ height: THUMB_H }}>
                    <Thumb item={item} />
                  </div>
                  <div className="text-sm font-medium text-ink mt-1.5">{item.title}</div>
                  <div className="text-xs text-ink-2 mt-0.5 line-clamp-2">{item.description}</div>
                </button>
              ))}
            </div>
          </div>

          {selected && (
            <form
              className="w-[364px] shrink-0 border-l border-line flex flex-col min-h-0"
              onSubmit={(e) => {
                e.preventDefault();
                create(selected);
              }}
            >
              <div className="flex-1 min-h-0 overflow-y-auto overflow-x-hidden p-4 space-y-3" data-testid="pf-tpl-preview">
                <Preview item={selected} values={values} themeId={themeId} />
                {selected.themeId && (
                  <label className="block text-xs">
                    <span className="font-medium text-ink-2 block mb-1">Temă</span>
                    <select
                      value={themeId ?? selected.themeId}
                      onChange={(e) => setThemeId(e.target.value as SlideThemeId)}
                      data-testid="pf-tpl-theme"
                      className={inputCls}
                    >
                      {Object.values(SLIDE_THEMES).map((t) => (
                        <option key={t.id} value={t.id}>
                          {t.name}
                        </option>
                      ))}
                    </select>
                  </label>
                )}
                {selected.fields.length > 0 && (
                  <p className="text-xs text-ink-2">
                    Completează acum (opțional) sau direct în document. Ce lași gol rămâne ca puncte de completat.
                  </p>
                )}
                {selected.fields.map((field) => (
                  <label key={field.key} className="block text-xs">
                    <span className="font-medium text-ink-2 block mb-1">{field.label}</span>
                    <input
                      type="text"
                      value={values[field.key] ?? ''}
                      onChange={(e) => setValues((prev) => ({ ...prev, [field.key]: e.target.value }))}
                      placeholder={field.placeholder}
                      className={inputCls}
                    />
                  </label>
                ))}
              </div>
              <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-line">
                <button
                  type="button"
                  onClick={onClose}
                  className="px-3 py-1.5 rounded-md border border-line text-xs font-medium text-ink-2 hover:text-ink hover:bg-surface-2 cursor-pointer"
                >
                  Anulează
                </button>
                <button
                  type="submit"
                  data-testid="pf-tpl-create-btn"
                  className="px-4 py-1.5 rounded-md bg-accent text-white text-xs font-medium hover:opacity-95 cursor-pointer"
                >
                  Deschide în {MODULE_NAMES[selected.module].short}
                </button>
              </div>
            </form>
          )}
        </div>
      </div>
    </div>
  );
};
