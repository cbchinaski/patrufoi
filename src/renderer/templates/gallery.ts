/** Catalogul galeriei „Nou din șablon”: aceeași formă pentru toate modulele. */
import type { ProseMirrorNode, SheetWorkbook, SlideDeck, SlideThemeId } from '@shared/types';
import { moreDocumentTemplates } from './docs';
import { buildTemplateDocument, DOCUMENT_TEMPLATES, type TemplateField } from './index';
import { SHEET_TEMPLATES } from './sheets';
import { SLIDE_TEMPLATES } from './slides';

export type TemplateModule = 'docs' | 'sheets' | 'slides';

export type TemplateResult =
  | { kind: 'docs'; fileName: string; content: ProseMirrorNode }
  | { kind: 'sheets'; fileName: string; workbook: SheetWorkbook }
  | { kind: 'slides'; fileName: string; deck: SlideDeck };

export interface GalleryItem {
  id: string;
  module: TemplateModule;
  category: string;
  title: string;
  description: string;
  fields: TemplateField[];
  /** Doar la prezentări: tema propusă. */
  themeId?: SlideThemeId;
  build: (values: Record<string, string>, themeId?: SlideThemeId) => TemplateResult;
}

export function galleryItems(now: Date = new Date()): GalleryItem[] {
  const docs = [...DOCUMENT_TEMPLATES, ...moreDocumentTemplates(now)].map(
    (t): GalleryItem => ({
      id: t.id,
      module: 'docs',
      category: 'Documente',
      title: t.title,
      description: t.description,
      fields: t.fields,
      build: (values) => ({ kind: 'docs', ...buildTemplateDocument(t, values) }),
    }),
  );
  const sheets = SHEET_TEMPLATES.map(
    (t): GalleryItem => ({
      id: t.id,
      module: 'sheets',
      category: t.category,
      title: t.title,
      description: t.description,
      fields: [],
      build: () => ({ kind: 'sheets', fileName: t.fileName(now), workbook: t.build(now) }),
    }),
  );
  const slides = SLIDE_TEMPLATES.map(
    (t): GalleryItem => ({
      id: t.id,
      module: 'slides',
      category: t.category,
      title: t.title,
      description: t.description,
      fields: [],
      themeId: t.themeId,
      build: (_values, themeId) => ({ kind: 'slides', fileName: t.fileName(now), deck: t.build(now, themeId ?? t.themeId) }),
    }),
  );
  return [...docs, ...sheets, ...slides];
}

const plain = (s: string) => s.normalize('NFD').replace(/\p{M}/gu, '').toLowerCase();

/** Fiecare cuvânt căutat trebuie să apară în titlu, descriere sau categorie; diacriticele nu contează. */
export function matchesSearch(item: GalleryItem, query: string): boolean {
  const text = plain(`${item.title} ${item.description} ${item.category}`);
  return plain(query).split(/\s+/).every((word) => text.includes(word));
}
