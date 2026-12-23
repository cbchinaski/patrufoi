import React from 'react';
import { MODULE_DEFINITIONS } from '@shared/modules-registry';
import type { DocumentKind } from '@shared/types';
import type { WordEditor } from './docs/WordEditor';
import type { PdfWorkspace } from './pdf/PdfWorkspace';
import type { SlidesWorkspace } from './slides/SlidesWorkspace';
import type { SheetsWorkspace } from './sheets/SheetsWorkspace';

type WordEditorProps = React.ComponentProps<typeof WordEditor>;
type PdfWorkspaceProps = React.ComponentProps<typeof PdfWorkspace>;
type SlidesWorkspaceProps = React.ComponentProps<typeof SlidesWorkspace>;
type SheetsWorkspaceProps = React.ComponentProps<typeof SheetsWorkspace>;

type ModuleLoader<P> = (() => Promise<{ default: React.ComponentType<P> }>) | null;

export const MODULES: {
  docs: { ext: readonly string[]; load: NonNullable<ModuleLoader<WordEditorProps>> };
  pdf: { ext: readonly string[]; load: NonNullable<ModuleLoader<PdfWorkspaceProps>> };
  slides: { ext: readonly string[]; load: NonNullable<ModuleLoader<SlidesWorkspaceProps>> };
  sheets: { ext: readonly string[]; load: NonNullable<ModuleLoader<SheetsWorkspaceProps>> };
} = {
  docs: {
    ext: MODULE_DEFINITIONS.docs.ext,
    load: () => import('./docs/WordEditor').then((m) => ({ default: m.WordEditor })),
  },
  pdf: {
    ext: MODULE_DEFINITIONS.pdf.ext,
    load: () => import('./pdf/PdfWorkspace').then((m) => ({ default: m.PdfWorkspace })),
  },
  slides: {
    ext: MODULE_DEFINITIONS.slides.ext,
    load: () => import('./slides/SlidesWorkspace').then((m) => ({ default: m.SlidesWorkspace })),
  },
  sheets: {
    ext: MODULE_DEFINITIONS.sheets.ext,
    load: () => import('./sheets/SheetsWorkspace').then((m) => ({ default: m.SheetsWorkspace })),
  },
};

export function isModuleComingSoon(kind: DocumentKind): boolean {
  return MODULES[kind].load === null;
}

export const LazyWordEditor = React.lazy(MODULES.docs.load);
export const LazyPdfWorkspace = React.lazy(MODULES.pdf.load);
export const LazySlidesWorkspace = React.lazy(MODULES.slides.load);
export const LazySheetsWorkspace = React.lazy(MODULES.sheets.load);
