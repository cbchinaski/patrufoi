import type { DocumentKind } from './types';

export interface ModuleRegistryMeta {
  ext: readonly string[];
  filterName: string;
}

export const MODULE_DEFINITIONS: Record<DocumentKind, ModuleRegistryMeta> = {
  docs: { ext: ['docx', 'md', 'markdown', 'txt'], filterName: 'Documente Word, Markdown și text' },
  pdf: { ext: ['pdf'], filterName: 'Documente PDF' },
  slides: { ext: ['pptx'], filterName: 'Prezentări PowerPoint' },
  sheets: { ext: ['xlsx', 'csv'], filterName: 'Foi de calcul Excel' },
} as const;

const MODULE_ORDER: readonly DocumentKind[] = ['docs', 'pdf', 'sheets', 'slides'];

/** Detects the PatruFoi module kind from a file path using `MODULE_DEFINITIONS`. */
export function detectKindFromPath(filePath: string): DocumentKind {
  const dot = filePath.lastIndexOf('.');
  const ext = dot >= 0 ? filePath.slice(dot + 1).toLowerCase() : '';
  for (const kind of MODULE_ORDER) {
    if (MODULE_DEFINITIONS[kind].ext.includes(ext)) {
      return kind;
    }
  }
  return 'docs';
}

/** Builds native open-file dialog filters from `MODULE_DEFINITIONS`. */
export function buildOpenDialogFilters(
  kind?: DocumentKind,
): { name: string; extensions: string[] }[] {
  if (kind && kind in MODULE_DEFINITIONS) {
    const def = MODULE_DEFINITIONS[kind];
    return [{ name: def.filterName, extensions: [...def.ext] }];
  }
  const allExtensions = MODULE_ORDER.flatMap((k) => [...MODULE_DEFINITIONS[k].ext]);
  return [
    { name: 'Documente Office și PDF', extensions: allExtensions },
    ...MODULE_ORDER.map((k) => ({
      name: MODULE_DEFINITIONS[k].filterName,
      extensions: [...MODULE_DEFINITIONS[k].ext],
    })),
  ];
}
