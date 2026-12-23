import { AnnotationEditorParamsType, AnnotationEditorType } from 'pdfjs-dist';

export type PdfAnnotationTool = 'cursor' | 'marker' | 'pen' | 'note' | 'stamp';

export interface SwatchOption {
  hex: string;
  label: string;
}

export const PDF_EDITOR_MODE: Record<PdfAnnotationTool, number> = {
  cursor: AnnotationEditorType.NONE,
  marker: AnnotationEditorType.HIGHLIGHT,
  pen: AnnotationEditorType.INK,
  note: AnnotationEditorType.FREETEXT,
  stamp: AnnotationEditorType.STAMP,
};

export const PDF_COLOR_PARAM: Partial<Record<PdfAnnotationTool, number>> = {
  marker: AnnotationEditorParamsType.HIGHLIGHT_COLOR,
  pen: AnnotationEditorParamsType.INK_COLOR,
  note: AnnotationEditorParamsType.FREETEXT_COLOR,
};

// PatruFoi brand-harmonized palettes (original selection, high legibility on white paper)
export const MARKER_SWATCHES: readonly SwatchOption[] = [
  { hex: '#FEF08A', label: 'Galben' },
  { hex: '#BBF7D0', label: 'Verde mentă' },
  { hex: '#BAE6FD', label: 'Albastru deschis' },
  { hex: '#FECDD3', label: 'Roz pastel' },
  { hex: '#FED7AA', label: 'Portocaliu deschis' },
];

export const STROKE_SWATCHES: readonly SwatchOption[] = [
  { hex: '#1E293B', label: 'Antracit' },
  { hex: '#D23F3F', label: 'Roșu PatruFoi' },
  { hex: '#3557D4', label: 'Albastru PatruFoi' },
  { hex: '#1E8E5A', label: 'Verde PatruFoi' },
  { hex: '#7C3AED', label: 'Violet' },
];

export const PDF_LIMITS = {
  minZoom: 0.4,
  maxZoom: 3.0,
  initialMaxZoom: 1.25,
  zoomStep: 0.1,
  maxCanvasPixels: 8_388_608, // 8 MP cap for low-RAM PCs (W6)
  thumbnailWidthPx: 96,
  thumbnailRetentionRadius: 20,
} as const;

export const PDF_ZOOM_PRESETS = [50, 75, 100, 125, 150, 200] as const;
export const PDF_NOTE_FONT_SIZES = [8, 10, 12, 14, 16, 18, 24, 30, 36] as const;

export function swatchesForTool(tool: PdfAnnotationTool): readonly SwatchOption[] | null {
  if (tool === 'marker') return MARKER_SWATCHES;
  if (tool === 'pen' || tool === 'note') return STROKE_SWATCHES;
  return null;
}

export function defaultColorForTool(tool: PdfAnnotationTool): string {
  return tool === 'marker' ? MARKER_SWATCHES[0].hex : STROKE_SWATCHES[0].hex;
}
