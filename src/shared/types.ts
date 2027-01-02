import type { DocBandStyle, DocPageSetup, DocStyle } from './doc-style';
export type DocumentKind = 'docs' | 'sheets' | 'slides' | 'pdf';

export type AppTheme = 'light' | 'dark';
export type UiScale = 100 | 115 | 130;

export type SlideThemeId =
  | 'classic-blue'
  | 'forest-green'
  | 'warm-amber'
  | 'slate-dark'
  | 'clean-white'
  | 'burgundy';

export type SlideLayoutKind =
  | 'title'
  | 'title-body'
  | 'title-image'
  | 'two-columns'
  | 'image-only';

export type SlidePathFill = 'norm' | 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess';

/** Geometria unei forme în formulele DrawingML (predefinită sau desenată liber). */
export interface SlideGeomDef {
  /** [nume, formulă], în ordinea din fișier. */
  guides: [string, string][];
  paths: { cmds: string; w?: number; h?: number; fill?: SlidePathFill; stroke?: boolean }[];
  /** Dreptunghiul textului: [stânga, sus, dreapta, jos] (nume de ghizi sau numere). */
  text?: [string, string, string, string];
}

/** Culorile sunt `#rrggbb` (+ alfa). */
export type SlidePaint =
  | { type: 'solid'; color: string }
  | {
      type: 'gradient';
      kind: 'linear' | 'radial' | 'rect';
      /** Grade, în sensul acelor de ceas de la axa orizontală. */
      angle: number;
      scaled: boolean;
      rotate: boolean;
      /** La cel radial: dreptunghiul de unde pleacă, ca fracții [stânga, sus, dreapta, jos] retrase. */
      focus?: [number, number, number, number];
      stops: { pos: number; color: string }[];
    }
  | { type: 'pattern'; preset: string; fg: string; bg: string }
  | { type: 'image'; src: string; tile?: { sx: number; sy: number; tx: number; ty: number }; crop?: [number, number, number, number]; opacity?: number; duotone?: [string, string] };

export interface SlideArrowEnd {
  type: 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
  w: 'sm' | 'med' | 'lg';
  len: 'sm' | 'med' | 'lg';
}

export interface SlideStroke {
  color: string;
  /** În px PatruFoi. */
  width: number;
  /** Numele `prstDash`; lipsă = continuă. */
  dash?: string;
  cap?: 'round' | 'square';
  join?: 'bevel' | 'miter';
  head?: SlideArrowEnd;
  tail?: SlideArrowEnd;
}

export interface SlideShadow {
  dx: number;
  dy: number;
  blur: number;
  color: string;
}

/**
 * Aspectul unei forme din .pptx: ce se desenează și fragmentele XML originale, care se scriu la loc cât timp
 * omul nu schimbă umplerea sau conturul.
 */
export interface SlideArt {
  /** Numele formei din fișier. */
  name?: string;
  /** `prstGeom`; lipsă = formă desenată liber (`custom`). */
  prst?: string;
  av?: Record<string, string>;
  custom?: SlideGeomDef;
  fill?: SlidePaint;
  line?: SlideStroke;
  shadow?: SlideShadow;
  flipH?: boolean;
  flipV?: boolean;
  /** Casetă de text a cărei formă e răsturnată: rotirea ei are deja cele 180° în plus. */
  textFlipped?: boolean;
  connector?: boolean;
  /** Px adăugați în jurul unui conector subțire, ca să poată fi prins; [orizontal, vertical] pe fiecare parte. */
  slack?: [number, number];
  xml: { geom: string; fill: string; line: string; effect: string };
  /** Imaginile cerute de `xml.fill` (`r:embed="PFMEDIA0"`), ca data URL. */
  media?: string[];
  /** Culoarea, conturul și grosimea de la import: cât timp sunt aceleași, se folosește aspectul din fișier. */
  was: { fill?: string; stroke?: string; strokeWidth?: number };
}

/** Fundal din fișier pe care o culoare sau o imagine nu îl pot spune (degradeu, model, dale). */
export interface SlideBackgroundFill {
  paint: SlidePaint;
  xml: string;
  media?: string[];
  /** `backgroundColor` de la import: dacă omul schimbă fundalul, umplerea din fișier nu mai contează. */
  was: string;
}

export interface SlideBoxBase {
  id: string;
  x: number;
  y: number;
  w: number;
  h: number;
  /** Rotirea în grade, în jurul centrului; lipsă = drept. */
  rot?: number;
  /** Grupurile din .pptx în care stă (`cheie:nume`, de la cel mai din afară): se refac la salvare. */
  group?: string[];
}

export interface SlideTextBox extends SlideBoxBase {
  kind: 'text';
  html: string;
  placeholder?: string;
  role?: 'title' | 'subtitle' | 'body';
  /** Margini interioare din bodyPr [top, right, bottom, left] în px. */
  insets?: [number, number, number, number];
  /** Ancorarea verticală a textului (implicit 'top'). */
  valign?: 'top' | 'middle' | 'bottom';
  /** Titlu importat care nu e îngroșat în fișier; lipsă = titlu îngroșat, ca în prezentările PatruFoi. */
  plainTitle?: boolean;
  /** Umplerea și conturul formei care ține textul (formă cu text din .pptx). */
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  /** Lipsă = dreptunghi. */
  geometry?: 'roundRect' | 'ellipse';
  /** Raza colțurilor din fișier, în px; lipsă = cea implicită. */
  cornerRadius?: number;
  art?: SlideArt;
  /** Retragerea bulinelor din fișier, în px; lipsă = cea implicită. */
  bulletIndent?: number;
  /** Casetă importată: textul care nu încape se vede în afara ei, ca în PowerPoint. */
  showOverflow?: boolean;
  /** `wrap="none"`: textul nu se rupe pe rânduri și iese din casetă după aliniere, ca în PowerPoint. */
  noWrap?: boolean;
  /** `anchorCtr`: blocul de text al unei casete fără rupere stă centrat în casetă. */
  anchorCtr?: boolean;
  /** Interlinia unei casete importate (1,2 = un rând din PowerPoint); lipsă = interlinia aplicației. */
  lineHeight?: number;
}

export interface SlideImageBox extends SlideBoxBase {
  kind: 'image';
  src: string;
  alt?: string;
  /**
   * Decuparea din fișier (`srcRect`): cât se taie din fiecare margine a imaginii, ca fracție din ea; o valoare
   * negativă adaugă margine. Ce rămâne umple toată caseta. Lipsă = imaginea întreagă, încadrată în casetă.
   */
  crop?: { l: number; t: number; r: number; b: number };
  flipH?: boolean;
  flipV?: boolean;
  art?: SlideArt;
  /** Fișierul original (EMF sau WMF) când `src` e desenul lui. */
  original?: string;
}

export type SlideShapeKind = 'rect' | 'circle' | 'arrow' | 'line';

export interface SlideShapeBox extends SlideBoxBase {
  kind: 'shape';
  shape: SlideShapeKind;
  strokeColor?: string;
  fillColor?: string;
  strokeWidth?: number;
  cornerRadius?: number;
  text?: string;
  art?: SlideArt;
  /**
   * La linie și săgeată: capetele [x1, y1, x2, y2] ca fracții din casetă (vertical, oblic, întors).
   * Lipsă = orizontală, de la stânga la dreapta, pe mijlocul casetei.
   */
  lineEnds?: [number, number, number, number];
  /** Vârf de săgeată și la primul capăt. */
  headArrow?: boolean;
}

export interface SlideTableBorder {
  color: string;
  /** Grosimea în px PatruFoi. */
  width: number;
}

export interface SlideTableCell {
  html: string;
  /** `#rrggbb` (+ alfa); lipsă = fără umplere. */
  fill?: string;
  /** Degradeul din fișier: cum se desenează și ce se scrie la loc cât timp `fill` e cel de la import. */
  gradient?: { css: string; xml: string; was: string };
  /** Culoarea textului fără culoare proprie. */
  color?: string;
  /** [sus, dreapta, jos, stânga]; null = fără linie. */
  borders?: (SlideTableBorder | null)[];
  /** [sus, dreapta, jos, stânga] în px. */
  insets?: [number, number, number, number];
  valign?: 'middle' | 'bottom';
  colSpan?: number;
  rowSpan?: number;
  /** Acoperită de o celulă unită: nu se desenează. */
  covered?: boolean;
}

export interface SlideTableBox extends SlideBoxBase {
  kind: 'table';
  /** Lățimile coloanelor în px; se întind proporțional pe lățimea casetei. */
  cols: number[];
  rows: { h: number; cells: SlideTableCell[] }[];
}

export interface SlideChartSeries {
  name: string;
  values: (number | null)[];
  /** `#rrggbb`. */
  color?: string;
  /** Culoare pe punct (plăcintă, inel). */
  pointColors?: string[];
  /** Degradeul, imaginea sau umbra seriei din fișier. */
  shape?: SlideChartShape;
}

/** `c:spPr`: ce se desenează și fragmentul scris la loc. */
export interface SlideChartShape {
  paint?: SlidePaint;
  noFill?: boolean;
  line?: { color: string; width: number };
  noLine?: boolean;
  shadow?: SlideShadow;
  xml: string;
  media?: string[];
}

export interface SlideChartData {
  type: SheetChartKind;
  title?: string;
  barDir?: 'bar';
  grouping?: SheetChartGrouping;
  legend: SheetChartLegend;
  showValues: boolean;
  /** Celulele goale la linie; lipsă = linia se întrerupe. */
  blanksAs?: 'zero' | 'span';
  categories: string[];
  series: SlideChartSeries[];
  /** Valorile X la „Puncte XY”. */
  xValues?: (number | null)[];
  /** Formatul numeric al valorilor din fișier (ex. `0%`). */
  format?: string;
  /** Limitele axei valorilor, dacă au fost puse de mână. */
  valMax?: number;
  valMin?: number;
  /** Liniile de grilă: ale axei valorilor și ale categoriilor (graficele citite din fișier). */
  gridLines?: boolean;
  catGridLines?: boolean;
  titleBold?: boolean;
  /** Golul dintre grupurile de bare și suprapunerea lor, în procente din lățimea unei bare. */
  gapWidth?: number;
  overlap?: number;
  legendPt?: number;
  /** Mărimile din fișier, în puncte. */
  titlePt?: number;
  textPt?: number;
  /** Culoarea etichetelor de valori. */
  labelColor?: string;
  /** Culorile textului din fișier: axe și legendă, respectiv titlu. */
  textColor?: string;
  titleColor?: string;
  /** Zona graficului: fundalul și chenarul. */
  area?: SlideChartShape;
  /** Pasul axei valorilor, dacă a fost pus de mână. */
  majorUnit?: number;
  catAxisLine?: boolean;
  valAxisLine?: boolean;
  gridColor?: string;
  /** Mărimile din fișier ale textului axelor și al etichetelor, în puncte. */
  axisPt?: number;
  labelPt?: number;
  /** Legenda așezată de mână: cât de jos începe (fracțiune din grafic) și `c:layout`-ul ei. */
  legendY?: number;
  legendLayout?: string;
  /** Fontul textului din grafic, așa cum îl spune fișierul (`+mn-lt` = al temei). */
  font?: string;
}

export interface SlideChartBox extends SlideBoxBase {
  kind: 'chart';
  /** Lipsă = grafic de un tip pe care nu îl putem afișa: rămâne locul lui. */
  chart?: SlideChartData;
}

export type SlideBox = SlideTextBox | SlideImageBox | SlideShapeBox | SlideTableBox | SlideChartBox;

export type SlideTransitionKind = 'none' | 'fade' | 'push' | 'wipe' | 'cover';

export interface SlideItem {
  id: string;
  layout: SlideLayoutKind;
  boxes: SlideBox[];
  backdrop?: SlideBox[];
  backgroundColor?: string;
  backgroundImage?: string;
  backgroundFill?: SlideBackgroundFill;
  transition?: SlideTransitionKind;
  transitionDuration?: number;
  /** Notele vorbitorului: text simplu, cu rânduri. Lipsă = fără note. */
  notes?: string;
}

/** Mărimea unui slide care nu e cel al aplicației (16:9, 10 × 5,625 in). */
export interface SlideSize {
  /** În px PatruFoi: lățimea e mereu 1280, înălțimea urmează raportul fișierului. */
  w: number;
  h: number;
  /** Mărimea reală din `sldSz`, în EMU, ca fișierul să rămână cum era. */
  cx: number;
  cy: number;
  type?: string;
}

export interface SlideDeck {
  /** Lipsă = 1280 × 720. */
  size?: SlideSize;
  title: string;
  themeId: SlideThemeId;
  slides: SlideItem[];
}

export type SheetCellAlign = 'left' | 'center' | 'right';
export type SheetNumberFormat = 'general' | 'number' | 'percent' | 'currency' | 'date';

export type SheetBorderStyle =
  | 'thin'
  | 'medium'
  | 'thick'
  | 'dashed'
  | 'dotted'
  | 'double'
  | 'hair'
  // Fără corespondent exact în aplicație: numele se păstrează pentru scriere.
  | 'mediumDashed'
  | 'dashDot'
  | 'mediumDashDot'
  | 'dashDotDot'
  | 'mediumDashDotDot'
  | 'slantDashDot';
export interface SheetBorderEdge {
  style: SheetBorderStyle;
  color?: string;
}
export interface SheetBorders {
  top?: SheetBorderEdge;
  right?: SheetBorderEdge;
  bottom?: SheetBorderEdge;
  left?: SheetBorderEdge;
}
export interface SheetCellStyle {
  bold?: boolean;
  align?: SheetCellAlign;
  bg?: string;
  numFmt?: SheetNumberFormat;
  /** Codul de format exact din fișierul Excel; `numFmt` rămâne categoria pentru butoane. */
  numFmtCode?: string;
  /** Încadrează textul pe mai multe rânduri. */
  wrap?: boolean;
  /** Lipsă = centrat vizual în aplicație; nu se scrie în fișier. */
  valign?: 'top' | 'center' | 'bottom';
  /** #rrggbb; lipsă = culoarea obișnuită a textului. */
  color?: string;
  /** Lipsă = fontul obișnuit (Calibri în fișier). */
  fontName?: string;
  /** În puncte; lipsă = 11. */
  fontSize?: number;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  borders?: SheetBorders;
}

export interface SheetMergeRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

/** 'bar' este `barChart` din Excel: coloane, sau bare orizontale cu `barDir: 'bar'`. */
export type SheetChartKind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';
export type SheetChartGrouping = 'clustered' | 'stacked' | 'percentStacked';
export type SheetChartLegend = 'right' | 'bottom' | 'top' | 'left' | 'none';

export interface SheetCellRangeRef {
  sheet: string;
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

export interface SheetChartSeries {
  nameRef?: SheetCellRangeRef;
  valuesRef: SheetCellRangeRef;
}

export interface SheetChart {
  id: string;
  kind: SheetChartKind;
  title: string;
  anchor: { row: number; col: number };
  widthPx: number;
  heightPx: number;
  /** La 'scatter', valorile X. */
  categoriesRef?: SheetCellRangeRef;
  series: SheetChartSeries[];
  /** Lipsă = coloane verticale (graficele salvate de versiunile mai vechi). */
  barDir?: 'bar';
  /** Doar la coloane, bare și arie; lipsă = alăturat. */
  grouping?: SheetChartGrouping;
  /** Lipsă = implicit: dreapta la plăcintă și inel, sus de la două serii, altfel fără. */
  legend?: SheetChartLegend;
  /** Lipsă = automat (coloane și linii cu cel mult 14 valori). */
  showValues?: boolean;
  /** Fișierul nu are titlu scris: Excel arată numele seriei unice. */
  autoTitle?: boolean;
  /** Celulele goale la linie și „Puncte XY”; lipsă = linia se întrerupe. */
  blanksAs?: 'zero' | 'span';
  /** Desenează și datele din rândurile și coloanele ascunse; lipsă = doar ce se vede, ca în Excel. */
  plotHidden?: boolean;
  /** Ancorat să nu se micșoreze când i se ascund rânduri sau coloane dedesubt; lipsă = se micșorează. */
  fixedSize?: boolean;
}

export interface SheetCellData {
  raw: string;
  value?: string | number | boolean | null;
  style?: SheetCellStyle;
  /** Text în fișier care arată ca număr sau TRUE/FALSE („2603”). */
  isText?: boolean;
  /** Doar la salvare: forma OOXML a formulei, când diferă de `raw`. */
  saveRaw?: string;
  /** Doar la salvare: formula e cea de la deschidere, dar rezultatul ei s-a schimbat. */
  valueChanged?: true;
}

export interface SheetStructureOp {
  axis: 'row' | 'col';
  kind: 'insert' | 'delete';
  /** De la 0, în coordonatele din momentul operației. */
  index: number;
  count: number;
}

export type PivotAgg = 'sum' | 'count' | 'average' | 'min' | 'max' | 'product' | 'countNums';
export type PivotShowAs = 'normal' | 'percentTotal' | 'percentRow' | 'percentCol';
export type PivotDateGroup = 'year' | 'quarter' | 'month';

export interface PivotAxisField {
  /** Numele din rândul de antet al sursei. */
  field: string;
  /** Doar la date calendaristice. */
  group?: PivotDateGroup;
  /** Cheile elementelor ascunse (`itemKey` din motorul de pivot). */
  hidden?: string[];
  /** Lipsă = după etichetă, crescător. `by` = 'label' sau indicele din `values`. */
  sort?: { by: 'label' | number; desc: boolean };
}

export interface PivotValueField {
  field: string;
  agg: PivotAgg;
  showAs?: PivotShowAs;
  /** Numele dat în Excel; se renunță la el când se schimbă calculul. */
  name?: string;
}

export interface SheetPivot {
  id: string;
  name: string;
  /** Include rândul de antet. */
  source: SheetCellRangeRef;
  /** Colțul stânga-sus al întregului bloc, cu tot cu zona de filtre. */
  anchor: { row: number; col: number };
  rows: PivotAxisField[];
  cols: PivotAxisField[];
  filters: PivotAxisField[];
  values: PivotValueField[];
  rowGrand: boolean;
  colGrand: boolean;
  subtotals: boolean;
  /** Cât ocupă acum, de la `anchor`. */
  size: { rows: number; cols: number };
  /** Formatarea pusă de om, pe coloană (de la `anchor.col`); rămâne la actualizare. */
  colStyles?: Record<number, Partial<SheetCellStyle>>;
  /** Citit din fișier: partea din pachet, dacă s-a schimbat, și dacă celulele se potrivesc cu calculul nostru. */
  fromFile?: { part: string; changed?: boolean; matches?: boolean };
  /** Șters de om, dar încă în originalul din care se peticește. */
  deleted?: true;
  /** Din fișier, cu lucruri pe care nu le știm reface: doar se afișează. */
  foreign?: true;
}

/** Interval închis de rânduri sau coloane, numărate de la 0. */
export type SheetSpan = [number, number];

export type SheetDataValidationSource =
  | { kind: 'list'; items: string[] }
  | { kind: 'range'; ref: string };

/** Listă derulantă (`dataValidation type="list"`) aplicată uneia sau mai multor zone. */
export interface SheetDataValidation {
  ranges: SheetMergeRange[];
  source: SheetDataValidationSource;
  /** Implicit `true` (blochează alte valori); `false` = permite și text liber. */
  strict?: boolean;
  /** Implicit `true` (celula goală e permisă). */
  allowBlank?: boolean;
  /** Zona spre care duce numele definit din `source` (`Orase` → `'2026'!$A$1:$A$3`), citită din fișier. */
  resolved?: string;
}

export interface SheetTabData {
  id: string;
  name: string;
  cells: Record<string, SheetCellData>;
  colWidths?: Record<number, number>;
  /** Doar înălțimile fixate (din fișier sau trase de utilizator), în px; restul sunt automate. */
  rowHeights?: Record<number, number>;
  /**
   * Rândurile și coloanele ascunse, în ordine; pot trece de grilă, până la capătul foii. Lipsă = nimic
   * ascuns; o listă goală = afișate de om, deci salvarea le afișează și în fișier.
   */
  hiddenRows?: SheetSpan[];
  hiddenCols?: SheetSpan[];
  /** Rândurile de date ale filtrelor cu criterii din fișier: ce e ascuns aici a ascuns filtrul. */
  filterRows?: SheetSpan[];
  merges?: SheetMergeRange[];
  validations?: SheetDataValidation[];
  /** Listele derulante au fost modificate de om (pentru peticire după restructurare). */
  validationsEdited?: true;
  charts?: SheetChart[];
  pivots?: SheetPivot[];
  csvDelimiter?: ',' | ';' | '\t';
  /** Inserările și ștergerile de rânduri / coloane de la deschidere, în ordine; motorul le reface pe original. */
  structureOps?: SheetStructureOp[];
  /** Doar din copii de recuperare vechi: structură schimbată fără listă, deci foaia nu poate fi peticită. */
  structureEdited?: true;
  /** Foaia nu a putut fi citită din fișier și apare goală. */
  unreadable?: true;
}

export interface SheetWorkbook {
  title: string;
  sheets: SheetTabData[];
  unsupportedChartCount?: number;
}

export type PageSize = 'A4' | 'Letter' | 'document';
export type PageOrientation = 'portrait' | 'landscape';
export type PageMargins = 'normal' | 'narrow' | 'wide' | 'document';
export type PageNumberPosition = 'footer' | 'header';
export type PageNumberFormat = 'number' | 'page-n' | 'page-n-of-total';
export type PageNumberAlign = 'left' | 'center' | 'right';

export interface RecentFile {
  path: string;
  name: string;
  kind: DocumentKind;
  lastOpened: string;
}

export interface DocxOpenResult {
  canceled?: boolean;
  kind?: DocumentKind;
  filePath?: string;
  fileName?: string;
  html?: string;
  pdfData?: Uint8Array;
  pdfInfo?: PdfInfo;
  deck?: SlideDeck;
  workbook?: SheetWorkbook;
  /** Copia .xlsx de la deschidere (doar id-ul) și hash-ul fișierului. */
  originalId?: string;
  targetHash?: string;
  pageSettings?: AutosaveSettings;
  markdownFrontmatter?: string;
  warnings?: string[];
  error?: string;
}

export interface PdfInfo {
  page_count: number;
  title?: string | null;
  author?: string | null;
  subject?: string | null;
  creator?: string | null;
  producer?: string | null;
  encrypted: boolean;
  file_size_bytes: number;
}

export interface PdfOpResult {
  ok?: boolean;
  canceled?: boolean;
  output_path?: string;
  page_count?: number;
  pdfData?: Uint8Array;
  versionCount?: number;
  redoCount?: number;
  fileSizeBytes?: number;
  error?: string;
}

export interface PdfSessionOpenResult {
  sessionId?: string;
  versionCount?: number;
  error?: string;
}

export interface PdfCommitWorkingResult {
  versionCount?: number;
  fileSizeBytes?: number;
  error?: string;
}

export interface PdfCommitResult extends SaveResult {
  versionCount?: number;
  fileSizeBytes?: number;
}

export interface ProseMirrorMark {
  type: string;
  attrs?: Record<string, unknown>;
}

export interface ProseMirrorNode {
  type?: string;
  attrs?: Record<string, unknown>;
  content?: ProseMirrorNode[];
  marks?: ProseMirrorMark[];
  text?: string;
}

export interface DocxSavePayload {
  /** Copia fișierului de la deschidere, textul de atunci și hash-ul fișierului de pe disc. */
  originalId?: string;
  targetHash?: string;
  baseDoc?: ProseMirrorNode;
  filePath?: string;
  doc?: ProseMirrorNode;
  html?: string;
  rawMarkdown?: string;
  markdownFrontmatter?: string;
  headerText?: string;
  footerText?: string;
  showPageNumbers?: boolean;
  pageNumberPosition?: PageNumberPosition;
  pageNumberFormat?: PageNumberFormat;
  pageNumberAlign?: PageNumberAlign;
  hideFirstPageNumber?: boolean;
  pageSize?: PageSize;
  orientation?: PageOrientation;
  margins?: PageMargins;
  /** Foaia din fișierul .docx: mărimea și marginile exacte. */
  page?: DocPageSetup;
  /** Aspectul unui .docx străin: stilul implicit, titlurile, antetul și subsolul. */
  docStyle?: DocStyle;
  headerStyle?: DocBandStyle;
  footerStyle?: DocBandStyle;
}

export interface DocCommentReply {
  author: string;
  /** ISO 8601, ora locală a celui care a scris. */
  date?: string;
  text: string;
}

/** Comentariu dintr-un .docx, doar de citit; textul comentat e marcat în editor cu `id`. */
export interface DocComment extends DocCommentReply {
  id: string;
  done: boolean;
  /** Are text marcat în document; dacă marcajul dispare din editor, textul a fost șters. */
  anchored: boolean;
  replies: DocCommentReply[];
}

export interface SaveResult {
  canceled?: boolean;
  filePath?: string;
  fileName?: string;
  error?: string;
  /** Tabel: originalul rămas valabil (lipsă = salvarea a refăcut fișierul) și hash-ul fișierului scris. */
  originalId?: string;
  targetHash?: string;
  /** Tabel: formule greșite salvate ca text (primele celule și numărul total). */
  brokenFormulas?: BrokenFormulaRef[];
  brokenFormulaCount?: number;
  /** Tabel: tabelele pivot n-au putut fi scrise ca pivot, doar ca valori. */
  pivotError?: string;
}

export interface BrokenFormulaRef {
  sheet: string;
  cell: string;
}

export interface AppSettings {
  theme: AppTheme;
  autoSaveEnabled: boolean;
  spellLanguages: string[];
  uiScale: UiScale;
  tutorialSeen?: boolean;
}

export type UnsavedAction = 'save' | 'discard' | 'cancel';
export type UnsavedContext = 'close' | 'merge';
export type OverwriteImportedAction = 'copy' | 'overwrite' | 'cancel';

export interface PrintPageOptions {
  suggestedName?: string;
  page?: DocPageSetup;
  pageSize?: PageSize;
  landscape?: boolean;
  margins?: PageMargins;
}

export interface AutosaveSettings {
  headerText?: string;
  footerText?: string;
  showPageNumbers?: boolean;
  pageNumberPosition?: PageNumberPosition;
  pageNumberFormat?: PageNumberFormat;
  pageNumberAlign?: PageNumberAlign;
  hideFirstPageNumber?: boolean;
  pageSize?: PageSize;
  orientation?: PageOrientation;
  margins?: PageMargins;
  /** Foaia din fișierul .docx: mărimea și marginile exacte. */
  page?: DocPageSetup;
  /** Aspectul unui .docx străin: stilul implicit, titlurile, antetul și subsolul. */
  docStyle?: DocStyle;
  headerStyle?: DocBandStyle;
  footerStyle?: DocBandStyle;
}

export interface AutosavePayload extends AutosaveSettings {
  docId: string;
  kind?: DocumentKind;
  fileName: string;
  filePath?: string | null;
  html?: string;
  data?: string;
  originalId?: string;
  targetHash?: string;
}

export interface AutosaveEntry {
  docId: string;
  kind?: DocumentKind;
  fileName: string;
  filePath: string | null;
  savedAt: string;
}

export interface AutosaveDocument extends AutosaveEntry, AutosaveSettings {
  html?: string;
  data?: string;
  originalId?: string;
  targetHash?: string;
}

export interface SavedSignature {
  id: string;
  name: string;
  dataUrl: string;
  createdAt: string;
}

export interface PatruFoiApi {
  getAppVersion: () => Promise<string>;
  copyText: (text: string) => Promise<void>;
  readClipboardText: () => Promise<string>;
  getSettings: () => Promise<AppSettings>;
  setTheme: (theme: AppTheme) => Promise<AppSettings>;
  setAutoSave: (enabled: boolean) => Promise<AppSettings>;
  setSpellLanguages: (languages: string[]) => Promise<AppSettings>;
  setUiScale: (scale: UiScale) => Promise<AppSettings>;
  setTutorialSeen: (seen: boolean) => Promise<AppSettings>;
  setDirtyState: (dirty: boolean, fileName?: string, docId?: string) => Promise<void>;
  setWindowTitle: (title: string) => Promise<void>;
  setFullScreen: (enabled: boolean) => Promise<void>;
  confirmUnsaved: (fileName: string, context?: UnsavedContext) => Promise<UnsavedAction>;
  /** With `alwaysAsk = false` it asks only when the file on disk holds something the save would drop. */
  confirmOverwriteImported: (
    fileName: string,
    filePath?: string,
    alwaysAsk?: boolean,
    /** Pierderi pe care fișierul singur nu le arată (foile necitite). */
    alsoLost?: string[],
  ) => Promise<OverwriteImportedAction>;
  notifySaveBeforeCloseDone: (saved: boolean) => void;
  getRecentFiles: () => Promise<RecentFile[]>;
  removeRecentFile: (filePath: string) => Promise<RecentFile[]>;
  clearRecentFiles: () => Promise<void>;

  openFileDialog: (kind?: DocumentKind) => Promise<DocxOpenResult>;
  openFilePath: (filePath: string) => Promise<DocxOpenResult>;
  showItemInFolder: (filePath: string) => Promise<void>;
  saveDocx: (payload: DocxSavePayload) => Promise<SaveResult>;
  saveDocxAs: (payload: DocxSavePayload) => Promise<SaveResult>;
  docsPreviewMarkdown: (html: string, frontmatter?: string) => Promise<string>;
  docsParseMarkdown: (
    markdown: string,
    filePath?: string,
  ) => Promise<{ html: string; warnings: string[]; markdownFrontmatter?: string }>;
  exportPdf: (options?: PrintPageOptions) => Promise<SaveResult>;
  slidesExportPdf: (suggestedName?: string) => Promise<SaveResult>;
  slidesSave: (payload: { filePath?: string; deck: SlideDeck }) => Promise<SaveResult>;
  slidesSaveAs: (payload: { filePath?: string; deck: SlideDeck }) => Promise<SaveResult>;
  /** Modelul citit din copia de la deschidere; `null` dacă nu mai există. */
  sheetsReadOriginal: (originalId: string) => Promise<SheetWorkbook | null>;
  sheetsReadExtras: (originalId: string) => Promise<import('./sheet-extras').SheetExtras | null>;
  sheetsReadPivots: (originalId: string) => Promise<{ sheet: string; pivot: SheetPivot }[]>;
  docsReadOriginal: (originalId: string) => Promise<{ html: string } | null>;
  docsReadComments: (originalId: string) => Promise<DocComment[]>;
  sheetsSave: (payload: {
    filePath?: string;
    workbook: SheetWorkbook;
    activeSheetIdx?: number;
    originalId?: string;
    targetHash?: string;
    pivots?: import('./sheet-pivot-file').PivotFileJob;
  }) => Promise<SaveResult>;
  sheetsSaveAs: (payload: {
    filePath?: string;
    workbook: SheetWorkbook;
    activeSheetIdx?: number;
    csvOnly?: boolean;
    originalId?: string;
    targetHash?: string;
    pivots?: import('./sheet-pivot-file').PivotFileJob;
    rebuild?: boolean;
  }) => Promise<SaveResult>;
  printDocument: (options?: PrintPageOptions) => Promise<{ ok: boolean; error?: string }>;
  pickImageAsDataUrl: () => Promise<{ canceled?: boolean; dataUrl?: string; error?: string }>;
  writeAutosave: (payload: AutosavePayload) => Promise<void>;
  clearAutosave: (docId: string) => Promise<void>;
  listAutosaves: () => Promise<AutosaveEntry[]>;
  readAutosave: (docId: string) => Promise<AutosaveDocument | null>;

  pdfOpenSession: (filePath: string) => Promise<PdfSessionOpenResult>;
  pdfCloseSession: (sessionId: string) => Promise<void>;
  pdfCommitWorking: (sessionId: string, data: Uint8Array) => Promise<PdfCommitWorkingResult>;
  pdfUndo: (sessionId: string) => Promise<PdfOpResult>;
  pdfRedo: (sessionId: string) => Promise<PdfOpResult>;
  pdfCommit: (sessionId: string, data: Uint8Array | null, saveAs?: boolean) => Promise<PdfCommitResult>;
  pdfRotatePage: (
    sessionId: string,
    pages: number | number[] | 'all',
    degrees: number,
  ) => Promise<PdfOpResult>;
  pdfReorderPages: (sessionId: string, pageOrder: number[]) => Promise<PdfOpResult>;
  pdfInsertBlankPage: (sessionId: string, afterPage: number | 'end') => Promise<PdfOpResult>;
  pdfExtractPages: (
    sessionId: string,
    pageNumbers: number[],
  ) => Promise<{
    canceled?: boolean;
    filePath?: string;
    fileName?: string;
    pageCount?: number;
    error?: string;
  }>;
  pdfPickFiles: () => Promise<{ canceled?: boolean; filePaths: string[] }>;
  pdfMergeFiles: (filePaths: string[], defaultOutputPath?: string) => Promise<PdfOpResult>;
  pdfPickImages: () => Promise<{ canceled?: boolean; filePaths: string[] }>;
  pdfFromImages: (imagePaths: string[], pageMode?: 'a4' | 'auto') => Promise<PdfOpResult>;
  pdfExportMarkdown: (sessionId: string) => Promise<{ canceled?: boolean; outputPath?: string; pageCount?: number; error?: string }>;
  pdfExtractText: (sessionId: string) => Promise<{
    pageCount?: number;
    pages?: { page: number; text: string }[];
    suggestedTitle?: string;
    error?: string;
  }>;
  pdfPrint: (sessionId: string, data: Uint8Array | null) => Promise<{ ok: boolean; error?: string }>;
  pdfListSignatures: () => Promise<SavedSignature[]>;
  pdfSaveSignature: (name: string, dataUrl: string) => Promise<SavedSignature[]>;
  pdfDeleteSignature: (id: string) => Promise<SavedSignature[]>;

  onOpenFileFromOS: (callback: (filePath: string) => void) => () => void;
  takePendingFile: () => Promise<string | null>;
  onSpellLanguagesChanged: (callback: (languages: string[]) => void) => () => void;
  onSaveBeforeClose: (callback: () => void) => () => void;
  onExternalLinkBlocked: (callback: (url: string) => void) => () => void;
}
