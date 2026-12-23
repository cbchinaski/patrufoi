import fs from 'node:fs/promises';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { normalizeDocxSymbols } from './docx-sym';
import {
  APP_ASPECT_PROPERTY,
  prepareDocxStyles,
  sectionBandXml,
  type PreparedDocx,
} from './docx-style-restore';
import {
  readCellFormat,
  readParaFormat,
  readRowFormat,
  readRuleLook,
  readTableFormat,
  type DocBandStyle,
  type DocBorder,
  type DocCellFormat,
  type DocListLevel,
  type DocPageSetup,
  type DocFlow,
  type DocParaFormat,
  type DocStyle,
  type DocTextStyle,
} from '../shared/doc-style';
import { placeholderImage } from './docx-placeholder';
import { readComments, wrapComments } from './docx-comments';
import { writeFileAtomic } from './fs-safe';
import {
  AlignmentType,
  Tab,
  type TabStopDefinition,
  BorderStyle,
  Document,
  ExternalHyperlink,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  Packer,
  PageBreak,
  PageNumber,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableOfContents,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
  convertInchesToTwip,
  HeightRule,
  TableLayoutType,
  VerticalAlignTable,
} from 'docx';
import type { ILevelsOptions } from 'docx';
import type {
  AutosaveSettings,
  DocxSavePayload,
  PageNumberAlign,
  PageNumberFormat,
  PageOrientation as AppPageOrientation,
  ProseMirrorMark,
  ProseMirrorNode,
} from '../shared/types';
import { getMarginsPx, getMarginsTwips, getPagePx, getPageTwips, pageChoice } from '../shared/page-setup';
import { fixCedillaDiacritics } from '../shared/diacritics';

const COMMON_DOCX_STYLE_MAP: string[] = [
  // Lists MUST match before 'List Paragraph' so bullet/numbered lists keep <ul>/<ol>
  'p:unordered-list(1) => ul > li:fresh',
  'p:unordered-list(2) => ul|ol > li > ul > li:fresh',
  'p:unordered-list(3) => ul|ol > li > ul|ol > li > ul > li:fresh',
  'p:ordered-list(1) => ol > li:fresh',
  'p:ordered-list(2) => ol|ul > li > ol > li:fresh',
  'p:ordered-list(3) => ol|ul > li > ol|ul > li > ol > li:fresh',
  ...[4, 5, 6].flatMap((depth) => {
    const above = 'ul|ol > li > '.repeat(depth - 1);
    return [
      `p:unordered-list(${depth}) => ${above}ul > li:fresh`,
      `p:ordered-list(${depth}) => ${above}ol > li:fresh`,
    ];
  }),
  // Titles & headings
  "p[style-name='Title'] => h1:fresh",
  "p[style-name='Main Title'] => h1:fresh",
  'p.MainTitle => h1:fresh',
  "p[style-name='Subtitle'] => h5:fresh",
  "p[style-name='Sub Title'] => h5:fresh",
  "p[style-name='TOC Heading'] => h2:fresh",
  'p.TOCHeading => h2:fresh',
  "p[style-name='Heading 4'] => h4:fresh",
  "p[style-name='Heading 5'] => h4:fresh",
  "p[style-name='Heading 6'] => h4:fresh",
  // Quotes & code
  "p[style-name='Quote'] => blockquote > p:fresh",
  "p[style-name='Intense Quote'] => blockquote > p:fresh",
  "p[style-name='Block Text'] => blockquote > p:fresh",
  "p[style-name='Code'] => pre:fresh",
  // Common Word body / spacing / list / TOC / caption paragraph styles
  "p[style-name='No Spacing'] => p:fresh",
  'p.NoSpacing => p:fresh',
  "p[style-name='Body Text'] => p:fresh",
  'p.BodyText => p:fresh',
  "p[style-name='BodyText1'] => p:fresh",
  'p.BodyText1 => p:fresh',
  "p[style-name='Body Text 1'] => p:fresh",
  "p[style-name='Body Text 2'] => p:fresh",
  "p[style-name='Body Text 3'] => p:fresh",
  "p[style-name='Body Text First Indent'] => p:fresh",
  "p[style-name='Body Text Indent'] => p:fresh",
  "p[style-name='List Paragraph'] => p:fresh",
  'p.ListParagraph => p:fresh',
  "p[style-name='Normal (Web)'] => p:fresh",
  "p[style-name='Plain Text'] => p:fresh",
  "p[style-name='Compact'] => p:fresh",
  "p[style-name='Caption'] => p:fresh",
  "p[style-name='Header'] => p:fresh",
  "p[style-name='Footer'] => p:fresh",
  "p[style-name='Footnote Text'] => p:fresh",
  "p[style-name='Endnote Text'] => p:fresh",
  "p[style-name='toc 1'] => p:fresh",
  'p.TOC1 => p:fresh',
  "p[style-name='toc 2'] => p:fresh",
  'p.TOC2 => p:fresh',
  "p[style-name='toc 3'] => p:fresh",
  'p.TOC3 => p:fresh',
  "p[style-name='toc 4'] => p:fresh",
  'p.TOC4 => p:fresh',
  // Common Word character (run) styles
  "r[style-name='Strong'] => strong",
  "r[style-name='Emphasis'] => em",
  "r[style-name='Intense Emphasis'] => em",
  "r[style-name='Subtle Emphasis'] => em",
  "r[style-name='Book Title'] => em",
  "r[style-name='Default Paragraph Font'] => span",
  "r[style-name='Hyperlink'] => span",
  "r[style-name='FollowedHyperlink'] => span",
  "r[style-name='Heading 1 Char'] => span",
  "r[style-name='Heading 2 Char'] => span",
  "r[style-name='Heading 3 Char'] => span",
  "r[style-name='Title Char'] => span",
  "r[style-name='Subtitle Char'] => span",
  "r[style-name='Quote Char'] => span",
  "r[style-name='Body Text Char'] => span",
  "r[style-name='No Spacing Char'] => span",
  "r[style-name='Footnote Reference'] => sup",
  "r[style-name='Endnote Reference'] => sup",
  "p[style-name='PatruFoiPageBreak'] => div.pf-docx-page-break:fresh",
  "p[style-name='PatruFoiPageBreakPrevious'] => div.pf-docx-page-break.pf-join-previous:fresh",
  "p[style-name='PatruFoiPageBreakNext'] => div.pf-docx-page-break.pf-join-next:fresh",
];

function formatImportWarning(raw: string): string {
  const pMatch = raw.match(/^Unrecognised paragraph style:\s*'([^']+)'/i);
  if (pMatch) {
    return `Stil de paragraf simplificat: „${pMatch[1]}”`;
  }
  const rMatch = raw.match(/^Unrecognised run style:\s*'([^']+)'/i);
  if (rMatch) {
    return `Stil de text simplificat: „${rMatch[1]}”`;
  }
  return raw;
}

function decodeXmlEntities(raw: string): string {
  return raw
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function readXmlAttr(tag: string, name: string): string | undefined {
  const re = new RegExp(`(?:^|\\s)${name}\\s*=\\s*"([^"]*)"`, 'i');
  return tag.match(re)?.[1];
}

/** Foaia secțiunii folosite, exact cum e scrisă. */
function readPageSetup(sectXml: string): { page: DocPageSetup; landscape: boolean } {
  const size = sectXml.match(/<w:pgSz\b[^>]*\/?>/i)?.[0] ?? '';
  const mar = sectXml.match(/<w:pgMar\b[^>]*\/?>/i)?.[0] ?? '';
  const value = (tag: string, name: string, fallback: number) => {
    const n = Number(readXmlAttr(tag, name) ?? fallback);
    return Number.isFinite(n) && n >= 0 ? n : fallback;
  };
  const a4 = getPageTwips('A4');
  const w = value(size, 'w:w', a4.width) || a4.width;
  const h = value(size, 'w:h', a4.height) || a4.height;
  return {
    landscape: readXmlAttr(size, 'w:orient')?.toLowerCase() === 'landscape' || w > h,
    page: {
      shortTw: Math.min(w, h),
      longTw: Math.max(w, h),
      // O margine negativă în Word înseamnă „exact atât, chiar peste antet”.
      topTw: Math.abs(Number(readXmlAttr(mar, 'w:top') ?? 1440)) || 0,
      rightTw: value(mar, 'w:right', 1440),
      bottomTw: Math.abs(Number(readXmlAttr(mar, 'w:bottom') ?? 1440)) || 0,
      leftTw: value(mar, 'w:left', 1440),
      headerTw: value(mar, 'w:header', 720),
      footerTw: value(mar, 'w:footer', 720),
      gutterTw: value(mar, 'w:gutter', 0),
    },
  };
}

interface ParsedBand {
  text: string;
  hasPage: boolean;
  hasNumPages: boolean;
  hasPaginaWord: boolean;
  align: PageNumberAlign;
}

function parseHeaderFooterXml(xml: string): ParsedBand {
  const instrTexts = [...xml.matchAll(/<w:instrText[^>]*>([\s\S]*?)<\/w:instrText>/gi)].map(
    (m) => m[1],
  );
  const fldSimples = [...xml.matchAll(/<w:fldSimple[^>]*w:instr="([^"]*)"/gi)].map((m) => m[1]);
  const allInstr = [...instrTexts, ...fldSimples].join(' ');
  const hasPage = /\bPAGE\b/i.test(allInstr);
  const hasNumPages = /\bNUMPAGES\b/i.test(allInstr);

  const jcMatch = xml.match(/<w:jc\b[^>]*w:val="([^"]+)"/i);
  const jcVal = jcMatch?.[1]?.toLowerCase();
  const align: PageNumberAlign =
    jcVal === 'left' || jcVal === 'start'
      ? 'left'
      : jcVal === 'right' || jcVal === 'end'
        ? 'right'
        : 'center';

  // Extract visible runs outside field results; if PAGE field exists, split off the page-number suffix.
  const withoutInstr = xml.replace(/<w:instrText[^>]*>[\s\S]*?<\/w:instrText>/gi, '');
  const textParts = [...withoutInstr.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi)].map((m) =>
    decodeXmlEntities(m[1]),
  );
  const fullText = textParts.join('').replace(/\s+/g, ' ').trim();
  const hasPaginaWord = /\bPagina\b/i.test(fullText);

  let customText = fullText;
  if (hasPage) {
    const sepIdx = fullText.indexOf('—');
    if (sepIdx >= 0) {
      customText = fullText.slice(0, sepIdx).trim();
    } else if (/^(Pagina\s*)?\d*(\s+din\s+\d*)?$/i.test(fullText)) {
      customText = '';
    }
  }

  return { text: customText, hasPage, hasNumPages, hasPaginaWord, align };
}

async function extractDocxPageSettings(
  buffer: Buffer,
  styles: PreparedDocx,
): Promise<AutosaveSettings | undefined> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const docXml = await zip.file('word/document.xml')?.async('string');
    if (!docXml) return undefined;

    const sectMatches = [...docXml.matchAll(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/gi)];
    const sectXml = sectMatches[sectMatches.length - 1]?.[0] ?? '';

    const { page, landscape } = readPageSetup(sectXml);
    const orientation: AppPageOrientation = landscape ? 'landscape' : 'portrait';
    const { pageSize, margins } = pageChoice(page);

    let hideFirstPageNumber = false;
    const titlePgMatch = sectXml.match(/<w:titlePg\b[^>]*\/?>/i);
    if (titlePgMatch) {
      const val = readXmlAttr(titlePgMatch[0], 'w:val')?.toLowerCase();
      hideFirstPageNumber = val !== 'false' && val !== '0';
    }

    const readBand = async (kind: 'header' | 'footer', style: DocBandStyle | undefined): Promise<ParsedBand> => {
      const xml = await sectionBandXml(zip, docXml, kind);
      const parsed = xml ? parseHeaderFooterXml(xml) : undefined;
      if (!parsed || !(parsed.text || parsed.hasPage)) {
        return { text: '', hasPage: false, hasNumPages: false, hasPaginaWord: false, align: 'center' };
      }
      // Cu stiluri rezolvate, alinierea vine din ele; lipsa lui `w:jc` înseamnă stânga.
      return style ? { ...parsed, align: style.align } : parsed;
    };
    const headerBand = await readBand('header', styles.headerStyle);
    const footerBand = await readBand('footer', styles.footerStyle);

    const numInHeader = headerBand.hasPage;
    const numInFooter = footerBand.hasPage;
    const showPageNumbers = numInHeader || numInFooter;
    const activeNumBand = numInHeader ? headerBand : footerBand;
    const pageNumberFormat: PageNumberFormat = activeNumBand.hasNumPages
      ? 'page-n-of-total'
      : activeNumBand.hasPaginaWord
        ? 'page-n'
        : 'number';

    return {
      pageSize,
      orientation,
      margins,
      // Documentele aplicației se potrivesc cu presetările; numai cele străine își țin foaia.
      ...(styles.flavor === 'generic' ? { page } : {}),
      headerText: fixCedillaDiacritics(headerBand.text),
      footerText: fixCedillaDiacritics(footerBand.text),
      showPageNumbers,
      pageNumberPosition: numInHeader ? 'header' : 'footer',
      pageNumberFormat,
      pageNumberAlign: showPageNumbers ? activeNumBand.align : 'center',
      hideFirstPageNumber,
      ...(styles.docStyle ? { docStyle: styles.docStyle } : {}),
      ...(styles.headerStyle && headerBand.text + (headerBand.hasPage ? 'x' : '') ? { headerStyle: styles.headerStyle } : {}),
      ...(styles.footerStyle && footerBand.text + (footerBand.hasPage ? 'x' : '') ? { footerStyle: styles.footerStyle } : {}),
    };
  } catch {
    return undefined;
  }
}

interface MammothNode {
  type?: string;
  breakType?: string;
  value?: string;
  name?: string;
  styleId?: string | null;
  styleName?: string | null;
  numbering?: unknown;
  children?: MammothNode[];
}

function hasPageBreakChild(node: MammothNode): boolean {
  if (node.type === 'break' && node.breakType === 'page') return true;
  if (!Array.isArray(node.children)) return false;
  return node.children.some(hasPageBreakChild);
}

function hasNonBreakContent(node: MammothNode): boolean {
  if (node.type === 'break') return false;
  if (node.type === 'text') return Boolean(node.value && node.value.length > 0);
  if (node.type === 'image' || node.type === 'tab') return true;
  if (!Array.isArray(node.children)) return false;
  return node.children.some(hasNonBreakContent);
}

const isMark = (node: MammothNode, kind: 'p' | 'r') =>
  node.type === 'bookmarkStart' && Boolean(node.name?.startsWith(`_pfm_${kind}_`));

function splitChildrenAtPageBreaks(children: MammothNode[]): MammothNode[][] {
  const segments: MammothNode[][] = [[]];
  for (const child of children) {
    if (child.type === 'break' && child.breakType === 'page') {
      segments.push([]);
      continue;
    }
    if (hasPageBreakChild(child) && Array.isArray(child.children)) {
      const childSegments = splitChildrenAtPageBreaks(child.children);
      for (let i = 0; i < childSegments.length; i++) {
        const part = childSegments[i];
        if (part.length > 0) {
          segments[segments.length - 1].push({ ...child, children: part });
        }
        if (i < childSegments.length - 1) {
          segments.push([]);
        }
      }
      continue;
    }
    segments[segments.length - 1].push(child);
  }
  return segments;
}

/** `join`: ruptura stătea în același paragraf Word cu textul dinaintea ei sau cu cel de după. */
function makeBreakNode(template: MammothNode, join: '' | 'Previous' | 'Next'): MammothNode {
  // Un paragraf numai cu ruptura își trimite semnul cu ea.
  const mark = join === '' ? template.children?.find((c) => isMark(c, 'p')) : undefined;
  return {
    ...template,
    styleId: `PatruFoiPageBreak${join}`,
    styleName: `PatruFoiPageBreak${join}`,
    // Ruptura dintr-un element de listă stă între liste, nu în element.
    numbering: null,
    children: [...(mark ? [mark] : []), { type: 'run', children: [{ type: 'text', value: '\u200B' }] }],
  };
}

function preserveTopLevelPageBreaks(docEl: MammothNode): MammothNode {
  if (!Array.isArray(docEl.children)) return docEl;
  const next: MammothNode[] = [];
  for (const child of docEl.children) {
    if (child.type === 'paragraph' && hasPageBreakChild(child)) {
      const segments = splitChildrenAtPageBreaks(child.children ?? []);
      const paraMark = child.children?.find((c) => isMark(c, 'p'));
      let runMark: MammothNode | undefined;
      for (let i = 0; i < segments.length; i++) {
        let seg = segments[i];
        if (seg.some(hasNonBreakContent)) {
          // Partea de după pagină nouă are aceleași semne ca începutul paragrafului și al secvenței.
          if (runMark && !isMark(seg[0], 'r')) seg = [runMark, ...seg];
          if (paraMark && !seg.includes(paraMark)) seg = [paraMark, ...seg];
          next.push({ ...child, children: seg });
        }
        runMark = segments[i].filter((c) => isMark(c, 'r')).pop() ?? runMark;
        if (i < segments.length - 1) {
          // A doua ruptură la rând stă în paragraful celei dinainte.
          const before = i > 0 || seg.some(hasNonBreakContent);
          const after = segments[i + 1].some(hasNonBreakContent);
          next.push(makeBreakNode(child, before ? 'Previous' : after ? 'Next' : ''));
        }
      }
      continue;
    }
    next.push(child);
  }
  return { ...docEl, children: next };
}

function parseVmlStyleSize(attrs: string): ImageSize {
  const styleAttr = attrs.match(/\bstyle=["']([^"']*)["']/i)?.[1] ?? '';
  const perUnit: Record<string, number> = { pt: 4 / 3, px: 1, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 };
  const read = (name: string) => {
    const m = styleAttr.match(new RegExp(`(?:^|[;\\s])${name}\\s*:\\s*(\\d+(?:\\.\\d+)?)\\s*(pt|px|in|cm|mm)\\b`, 'i'));
    const px = m ? Number(m[1]) * perUnit[m[2].toLowerCase()] : 0;
    return px > 0 ? px : undefined;
  };
  return { width: read('width'), height: read('height') };
}

const VML_SHAPE_TAGS = new Set([
  'v:shape',
  'v:rect',
  'v:roundrect',
  'v:oval',
  'v:line',
  'v:polyline',
  'v:arc',
  'v:curve',
  'v:image',
]);

export function extractDocxImageWidthsFromXml(docXml: string): (number | undefined)[] {
  return extractDocxImageSizesFromXml(docXml).map((s) => (s.width ? Math.max(1, Math.round(s.width)) : undefined));
}

interface ImageSize {
  /** Pixeli, nerotunjiți: din ei se reface exact mărimea la salvare. */
  width?: number;
  height?: number;
}

export function extractDocxImageSizesFromXml(docXml: string): ImageSize[] {
  // Mammoth ignores mc:Choice and only reads mc:Fallback in mc:AlternateContent.
  const withoutChoice = docXml.replace(/<mc:Choice\b[^>]*>[\s\S]*?<\/mc:Choice>/gi, '');
  const widths: ImageSize[] = [];
  const drawingExtents: ImageSize[] = [];
  const vmlShapeWidths: ImageSize[] = [];
  let picDepth = 0;

  const tagRe = /<(\/?)([\w:.-]+)([^>]*?)(\/?)>/g;
  for (const m of withoutChoice.matchAll(tagRe)) {
    const isClose = m[1] === '/';
    const tag = m[2].toLowerCase();
    const attrs = m[3] ?? '';
    const isSelfClose = m[4] === '/';

    if (tag === 'w:drawing') {
      if (isClose) {
        if (drawingExtents.length > 0) drawingExtents.pop();
      } else if (!isSelfClose) {
        drawingExtents.push({});
      }
      continue;
    }

    if (tag === 'wp:extent' && !isClose && drawingExtents.length > 0) {
      const emu = (name: string) => {
        const v = Number(attrs.match(new RegExp(`\\b${name}=["'](\\d+)["']`, 'i'))?.[1]);
        return v > 0 ? v / 9525 : undefined;
      };
      drawingExtents[drawingExtents.length - 1] = { width: emu('cx'), height: emu('cy') };
      continue;
    }

    if (tag === 'pic:pic') {
      if (isClose) {
        picDepth = Math.max(0, picDepth - 1);
      } else if (!isSelfClose) {
        picDepth++;
      }
      continue;
    }

    if (tag === 'a:blip' && !isClose && picDepth > 0) {
      if (/\br:(?:embed|link)\s*=\s*["'][^"']+["']/i.test(attrs)) {
        widths.push(drawingExtents[drawingExtents.length - 1] ?? {});
      }
      continue;
    }

    if (VML_SHAPE_TAGS.has(tag)) {
      if (isClose) {
        if (vmlShapeWidths.length > 0) vmlShapeWidths.pop();
      } else if (!isSelfClose) {
        vmlShapeWidths.push(parseVmlStyleSize(attrs));
      }
      continue;
    }

    if (tag === 'v:imagedata' && !isClose) {
      if (/\br:id\s*=\s*["'][^"']+["']/i.test(attrs)) {
        const own = parseVmlStyleSize(attrs);
        widths.push(own.width ? own : (vmlShapeWidths[vmlShapeWidths.length - 1] ?? {}));
      }
    }
  }

  return widths;
}

async function extractDocxImageSizes(buffer: Buffer): Promise<ImageSize[]> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const docXml = await zip.file('word/document.xml')?.async('string');
    if (!docXml) return [];
    return extractDocxImageSizesFromXml(docXml);
  } catch {
    return [];
  }
}

/** Formatele pe care Chromium nu le desenează: fișierul lor se păstrează în spatele unui loc rezervat. */
const UNDRAWABLE: Record<string, 'emf' | 'wmf' | 'pict' | 'tiff'> = {
  'image/x-emf': 'emf',
  'image/emf': 'emf',
  'image/x-wmf': 'wmf',
  'image/wmf': 'wmf',
  'image/pict': 'pict',
  'image/x-pict': 'pict',
  'image/tiff': 'tiff',
};

export async function readDocxComments(filePath: string) {
  const zip = await JSZip.loadAsync(await fs.readFile(filePath));
  return (await readComments(zip)).comments;
}

/** Doar așezarea în pagină, cum o dă importul; fără conversia întregului text. */
export async function readDocxPageSettings(filePath: string): Promise<AutosaveSettings | undefined> {
  const buffer = await normalizeDocxSymbols(await fs.readFile(filePath));
  return extractDocxPageSettings(buffer, await prepareDocxStyles(buffer));
}

/** `tag`: prefixul `data-pf-from`, când salvarea va porni din acest fișier. */
export async function importDocxToHtml(
  filePath: string,
  tag?: string,
  /** Desenează EMF și WMF ca PNG; fără el rămâne locul rezervat. Ce se salvează e același. */
  renderMetafile?: (data: Buffer, maxWidth?: number) => Promise<Buffer | null>,
): Promise<{ html: string; warnings: string[]; pageSettings?: AutosaveSettings }> {
  const buffer = await normalizeDocxSymbols(await fs.readFile(filePath));
  const styles = await prepareDocxStyles(buffer, tag);
  const [imageSizes, pageSettings] = await Promise.all([
    // Din pachetul pregătit: acolo graficele nu mai au imagine de rezervă care să decaleze numărătoarea.
    extractDocxImageSizes(styles.buffer),
    extractDocxPageSettings(buffer, styles),
  ]);
  let imgIdx = 0;
  const result = await mammoth.convertToHtml(
    { buffer: styles.buffer },
    {
      styleMap: COMMON_DOCX_STYLE_MAP,
      transformDocument: preserveTopLevelPageBreaks as (doc: unknown) => unknown,
      convertImage: mammoth.images.imgElement(async (image) => {
        const b64 = await image.read('base64');
        const size = imageSizes[imgIdx++] ?? {};
        const wPx = size.width ? Math.max(1, Math.round(size.width)) : undefined;
        const src = `data:${image.contentType};base64,${b64}`;
        const format = UNDRAWABLE[image.contentType.toLowerCase()];
        if (format) {
          const width = size.width ?? 192;
          const height = size.height ?? (width * 2) / 3;
          const name = format.toUpperCase();
          const png = renderMetafile && (format === 'emf' || format === 'wmf') ? await renderMetafile(Buffer.from(b64, 'base64')) : null;
          if (png) {
            return {
              src: `data:image/png;base64,${png.toString('base64')}`,
              width: `${Math.round(width)}px`,
              'data-natural-width': String(width),
              'data-natural-height': String(height),
              'data-pf-original': src,
            };
          }
          return {
            src: placeholderImage(Math.round(width), Math.round(height), [`Imagine ${name}: PatruFoi nu o poate desena`]),
            alt: `Imagine ${name}: PatruFoi nu o poate desena`,
            width: `${Math.round(width)}px`,
            'data-natural-width': String(width),
            'data-natural-height': String(height),
            'data-pf-original': src,
          };
        }
        return {
          src,
          ...(wPx && wPx > 0 ? { width: `${wPx}px` } : {}),
        };
      }),
    },
  );
  const styledHtml = wrapComments(styles.finish(result.value || '<p></p>')).replace(
    /<div class="pf-docx-page-break(?: pf-join-(previous|next))?"( data-pf-from="[^"]*")?>[\s\S]*?<\/div>/g,
    (_all, join: string | undefined, from: string | undefined) =>
      `<div data-page-break="true" class="pf-manual-break"${join ? ` data-pf-join="${join}"` : ''}${from ?? ''}></div>`,
  );
  return {
    html: fixCedillaDiacritics(styledHtml),
    warnings: result.messages.map((m) => formatImportWarning(m.message)),
    pageSettings,
  };
}

interface InlineStyle {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  strike?: boolean;
  subScript?: boolean;
  superScript?: boolean;
  color?: string;
  font?: string;
  size?: number; // half-points (pt * 2)
  highlightHex?: string;
  href?: string;
}

interface NumberingDefinitionConfig {
  reference: string;
  levels: ILevelsOptions[];
}

interface ExportContext {
  /** Document cu aspect propriu: spațierea vine din `docDefaults`, nu din cea a aplicației. */
  docStyle?: DocStyle;
  usableWidthPx: number;
  nextOrderedInstance: number;
  customNumberings: Map<string, NumberingDefinitionConfig>;
  /** Numărătoarea fiecărei liste din fișier, pe cheia din `DocStyle.lists`. */
  docLists: Map<string, { reference: string; count: number[]; variants: number }>;
  /** Formatele vechi de imagine scrise, pentru `[Content_Types].xml`. */
  mediaFormats: Set<string>;
}

function docListLevels(levels: DocListLevel[], startAt: number, depth: number): ILevelsOptions[] {
  return levels.map((l, i) => ({
    level: i,
    format: l.fmt as (typeof LevelFormat)[keyof typeof LevelFormat],
    text: l.text,
    alignment: AlignmentType.LEFT,
    start: i === depth ? startAt : (l.start ?? 1),
    ...(l.suff ? { suffix: l.suff } : {}),
    style: {
      paragraph: {
        indent: {
          left: Math.round(l.left * 20),
          ...(l.first < 0 ? { hanging: Math.round(-l.first * 20) } : { firstLine: Math.round(l.first * 20) }),
        },
      },
      run: {
        ...(l.font ? { font: l.font } : {}),
        ...(l.sizePt ? { size: Math.round(l.sizePt * 2) } : {}),
        ...(l.color ? { color: l.color.replace('#', '').toUpperCase() } : {}),
        ...(l.bold ? { bold: true } : {}),
        ...(l.italic ? { italics: true } : {}),
      },
    },
  }));
}

/** Numerotarea unui element dintr-o listă venită din fișier: continuă sau repornește ca pe ecran. */
function docListNumbering(
  key: string,
  depth: number,
  start: number | undefined,
  ctx: ExportContext,
): { reference: string; level: number; instance: number } {
  const levels = ctx.docStyle!.lists![key];
  const state = ctx.docLists.get(key) ?? { reference: `pf-doc-${key}`, count: [], variants: 0 };
  let next = state.count[depth] === undefined ? (levels[depth]?.start ?? 1) : state.count[depth] + 1;
  if (start !== undefined && start !== next) {
    state.variants += 1;
    state.reference = `pf-doc-${key}-${state.variants}`;
    ctx.customNumberings.set(state.reference, { reference: state.reference, levels: docListLevels(levels, start, depth) });
    state.count = [];
    next = start;
  }
  if (!ctx.customNumberings.has(state.reference)) {
    ctx.customNumberings.set(state.reference, {
      reference: state.reference,
      levels: docListLevels(levels, levels[0]?.start ?? 1, 0),
    });
  }
  state.count[depth] = next;
  state.count.length = depth + 1;
  ctx.docLists.set(key, state);
  return { reference: state.reference, level: depth, instance: 0 };
}

const HEADING_MAP: Record<number, (typeof HeadingLevel)[keyof typeof HeadingLevel]> = {
  1: HeadingLevel.HEADING_1,
  2: HeadingLevel.HEADING_2,
  3: HeadingLevel.HEADING_3,
  4: HeadingLevel.HEADING_4,
  5: HeadingLevel.HEADING_5,
  6: HeadingLevel.HEADING_6,
};

const ORDERED_LEVEL_FORMATS = [
  { format: LevelFormat.DECIMAL, text: '%1.' },
  { format: LevelFormat.LOWER_LETTER, text: '%2.' },
  { format: LevelFormat.LOWER_ROMAN, text: '%3.' },
  { format: LevelFormat.DECIMAL, text: '%4.' },
  { format: LevelFormat.LOWER_LETTER, text: '%5.' },
  { format: LevelFormat.LOWER_ROMAN, text: '%6.' },
] as const;

function buildOrderedLevels(level0Start = 1): ILevelsOptions[] {
  return ORDERED_LEVEL_FORMATS.map((spec, level) => ({
    level,
    format: spec.format,
    text: spec.text,
    start: level === 0 ? level0Start : 1,
    alignment: AlignmentType.LEFT,
    style: {
      paragraph: {
        indent: {
          left: convertInchesToTwip(0.5 * (level + 1)),
          hanging: convertInchesToTwip(0.25),
        },
      },
    },
  }));
}

function normalizeColorHex(raw: unknown): string | undefined {
  if (typeof raw !== 'string') return undefined;
  const val = raw.trim();
  const hex = val.match(/^#?([0-9a-f]{3}|[0-9a-f]{6})$/i);
  if (hex) {
    const h = hex[1];
    return (h.length === 3 ? h.split('').map((c) => c + c).join('') : h).toUpperCase();
  }
  const rgb = val.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) => Math.min(255, Math.max(0, Number(n))).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
  }
  return undefined;
}

function normalizeFontFamily(raw: unknown): string | undefined {
  if (typeof raw !== 'string') return undefined;
  const first = raw.split(',')[0]?.replace(/['"]/g, '').trim();
  return first || undefined;
}

function parseFontSizeHalfPoints(raw: unknown): number | undefined {
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 0) {
    return Math.round(raw * 2);
  }
  if (typeof raw !== 'string') return undefined;
  const trimmed = raw.trim().toLowerCase();
  const ptMatch = trimmed.match(/^(\d+(?:\.\d+)?)\s*pt$/);
  if (ptMatch) return Math.round(Number(ptMatch[1]) * 2);
  const pxMatch = trimmed.match(/^(\d+(?:\.\d+)?)\s*px$/);
  if (pxMatch) return Math.round(Number(pxMatch[1]) * 0.75 * 2);
  const plain = Number(trimmed);
  if (Number.isFinite(plain) && plain > 0) return Math.round(plain * 2);
  return undefined;
}

function mapTextAlign(raw: unknown): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  if (typeof raw !== 'string') return undefined;
  switch (raw.toLowerCase()) {
    case 'center':
      return AlignmentType.CENTER;
    case 'right':
      return AlignmentType.RIGHT;
    case 'justify':
      return AlignmentType.JUSTIFIED;
    case 'left':
      return AlignmentType.LEFT;
    default:
      return undefined;
  }
}

function parseLineHeightTwips(raw: unknown): number | undefined {
  if (raw === undefined || raw === null || raw === '') return undefined;
  const num = Number(raw);
  if (!Number.isFinite(num) || num <= 0) return undefined;
  return Math.round(240 * num);
}

function probeImageDimensions(
  buf: Buffer,
  imgType: 'png' | 'jpg' | 'gif' | 'bmp',
): { width: number; height: number } | null {
  try {
    if (imgType === 'png' && buf.length >= 24 && buf.readUInt32BE(0) === 0x89504e47) {
      const w = buf.readUInt32BE(16);
      const h = buf.readUInt32BE(20);
      if (w > 0 && h > 0) return { width: w, height: h };
    }
    if (imgType === 'gif' && buf.length >= 10 && buf.subarray(0, 4).toString('ascii') === 'GIF8') {
      const w = buf.readUInt16LE(6);
      const h = buf.readUInt16LE(8);
      if (w > 0 && h > 0) return { width: w, height: h };
    }
    if (imgType === 'bmp' && buf.length >= 26 && buf[0] === 0x42 && buf[1] === 0x4d) {
      const w = Math.abs(buf.readInt32LE(18));
      const h = Math.abs(buf.readInt32LE(22));
      if (w > 0 && h > 0) return { width: w, height: h };
    }
    if (imgType === 'jpg' && buf.length >= 4 && buf[0] === 0xff && buf[1] === 0xd8) {
      let offset = 2;
      while (offset + 9 < buf.length) {
        if (buf[offset] !== 0xff) {
          offset++;
          continue;
        }
        const marker = buf[offset + 1];
        if (marker === 0xd8 || marker === 0xd9 || marker === 0x01) {
          offset += 2;
          continue;
        }
        const len = buf.readUInt16BE(offset + 2);
        if (len < 2) break;
        const isSof =
          (marker >= 0xc0 && marker <= 0xc3) ||
          (marker >= 0xc5 && marker <= 0xc7) ||
          (marker >= 0xc9 && marker <= 0xcb) ||
          (marker >= 0xcd && marker <= 0xcf);
        if (isSof && offset + 9 <= buf.length) {
          const h = buf.readUInt16BE(offset + 5);
          const w = buf.readUInt16BE(offset + 7);
          if (w > 0 && h > 0) return { width: w, height: h };
        }
        offset += 2 + len;
      }
    }
  } catch {
    // Fall back to default aspect ratio
  }
  return null;
}

/** Imaginea pe care n-o desenăm se scrie cu octeții ei și cu mărimea ei. */
function buildOriginalImageRun(node: ProseMirrorNode, original: string, ctx: ExportContext): ImageRun | null {
  const match = original.match(/^data:([^;]+);base64,(.+)$/);
  const format = match ? UNDRAWABLE[match[1].toLowerCase()] : undefined;
  if (!match || !format) return null;
  const natW = Number(node.attrs?.naturalWidth) || 192;
  const natH = Number(node.attrs?.naturalHeight) || 128;
  const chosen = parseFloat(String(node.attrs?.width ?? ''));
  const width = chosen > 0 && chosen !== Math.round(natW) ? chosen : natW;
  ctx.mediaFormats.add(format);
  return new ImageRun({
    type: format as 'png',
    data: Buffer.from(match[2], 'base64'),
    transformation: { width, height: width === natW ? natH : (width * natH) / natW },
  });
}

function buildImageRun(node: ProseMirrorNode, ctx: ExportContext): ImageRun | null {
  if (typeof node.attrs?.original === 'string') return buildOriginalImageRun(node, node.attrs.original, ctx);
  const src = typeof node.attrs?.src === 'string' ? node.attrs.src : '';
  const dataMatch = src.match(/^data:image\/(png|jpeg|jpg|gif|bmp);base64,(.+)$/i);
  if (!dataMatch) return null;

  const rawType = dataMatch[1].toLowerCase();
  const imgType = (rawType === 'jpeg' ? 'jpg' : rawType) as 'png' | 'jpg' | 'gif' | 'bmp';
  const imgBuf = Buffer.from(dataMatch[2], 'base64');

  const attrNatW = Number(node.attrs?.naturalWidth);
  const attrNatH = Number(node.attrs?.naturalHeight);
  let natW = Number.isFinite(attrNatW) && attrNatW > 0 ? attrNatW : 0;
  let natH = Number.isFinite(attrNatH) && attrNatH > 0 ? attrNatH : 0;

  if (!natW || !natH) {
    const probed = probeImageDimensions(imgBuf, imgType);
    if (probed) {
      natW = probed.width;
      natH = probed.height;
    }
  }

  const widthRaw = node.attrs?.width;
  let targetW: number;
  if (typeof widthRaw === 'string' && widthRaw.trim().endsWith('%')) {
    const pct = parseFloat(widthRaw);
    targetW = Number.isFinite(pct) && pct > 0
      ? Math.max(24, Math.round((Math.min(100, pct) / 100) * ctx.usableWidthPx))
      : Math.min(ctx.usableWidthPx, natW || 420);
  } else if (typeof widthRaw === 'string' || typeof widthRaw === 'number') {
    const num = typeof widthRaw === 'number' ? widthRaw : parseFloat(widthRaw);
    targetW = Number.isFinite(num) && num > 0
      ? Math.min(ctx.usableWidthPx, Math.max(24, Math.round(num)))
      : Math.min(ctx.usableWidthPx, natW || 420);
  } else {
    targetW = Math.min(ctx.usableWidthPx, natW || 420);
  }

  const targetH =
    natW > 0 && natH > 0
      ? Math.max(1, Math.round(targetW * (natH / natW)))
      : Math.max(1, Math.round(targetW * 0.66));

  return new ImageRun({
    type: imgType,
    data: imgBuf,
    transformation: { width: targetW, height: targetH },
  });
}

function resolveMarks(marks: ProseMirrorMark[] | undefined, base: InlineStyle): InlineStyle {
  const style: InlineStyle = { ...base };
  if (!marks) return style;

  for (const mark of marks) {
    switch (mark.type) {
      case 'bold':
        style.bold = true;
        break;
      case 'italic':
        style.italics = true;
        break;
      case 'underline':
        style.underline = true;
        break;
      case 'strike':
        style.strike = true;
        break;
      case 'subscript':
        style.subScript = true;
        break;
      case 'superscript':
        style.superScript = true;
        break;
      case 'code':
        style.font = 'Consolas';
        style.highlightHex = style.highlightHex ?? 'F1F5F9';
        break;
      case 'textStyle': {
        const c = normalizeColorHex(mark.attrs?.color);
        if (c) style.color = c;
        const f = normalizeFontFamily(mark.attrs?.fontFamily);
        if (f) style.font = f;
        const sz = parseFontSizeHalfPoints(mark.attrs?.fontSize);
        if (sz) style.size = sz;
        break;
      }
      case 'highlight': {
        const hex = normalizeColorHex(mark.attrs?.color) ?? 'FEF08A';
        style.highlightHex = hex;
        break;
      }
      case 'link': {
        const href = typeof mark.attrs?.href === 'string' ? mark.attrs.href.trim() : '';
        if (href) style.href = href;
        break;
      }
    }
  }
  return style;
}

function inlineNodesToRuns(
  nodes: ProseMirrorNode[] | undefined,
  baseStyle: InlineStyle,
  ctx: ExportContext,
): (TextRun | ExternalHyperlink | ImageRun)[] {
  const runs: (TextRun | ExternalHyperlink | ImageRun)[] = [];
  if (!nodes) return runs;

  // Un tab trebuie scris ca `w:tab`, altfel opritoarele documentului nu îl ating.
  const content = (text: string) =>
    text.includes('\t')
      ? { children: text.split(/(\t)/).filter(Boolean).map((part) => (part === '\t' ? new Tab() : part)) }
      : { text };

  for (const child of nodes) {
    if (child.type === 'text') {
      const text = child.text ?? '';
      if (text.length === 0) continue;
      const cur = resolveMarks(child.marks, baseStyle);
      const shading = cur.highlightHex
        ? { type: ShadingType.CLEAR, fill: cur.highlightHex }
        : undefined;

      if (cur.href) {
        runs.push(
          new ExternalHyperlink({
            link: cur.href,
            children: [
              new TextRun({
                ...content(text),
                style: 'Hyperlink',
                bold: cur.bold,
                italics: cur.italics,
                underline: { type: UnderlineType.SINGLE },
                strike: cur.strike,
                subScript: cur.subScript,
                superScript: cur.superScript,
                color: cur.color ?? '0563C1',
                font: cur.font,
                size: cur.size,
                shading,
              }),
            ],
          }),
        );
      } else {
        runs.push(
          new TextRun({
            ...content(text),
            bold: cur.bold,
            italics: cur.italics,
            underline: cur.underline ? { type: UnderlineType.SINGLE } : undefined,
            strike: cur.strike,
            subScript: cur.subScript,
            superScript: cur.superScript,
            color: cur.color,
            font: cur.font,
            size: cur.size,
            shading,
          }),
        );
      }
    } else if (child.type === 'hardBreak') {
      runs.push(new TextRun({ break: 1, size: baseStyle.size, font: baseStyle.font }));
    } else if (child.type === 'image') {
      const imgRun = buildImageRun(child, ctx);
      if (imgRun) runs.push(imgRun);
    }
  }

  return runs;
}

function collectPlainText(node: ProseMirrorNode): string {
  if (node.type === 'text') return node.text ?? '';
  if (node.type === 'hardBreak') return '\n';
  if (!node.content) return '';
  return node.content.map(collectPlainText).join('');
}

function buildParagraphFromNode(
  node: ProseMirrorNode,
  ctx: ExportContext,
  baseStyle: InlineStyle,
  overrides?: {
    bulletLevel?: number;
    numbering?: { reference: string; level: number; instance: number };
    /** Nivelul listei din fișier: retragerea vine din numerotare, se scrie doar ce diferă. */
    docLevel?: DocListLevel;
    extraLeftIndentInches?: number;
    quoteBorder?: boolean;
  },
): Paragraph {
  const isHeading = node.type === 'heading';
  let alignment = mapTextAlign(node.attrs?.textAlign);

  // If a paragraph only holds a centered image, reflect that alignment in Word
  if (
    !alignment &&
    node.content?.length === 1 &&
    node.content[0].type === 'image' &&
    node.content[0].attrs?.wrap === 'center'
  ) {
    alignment = AlignmentType.CENTER;
  }

  const own: DocParaFormat = readParaFormat(node.attrs?.docxPara && JSON.stringify(node.attrs.docxPara)) ?? {};
  const rawLevel = Number(node.attrs?.indent ?? 0);
  const indentLevel = Number.isFinite(rawLevel) && rawLevel > 0 ? rawLevel : 0;
  const listLevel = overrides?.bulletLevel ?? overrides?.numbering?.level;
  const indent: { left?: number; right?: number; firstLine?: number; hanging?: number } = {};
  // Butonul de retragere pune 36 px pe nivel; în aplicație se scrie 0,4 in, ca până acum.
  const levelTwips = indentLevel * (ctx.docStyle ? 540 : convertInchesToTwip(0.4));
  const extraTwips = Math.round((own.left ?? 0) * 20) + levelTwips;
  const docLevel = overrides?.docLevel;
  if (docLevel) {
    if (own.left !== undefined || own.first !== undefined || levelTwips > 0) {
      const first = own.first ?? docLevel.first;
      indent.left = Math.round((own.left ?? docLevel.left) * 20) + levelTwips;
      if (first < 0) indent.hanging = Math.round(-first * 20);
      else indent.firstLine = Math.round(first * 20);
    }
  } else if (listLevel !== undefined) {
    if (extraTwips !== 0) {
      indent.left = 720 * (listLevel + 1) + extraTwips;
      indent.hanging = 360;
    }
  } else {
    const quoted = own.left === undefined ? (overrides?.extraLeftIndentInches ?? 0) : 0;
    const left = extraTwips + convertInchesToTwip(quoted);
    if (left !== 0 || own.left !== undefined) indent.left = left;
    if (own.first !== undefined) {
      if (own.first < 0) indent.hanging = Math.round(-own.first * 20);
      else indent.firstLine = Math.round(own.first * 20);
    }
  }
  if (own.right !== undefined) indent.right = Math.round(own.right * 20);

  const lineTwips = parseLineHeightTwips(node.attrs?.lineHeight);

  const headingNum = isHeading ? Number(node.attrs?.level ?? 1) : 0;
  const isSubtitle = isHeading && headingNum === 5;
  const headingLevel =
    isHeading && !isSubtitle
      ? HEADING_MAP[headingNum] ?? HeadingLevel.HEADING_1
      : undefined;
  const paragraphStyle = isSubtitle
    ? 'Subtitle'
    : overrides?.quoteBorder
      ? 'Quote'
      : own.contextual && !isHeading
        ? // „Fără spațiu între paragrafele cu același stil” are efect lângă o listă doar cu stilul ei.
          'ListParagraph'
        : undefined;

  const automatic: { before?: number; after?: number } = ctx.docStyle
    ? {}
    : isHeading
      ? { before: 240, after: 120 }
      : listLevel !== undefined
        ? { after: 80 }
        : overrides?.quoteBorder
          ? { before: 120, after: 120 }
          : {};
  const spacing: {
    before?: number;
    after?: number;
    line?: number;
    lineRule?: 'auto' | 'exact' | 'atLeast';
    beforeAutoSpacing?: boolean;
    afterAutoSpacing?: boolean;
  } = { ...automatic };
  if (own.before !== undefined) spacing.before = Math.round(own.before * 20);
  if (own.after !== undefined) spacing.after = Math.round(own.after * 20);
  if (own.autoBefore) spacing.beforeAutoSpacing = true;
  if (own.autoAfter) spacing.afterAutoSpacing = true;
  if (lineTwips) {
    spacing.line = lineTwips;
    spacing.lineRule = 'auto';
  } else if (own.line !== undefined) {
    spacing.lineRule = own.lineRule ?? 'auto';
    spacing.line = Math.round(own.line * (spacing.lineRule === 'auto' ? 240 : 20));
  }

  const markRun = {
    ...(own.markSize ? { size: Math.round(own.markSize * 2) } : {}),
    ...(own.markFont ? { font: own.markFont } : {}),
  };

  const flow = (node.attrs?.docxFlow ?? {}) as DocFlow;

  // Un paragraf numai cu rupturi de rând își ține înălțimea prin mărimea rupturilor.
  const onlyBreaks = node.content?.length && node.content.every((c) => c.type === 'hardBreak');

  return new Paragraph({
    style: paragraphStyle,
    heading: headingLevel,
    alignment,
    indent: Object.keys(indent).length > 0 ? indent : undefined,
    contextualSpacing: own.contextual || undefined,
    pageBreakBefore: flow.page,
    keepNext: flow.next,
    keepLines: flow.lines,
    tabStops: own.tabs?.map((t) => ({ position: t.pos, type: t.type, leader: t.leader }) as TabStopDefinition),
    run: Object.keys(markRun).length > 0 ? markRun : undefined,
    bullet: overrides?.bulletLevel !== undefined ? { level: overrides.bulletLevel } : undefined,
    numbering: overrides?.numbering,
    border: overrides?.quoteBorder
      ? {
          left: { color: '94A3B8', space: 8, style: BorderStyle.SINGLE, size: 12 },
        }
      : undefined,
    spacing: Object.keys(spacing).length > 0 ? spacing : undefined,
    children: inlineNodesToRuns(
      node.content,
      {
        ...baseStyle,
        ...(own.noBold ? { bold: false } : {}),
        ...(own.noItalic ? { italics: false } : {}),
        ...(onlyBreaks ? { size: markRun.size, font: markRun.font } : {}),
      },
      ctx,
    ),
  });
}

function getOrderedListReference(start: number, ctx: ExportContext): string {
  if (!Number.isFinite(start) || start <= 1) {
    return 'pf-numbered';
  }
  const ref = `pf-numbered-start-${Math.floor(start)}`;
  if (!ctx.customNumberings.has(ref)) {
    ctx.customNumberings.set(ref, {
      reference: ref,
      levels: buildOrderedLevels(Math.floor(start)),
    });
  }
  return ref;
}

function convertListNode(
  listNode: ProseMirrorNode,
  kind: 'bullet' | 'ordered',
  depth: number,
  ctx: ExportContext,
  baseStyle: InlineStyle,
  inheritedOrdered?: { reference: string; instance: number },
): (Paragraph | Table)[] {
  let orderedMeta = inheritedOrdered;

  if (kind === 'ordered') {
    if (!orderedMeta || depth === 0) {
      const startAttr = Number(listNode.attrs?.start ?? 1);
      orderedMeta = {
        reference: getOrderedListReference(startAttr, ctx),
        instance: ctx.nextOrderedInstance++,
      };
    }
  }

  const out: (Paragraph | Table)[] = [];
  let index = -1;
  for (const item of listNode.content ?? []) {
    if (item.type !== 'listItem') continue;
    index += 1;
    let usedMarker = false;
    // Elementele fără părinte își țin nivelul din fișier, nu pe cel al imbricării.
    const marker = item.content?.[0]?.attrs?.docxPara as DocParaFormat | null | undefined;
    const ownLevel = Math.max(0, Math.min(5, depth + (marker?.levelOffset ?? 0)));
    // Unde începe textul elementului: acolo stau și restul paragrafelor și tabelele din el.
    const listed = marker?.list ? ctx.docStyle?.lists?.[marker.list]?.[ownLevel] : undefined;
    const textLeft = marker?.left ?? listed?.left ?? 36 * (ownLevel + 1);
    for (const child of item.content ?? []) {
      if (child.type === 'bulletList') {
        out.push(...convertListNode(child, 'bullet', depth + 1, ctx, baseStyle, orderedMeta));
      } else if (child.type === 'orderedList') {
        out.push(...convertListNode(child, 'ordered', depth + 1, ctx, baseStyle, orderedMeta));
      } else if (child.type === 'paragraph' || child.type === 'heading') {
        if (!usedMarker) {
          usedMarker = true;
          const key = (child.attrs?.docxPara as DocParaFormat | null | undefined)?.list;
          if (key && ctx.docStyle?.lists?.[key]) {
            const start = index === 0 && kind === 'ordered' ? Number(listNode.attrs?.start ?? 1) : undefined;
            out.push(
              buildParagraphFromNode(child, ctx, baseStyle, {
                numbering: docListNumbering(key, ownLevel, start, ctx),
                docLevel: ctx.docStyle.lists[key][ownLevel],
              }),
            );
            continue;
          }
          out.push(
            buildParagraphFromNode(
              child,
              ctx,
              baseStyle,
              kind === 'bullet'
                ? { bulletLevel: ownLevel }
                : {
                    numbering: {
                      reference: orderedMeta!.reference,
                      level: ownLevel,
                      instance: orderedMeta!.instance,
                    },
                  },
            ),
          );
        } else {
          // Subsequent paragraphs inside the same list item stay indented without a new marker
          out.push(
            buildParagraphFromNode(child, ctx, baseStyle, {
              extraLeftIndentInches: textLeft / 72,
            }),
          );
        }
      } else if (child.type === 'table') {
        out.push(convertTableNode(child, ctx, baseStyle, Math.round(textLeft * 20)));
      } else {
        out.push(...onlyFlowBlocks(convertBlockNode(child, ctx, baseStyle)));
      }
    }
  }

  return out;
}

/** Aspectul tabelelor făcute aici, ca pe ecran (globals.css): chenar de 1 px, 6 și 10 px margini. */
const APP_BORDER: DocBorder = { style: 'single', size: 6, color: '#cbd5e1' };
const APP_CELL_BORDERS = { top: APP_BORDER, right: APP_BORDER, bottom: APP_BORDER, left: APP_BORDER };
const APP_MARGINS: DocCellFormat['margins'] = [90, 150, 90, 150];
/** Într-un document din Word editorul arată celulele cu marginile lui Word. */
const WORD_MARGINS: DocCellFormat['margins'] = [0, 108, 0, 108];

function docxBorder(b: DocBorder | undefined) {
  if (!b) return { style: BorderStyle.NIL, size: 0, color: 'auto' };
  return {
    style: b.style as (typeof BorderStyle)[keyof typeof BorderStyle],
    size: b.size,
    // Biblioteca primește `auto` numai cu litere mici.
    color: b.color === 'auto' ? 'auto' : b.color.replace('#', '').toUpperCase(),
  };
}

const NO_TABLE_BORDERS = {
  top: docxBorder(undefined),
  bottom: docxBorder(undefined),
  left: docxBorder(undefined),
  right: docxBorder(undefined),
  insideHorizontal: docxBorder(undefined),
  insideVertical: docxBorder(undefined),
};

/** Lățimea fiecărei coloane a grilei, în pixeli; `0` unde editorul n-o știe. */
function columnPixels(rows: ProseMirrorNode[]): number[] {
  const widths: number[] = [];
  const taken = new Map<number, number>();
  for (const row of rows) {
    let col = 0;
    for (const cell of row.content ?? []) {
      while ((taken.get(col) ?? 0) > 0) {
        taken.set(col, taken.get(col)! - 1);
        col += 1;
      }
      const span = Math.max(1, Number(cell.attrs?.colspan) || 1);
      const rowspan = Math.max(1, Number(cell.attrs?.rowspan) || 1);
      const own = Array.isArray(cell.attrs?.colwidth) ? (cell.attrs.colwidth as unknown[]).map(Number) : [];
      for (let i = 0; i < span; i++) {
        widths[col] ||= own[i] > 0 ? own[i] : 0;
        if (rowspan > 1) taken.set(col, rowspan - 1);
        col += 1;
      }
    }
    for (const [c, left] of taken) if (c >= col && left > 0) taken.set(c, left - 1);
  }
  return Array.from(widths, (w) => w ?? 0);
}

function convertTableNode(
  tableNode: ProseMirrorNode,
  ctx: ExportContext,
  baseStyle: InlineStyle,
  /** Retragerea tabelului pus într-un element de listă (twips). */
  listIndent?: number,
): Table {
  const format = readTableFormat(JSON.stringify(tableNode.attrs?.docxTable ?? null));
  const rowNodes = (tableNode.content ?? []).filter((r) => r.type === 'tableRow');
  const pixels = columnPixels(rowNodes);
  const known = pixels.length > 0 && pixels.every((w) => w > 0);
  // Coloana neatinsă își ține lățimea exactă din fișier, nu pe cea rotunjită la pixel.
  const grid = pixels.map((px, i) => {
    const original = format?.grid[i];
    if (original !== undefined && (!px || Math.round(original / 15) === px)) return original;
    return px ? px * 15 : Math.floor((ctx.usableWidthPx * 15) / pixels.length);
  });
  const indent = listIndent ?? format?.indent;
  // Retras în listă, tabelul nu iese din foaie.
  const room = listIndent ? ctx.usableWidthPx * 15 - listIndent : 0;
  const wide = room > 0 ? grid.reduce((a, b) => a + b, 0) : 0;
  const shrunk = wide > room;
  if (shrunk) grid.forEach((w, i) => (grid[i] = Math.floor((w * room) / wide)));
  const total = grid.reduce((a, b) => a + b, 0);
  const rows: TableRow[] = [];

  for (const rowNode of rowNodes) {
    const cells: TableCell[] = [];
    let onlyHeaders = true;

    for (const cellNode of rowNode.content ?? []) {
      if (cellNode.type !== 'tableCell' && cellNode.type !== 'tableHeader') continue;
      const look = readCellFormat(JSON.stringify(cellNode.attrs?.docxCell ?? null));
      // În tabelele din fișier un rând de antet nu primește aspectul antetului din aplicație.
      const isHeader = cellNode.type === 'tableHeader' && !look && !format;
      if (cellNode.type !== 'tableHeader') onlyHeaders = false;
      const colspan = Number(cellNode.attrs?.colspan ?? 1);
      const rowspan = Number(cellNode.attrs?.rowspan ?? 1);

      let width: { size: number; type: (typeof WidthType)[keyof typeof WidthType] } | undefined;
      const colwidth = cellNode.attrs?.colwidth;
      if (Array.isArray(colwidth)) {
        const pxSum = colwidth.reduce((acc: number, v: unknown) => {
          const n = Number(v);
          return Number.isFinite(n) && n > 0 ? acc + n : acc;
        }, 0);
        if (pxSum > 0) {
          width = { size: Math.round(pxSum * 15 * (shrunk ? room / wide : 1)), type: WidthType.DXA };
        }
      }

      const cellStyle: InlineStyle = isHeader ? { ...baseStyle, bold: true } : baseStyle;
      const cellChildren = onlyFlowBlocks(convertBlockList(cellNode.content, ctx, cellStyle));
      const borders = look?.borders ?? APP_CELL_BORDERS;
      const [top, right, bottom, left] = look?.margins ?? (ctx.docStyle ? WORD_MARGINS : APP_MARGINS);
      const fill = look ? look.fill : cellNode.type === 'tableHeader' ? '#f1f5f9' : undefined;

      cells.push(
        new TableCell({
          columnSpan: Number.isFinite(colspan) && colspan > 1 ? Math.floor(colspan) : undefined,
          rowSpan: Number.isFinite(rowspan) && rowspan > 1 ? Math.floor(rowspan) : undefined,
          width,
          borders: {
            top: docxBorder(borders.top),
            right: docxBorder(borders.right),
            bottom: docxBorder(borders.bottom),
            left: docxBorder(borders.left),
          },
          margins: { marginUnitType: WidthType.DXA, top, right, bottom, left },
          verticalAlign:
            look?.vAlign === 'center'
              ? VerticalAlignTable.CENTER
              : look?.vAlign === 'bottom'
                ? VerticalAlignTable.BOTTOM
                : undefined,
          shading: fill ? { type: ShadingType.CLEAR, fill: fill.replace('#', '').toUpperCase() } : undefined,
          children: cellChildren.length > 0 ? cellChildren : [new Paragraph('')],
        }),
      );
    }

    if (cells.length > 0) {
      const row = readRowFormat(JSON.stringify(rowNode.attrs?.docxRow ?? null));
      rows.push(
        new TableRow({
          children: cells,
          height: row?.height
            ? { value: row.height, rule: row.exact ? HeightRule.EXACT : HeightRule.ATLEAST }
            : undefined,
          tableHeader: row?.header || (!format && onlyHeaders) || undefined,
          cantSplit: row?.cantSplit || undefined,
        }),
      );
    }
  }

  const width = listIndent
    ? { size: total, type: WidthType.DXA }
    : format?.widthType === 'pct' && format.width
      ? { size: `${format.width / 50}%` as const, type: WidthType.PERCENTAGE }
      : format
        ? !format.width
          ? { size: 0, type: WidthType.AUTO }
          : { size: total, type: WidthType.DXA }
        : known
          ? { size: total, type: WidthType.DXA }
          : { size: 100, type: WidthType.PERCENTAGE };

  return new Table({
    width,
    columnWidths: grid.length > 0 ? grid : undefined,
    indent: indent ? { size: indent, type: WidthType.DXA } : undefined,
    alignment:
      format?.jc === 'center' ? AlignmentType.CENTER : format?.jc === 'right' ? AlignmentType.RIGHT : undefined,
    layout: format?.fixed ? TableLayoutType.FIXED : undefined,
    borders: NO_TABLE_BORDERS,
    rows:
      rows.length > 0
        ? rows
        : [new TableRow({ children: [new TableCell({ children: [new Paragraph('')] })] })],
  });
}

function buildCaptionParagraph(
  text: string,
  wrap?: unknown,
  parentTextAlign?: unknown,
): Paragraph {
  const align = mapTextAlign(parentTextAlign) ?? (wrap === 'center' ? AlignmentType.CENTER : undefined);
  return new Paragraph({
    style: 'Caption',
    alignment: align,
    spacing: { before: 40, after: 120 },
    children: [
      new TextRun({
        text,
        italics: true,
        size: 20,
        color: '475569',
      }),
    ],
  });
}

function convertBlockNode(
  node: ProseMirrorNode,
  ctx: ExportContext,
  baseStyle: InlineStyle,
): (Paragraph | Table | TableOfContents)[] {
  switch (node.type) {
    case 'paragraph': {
      const out: (Paragraph | Table | TableOfContents)[] = [
        buildParagraphFromNode(node, ctx, baseStyle),
      ];
      for (const child of node.content ?? []) {
        if (child.type === 'image' && typeof child.attrs?.caption === 'string') {
          const cap = child.attrs.caption.trim();
          if (cap.length > 0) {
            out.push(buildCaptionParagraph(cap, child.attrs.wrap, node.attrs?.textAlign));
          }
        }
      }
      return out;
    }
    case 'heading':
      return [buildParagraphFromNode(node, ctx, baseStyle)];

    case 'bulletList':
      return convertListNode(node, 'bullet', 0, ctx, baseStyle);

    case 'orderedList':
      return convertListNode(node, 'ordered', 0, ctx, baseStyle);

    case 'table':
      return [convertTableNode(node, ctx, baseStyle)];

    case 'blockquote': {
      const quoteStyle: InlineStyle = { ...baseStyle, italics: true, color: '475569' };
      const out: (Paragraph | Table)[] = [];
      for (const child of node.content ?? []) {
        if (child.type === 'paragraph' || child.type === 'heading') {
          out.push(
            buildParagraphFromNode(child, ctx, quoteStyle, {
              extraLeftIndentInches: 0.5,
              quoteBorder: true,
            }),
          );
        } else {
          out.push(...onlyFlowBlocks(convertBlockNode(child, ctx, quoteStyle)));
        }
      }
      return out;
    }

    case 'codeBlock': {
      const text = collectPlainText(node);
      return text.split('\n').map(
        (line) =>
          new Paragraph({
            style: 'Code',
            shading: { fill: 'F8FAFC' },
            spacing: { after: 40 },
            children: [new TextRun({ text: line, font: 'Consolas', size: 20 })],
          }),
      );
    }

    case 'horizontalRule': {
      const look = readRuleLook(node.attrs?.ruleLook);
      return [
        new Paragraph({
          border: {
            bottom: {
              color: look?.color?.slice(1).toUpperCase() ?? 'CBD5E1',
              space: 1,
              style: BorderStyle.SINGLE,
              size: look ? Math.max(2, Math.min(96, Math.round(look.pt * 8))) : 6,
            },
          },
        }),
      ];
    }

    case 'pageBreak':
      return [new Paragraph({ children: [new PageBreak()] })];

    case 'tableOfContents': {
      const title =
        typeof node.attrs?.title === 'string' && node.attrs.title.trim()
          ? node.attrs.title.trim()
          : 'Cuprins';
      const rawEntries = Array.isArray(node.attrs?.entries) ? node.attrs.entries : [];
      const cachedEntries = rawEntries
        .filter(
          (e): e is { level?: number; text?: string; page?: number } =>
            Boolean(e && typeof e === 'object'),
        )
        .map((e) => ({
          title: typeof e.text === 'string' ? e.text : '',
          level: typeof e.level === 'number' && e.level >= 1 && e.level <= 3 ? e.level : 1,
          page: typeof e.page === 'number' && e.page >= 1 ? e.page : 1,
        }))
        .filter((e) => e.title.length > 0);
      return [
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          children: [new TextRun({ text: title })],
        }),
        new TableOfContents(title, {
          hyperlink: true,
          headingStyleRange: '1-3',
          cachedEntries: cachedEntries.length > 0 ? cachedEntries : undefined,
        }),
      ];
    }

    case 'image': {
      const imgRun = buildImageRun(node, ctx);
      if (!imgRun) return [];
      const out: Paragraph[] = [
        new Paragraph({
          alignment: node.attrs?.wrap === 'center' ? AlignmentType.CENTER : undefined,
          children: [imgRun],
        }),
      ];
      if (typeof node.attrs?.caption === 'string' && node.attrs.caption.trim().length > 0) {
        out.push(buildCaptionParagraph(node.attrs.caption.trim(), node.attrs.wrap));
      }
      return out;
    }

    default:
      if (node.content) {
        return convertBlockList(node.content, ctx, baseStyle);
      }
      return [];
  }
}

function convertBlockList(
  nodes: ProseMirrorNode[] | undefined,
  ctx: ExportContext,
  baseStyle: InlineStyle,
): (Paragraph | Table | TableOfContents)[] {
  const blocks: (Paragraph | Table | TableOfContents)[] = [];
  if (!nodes) return blocks;
  let joinNext = false;
  for (const node of nodes) {
    // Ruptura venită din același paragraf Word cu un text se scrie în el, nu într-unul nou.
    if (node.type === 'pageBreak') {
      const previous = blocks[blocks.length - 1];
      if (node.attrs?.join === 'previous' && previous instanceof Paragraph) {
        previous.addChildElement(new PageBreak());
        continue;
      }
      if (node.attrs?.join === 'next') {
        joinNext = true;
        continue;
      }
    }
    const built = convertBlockNode(node, ctx, baseStyle);
    if (joinNext && built[0] instanceof Paragraph) built[0].addRunToFront(new PageBreak());
    else if (joinNext) blocks.push(new Paragraph({ children: [new PageBreak()] }));
    joinNext = false;
    blocks.push(...built);
  }
  if (joinNext) blocks.push(new Paragraph({ children: [new PageBreak()] }));
  return blocks;
}

function onlyFlowBlocks(items: (Paragraph | Table | TableOfContents)[]): (Paragraph | Table)[] {
  return items.filter((b): b is Paragraph | Table => !(b instanceof TableOfContents));
}

export function jsonToDocxBlocks(
  doc: ProseMirrorNode | undefined,
  ctx: ExportContext,
): (Paragraph | Table | TableOfContents)[] {
  const blocks = convertBlockList(doc?.content, ctx, {});
  if (blocks.length === 0) {
    blocks.push(new Paragraph({ children: [new TextRun('')] }));
  }
  return blocks;
}

function buildPageNumberRuns(
  format: DocxSavePayload['pageNumberFormat'],
  band: DocBandStyle | undefined,
): TextRun[] {
  const style = bandRun(band, '64748B') as Record<string, unknown>;
  if (format === 'number') {
    return [new TextRun({ children: [PageNumber.CURRENT], ...style })];
  }
  if (format === 'page-n-of-total') {
    return [
      new TextRun({ text: 'Pagina ', ...style }),
      new TextRun({ children: [PageNumber.CURRENT], ...style }),
      new TextRun({ text: ' din ', ...style }),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], ...style }),
    ];
  }
  return [
    new TextRun({ text: 'Pagina ', ...style }),
    new TextRun({ children: [PageNumber.CURRENT], ...style }),
  ];
}

function toDocxAlign(align: DocxSavePayload['pageNumberAlign']) {
  if (align === 'left') return AlignmentType.LEFT;
  if (align === 'right') return AlignmentType.RIGHT;
  return AlignmentType.CENTER;
}

type RunStyleOptions = NonNullable<ConstructorParameters<typeof TextRun>[0]>;

function styleRun(t: DocTextStyle) {
  return {
    ...(t.font ? { font: t.font } : {}),
    ...(t.sizePt ? { size: Math.round(t.sizePt * 2) } : {}),
    color: t.color ? t.color.replace('#', '').toUpperCase() : 'auto',
    bold: Boolean(t.bold),
    italics: Boolean(t.italic),
  };
}

function styleSpacing(t: DocTextStyle) {
  const lineRule = t.lineRule ?? 'auto';
  return {
    before: Math.round((t.before ?? 0) * 20),
    after: Math.round((t.after ?? 0) * 20),
    line: Math.round((t.line ?? 1) * (lineRule === 'auto' ? 240 : 20)),
    lineRule,
    ...(t.autoBefore ? { beforeAutoSpacing: true } : {}),
    ...(t.autoAfter ? { afterAutoSpacing: true } : {}),
  };
}

/** Titlurile documentelor făcute aici arată în Word ca pe ecran (globals.css). */
const APP_HEADINGS: DocStyle['headings'] = {
  '1': { font: 'Calibri', sizePt: 22, color: '#0f172a', bold: true },
  '2': { font: 'Calibri', sizePt: 16.5, color: '#1e293b', bold: true },
  '3': { font: 'Calibri', sizePt: 13, color: '#334155', bold: true },
  '4': { font: 'Calibri', sizePt: 12, color: '#334155', bold: true },
};

function buildStyles(docStyle: DocStyle | undefined) {
  const headings = docStyle?.headings ?? APP_HEADINGS;
  const heading = (level: '1' | '2' | '3' | '4') => {
    const t = headings[level];
    if (!t) return {};
    return {
      [`heading${level}`]: {
        run: styleRun(t),
        ...(docStyle ? { paragraph: { spacing: styleSpacing(t) } } : {}),
      },
    };
  };
  const subtitle = docStyle?.headings['5'];
  const language = { value: 'ro-RO' };
  return {
    default: {
      document: docStyle
        ? { run: { ...styleRun(docStyle.base), language }, paragraph: { spacing: styleSpacing(docStyle.base) } }
        : {
            run: { font: 'Calibri', size: 22, language },
            paragraph: { spacing: { after: 140, line: 276, lineRule: 'auto' as const } },
          },
      ...heading('1'),
      ...heading('2'),
      ...heading('3'),
      ...heading('4'),
    },
    paragraphStyles: [
      {
        id: 'Caption',
        name: 'Caption',
        basedOn: 'Normal',
        next: 'Normal',
        run: { italics: true, size: 20, color: '475569' },
      },
      {
        id: 'Subtitle',
        name: 'Subtitle',
        basedOn: 'Normal',
        next: 'Normal',
        run: subtitle ? styleRun(subtitle) : { italics: true, size: 26, color: '475569' },
        ...(subtitle ? { paragraph: { spacing: styleSpacing(subtitle) } } : {}),
      },
      {
        id: 'Quote',
        name: 'Quote',
        basedOn: 'Normal',
        next: 'Normal',
        run: { italics: true, color: '475569' },
      },
      {
        id: 'Code',
        name: 'Code',
        basedOn: 'Normal',
        next: 'Code',
        run: { font: 'Consolas', size: 20 },
      },
    ],
  };
}

/** Textul antetului ori al subsolului: cu aspectul din fișier sau, fără el, cu cel al aplicației. */
function bandRun(style: DocBandStyle | undefined, color: string): RunStyleOptions {
  if (!style) return { color, size: 18 };
  return {
    ...(style.font ? { font: style.font } : {}),
    ...(style.sizePt ? { size: Math.round(style.sizePt * 2) } : {}),
    ...(style.color ? { color: style.color.replace('#', '').toUpperCase() } : {}),
  };
}

const MEDIA_TYPES: Record<string, string> = {
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  pict: 'image/pict',
  tiff: 'image/tiff',
};

/** Biblioteca nu declară formatele vechi; fără declarație Word socotește fișierul stricat. */
async function declareMediaTypes(buffer: Buffer, formats: Set<string>): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buffer);
  const types = await zip.file('[Content_Types].xml')!.async('string');
  const added = [...formats]
    .filter((f) => !types.includes(`Extension="${f}"`))
    .map((f) => `<Default Extension="${f}" ContentType="${MEDIA_TYPES[f]}"/>`)
    .join('');
  zip.file('[Content_Types].xml', types.replace('</Types>', `${added}</Types>`));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export async function exportDocToDocx(filePath: string, payload: DocxSavePayload): Promise<void> {
  await writeFileAtomic(filePath, await buildDocxBuffer(payload));
}

export async function buildDocxBuffer(payload: DocxSavePayload): Promise<Buffer> {
  const pageSize = payload.pageSize ?? 'A4';
  const orientation: AppPageOrientation = payload.orientation ?? 'portrait';
  const marginsKey = payload.margins ?? 'normal';
  const page = payload.page;

  const { width, height } = getPageTwips(pageSize, page);
  const margin = {
    ...getMarginsTwips(marginsKey, page),
    ...(page ? { header: page.headerTw, footer: page.footerTw, gutter: page.gutterTw } : {}),
  };
  const isLandscape = orientation === 'landscape';
  const showNums = Boolean(payload.showPageNumbers);
  const numPos = payload.pageNumberPosition ?? 'footer';
  const numAlign = toDocxAlign(payload.pageNumberAlign);

  const pagePx = getPagePx(pageSize, orientation, page);
  const marginsPx = getMarginsPx(marginsKey, page);
  const usableWidthPx = Math.max(120, pagePx.width - marginsPx.left - marginsPx.right);

  const docStyle = payload.docStyle;
  const ctx: ExportContext = {
    docStyle,
    usableWidthPx,
    nextOrderedInstance: 1,
    customNumberings: new Map(),
    docLists: new Map(),
    mediaFormats: new Set(),
  };

  const children = jsonToDocxBlocks(payload.doc, ctx);

  const headerChildren: TextRun[] = [];
  if (payload.headerText) {
    headerChildren.push(new TextRun({ ...(bandRun(payload.headerStyle, '64748B') as object), text: payload.headerText }));
  }
  if (showNums && numPos === 'header') {
    if (headerChildren.length > 0) {
      headerChildren.push(new TextRun({ ...(bandRun(payload.headerStyle, '94A3B8') as object), text: '   —   ' }));
    }
    headerChildren.push(...buildPageNumberRuns(payload.pageNumberFormat, payload.headerStyle));
  }

  const footerChildren: TextRun[] = [];
  if (payload.footerText) {
    footerChildren.push(new TextRun({ ...(bandRun(payload.footerStyle, '64748B') as object), text: payload.footerText }));
  }
  if (showNums && numPos === 'footer') {
    if (footerChildren.length > 0) {
      footerChildren.push(new TextRun({ ...(bandRun(payload.footerStyle, '94A3B8') as object), text: '   —   ' }));
    }
    footerChildren.push(...buildPageNumberRuns(payload.pageNumberFormat, payload.footerStyle));
  }

  const numberingConfig: NumberingDefinitionConfig[] = [
    {
      reference: 'pf-numbered',
      levels: buildOrderedLevels(1),
    },
    ...ctx.customNumberings.values(),
  ];

  const doc = new Document({
    // Semnul că aspectul e cel al aplicației: la redeschidere se citește doar formatarea directă.
    ...(docStyle ? {} : { customProperties: [{ name: APP_ASPECT_PROPERTY, value: 'app' }] }),
    styles: buildStyles(docStyle),
    numbering: {
      config: numberingConfig,
    },
    sections: [
      {
        properties: {
          titlePage: Boolean(payload.hideFirstPageNumber),
          page: {
            size: {
              // Latura scurtă și cea lungă: la „pe lat” biblioteca le inversează singură.
              width,
              height,
              orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin,
          },
        },
        headers:
          headerChildren.length > 0
            ? {
                default: new Header({
                  children: [
                    new Paragraph({
                      alignment:
                        showNums && numPos === 'header'
                          ? numAlign
                          : payload.headerStyle
                            ? toDocxAlign(payload.headerStyle.align)
                            : AlignmentType.RIGHT,
                      children: headerChildren,
                    }),
                  ],
                }),
                ...(payload.hideFirstPageNumber
                  ? {
                      first: new Header({
                        children: [new Paragraph('')],
                      }),
                    }
                  : {}),
              }
            : undefined,
        footers:
          footerChildren.length > 0
            ? {
                default: new Footer({
                  children: [
                    new Paragraph({
                      alignment:
                        showNums && numPos === 'footer'
                          ? numAlign
                          : payload.footerStyle
                            ? toDocxAlign(payload.footerStyle.align)
                            : AlignmentType.CENTER,
                      children: footerChildren,
                    }),
                  ],
                }),
                ...(payload.hideFirstPageNumber
                  ? {
                      first: new Footer({
                        children: [new Paragraph('')],
                      }),
                    }
                  : {}),
              }
            : undefined,
        children,
      },
    ],
  });

  let buffer = await Packer.toBuffer(doc);
  if (ctx.mediaFormats.size > 0) buffer = await declareMediaTypes(buffer, ctx.mediaFormats);
  return buffer;
}
