import fs from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import { bulletCss, readBulletData, type SlideBullet } from '../shared/slide-bullets';
import PptxGenJS from 'pptxgenjs';
import { writeFileAtomic } from './fs-safe';
import type {
  SlideArt,
  SlideBox,
  SlideChartData,
  SlideDeck,
  SlideItem,
  SlideShapeBox,
  SlideTableBox,
  SlideTableCell,
  SlideTextBox,
  SlideThemeId,
  SlideTransitionKind,
} from '../shared/types';
import { fixCedillaDiacritics } from '../shared/diacritics';
import { isSlideTextEmpty } from '../shared/slide-text';
import { SLIDE_EMU_MAX, SLIDE_EMU_MIN, slideHeightPx } from '../shared/slide-size';
import {
  mergeStyles,
  parseClrMap,
  parseLevelStyles,
  overrideClrMap,
  parseTheme,
  readParaLayout,
  readBullet,
  readLineSpacing,
  readRunProps,
  resolveColor,
  type PptxLevelStyles,
  type PptxParaStyle,
  type PptxSpacing,
  type PptxStyleContext,
} from './pptx-style';
import {
  normalizeDeg,
  readXfrm,
  smartArtElements,
  regroup,
  walkSpTree,
  type TreeElement,
} from './pptx-tree';
import {
  applyCropMarks,
  cropMarkName,
  drawableGeometry,
  hasLineEnd,
  lineGeometry,
  readCrop,
  renumberShapeIds,
  type EmuFrame,
} from './pptx-objects';
import { addTableToSlide, readTable } from './pptx-table';
import { addChartToSlide, cleanChartXml, readSlideChart, restoreChartLook } from './pptx-chart';
import {
  applyArtToPackage,
  PF_ART_EXT,
  artMarkName,
  artOverrides,
  backgroundFillOf,
  readArt,
  readBackground,
  mediaWriter,
  type ArtContext,
  type ArtMark,
  type ArtResult,
  type BackgroundMark,
  type PptxMedia,
} from './pptx-art';

/** Desenează un EMF sau WMF ca PNG; `null` dacă nu se poate. */
export type MetafileRenderer = (data: Buffer) => Promise<Buffer | null>;

const SLIDE_W_PX = 1280;
const PX_PER_INCH = 128; // 1280px = 10in (LAYOUT_16x9), 720px = 5.625in
/** Mărimea implicită, în EMU. */
const DEFAULT_CX = 9_144_000;
const DEFAULT_CY = 5_143_500;

function pxToPt(px: number, ppi: number): number {
  return Math.round((px * 72) / ppi);
}

/** Mărimea fontului în puncte, la jumătate de punct (PowerPoint o păstrează), ca la redeschidere să revină aceiași pixeli. */
function pxToFontPt(px: number, ppi: number): number {
  return Math.round(((px * 72) / ppi) * 2) / 2;
}

const THEME_PPTX_COLORS: Record<
  SlideThemeId,
  { bg: string; titleColor: string; textColor: string; fontFace: string }
> = {
  'classic-blue': { bg: 'F8FAFC', titleColor: '1E3A8A', textColor: '1E293B', fontFace: 'Calibri' },
  'forest-green': { bg: 'F0FDF4', titleColor: '14532D', textColor: '1E293B', fontFace: 'Calibri' },
  'warm-amber': { bg: 'FFFBEB', titleColor: '78350F', textColor: '292524', fontFace: 'Georgia' },
  'slate-dark': { bg: '0F172A', titleColor: 'F8FAFC', textColor: 'E2E8F0', fontFace: 'Segoe UI' },
  'clean-white': { bg: 'FFFFFF', titleColor: '0F172A', textColor: '334155', fontFace: 'Segoe UI' },
  burgundy: { bg: 'FFF1F2', titleColor: '881337', textColor: '1F2937', fontFace: 'Georgia' },
};

function decodeEntities(raw: string): string {
  return raw
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'");
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/gi, '&gt;')
    .replace(/"/gi, '&quot;');
}

function stripTags(html: string): string {
  return decodeEntities(html.replace(/<[^>]+>/g, ''));
}

interface ParsedRunSegment {
  text: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontPx?: number;
  /** Hex fără „#” (din `color:` al span-ului). */
  color?: string;
  /** Primul font din `font-family:` al span-ului. */
  fontFace?: string;
  cap?: 'all' | 'small';
  spacingPx?: number;
  outline?: { px: number; color: string };
}

interface SpanStyle {
  fontPx?: number;
  color?: string;
  fontFace?: string;
  cap?: 'all' | 'small';
  spacingPx?: number;
  outline?: { px: number; color: string };
}

// Marcaje temporare pe care pptxgenjs le scrie ca text; finalizeSlideRuns le transformă în XML.
const BREAK_MARK = '\uE000';
const CAP_MARK = { all: '\uE001', small: '\uE002' } as const;
/** `marL` al paragrafului, în px, între \uE003 și \uE004. */
const indentMark = (px: number, first = 0): string => `\uE003${px},${first}\uE004`;
const ANCHOR_CTR_MARK = '\uE005';

function cssColorToHex(value: string): string | undefined {
  const v = value.trim().toLowerCase();
  const hex = v.match(/^#([0-9a-f]{6})$/)?.[1];
  if (hex) return hex;
  const short = v.match(/^#([0-9a-f])([0-9a-f])([0-9a-f])$/);
  if (short) return `${short[1]}${short[1]}${short[2]}${short[2]}${short[3]}${short[3]}`;
  const rgb = v.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/);
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0'))
      .join('');
  }
  return undefined;
}

function parseSpanStyle(tag: string, parent: SpanStyle | undefined): SpanStyle {
  const style = tag.match(/\bstyle\s*=\s*"([^"]*)"/i)?.[1] ?? tag.match(/\bstyle\s*=\s*'([^']*)'/i)?.[1] ?? '';
  const out: SpanStyle = { ...(parent ?? {}) };
  const size = style.match(/font-size:\s*([\d.]+)px/i);
  const px = size ? Number(size[1]) : NaN;
  if (Number.isFinite(px) && px > 0) out.fontPx = px;
  const color = style.match(/(?:^|;)\s*color:\s*([^;]+)/i)?.[1];
  const hex = color ? cssColorToHex(color.replace(/&quot;/g, '')) : undefined;
  if (hex) out.color = hex;
  const family = style.match(/font-family:\s*([^;]+)/i)?.[1];
  const first = family
    ?.replace(/&quot;/g, '"')
    .split(',')[0]
    ?.replace(/["']/g, '')
    .trim();
  if (first) out.fontFace = first;
  const stroke = style.match(/-webkit-text-stroke:\s*([\d.]+)px\s+([^;]+)/i);
  if (stroke) {
    const color = cssColorToHex(stroke[2].trim());
    if (color) out.outline = { px: Number(stroke[1]), color };
  }
  const spacing = Number(style.match(/letter-spacing:\s*(-?[\d.]+)px/i)?.[1]);
  if (Number.isFinite(spacing) && spacing !== 0) out.spacingPx = spacing;
  const cap = tag.match(/\bdata-cap\s*=\s*["'](all|small)["']/i)?.[1]?.toLowerCase();
  if (cap === 'all' || cap === 'small') out.cap = cap;
  else if (/text-transform:\s*uppercase/i.test(style)) out.cap = 'all';
  return out;
}

interface ParsedPara {
  runs: ParsedRunSegment[];
  align: 'left' | 'center' | 'right' | 'justify';
  bullet: false | 'bullet' | 'number';
  /** Nivelul listei imbricate (0 = primul). */
  level: number;
  /** Primul număr al listei numerotate. */
  startAt?: number;
  /** Marginea din stânga a unui paragraf fără bulină, în px. */
  indentPx?: number;
  /** Retragerea primului rând față de margine (negativă = agățată). */
  firstPx?: number;
  /** Bulina din fișierul deschis, de scris înapoi. */
  bu?: SlideBullet;
  spaceBeforePx?: number;
  spaceAfterPx?: number;
}

function parseInlineRuns(htmlFragment: string, baseBold: boolean): ParsedRunSegment[] {
  const runs: ParsedRunSegment[] = [];
  const tokenRe = /(<\/?(?:strong|b|em|i|u|span)\b[^>]*>|<br\s*\/?>)/gi;
  let bold = baseBold;
  let italic = false;
  let underline = false;
  let lastIdx = 0;
  const spanStack: SpanStyle[] = [];
  const current = (): SpanStyle | undefined => spanStack[spanStack.length - 1];

  const pushText = (raw: string) => {
    const clean = fixCedillaDiacritics(decodeEntities(raw.replace(/<[^>]+>/g, ''))).replace(/[\uE000-\uE007]/g, '');
    if (!clean) return;
    const s = current();
    runs.push({
      text: clean,
      bold,
      italic,
      underline,
      ...(s?.fontPx ? { fontPx: s.fontPx } : {}),
      ...(s?.color ? { color: s.color } : {}),
      ...(s?.fontFace ? { fontFace: s.fontFace } : {}),
      ...(s?.cap ? { cap: s.cap } : {}),
      ...(s?.spacingPx ? { spacingPx: s.spacingPx } : {}),
      ...(s?.outline ? { outline: s.outline } : {}),
    });
  };

  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(htmlFragment)) !== null) {
    if (m.index > lastIdx) {
      pushText(htmlFragment.slice(lastIdx, m.index));
    }
    const tag = m[0].toLowerCase();
    if (tag.startsWith('<br')) {
      const s = current();
      runs.push({
        text: '\n',
        bold,
        italic,
        underline,
        ...(s?.fontPx ? { fontPx: s.fontPx } : {}),
        ...(s?.color ? { color: s.color } : {}),
        ...(s?.fontFace ? { fontFace: s.fontFace } : {}),
      });
    } else if (tag.startsWith('</span')) {
      spanStack.pop();
    } else if (tag.startsWith('<span')) {
      spanStack.push(parseSpanStyle(m[0], current()));
    } else if (tag.startsWith('</')) {
      if (tag.startsWith('</strong') || tag.startsWith('</b')) bold = baseBold;
      else if (tag.startsWith('</em') || tag.startsWith('</i')) italic = false;
      else if (tag.startsWith('</u')) underline = false;
    } else {
      if (tag.startsWith('<strong') || tag.startsWith('<b')) bold = true;
      else if (tag.startsWith('<em') || tag.startsWith('<i')) italic = true;
      else if (tag.startsWith('<u')) underline = true;
    }
    lastIdx = m.index + m[0].length;
  }
  if (lastIdx < htmlFragment.length) {
    pushText(htmlFragment.slice(lastIdx));
  }
  return runs;
}

function parseBoxHtmlToParas(html: string, headingBold = true): ParsedPara[] {
  const paras: ParsedPara[] = [];
  const tokenRe = /<(\/?)(ol|ul|li|p|h[1-6])\b([^>]*)>/gi;
  const lists: { tag: string; start: number }[] = [];
  let itemStart = false;
  let itemBullet: SlideBullet | undefined;
  let block: { tag: string; attrs: string } | undefined;
  let textFrom = 0;
  let match: RegExpExecArray | null;

  const emit = (inner: string, tag: string, attrs: string) => {
    const runs = parseInlineRuns(inner, headingBold && tag.startsWith('h'));
    const alignMatch = attrs.match(/text-align:\s*(left|center|right|justify)/i);
    const align = (alignMatch?.[1]?.toLowerCase() as ParsedPara['align']) ?? 'left';
    const list = itemStart ? lists[lists.length - 1] : undefined;
    itemStart = false;
    const empty = runs.every((r) => !r.text.trim());
    const indentPx = Number(attrs.match(/margin-left:\s*([\d.]+)px/i)?.[1] ?? 0);
    const firstPx = Number(attrs.match(/text-indent:\s*(-?[\d.]+)px/i)?.[1] ?? 0);
    const spaceBeforePx = Number(attrs.match(/margin-top:\s*([\d.]+)px/i)?.[1] ?? 0);
    const spaceAfterPx = Number(attrs.match(/margin-bottom:\s*([\d.]+)px/i)?.[1] ?? 0);
    paras.push({
      runs: empty ? [{ text: '', bold: false, italic: false, underline: false }] : runs,
      ...(indentPx > 0 && !empty ? { indentPx, ...(firstPx ? { firstPx } : {}) } : {}),
      ...(spaceBeforePx > 0 && !empty ? { spaceBeforePx } : {}),
      ...(spaceAfterPx > 0 && !empty ? { spaceAfterPx } : {}),
      ...(list && !empty && itemBullet ? { bu: itemBullet } : {}),
      align,
      bullet: list && !empty ? (list.tag === 'ol' ? 'number' : 'bullet') : false,
      level: list && !empty ? Math.min(8, lists.length - 1) : 0,
      ...(list?.tag === 'ol' && list.start > 1 ? { startAt: list.start } : {}),
    });
  };

  while ((match = tokenRe.exec(html)) !== null) {
    const closing = match[1] === '/';
    const tag = match[2].toLowerCase();
    const isBlock = tag === 'p' || tag.startsWith('h');
    if (!block) {
      // Text pus direct în <li>, fără paragraf.
      const loose = html.slice(textFrom, match.index);
      if (itemStart && stripTags(loose).trim()) emit(loose, 'li', '');
    }
    if (isBlock && !closing) {
      block = { tag, attrs: match[3] ?? '' };
    } else if (isBlock && block) {
      emit(html.slice(textFrom, match.index), block.tag, block.attrs);
      block = undefined;
    } else if (!block && tag === 'li') {
      itemStart = !closing;
      if (!closing) {
        const raw = (match[3] ?? '').match(/\bdata-bu="([^"]*)"/)?.[1];
        itemBullet = readBulletData(raw === undefined ? undefined : decodeEntities(raw));
      }
    } else if (!block) {
      if (closing) lists.pop();
      else lists.push({ tag, start: Number((match[3] ?? '').match(/\bstart="(\d+)"/)?.[1] ?? 1) });
    }
    if (!block || (isBlock && !closing)) textFrom = match.index + match[0].length;
  }

  // Paragrafele goale se păstrează doar între cele cu text.
  const isEmpty = (p: ParsedPara) => p.runs.every((r) => !r.text.trim());
  while (paras.length > 0 && isEmpty(paras[0])) paras.shift();
  while (paras.length > 0 && isEmpty(paras[paras.length - 1])) paras.pop();

  if (paras.length === 0) {
    const fallback = fixCedillaDiacritics(stripTags(html).trim());
    if (fallback) {
      paras.push({
        runs: [{ text: fallback, bold: false, italic: false, underline: false }],
        align: 'left',
        bullet: false,
        level: 0,
      });
    }
  }
  return paras;
}

/** Curăță XML-ul scris de pptxgenjs: un singur <a:pPr> pe paragraf, ruperi de rând și majuscule din marcaje. */
async function finalizeSlideRuns(
  buffer: Buffer,
  notes: (string | undefined)[],
  ppi: number,
  sizeType: string | undefined,
  charts: SlideChartData[] = [],
  groups: (string[] | undefined)[][] = [],
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buffer);
  await writeSpeakerNotes(zip, notes);
  // pptxgenjs numerotează graficele în ordinea în care au fost adăugate.
  const chartParts = Object.keys(zip.files)
    .filter((n) => /^ppt\/charts\/chart\d+\.xml$/i.test(n))
    .sort((a, b) => Number(a.match(/(\d+)\.xml$/)![1]) - Number(b.match(/(\d+)\.xml$/)![1]));
  const addMedia = mediaWriter(zip);
  // pptxgenjs nu scrie tipul mărimii (screen4x3 etc.).
  const pres = sizeType ? await zip.file('ppt/presentation.xml')?.async('string') : undefined;
  if (pres) {
    zip.file('ppt/presentation.xml', pres.replace(/(<p:sldSz\b[^>]*?)\/>/, `$1 type="${escapeHtml(sizeType!)}"/>`));
  }
  for (const name of Object.keys(zip.files)) {
    if (/^ppt\/charts\/[^/]+\.xml$/i.test(name)) {
      const chart = await zip.file(name)!.async('string');
      const data = charts[chartParts.indexOf(name)];
      const plain = cleanChartXml(chart);
      const cleaned = data ? await restoreChartLook(plain, data, (url) => addMedia(name, url)) : plain;
      if (cleaned !== chart) zip.file(name, cleaned);
      continue;
    }
    if (!/^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/i.test(name)) continue;
    const xml = await zip.file(name)!.async('string');
    const out = xml
      .replace(/<a:p>[\s\S]*?<\/a:p>/g, (para) => {
        let seen = false;
        return para.replace(/<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g, (pPr) => {
          if (seen) return '';
          seen = true;
          return pPr;
        });
      })
      .replace(
        /<a:r>(<a:rPr\b[^>]*?(?:\/>|>(?:(?!<\/a:rPr>)[\s\S])*<\/a:rPr>))<a:t>\uE000<\/a:t><\/a:r>/g,
        '<a:br>$1</a:br>',
      )
      .replace(
        /<a:rPr\b([^>]*?)(\/?)>((?:(?!<a:rPr\b)[\s\S])*?)<a:t>([\uE001\uE002])/g,
        (_m, attrs: string, slash: string, inner: string, mark: string) =>
          `<a:rPr${attrs} cap="${mark === CAP_MARK.all ? 'all' : 'small'}"${slash}>${inner}<a:t>`,
      )
      .replace(/<p:sp>[\s\S]*?<\/p:sp>/g, (sp) =>
        sp.includes(ANCHOR_CTR_MARK)
          ? sp.split(ANCHOR_CTR_MARK).join('').replace('<a:bodyPr', '<a:bodyPr anchorCtr="1"')
          : sp,
      )
      .replace(/<a:p>[\s\S]*?<\/a:p>/g, (para) => applyBulletMark(applyIndentMark(para, ppi), ppi));
    const slideNo = Number(name.match(/^ppt\/slides\/slide(\d+)\.xml$/i)?.[1] ?? 0);
    const cropped = regroup(applyCropMarks(out), groups[slideNo - 1] ?? []);
    const done = /<p:graphicFrame>/.test(cropped) ? renumberShapeIds(cropped) : cropped;
    if (done !== xml) zip.file(name, done);
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Bulina unui paragraf, purtată prin pptxgenjs ca text între \uE006 și \uE007. */
const bulletMark = (bu: SlideBullet): string =>
  `\uE006${Buffer.from(JSON.stringify(bu), 'utf8').toString('base64')}\uE007`;

/** Rescrie bulina pusă de pptxgenjs cu cea din fișier: semn, font, culoare, mărime și retrageri. */
function applyBulletMark(para: string, ppi: number): string {
  const raw = para.match(/\uE006([A-Za-z0-9+/=]+)\uE007/)?.[1];
  if (!raw) return para;
  const clean = para.replace(/\uE006[A-Za-z0-9+/=]*\uE007/g, '');
  const bu = readBulletData(Buffer.from(raw, 'base64').toString('utf8'));
  // Imaginea de bulină cere o relație nouă; rămâne punctul pus de pptxgenjs.
  if (!bu) return clean;
  const emu = (px: number) => Math.round((px / ppi) * 914400);
  const parts = [
    bu.col ? `<a:buClr><a:srgbClr val="${bu.col.slice(1).toUpperCase()}"/></a:buClr>` : '',
    bu.pct !== undefined ? `<a:buSzPct val="${Math.round(bu.pct * 100000)}"/>` : bu.pts ? `<a:buSzPts val="${Math.round(bu.pts * 100)}"/>` : '',
    bu.f ? `<a:buFont typeface="${escapeHtml(bu.f)}"/>` : '',
    bu.k === 'c' ? `<a:buChar char="${escapeHtml(bu.v)}"/>` : '',
  ];
  return clean.replace(/<a:pPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:pPr>)/, (_m, own: string, inner = '') => {
    const attrs =
      bu.ml !== undefined || bu.ind !== undefined
        ? `${own.replace(/ (?:marL|indent)="[^"]*"/g, '')} marL="${emu(bu.ml ?? 0)}" indent="${emu(bu.ind ?? 0)}"`
        : own.replace(/ (?:marL|indent)="[^"]*"/g, '');
    let body: string = inner;
    const auto = body.match(/<a:buAutoNum\b[^>]*>/)?.[0]?.replace(/type="[^"]*"/, `type="${escapeHtml(bu.v)}"`);
    const dot = bu.k === 'i' ? body.match(/<a:buChar\b[^>]*>/)?.[0] : undefined;
    body = body.replace(/<a:bu(?:ClrTx|SzTx|FontTx|None|SzPct|SzPts|AutoNum|Char)\b[^>]*\/>|<a:bu(?:Clr|Font|Blip)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:bu(?:Clr|Font|Blip)>)/g, '');
    const list = [...parts, bu.k === 'n' ? (auto ?? '') : '', dot ?? ''].join('');
    const at = body.search(/<a:(?:tabLst|defRPr)\b/);
    body = at < 0 ? body + list : body.slice(0, at) + list + body.slice(at);
    return `<a:pPr${attrs}>${body}</a:pPr>`;
  });
}

/** Mută marcajul de margine dintr-un paragraf în `marL` al lui. */
function applyIndentMark(para: string, ppi: number): string {
  const mark = para.match(/\uE003([\d.]+),(-?[\d.]+)\uE004/);
  if (!mark) return para;
  const emu = (v: string) => Math.round((Number(v) / ppi) * 914400);
  const clean = para.replace(/\uE003[\d.,-]+\uE004/g, '');
  const attrs = ` marL="${emu(mark[1])}" indent="${emu(mark[2])}"`;
  return /<a:pPr\b/.test(clean)
    ? clean.replace(/<a:pPr\b([^>]*?)(\/?)>/, (_m, own: string, slash: string) =>
        `<a:pPr${own.replace(/ (?:marL|indent)="[^"]*"/g, '')}${attrs}${slash}>`,
      )
    : clean.replace('<a:p>', `<a:p><a:pPr${attrs}/>`);
}

/**
 * pptxgenjs face o pagină de note la fiecare slide și lipește toate rândurile într-un singur paragraf:
 * rescriem paragrafele (un rând = un paragraf) și scoatem paginile slide-urilor fără note.
 */
async function writeSpeakerNotes(zip: JSZip, notes: (string | undefined)[]): Promise<void> {
  for (let i = 0; i < notes.length; i++) {
    const n = i + 1;
    const part = `ppt/notesSlides/notesSlide${n}.xml`;
    const xml = await zip.file(part)?.async('string');
    if (!xml) continue;
    const text = cleanNotes(notes[i]);
    if (!text) {
      zip.remove(part);
      zip.remove(`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`);
      const relsPath = `ppt/slides/_rels/slide${n}.xml.rels`;
      const rels = await zip.file(relsPath)?.async('string');
      if (rels) zip.file(relsPath, rels.replace(/<Relationship\b[^>]*notesSlide[^>]*\/>/g, ''));
      const types = await zip.file('[Content_Types].xml')?.async('string');
      if (types) {
        zip.file('[Content_Types].xml', types.replace(new RegExp(`<Override\\b[^>]*/${part}"[^>]*/>`), ''));
      }
      continue;
    }
    const paragraphs = text
      .split('\n')
      .map((line) =>
        line
          ? `<a:p><a:r><a:rPr lang="ro-RO" dirty="0"/><a:t>${escapeHtml(line)}</a:t></a:r></a:p>`
          : '<a:p><a:endParaRPr lang="ro-RO" dirty="0"/></a:p>',
      )
      .join('');
    zip.file(
      part,
      xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph type="body"[\s\S]*?<\/p:sp>/, (sp) =>
        sp.replace(/<a:p>[\s\S]*<\/a:p>/, () => paragraphs),
      ),
    );
  }
}

/** Fără caractere pe care XML nu le primește; sfârșiturile de rând devin `\n`, golurile de la final dispar. */
function cleanNotes(notes: string | undefined): string {
  return (notes ?? '')
    .replace(/\r\n?|\u000B|\u2028/g, '\n')
    .replace(/[\u0000-\u0008\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
    .replace(/\s+$/, '');
}

/** Textul casetei `body` din pagina de note: fără numărul slide-ului, antet sau subsol. */
function readSpeakerNotes(xml: string): string {
  const lines: string[] = [];
  for (const [sp] of xml.matchAll(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/g)) {
    if (readAttr(sp.match(/<p:ph\b([^>]*?)\/?>/)?.[1] ?? '', 'type') !== 'body') continue;
    for (const para of sp.matchAll(/<a:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/a:p>)/g)) {
      let line = '';
      for (const [token, kind, inner] of (para[1] ?? '').matchAll(/<a:br\b|<a:(r|fld)\b([^>]*>[\s\S]*?)<\/a:\1>/g)) {
        if (!kind) line += '\n';
        else if (!/^<a:fld\b[^>]*\btype="slidenum"/.test(token)) {
          line += [...inner.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g)].map((m) => decodeXmlText(m[1])).join('');
        }
      }
      lines.push(line);
    }
  }
  return fixCedillaDiacritics(cleanNotes(lines.join('\n')));
}

function decodeXmlText(raw: string): string {
  return raw.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_m, e: string) => {
    if (e.startsWith('#')) return String.fromCodePoint(Number(e.startsWith('#x') ? `0${e.slice(1)}` : e.slice(1)));
    return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e as 'amp'];
  });
}

async function patchExportedPptxMetadata(
  buffer: Buffer,
  themeId: SlideThemeId,
  titleShapeIndicesPerSlide: number[][],
  transitionsPerSlide: { kind: SlideTransitionKind; duration?: number }[],
): Promise<Buffer> {
  try {
    const zip = await JSZip.loadAsync(buffer);

    const customXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="patrufoiThemeId"><vt:lpwstr>${escapeHtml(themeId)}</vt:lpwstr></property>` +
      '</Properties>';
    zip.file('docProps/custom.xml', customXml);

    const ctXml = await zip.file('[Content_Types].xml')?.async('string');
    if (ctXml && !ctXml.includes('/docProps/custom.xml')) {
      zip.file(
        '[Content_Types].xml',
        ctXml.replace(
          '</Types>',
          '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>',
        ),
      );
    }
    const rootRels = await zip.file('_rels/.rels')?.async('string');
    if (rootRels && !rootRels.includes('docProps/custom.xml')) {
      zip.file(
        '_rels/.rels',
        rootRels.replace(
          '</Relationships>',
          '<Relationship Id="rIdPfCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>',
        ),
      );
    }

    for (let sIdx = 0; sIdx < titleShapeIndicesPerSlide.length; sIdx++) {
      const titleIndices = new Set(titleShapeIndicesPerSlide[sIdx]);
      const trInfo = transitionsPerSlide[sIdx] ?? { kind: 'none' as SlideTransitionKind };
      const transition = trInfo.kind;
      if (titleIndices.size === 0 && transition === 'none') continue;
      const slidePath = `ppt/slides/slide${sIdx + 1}.xml`;
      const slideXml = await zip.file(slidePath)?.async('string');
      if (!slideXml) continue;
      let updated = slideXml;
      if (titleIndices.size > 0) {
        let spIdx = 0;
        updated = updated.replace(/<p:sp\b[\s\S]*?<\/p:sp>/gi, (spXml) => {
          const cur = spIdx++;
          if (!titleIndices.has(cur) || /<p:ph\b/i.test(spXml)) return spXml;
          return spXml.replace(/<p:nvPr\s*\/>|<p:nvPr>([\s\S]*?)<\/p:nvPr>/i, (_m, inner = '') =>
            `<p:nvPr>${inner}<p:ph type="title"/></p:nvPr>`,
          );
        });
      }
      if (transition !== 'none') {
        const dur = trInfo.duration ?? 0.7;
        const spd = dur <= 0.4 ? 'fast' : dur >= 1.2 ? 'slow' : 'med';
        const innerTag =
          transition === 'fade'
            ? '<p:fade/>'
            : transition === 'push'
              ? '<p:push dir="l"/>'
              : transition === 'wipe'
                ? '<p:wipe dir="l"/>'
                : '<p:cover dir="l"/>';
        // PowerPoint 2010+ stores the exact duration in p14:dur inside mc:AlternateContent;
        // older readers (and our own reader) use the Fallback with the coarse `spd` value.
        const durMs = Math.round(Math.max(0.1, Math.min(10, dur)) * 1000);
        const transitionXml =
          '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
          '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">' +
          `<p:transition spd="${spd}" p14:dur="${durMs}">${innerTag}</p:transition>` +
          '</mc:Choice>' +
          '<mc:Fallback>' +
          `<p:transition spd="${spd}">${innerTag}</p:transition>` +
          '</mc:Fallback>' +
          '</mc:AlternateContent>';
        const afterClrIdx = updated.search(/<\/p:clrMapOvr>/i);
        const afterCSldIdx = updated.search(/<\/p:cSld>/i);
        const anchorStart =
          afterClrIdx >= 0
            ? afterClrIdx + '</p:clrMapOvr>'.length
            : afterCSldIdx >= 0
              ? afterCSldIdx + '</p:cSld>'.length
              : 0;
        const head = updated.slice(0, anchorStart);
        const tail = updated.slice(anchorStart);
        if (/<p:timing\b/i.test(tail)) {
          updated = head + tail.replace(/<p:timing\b/i, `${transitionXml}<p:timing`);
        } else if (/<p:extLst\b/i.test(tail)) {
          updated = head + tail.replace(/<p:extLst\b/i, `${transitionXml}<p:extLst`);
        } else if (/<\/p:sld>/i.test(tail)) {
          updated = head + tail.replace(/<\/p:sld>/i, `${transitionXml}</p:sld>`);
        }
      }
      zip.file(slidePath, updated);
    }

    return await zip.generateAsync({ type: 'nodebuffer' });
  } catch {
    return buffer;
  }
}

type MasterObject = NonNullable<PptxGenJS.SlideMasterProps['objects']>[number];

function backdropBoxToMasterObject(
  box: SlideBox,
  theme: { bg: string; titleColor: string; textColor: string; fontFace: string },
  ppi: number,
  marks: ArtMark[],
): MasterObject | null {
  // Fără limitare la 0: o casetă rotită sau care iese din slide are x sau y negativ.
  const x = box.x / ppi;
  const y = box.y / ppi;
  const w = Math.max(0.05, box.w / ppi);
  const h = Math.max(0.05, box.h / ppi);
  // Un model de slide nu poate ține tabele sau grafice.
  if (box.kind === 'table' || box.kind === 'chart') return null;

  if (box.kind === 'image') {
    if (!box.src.startsWith('data:image/')) return null;
    const name = imageMark(box, ppi, marks);
    return { image: { data: box.src, x, y, w, h, ...imageOptions(box, w, h, name) } };
  }

  if (box.kind === 'shape' && box.art) {
    const name = artMark(box, ppi, marks);
    return { rect: { ...artPlace(box, ppi), objectName: name } as PptxGenJS.ShapeProps };
  }

  if (box.kind === 'shape') {
    const hasStroke = box.strokeColor !== 'none' && box.strokeColor !== 'transparent';
    const strokeHex = (box.strokeColor ?? '#0b57d0').replace('#', '').slice(0, 6) || '0b57d0';
    const hasFill =
      (box.shape === 'rect' || box.shape === 'circle') &&
      box.fillColor !== 'none' &&
      box.fillColor !== 'transparent';
    const rawFillHex = (box.fillColor ?? '').replace('#', '');
    const fillHex = rawFillHex.length >= 6 ? rawFillHex.slice(0, 6) : strokeHex;
    const fillTransparency =
      rawFillHex.length === 8
        ? Math.round((1 - parseInt(rawFillHex.slice(6, 8), 16) / 255) * 100)
        : 0;
    const lineWidth = Math.max(1, Math.min(8, box.strokeWidth ?? 2.5));
    const fillOpt = hasFill
      ? { color: fillHex, ...(fillTransparency > 0 ? { transparency: fillTransparency } : {}) }
      : undefined;
    const lineOpt = hasStroke
      ? {
          color: strokeHex,
          width: lineWidth,
          endArrowType: box.shape === 'arrow' ? ('triangle' as const) : undefined,
        }
      : undefined;

    if (box.shape === 'line' || box.shape === 'arrow') {
      const arrows = { ...lineOpt, ...(box.headArrow && lineOpt ? { beginArrowType: 'triangle' as const } : {}) };
      return {
        line: {
          ...(box.lineEnds ? linePlace(box, ppi) : { x, y: y + h / 2, w, h: 0 }),
          line: lineOpt ? arrows : undefined,
        },
      };
    }
    return {
      rect: {
        x,
        y,
        w,
        h,
        fill: fillOpt,
        line: lineOpt,
        ...(box.rot ? { rotate: box.rot } : {}),
      },
    };
  }

  const name = box.art ? artMark(box, ppi, marks) : undefined;
  const look = name ? { shape: 'rect' as PptxGenJS.SHAPE_NAME, paint: { objectName: name } } : textBoxLookOptions(box, ppi);
  const lookOnly: MasterObject | null = look ? { rect: { x, y, w, h, ...look.paint } as PptxGenJS.ShapeProps } : null;
  if (isSlideTextEmpty(box.html)) return lookOnly;
  const paras = parseBoxHtmlToParas(box.html, !box.plainTitle);
  if (paras.length === 0) return lookOnly;
  // A master cannot hold a per-slide number as plain text: the token is dropped here and a lone
  // slide-number box is exported through `slideNumber` instead (see backdropSlideNumberProps).
  const fullText = paras
    .map((p) => p.runs.map((r) => r.text).join(''))
    .join('\n')
    .split(SLIDE_NUMBER_TOKEN)
    .join('');
  if (!fullText.trim()) return lookOnly;
  const firstPara = paras[0];
  const firstRun = firstPara.runs[0];
  return {
    text: {
      text: box.noWrap && box.anchorCtr ? `${ANCHOR_CTR_MARK}${fullText}` : fullText,
      options: {
        ...(box.noWrap ? { wrap: false } : {}),
        x,
        y,
        w,
        h,
        valign: box.valign ?? 'top',
        margin: exportMargin(box.insets, ppi),
        lang: 'ro-RO',
        fontFace: firstRun?.fontFace ?? theme.fontFace,
        fontSize: firstRun?.fontPx ? pxToFontPt(firstRun.fontPx, ppi) : pxToPt(24, ppi),
        color: firstRun?.color ?? theme.textColor,
        bold: firstRun?.bold ?? false,
        italic: firstRun?.italic ?? false,
        align: firstPara.align,
        ...(look ? { shape: look.shape, ...look.paint } : {}),
        ...(box.rot ? { rotate: box.rot } : {}),
      },
    },
  };
}

/** Decuparea, rotirea și oglindirea unei imagini, în termenii pptxgenjs. */
function imageOptions(
  box: Extract<SlideBox, { kind: 'image' }>,
  w: number,
  h: number,
  markName?: string,
): Partial<PptxGenJS.ImageProps> {
  return {
    // O imagine decupată umple caseta; una întreagă se încadrează în ea.
    ...(box.crop ? { objectName: cropMarkName(box.crop) } : { sizing: { type: 'contain' as const, w, h } }),
    ...(markName ? { objectName: markName } : {}),
    ...(box.rot ? { rotate: box.rot } : {}),
    ...(box.flipH ? { flipH: true } : {}),
    ...(box.flipV ? { flipV: true } : {}),
  };
}

/** Imaginea cu formă, contur sau fișier original propriu: se completează după pptxgenjs. */
function imageMark(box: Extract<SlideBox, { kind: 'image' }>, ppi: number, marks: ArtMark[]): string | undefined {
  if (!box.art && !box.original) return undefined;
  marks.push({
    ...(box.art ? { art: box.art, rot: box.rot, flipH: box.flipH, flipV: box.flipV } : {}),
    ...(box.original ? { original: box.original } : {}),
    ...(box.crop ? { crop: box.crop } : {}),
  });
  return artMarkName(marks.length - 1);
}

/** Forma cu aspect din fișier: pptxgenjs scrie un dreptunghi cu nume, restul vine din `applyArtToPackage`. */
function artMark(box: SlideShapeBox | SlideTextBox, ppi: number, marks: ArtMark[]): string {
  const art = box.art!;
  const ends = box.kind === 'shape' ? box.lineEnds : undefined;
  const isLine = box.kind === 'shape' && (box.shape === 'line' || box.shape === 'arrow') && !art.connector;
  marks.push({
    art,
    ...artOverrides(box, ppi),
    // La o linie dreaptă rotirea e deja în capete.
    ...(isLine
      ? { flipH: Boolean(ends && ends[2] < ends[0]), flipV: Boolean(ends && ends[3] < ends[1]) }
      : { rot: art.textFlipped ? ((box.rot ?? 0) + 180) % 360 : box.rot, flipH: art.flipH, flipV: art.flipV }),
  });
  return artMarkName(marks.length - 1);
}

function artPlace(box: SlideShapeBox, ppi: number) {
  if (!box.art?.connector && (box.shape === 'line' || box.shape === 'arrow')) {
    if (box.lineEnds) {
      const { x, y, w, h } = linePlace(box, ppi);
      return { x, y, w, h };
    }
    return { x: box.x / ppi, y: (box.y + box.h / 2) / ppi, w: box.w / ppi, h: 0 };
  }
  const [sx, sy] = box.art?.slack ?? [0, 0];
  return { x: (box.x + sx) / ppi, y: (box.y + sy) / ppi, w: Math.max(0, box.w - 2 * sx) / ppi, h: Math.max(0, box.h - 2 * sy) / ppi };
}

/** Poziția unei linii cu capete proprii: dreptunghiul dintre ele și oglindirile care le dau sensul. */
function linePlace(box: SlideShapeBox, ppi: number) {
  const [x1, y1, x2, y2] = box.lineEnds!;
  return {
    x: (box.x + Math.min(x1, x2) * box.w) / ppi,
    y: (box.y + Math.min(y1, y2) * box.h) / ppi,
    w: (Math.abs(x2 - x1) * box.w) / ppi,
    h: (Math.abs(y2 - y1) * box.h) / ppi,
    ...(x2 < x1 ? { flipH: true } : {}),
    ...(y2 < y1 ? { flipV: true } : {}),
  };
}

/** Paragrafele unei casete sau celule, ca bucăți de text pptxgenjs. */
function textRuns(
  paras: ParsedPara[],
  look: {
    fontSize: number;
    color: string;
    fontFace: string;
    bold: boolean;
    anchorCtr?: boolean;
    ppi: number;
    bulletIndent?: number;
  },
): PptxGenJS.TextProps[] {
  const textItems: PptxGenJS.TextProps[] = [];
  for (let pIdx = 0; pIdx < paras.length; pIdx++) {
    const p = paras[pIdx];
    const hasNextPara = pIdx < paras.length - 1;
    for (let rIdx = 0; rIdx < p.runs.length; rIdx++) {
      const run = p.runs[rIdx];
      const isLastRun = rIdx === p.runs.length - 1;
      const indent = look.bulletIndent ? { indent: (look.bulletIndent * 72) / look.ppi } : null;
      textItems.push({
        text:
          run.text === '\n'
            ? BREAK_MARK
            : `${rIdx === 0 && p.bu && p.bullet !== false ? bulletMark(p.bu) : ''}${run.cap ? CAP_MARK[run.cap] : ''}${rIdx === 0 && p.indentPx && p.bullet === false ? indentMark(p.indentPx, p.firstPx) : ''}${
                look.anchorCtr && pIdx === 0 && rIdx === 0 ? ANCHOR_CTR_MARK : ''
              }${run.text}`,
        options: {
          fontFace: run.fontFace ?? look.fontFace,
          lang: 'ro-RO',
          fontSize: run.fontPx ? pxToFontPt(run.fontPx, look.ppi) : look.fontSize,
          color: run.color ?? look.color,
          bold: run.bold || look.bold,
          italic: run.italic,
          ...(run.outline ? { outline: { color: run.outline.color, size: Math.round((run.outline.px * 7200) / look.ppi) / 100 } } : {}),
          ...(run.spacingPx ? { charSpacing: Math.round((run.spacingPx * 7200) / look.ppi) / 100 } : {}),
          underline: run.underline ? ({ style: 'sng' } as const) : undefined,
          align: p.align,
          bullet:
            rIdx === 0 && p.bullet !== false
              ? p.bullet === 'number'
                ? { type: 'number', ...(p.startAt ? { numberStartAt: p.startAt } : {}), ...indent }
                : (indent ?? true)
              : undefined,
          indentLevel: p.level > 0 ? p.level : undefined,
          ...(p.spaceBeforePx ? { paraSpaceBefore: Math.round((p.spaceBeforePx * 7200) / look.ppi) / 100 } : {}),
          ...(p.spaceAfterPx ? { paraSpaceAfter: Math.round((p.spaceAfterPx * 7200) / look.ppi) / 100 } : {}),
          breakLine: isLastRun && hasNextPara,
        },
      });
    }
  }
  return textItems;
}

/** Marginile casetei în ordinea pptxgenjs [stânga, dreapta, jos, sus], în puncte; 0,08 pentru casetele fără margini proprii. */
function exportMargin(insets: SlideTextBox['insets'], ppi: number): number | [number, number, number, number] {
  if (!insets) return 0.08;
  const [top, right, bottom, left] = insets.map((px) => (px * 72) / ppi);
  return [left, right, bottom, top];
}

/** Umplerea, conturul și forma unei casete cu text, în termenii pptxgenjs. */
function textBoxLookOptions(box: SlideTextBox, ppi: number) {
  const hex = (c: string | undefined) => (c && c.startsWith('#') && c.length >= 7 ? c.slice(1, 7) : undefined);
  const fillHex = hex(box.fillColor);
  const strokeHex = hex(box.strokeColor);
  if (!fillHex && !strokeHex) return null;
  const alpha = box.fillColor && box.fillColor.length === 9 ? parseInt(box.fillColor.slice(7), 16) / 255 : 1;
  const shape: PptxGenJS.SHAPE_NAME =
    box.geometry === 'ellipse' ? 'ellipse' : box.geometry === 'roundRect' ? 'roundRect' : 'rect';
  return {
    shape,
    paint: {
      // Raza hotărăște și cât loc rămâne textului în PowerPoint.
      ...(shape === 'roundRect' && box.cornerRadius !== undefined
        ? { rectRadius: Math.max(0.001, box.cornerRadius / ppi) }
        : {}),
      ...(fillHex
        ? { fill: { color: fillHex, ...(alpha < 1 ? { transparency: Math.round((1 - alpha) * 1000) / 10 } : {}) } }
        : {}),
      ...(strokeHex ? { line: { color: strokeHex, width: Math.max(1, Math.min(8, box.strokeWidth ?? 1)) } } : {}),
    },
  };
}

/** A backdrop text box holding only the slide-number token becomes the master's slide number. */
function backdropSlideNumberProps(
  box: SlideBox,
  theme: { textColor: string; fontFace: string },
  ppi: number,
): PptxGenJS.SlideNumberProps | null {
  if (box.kind !== 'text' || isSlideTextEmpty(box.html)) return null;
  const paras = parseBoxHtmlToParas(box.html);
  const text = paras.map((p) => p.runs.map((r) => r.text).join('')).join('').trim();
  if (text !== SLIDE_NUMBER_TOKEN) return null;
  const firstPara = paras[0];
  const firstRun = firstPara?.runs.find((r) => r.text.trim());
  return {
    x: box.x / ppi,
    y: box.y / ppi,
    w: Math.max(0.05, box.w / ppi),
    h: Math.max(0.05, box.h / ppi),
    margin: 0,
    valign: box.valign ?? 'top',
    fontFace: firstRun?.fontFace ?? theme.fontFace,
    fontSize: firstRun?.fontPx ? pxToFontPt(firstRun.fontPx, ppi) : pxToPt(24, ppi),
    color: firstRun?.color ?? theme.textColor,
    bold: firstRun?.bold ?? false,
    align: firstPara?.align === 'justify' ? 'left' : (firstPara?.align ?? 'left'),
  };
}

/**
 * Colour (6 hex, lower case) under the centre of backdrop item `index`: the topmost filled
 * rectangle/circle drawn before it, else the slide background. Null when it cannot be known
 * (an image underneath or a background image).
 */
function colorBeneath(items: SlideBox[], index: number, bgHex: string | null): string | null {
  const box = items[index];
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  for (let j = index - 1; j >= 0; j--) {
    const under = items[j];
    if (cx < under.x || cx > under.x + under.w || cy < under.y || cy > under.y + under.h) continue;
    if (under.kind === 'image') return null;
    if (under.kind === 'text' || (under.kind === 'shape' && (under.shape === 'rect' || under.shape === 'circle'))) {
      const fill = (under.fillColor ?? '').replace('#', '');
      if (fill.length >= 6) return fill.slice(0, 6).toLowerCase();
    }
  }
  return bgHex;
}

function backdropMasterKey(slideItem: SlideItem): string | null {
  const hasBackdrop = Boolean(slideItem.backdrop && slideItem.backdrop.length > 0);
  if (!hasBackdrop && !slideItem.backgroundColor && !slideItem.backgroundImage) return null;
  return JSON.stringify({
    bg: slideItem.backgroundColor ?? null,
    bgImg: slideItem.backgroundImage ?? null,
    bgFill: slideItem.backgroundFill?.xml ?? null,
    backdrop: (slideItem.backdrop ?? []).map(({ id: _id, ...rest }) => rest),
  });
}

/** Degradeurile celulelor sunt scrise întâi ca o culoare-semn, apoi înlocuite în XML. */
function withGradientMarks(box: SlideTableBox, gradients: string[]): SlideTableBox {
  if (!box.rows.some((r) => r.cells.some((c) => c.gradient && c.gradient.was === c.fill))) return box;
  return {
    ...box,
    rows: box.rows.map((r) => ({
      ...r,
      cells: r.cells.map((c) => {
        if (!c.gradient || c.gradient.was !== c.fill) return c;
        gradients.push(c.gradient.xml);
        return { ...c, fill: `#fd${(gradients.length - 1).toString(16).padStart(4, '0')}` };
      }),
    })),
  };
}

async function applyCellGradients(zip: JSZip, gradients: string[]): Promise<void> {
  if (gradients.length === 0) return;
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async('string');
    const out = xml.replace(
      /<a:solidFill>\s*<a:srgbClr val="FD([0-9A-Fa-f]{4})"\s*(?:\/>|>\s*<\/a:srgbClr>)\s*<\/a:solidFill>/g,
      (whole, index: string) => gradients[parseInt(index, 16)] ?? whole,
    );
    if (out !== xml) zip.file(name, out);
  }
}

/** Exports a PatruFoi SlideDeck to `.pptx` atomically using `pptxgenjs` (100% offline). */
export async function exportSlidesToPptx(filePath: string, deck: SlideDeck): Promise<void> {
  const pptx = new PptxGenJS();
  const exportedCharts: SlideChartData[] = [];
  const size = deck.size;
  if (size) {
    pptx.defineLayout({ name: 'PATRUFOI', width: size.cx / 914400, height: size.cy / 914400 });
    pptx.layout = 'PATRUFOI';
  } else {
    pptx.layout = 'LAYOUT_16x9';
  }
  // Câți px PatruFoi intră într-un inch al acestei prezentări.
  const ppi = size ? (SLIDE_W_PX * 914400) / size.cx : PX_PER_INCH;
  pptx.title = deck.title.replace(/\.pptx$/i, '');

  const theme = THEME_PPTX_COLORS[deck.themeId] ?? THEME_PPTX_COLORS['classic-blue'];
  const titleShapeIndicesPerSlide: number[][] = [];
  const masterNameByKey = new Map<string, string>();
  const marks: ArtMark[] = [];
  const groupsPerSlide: (string[] | undefined)[][] = [];
  const backgrounds: BackgroundMark[] = [];
  const cellGradients: string[] = [];

  for (const slideItem of deck.slides) {
    const key = backdropMasterKey(slideItem);
    let masterName: string | undefined;
    if (key) {
      masterName = masterNameByKey.get(key);
      if (!masterName) {
        masterName = `PF_MASTER_${masterNameByKey.size + 1}`;
        masterNameByKey.set(key, masterName);
        const objects: MasterObject[] = [];
        // A master holds one slide number. A layout may also keep a leftover number in the colour
        // of what lies beneath it (invisible); prefer one that stands out from its background.
        const backdropItems = slideItem.backdrop ?? [];
        const bgHex = slideItem.backgroundImage
          ? null
          : (slideItem.backgroundColor ?? `#${theme.bg}`).replace('#', '').slice(0, 6).toLowerCase();
        const numberCandidates = backdropItems.flatMap((b, i) => {
          const props = backdropSlideNumberProps(b, theme, ppi);
          return props ? [{ props, under: colorBeneath(backdropItems, i, bgHex) }] : [];
        });
        const slideNumber = (
          numberCandidates.find(
            (c) => !c.under || String(c.props.color ?? '').toLowerCase() !== c.under,
          ) ?? numberCandidates[0]
        )?.props;
        for (const bdBox of slideItem.backdrop ?? []) {
          const obj = backdropBoxToMasterObject(bdBox, theme, ppi, marks);
          if (obj) objects.push(obj);
        }
        const background: PptxGenJS.BackgroundProps = slideItem.backgroundImage?.startsWith(
          'data:image/',
        )
          ? { data: slideItem.backgroundImage }
          : {
              color: slideItem.backgroundColor
                ? slideItem.backgroundColor.replace('#', '').slice(0, 6)
                : theme.bg,
            };
        const fill = slideItem.backgroundFill;
        if (fill && fill.was === slideItem.backgroundColor) backgrounds.push({ fill, layoutName: masterName });
        pptx.defineSlideMaster({
          title: masterName,
          background,
          ...(objects.length > 0 ? { objects } : {}),
          ...(slideNumber ? { slideNumber } : {}),
        });
      }
    }

    const slide = masterName ? pptx.addSlide({ masterName }) : pptx.addSlide();
    if (!masterName) {
      slide.background = { color: theme.bg };
    }
    const slideTitleIndices: number[] = [];
    let textShapeIdx = 0;

    // Ce obiecte pptxgenjs aparține fiecărui grup (în `spTree` ies în ordinea adăugării).
    const written = () => ((slide as unknown as { _slideObjects?: { _type?: string }[] })._slideObjects ?? []).filter((o) => o._type !== 'notes').length;
    const groupOf: (string[] | undefined)[] = [];
    let previous: { group?: string[]; from: number } | undefined;
    const closeGroup = () => {
      if (previous?.group) for (let i = previous.from; i < written(); i++) groupOf[i] = previous.group;
    };
    for (const box of slideItem.boxes) {
      closeGroup();
      previous = { group: box.group, from: written() };
      const x = box.x / ppi;
      const y = box.y / ppi;
      // Formele mici din grupurile desfăcute rămân mici.
      const w = Math.max(0.02, box.w / ppi);
      const h = Math.max(0.02, box.h / ppi);
      const turn = box.rot ? { rotate: box.rot } : {};

      if (box.kind === 'image') {
        if (box.src.startsWith('data:image/')) {
          slide.addImage({ data: box.src, x, y, w, h, ...imageOptions(box, w, h, imageMark(box, ppi, marks)) });
        }
        continue;
      }

      if (box.kind === 'table') {
        addTableToSlide(slide, withGradientMarks(box, cellGradients), ppi, (cell) =>
          textRuns(isSlideTextEmpty(cell.html) ? [] : parseBoxHtmlToParas(cell.html, false), {
            fontSize: pxToPt(24, ppi),
            color: cell.color?.slice(1, 7) ?? theme.textColor,
            fontFace: theme.fontFace,
            bold: false,
            ppi,
          }),
        );
        continue;
      }

      if (box.kind === 'chart') {
        const place = { x: box.x / ppi, y: box.y / ppi, w: box.w / ppi, h: box.h / ppi };
        if (box.chart) {
          addChartToSlide(pptx, slide, { ...box, chart: box.chart }, place);
          exportedCharts.push(box.chart);
        }
        else {
          slide.addText('Grafic care nu poate fi afișat', {
            ...place,
            shape: pptx.ShapeType.rect,
            fill: { color: 'F1F5F9' },
            line: { color: '94A3B8', width: 1 },
            color: '475569',
            fontSize: 14,
            align: 'center',
            valign: 'middle',
          });
        }
        continue;
      }

      if (box.kind === 'shape') {
        textShapeIdx++; // formele sunt tot <p:sp>: contează la indexul titlului
        if (box.art) {
          const objectName = artMark(box, ppi, marks);
          const place = artPlace(box, ppi);
          if (box.text?.trim()) {
            slide.addText(box.text, {
              shape: pptx.ShapeType.rect, ...place, objectName, align: 'center', valign: 'middle',
              fontSize: 16, color: theme.textColor, lang: 'ro-RO',
            });
          } else slide.addShape(pptx.ShapeType.rect, { ...place, objectName });
          continue;
        }
        const hasStroke =
          box.strokeColor !== 'none' &&
          box.strokeColor !== 'transparent';
        const strokeHex = (box.strokeColor ?? '#0b57d0').replace('#', '').slice(0, 6) || '0b57d0';
        const hasFill =
          (box.shape === 'rect' || box.shape === 'circle') &&
          box.fillColor !== 'none' &&
          box.fillColor !== 'transparent';
        const rawFillHex = (box.fillColor ?? '').replace('#', '');
        const fillHex = rawFillHex.length >= 6 ? rawFillHex.slice(0, 6) : strokeHex;
        const fillTransparency = rawFillHex.length === 8 ? Math.round((1 - parseInt(rawFillHex.slice(6, 8), 16) / 255) * 1000) / 10 : 0;
        const lineWidth = Math.max(1, Math.min(8, box.strokeWidth ?? 2.5));
        const isSquareRect = box.shape === 'rect' && box.cornerRadius === 0;
        const shapeType =
          box.shape === 'circle'
            ? pptx.ShapeType.ellipse
            : box.shape === 'line' || box.shape === 'arrow'
              ? pptx.ShapeType.line
              : isSquareRect
                ? pptx.ShapeType.rect
                : pptx.ShapeType.roundRect;
        const rectRadiusOpt =
          box.shape === 'rect' && !isSquareRect
            ? { rectRadius: Math.min(1, Math.max(0, (box.cornerRadius ?? 8) / ppi)) }
            : {};
        const fillOpt = hasFill
          ? { color: fillHex, ...(fillTransparency > 0 ? { transparency: fillTransparency } : {}) }
          : undefined;
        const lineOpt = hasStroke
          ? {
              color: strokeHex,
              width: lineWidth,
              endArrowType: box.shape === 'arrow' ? ('triangle' as const) : undefined,
            }
          : undefined;

        if ((box.shape === 'rect' || box.shape === 'circle') && box.text && box.text.trim().length > 0) {
          slide.addText(box.text, {
            shape: shapeType,
            x,
            y,
            w,
            h,
            align: 'center',
            valign: 'middle',
            fontSize: 16,
            color: theme.textColor,
            lang: 'ro-RO',
            fill: fillOpt,
            line: lineOpt,
            ...rectRadiusOpt,
            ...turn,
          });
        } else {
          const straight = box.shape === 'line' || box.shape === 'arrow';
          slide.addShape(shapeType, {
            ...(straight
              ? box.lineEnds
                ? linePlace(box, ppi)
                : { x, y: y + h / 2, w, h: 0 }
              : { x, y, w, h, ...turn }),
            fill: fillOpt,
            line: lineOpt && box.headArrow ? { ...lineOpt, beginArrowType: 'triangle' as const } : lineOpt,
            ...rectRadiusOpt,
          });
        }
        continue;
      }

      const objectName = box.art ? artMark(box, ppi, marks) : undefined;
      const look = objectName
        ? { shape: 'rect' as PptxGenJS.SHAPE_NAME, paint: { objectName } }
        : textBoxLookOptions(box, ppi);
      const paras = isSlideTextEmpty(box.html) ? [] : parseBoxHtmlToParas(box.html, !box.plainTitle);
      if (paras.length === 0) {
        if (look) {
          slide.addShape(look.shape, { x, y, w, h, ...look.paint, ...turn });
          textShapeIdx++;
        }
        continue;
      }

      const isTitle = box.role === 'title';
      const isSubtitle = box.role === 'subtitle';
      if (isTitle) {
        slideTitleIndices.push(textShapeIdx);
      }
      textShapeIdx++;

      const fontSize = pxToPt(isTitle ? 42 : isSubtitle ? 26 : 24, ppi);
      const color = isTitle ? theme.titleColor : theme.textColor;

      const textItems = textRuns(paras, {
        fontSize,
        color,
        fontFace: theme.fontFace,
        bold: Boolean(isTitle && !box.plainTitle),
        anchorCtr: Boolean(box.noWrap && box.anchorCtr),
        ppi,
        bulletIndent: box.bulletIndent,
      });

      const lineMultiple = box.lineHeight ? Math.round((box.lineHeight / 1.2) * 1000) / 1000 : 1;
      slide.addText(textItems, {
        x,
        y,
        w,
        h,
        valign: box.valign ?? 'top',
        margin: exportMargin(box.insets, ppi),
        ...(lineMultiple !== 1 ? { lineSpacingMultiple: lineMultiple } : {}),
        lang: 'ro-RO',
        ...(box.noWrap ? { wrap: false } : {}),
        ...(look ? { shape: look.shape, ...look.paint } : {}),
        ...turn,
      });
    }
    closeGroup();
    groupsPerSlide.push(groupOf);
    titleShapeIndicesPerSlide.push(slideTitleIndices);
  }

  const out = await pptx.write({ outputType: 'nodebuffer' });
  const rawBuffer = Buffer.isBuffer(out) ? out : Buffer.from(out as ArrayBuffer);
  const transitionsPerSlide = deck.slides.map((s) => ({
    kind: s.transition ?? ('none' as SlideTransitionKind),
    duration: s.transitionDuration,
  }));
  const patched = await patchExportedPptxMetadata(
    await finalizeSlideRuns(rawBuffer, deck.slides.map((s) => s.notes), ppi, size?.type, exportedCharts, groupsPerSlide),
    deck.themeId,
    titleShapeIndicesPerSlide,
    transitionsPerSlide,
  );
  let out2 = patched;
  if (marks.length > 0 || backgrounds.length > 0 || cellGradients.length > 0) {
    const zip = await JSZip.loadAsync(patched);
    await applyArtToPackage(zip, marks, backgrounds);
    await applyCellGradients(zip, cellGradients);
    out2 = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  }
  await writeFileAtomic(filePath, out2);
}

function extractSlideTransition(
  slideXml: string,
): { transition?: SlideTransitionKind; transitionDuration?: number } {
  let targetSource = slideXml;
  for (const fbMatch of slideXml.matchAll(/<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/gi)) {
    if (/<p:transition\b/i.test(fbMatch[1])) {
      targetSource = fbMatch[1];
      break;
    }
  }
  const trMatch = targetSource.match(
    /<p:transition\b([^>]*)\/>|<p:transition\b([^>]*)>([\s\S]*?)<\/p:transition>/i,
  );
  if (!trMatch) return {};
  const attrs = trMatch[1] ?? trMatch[2] ?? '';
  const inner = trMatch[3];
  if (inner === undefined) return { transition: 'none' };
  const cleaned = inner
    .replace(/<p:sndAc\b[^>]*\/>|<p:sndAc\b[^>]*>[\s\S]*?<\/p:sndAc>/gi, '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .trim();
  if (!/<[a-z0-9_:-]+/i.test(cleaned)) return { transition: 'none' };

  let transition: SlideTransitionKind = 'fade';
  if (/<p:fade\b/i.test(cleaned)) transition = 'fade';
  else if (/<p:push\b/i.test(cleaned)) transition = 'push';
  else if (/<p:wipe\b/i.test(cleaned)) transition = 'wipe';
  else if (/<p:cover\b/i.test(cleaned)) transition = 'cover';

  let transitionDuration: number | undefined;
  const durMs = readAttr(attrs, 'p14:dur') ?? readAttr(attrs, 'dur');
  if (durMs && Number.isFinite(Number(durMs))) {
    const sec = Number(durMs) / 1000;
    transitionDuration = sec <= 0.45 ? 0.3 : sec >= 1.1 ? 1.5 : 0.7;
  } else {
    const spd = readAttr(attrs, 'spd');
    if (spd === 'fast') transitionDuration = 0.3;
    else if (spd === 'slow') transitionDuration = 1.5;
    else if (spd === 'med') transitionDuration = 0.7;
  }

  return { transition, ...(transitionDuration !== undefined ? { transitionDuration } : {}) };
}

function readAttr(tag: string, name: string): string | undefined {
  const re = new RegExp(`(?:^|\\s)${name}\\s*=\\s*"([^"]*)"`, 'i');
  return tag.match(re)?.[1];
}

function parseRelsXml(xml: string | undefined): Record<string, string> {
  const map: Record<string, string> = {};
  if (!xml) return map;
  for (const m of xml.matchAll(/<Relationship\b([^>]*)\/?>/gi)) {
    const attrs = m[1] ?? '';
    const id = readAttr(attrs, 'Id');
    const target = readAttr(attrs, 'Target');
    if (id && target) map[id] = target;
  }
  return map;
}

function mimeForImagePath(p: string): string {
  const ext = path.extname(p).toLowerCase();
  if (ext === '.png') return 'image/png';
  if (ext === '.gif') return 'image/gif';
  if (ext === '.webp') return 'image/webp';
  return 'image/jpeg';
}

type BoxRect = { x: number; y: number; w: number; h: number };

/** Token PowerPoint itself keeps in layouts for the slide-number field; replaced by the slide's number when shown. */
export const SLIDE_NUMBER_TOKEN = '‹#›';

/** True when the shape's text is only slide-number field(s), with no plain-text runs. */
export function isSlideNumberFieldOnly(spXml: string): boolean {
  const body = spXml.match(/<p:txBody\b[^>]*>([\s\S]*?)<\/p:txBody>/i)?.[1] ?? '';
  if (!/<a:fld\b[^>]*\btype="slidenum"/i.test(body)) return false;
  const withoutFields = body.replace(/<a:fld\b[\s\S]*?<\/a:fld>/gi, '');
  for (const m of withoutFields.matchAll(/<a:r\b[^>]*>([\s\S]*?)<\/a:r>/gi)) {
    const text = [...m[1].matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/gi)].map((t) => t[1]).join('');
    if (text.trim()) return false;
  }
  return true;
}

/** Replaces the cached number inside slide-number fields with {@link SLIDE_NUMBER_TOKEN}. */
export function withSlideNumberToken(spXml: string): string {
  return spXml.replace(
    /(<a:fld\b[^>]*\btype="slidenum"[^>]*>[\s\S]*?<a:t[^>]*>)[\s\S]*?(<\/a:t>)/gi,
    `$1${SLIDE_NUMBER_TOKEN}$2`,
  );
}

function parseBodyValign(spXml: string): 'top' | 'middle' | 'bottom' | undefined {
  const bodyPrAttrs = spXml.match(/<a:bodyPr\b([^>]*)\/?>/i)?.[1] ?? '';
  const anchor = readAttr(bodyPrAttrs, 'anchor');
  if (anchor === 't') return 'top';
  if (anchor === 'ctr') return 'middle';
  if (anchor === 'b') return 'bottom';
  return undefined;
}

interface BodyProps {
  /** Atributul din primul <a:bodyPr> al lanțului care îl are. */
  attr: (name: string) => string | undefined;
  /** `normAutofit`: cât se micșorează textul (1 = deloc) și cu cât scade interlinia. */
  fontScale: number;
  lineReduction: number;
}

/** Câmpurile unei casete al cărei text nu se rupe pe rânduri. */
function noWrapFields(body: BodyProps): Pick<SlideTextBox, 'noWrap' | 'anchorCtr'> {
  if (body.attr('wrap') !== 'none') return {};
  const ctr = body.attr('anchorCtr');
  return { noWrap: true, ...(ctr === '1' || ctr === 'true' ? { anchorCtr: true } : {}) };
}

/** <a:bodyPr> de pe formă, apoi cel din aranjament și din model. */
function readBodyProps(chain: string[]): BodyProps {
  const bodies = chain.map((sp) => sp.match(/<a:bodyPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:bodyPr>)/i));
  // Primul nivel care spune ceva despre potrivire decide, și când spune „fără”.
  const fit = bodies.map((m) => m?.[2] ?? '').find((inner) => /<a:(?:normAutofit|spAutoFit|noAutofit)\b/.test(inner));
  const norm = fit?.match(/<a:normAutofit\b[^>]*>/)?.[0] ?? '';
  const pct = (name: string): number | undefined => {
    const raw = Number(readAttr(norm.replace(/\/?>$/, ''), name));
    return raw > 0 ? raw / 100000 : undefined;
  };
  return {
    attr: (name) => bodies.map((m) => readAttr(m?.[1] ?? '', name)).find((v) => v !== undefined),
    fontScale: pct('fontScale') ?? 1,
    lineReduction: pct('lnSpcReduction') ?? 0,
  };
}

/** PatruFoi scrie `margin: 0.08` pt (1016 EMU) casetelor fără margini proprii: nu e o alegere a fișierului. */
function isPatruFoiDefaultMargin(body: BodyProps): boolean {
  return ['lIns', 'tIns', 'rIns', 'bIns'].every((name) => body.attr(name) === '1016');
}

function parseBodyInsets(
  body: BodyProps,
  slideCx: number,
  slideCy: number,
  /**
   * Textul diagramelor stă în casete strânse: ca formă obișnuită, PowerPoint rupe cuvântul pe care în diagramă
   * îl ține întreg. De aceea marginile rămân neîntregite, iar cele din lateral cedează o jumătate de px.
   */
  diagram = false,
): [number, number, number, number] {
  const scale = Math.min(SLIDE_W_PX / slideCx, slideHeightPx(slideCx, slideCy) / slideCy);
  const emu = (name: string, fallback: number, give = 0): number => {
    const raw = body.attr(name);
    const num = raw !== undefined && Number.isFinite(Number(raw)) ? Number(raw) : fallback;
    return Math.max(0, diagram ? Math.round((num * scale - give) * 100) / 100 : Math.round(num * scale));
  };
  return [
    emu('tIns', 45720),
    emu('rIns', 91440, 0.5),
    emu('bIns', 45720),
    emu('lIns', 91440, 0.5),
  ];
}

function parseXfrmBox(
  xml: string,
  slideCx: number,
  slideCy: number,
  minW = 80,
  minH = 40,
  /** Elementele rotite sau din grupuri nu sunt trase înapoi pe slide. */
  free = false,
): BoxRect | null {
  // Read only inside <a:xfrm>/<p:xfrm>: PowerPoint puts <a:ext uri="…"> extensions (in <a:blip>, <p:cNvPr>)
  // before the transform, and those carry no cx/cy.
  const xfrm = xml.match(/<(?:a|p):xfrm\b[^>]*>([\s\S]*?)<\/(?:a|p):xfrm>/i)?.[1] ?? xml;
  const offMatch = xfrm.match(/<a:off\b([^>]*)\/?>/i);
  const extMatch = xfrm.match(/<a:ext\b(?=[^>]*\bc[xy]=)([^>]*)\/?>/i);
  if (!offMatch || !extMatch) return null;
  const xEmu = Number(readAttr(offMatch[1], 'x') ?? 0);
  const yEmu = Number(readAttr(offMatch[1], 'y') ?? 0);
  const cxEmu = Number(readAttr(extMatch[1], 'cx') ?? 0);
  const cyEmu = Number(readAttr(extMatch[1], 'cy') ?? 0);
  if (cxEmu <= 0 && cyEmu <= 0) return null;
  // Slide-ul are raportul fișierului; rămân cel mult fracțiuni de px din rotunjirea înălțimii.
  const { scale, offsetX, offsetY } = emuFrame(slideCx, slideCy);
  const inside = (v: number) => (free ? Math.round(v) : Math.max(0, Math.round(v)));
  return {
    x: inside(offsetX + xEmu * scale),
    y: inside(offsetY + yEmu * scale),
    w: Math.max(minW, Math.round(cxEmu * scale)),
    h: Math.max(minH, Math.round(cyEmu * scale)),
  };
}

function emuFrame(slideCx: number, slideCy: number): EmuFrame {
  const slideH = slideHeightPx(slideCx, slideCy);
  const scale = Math.min(SLIDE_W_PX / slideCx, slideH / slideCy);
  return { scale, offsetX: (SLIDE_W_PX - slideCx * scale) / 2, offsetY: (slideH - slideCy * scale) / 2 };
}

/** Caseta unui element din arbore; cele din grupuri pot fi oricât de mici. */
function elementRect(el: TreeElement, slideCx: number, slideCy: number, minW = 80, minH = 40): BoxRect | null {
  const free = el.grouped || Boolean(readXfrm(el.xml)?.rot);
  return parseXfrmBox(el.xml, slideCx, slideCy, el.grouped ? 2 : minW, el.grouped ? 2 : minH, free);
}

/** Rotirea textului unei forme: o formă răsturnată își întoarce textul cu 180°. */
function textTurn(xml: string): { rot?: number } {
  const f = readXfrm(xml);
  const rot = f ? normalizeDeg(f.rot + (f.flipV ? 180 : 0)) : 0;
  return rot ? { rot } : {};
}

function pictureTurn(xml: string): { rot?: number; flipH?: boolean; flipV?: boolean } {
  const f = readXfrm(xml);
  return {
    ...(f?.rot ? { rot: f.rot } : {}),
    ...(f?.flipH ? { flipH: true } : {}),
    ...(f?.flipV ? { flipV: true } : {}),
  };
}

/** Conector: linie sau săgeată cu culoarea, grosimea, capetele și direcția lui; null dacă nu se vede. */
function parseConnector(
  el: TreeElement,
  ctx: PptxStyleContext,
  slideCx: number,
  slideCy: number,
): Omit<SlideShapeBox, 'id'> | null {
  const coords = elementRect(el, slideCx, slideCy, 2, 2);
  const f = readXfrm(el.xml);
  if (!coords || !f) return null;
  const spPr = el.xml.match(/<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/i)?.[1] ?? '';
  const ln = spPr.match(/<a:ln\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:ln>)/i);
  const lnInner = ln?.[2] ?? '';
  if (/<a:noFill\b/.test(lnInner)) return null;
  const own = lnInner.match(/<a:solidFill\b[^>]*>([\s\S]*?)<\/a:solidFill>/i)?.[1];
  let strokeHex = own ? resolveColor(own, ctx) : undefined;
  if (!strokeHex) {
    const lnRef = el.xml.match(/<a:lnRef\b([^>]*)>([\s\S]*?)<\/a:lnRef>/i);
    if (lnRef && readAttr(lnRef[1], 'idx') === '0') return null;
    if (lnRef) strokeHex = resolveColor(lnRef[2], ctx);
  }
  const width = Number(readAttr(ln?.[1] ?? '', 'w'));
  return {
    kind: 'shape',
    shape: hasLineEnd(lnInner, 'tailEnd') ? 'arrow' : 'line',
    ...(lineGeometry(f, emuFrame(slideCx, slideCy)) ?? {
      x: coords.x,
      y: Math.max(0, coords.y - 20),
      w: coords.w,
      h: Math.max(40, coords.h),
    }),
    fillColor: 'none',
    strokeColor: strokeHex ? `#${strokeHex}` : '#1e293b',
    strokeWidth: width > 0 ? Math.max(1, Math.min(8, Math.round(width / 12700))) : 2,
    ...(hasLineEnd(lnInner, 'headEnd') ? { headArrow: true } : {}),
  };
}

/** Formele unei diagrame SmartArt, din desenul pe care PowerPoint îl salvează lângă ea. */
async function smartArtShapes(
  frame: TreeElement,
  rels: Record<string, string>,
  slideDir: string,
  zip: JSZip,
): Promise<TreeElement[]> {
  const dataId = frame.xml.match(/<dgm:relIds\b[^>]*\br:dm="([^"]*)"/)?.[1];
  const xfrm = readXfrm(frame.xml);
  if (!dataId || !rels[dataId] || !xfrm) return [];
  const data = await zip.file(resolveRelTarget(slideDir, rels[dataId]))?.async('string');
  const drawingId = data?.match(/<dsp:dataModelExt\b[^>]*\brelId="([^"]*)"/)?.[1];
  const target = drawingId ? rels[drawingId] : undefined;
  const drawing = target ? await zip.file(resolveRelTarget(slideDir, target))?.async('string') : undefined;
  return drawing ? smartArtElements(drawing, xfrm) : [];
}

/** Tabelul dintr-un `graphicFrame`; null dacă în cadru e altceva. */
function parseTableFrame(
  el: TreeElement,
  opts: {
    ctx: PptxStyleContext;
    tableStyles: string | undefined;
    presDefault: PptxLevelStyles;
    slideCx: number;
    slideCy: number;
    pxPerPt: number;
    themeDefaults?: { colors: Set<string>; font: string };
  },
): Omit<SlideTableBox, 'id'> | null {
  const tbl = el.xml.match(/<a:tbl\b[^>]*>[\s\S]*<\/a:tbl>/)?.[0];
  const coords = elementRect(el, opts.slideCx, opts.slideCy, 2, 2);
  if (!tbl || !coords) return null;
  const table = readTable(tbl, {
    ctx: opts.ctx,
    tableStyles: opts.tableStyles,
    pxPerEmu: emuFrame(opts.slideCx, opts.slideCy).scale,
    text: (cellSp, style) =>
      parseShapeBodyHtml(cellSp, false, {
        ctx: opts.ctx,
        inherited: (level) => [style, opts.presDefault.get(level)],
        pxPerPt: opts.pxPerPt,
        ...(opts.themeDefaults ? { themeDefaults: opts.themeDefaults } : {}),
      }),
  });
  if (!table) return null;
  // Grila dă mărimea desenată; cadrul din fișier o poate spune cu aproximație.
  return {
    kind: 'table',
    x: coords.x,
    y: coords.y,
    w: Math.round(table.cols.reduce((s, c) => s + c, 0)),
    h: Math.round(table.rows.reduce((s, r) => s + r.h, 0)),
    ...table,
  };
}

function resolveRelTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  return path.posix.normalize(path.posix.join(baseDir, target));
}

function extractPlaceholderRects(
  xml: string | undefined,
  slideCx: number,
  slideCy: number,
): Map<string, BoxRect> {
  const map = new Map<string, BoxRect>();
  if (!xml) return map;
  for (const spMatch of xml.matchAll(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/gi)) {
    const spXml = spMatch[0];
    const phAttrs = spXml.match(/<p:ph\b([^>]*)\/?>/i)?.[1];
    if (!phAttrs) continue;
    const rect = parseXfrmBox(spXml, slideCx, slideCy);
    if (!rect) continue;
    const phType = readAttr(phAttrs, 'type');
    const phIdx = readAttr(phAttrs, 'idx');
    if (phType && !map.has(`type:${phType}`)) map.set(`type:${phType}`, rect);
    if (phIdx && !map.has(`idx:${phIdx}`)) map.set(`idx:${phIdx}`, rect);
  }
  return map;
}

/** Tipul de casetă după care se potrivește stilul modelului (titlu / corp / dată / subsol / număr). */
function masterPlaceholderType(phType: string): string {
  if (phType === 'title' || phType === 'ctrTitle') return 'title';
  if (phType === 'dt' || phType === 'ftr' || phType === 'sldNum') return phType;
  return 'body';
}

/** lstStyle-ul fiecărei casete (placeholder) dintr-un aranjament sau model, după `type:` și `idx:`. */
function extractPlaceholderLevelStyles(
  xml: string | undefined,
  ctx: PptxStyleContext,
): Map<string, PptxLevelStyles> {
  const map = new Map<string, PptxLevelStyles>();
  if (!xml) return map;
  for (const spMatch of xml.matchAll(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/gi)) {
    const spXml = spMatch[0];
    const phAttrs = spXml.match(/<p:ph\b([^>]*)\/?>/i)?.[1];
    if (phAttrs === undefined) continue;
    const lst = spXml.match(/<a:lstStyle\b[^>]*>([\s\S]*?)<\/a:lstStyle>/i)?.[1];
    const levels = parseLevelStyles(lst, ctx);
    const phType = readAttr(phAttrs, 'type') ?? 'body';
    const phIdx = readAttr(phAttrs, 'idx');
    if (!map.has(`type:${phType}`)) map.set(`type:${phType}`, levels);
    if (phIdx && !map.has(`idx:${phIdx}`)) map.set(`idx:${phIdx}`, levels);
    const masterKey = `master:${masterPlaceholderType(phType)}`;
    if (!map.has(masterKey)) map.set(masterKey, levels);
  }
  return map;
}

function extractPlaceholderValigns(
  xml: string | undefined,
): Map<string, 'top' | 'middle' | 'bottom'> {
  const map = new Map<string, 'top' | 'middle' | 'bottom'>();
  if (!xml) return map;
  for (const spMatch of xml.matchAll(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/gi)) {
    const spXml = spMatch[0];
    const phAttrs = spXml.match(/<p:ph\b([^>]*)\/?>/i)?.[1];
    if (phAttrs === undefined) continue;
    const valign = parseBodyValign(spXml);
    if (!valign) continue;
    const phType = readAttr(phAttrs, 'type') ?? 'body';
    const phIdx = readAttr(phAttrs, 'idx');
    if (!map.has(`type:${phType}`)) map.set(`type:${phType}`, valign);
    if (phIdx && !map.has(`idx:${phIdx}`)) map.set(`idx:${phIdx}`, valign);
    const masterKey = `master:${masterPlaceholderType(phType)}`;
    if (!map.has(masterKey)) map.set(masterKey, valign);
  }
  return map;
}

interface LayoutStyling {
  ctx: PptxStyleContext;
  layoutPh: Map<string, PptxLevelStyles>;
  masterPh: Map<string, PptxLevelStyles>;
  layoutPhValign: Map<string, 'top' | 'middle' | 'bottom'>;
  masterPhValign: Map<string, 'top' | 'middle' | 'bottom'>;
  layoutSp: Map<string, string>;
  masterSp: Map<string, string>;
  titleStyle: PptxLevelStyles;
  bodyStyle: PptxLevelStyles;
  presDefault: PptxLevelStyles;
}

function inheritedValignFor(
  styling: LayoutStyling,
  phType: string,
  phIdx: string,
  isPlaceholder: boolean,
): 'top' | 'middle' | 'bottom' | undefined {
  if (!isPlaceholder) return undefined;
  const fromLayout =
    (phIdx ? styling.layoutPhValign.get(`idx:${phIdx}`) : undefined) ??
    (phType ? styling.layoutPhValign.get(`type:${phType}`) : undefined) ??
    (phType === 'ctrTitle' ? styling.layoutPhValign.get('type:title') : undefined);
  if (fromLayout) return fromLayout;
  const masterType = masterPlaceholderType(phType);
  return styling.masterPhValign.get(`master:${masterType}`);
}

/** Lanțul moștenit pentru o casetă de pe slide: aranjament → model → stilul modelului → stilul prezentării. */
function inheritedChainFor(styling: LayoutStyling, phType: string, phIdx: string, isPlaceholder: boolean): InheritedChain {
  if (!isPlaceholder) {
    return (level) => [styling.presDefault.get(level)];
  }
  const layoutLevels =
    (phIdx ? styling.layoutPh.get(`idx:${phIdx}`) : undefined) ??
    (phType ? styling.layoutPh.get(`type:${phType}`) : undefined) ??
    (phType === 'ctrTitle' ? styling.layoutPh.get('type:title') : undefined);
  const masterType = masterPlaceholderType(phType);
  const masterLevels = styling.masterPh.get(`master:${masterType}`);
  const txStyle = masterType === 'title' ? styling.titleStyle : styling.bodyStyle;
  // Data, subsolul și numărul slide-ului nu iau bulinele din stilul corpului.
  const fromTxStyle = (level: number): PptxParaStyle | undefined => {
    const style = txStyle.get(level);
    if (!style || (masterType !== 'dt' && masterType !== 'ftr' && masterType !== 'sldNum')) return style;
    const { bullet: _bullet, startAt: _startAt, ...rest } = style;
    return rest;
  };
  return (level) => [
    layoutLevels?.get(level),
    masterLevels?.get(level),
    fromTxStyle(level),
    styling.presDefault.get(level),
  ];
}

/** Casetele (placeholder) dintr-un aranjament sau model, XML întreg, după aceleași chei ca stilurile. */
function extractPlaceholderShapes(xml: string | undefined): Map<string, string> {
  const map = new Map<string, string>();
  for (const spMatch of (xml ?? '').matchAll(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/gi)) {
    const phAttrs = spMatch[0].match(/<p:ph\b([^>]*)\/?>/i)?.[1];
    if (phAttrs === undefined) continue;
    const phType = readAttr(phAttrs, 'type') ?? 'body';
    const phIdx = readAttr(phAttrs, 'idx');
    for (const key of [`type:${phType}`, ...(phIdx ? [`idx:${phIdx}`] : []), `master:${masterPlaceholderType(phType)}`]) {
      if (!map.has(key)) map.set(key, spMatch[0]);
    }
  }
  return map;
}

/** XML-ul casetei din aranjament și apoi din model de la care moștenește un placeholder. */
function placeholderShapeChain(styling: LayoutStyling, phType: string, phIdx: string): string[] {
  const fromLayout =
    (phIdx ? styling.layoutSp.get(`idx:${phIdx}`) : undefined) ??
    (phType ? styling.layoutSp.get(`type:${phType}`) : undefined) ??
    (phType === 'ctrTitle' ? styling.layoutSp.get('type:title') : undefined);
  const fromMaster = styling.masterSp.get(`master:${masterPlaceholderType(phType)}`);
  return [fromLayout, fromMaster].filter((x): x is string => Boolean(x));
}

interface ShapeLook {
  /** `#rrggbb` (+ alfa) sau 'none'. */
  fill?: string;
  stroke?: string;
  strokeWidth?: number;
  /** Fontul temei cerut de `fontRef`. */
  font?: string;
  /** Culoarea textului din `fontRef`, hex fără „#”. */
  fontColor?: string;
  prst?: string;
}

/** Culoarea unui element de umplere, cu alfa ca sufix hex. */
function fillColorOf(fragment: string, ctx: PptxStyleContext): string | undefined {
  const hex = resolveColor(fragment, ctx);
  if (!hex) return undefined;
  const raw = readAttr(fragment.match(/<a:alpha\b([^>]*)\/?>/i)?.[1] ?? '', 'val');
  const alpha = raw !== undefined && Number(raw) < 100000 ? Math.max(0, Math.round((Number(raw) / 100000) * 255)) : 255;
  return `#${hex}${alpha < 255 ? alpha.toString(16).padStart(2, '0') : ''}`;
}

/** solidFill → culoarea; gradFill → media opririlor (nu desenăm degradeuri); noFill → 'none'. */
function readFill(xml: string, ctx: PptxStyleContext): string | undefined {
  if (/<a:noFill\b/.test(xml)) return 'none';
  const solid = xml.match(/<a:solidFill\b[^>]*>([\s\S]*?)<\/a:solidFill>/)?.[1];
  if (solid) return fillColorOf(solid, ctx);
  const grad = xml.match(/<a:gradFill\b[^>]*>([\s\S]*?)<\/a:gradFill>/)?.[1];
  if (grad) {
    const stops = [...grad.matchAll(/<a:gs\b[^>]*>([\s\S]*?)<\/a:gs>/g)]
      .map((m) => fillColorOf(m[1], ctx))
      .filter((c): c is string => Boolean(c))
      .map((c) => [1, 3, 5, 7].map((i) => (c.length > i ? parseInt(c.slice(i, i + 2), 16) : 255)));
    if (stops.length === 0) return undefined;
    const avg = [0, 1, 2, 3].map((k) => Math.round(stops.reduce((sum, st) => sum + st[k], 0) / stops.length));
    const hex = avg.map((v) => v.toString(16).padStart(2, '0')).join('');
    return `#${avg[3] < 255 ? hex : hex.slice(0, 6)}`;
  }
  // Imagine sau model: nu le desenăm, dar opresc moștenirea.
  return /<a:(?:blipFill|pattFill|grpFill)\b/.test(xml) ? 'none' : undefined;
}

/** Ce dă `fontRef`-ul formei textului ei. */
function fontRefStyle(look: { fontColor?: string; font?: string }): PptxParaStyle {
  return { ...(look.fontColor ? { color: look.fontColor } : {}), ...(look.font ? { font: look.font } : {}) };
}

/** Umplere, contur și geometrie: forma însăși, apoi cele de la care moștenește. */
function readShapeLook(chain: string[], ctx: PptxStyleContext): ShapeLook {
  const look: ShapeLook = {};
  for (const sp of chain) {
    const spPr = sp.match(/<p:spPr\b[^>]*?(?:\/>|>([\s\S]*?)<\/p:spPr>)/i)?.[1] ?? '';
    const ln = spPr.match(/<a:ln\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:ln>)/i);
    const body = spPr.replace(/<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)|<a:(effectLst|scene3d|sp3d)\b[\s\S]*?<\/a:\1>/gi, '');
    look.prst ??=
      readAttr(body.match(/<a:prstGeom\b([^>]*)\/?>/i)?.[1] ?? '', 'prst') ?? (/<a:custGeom\b/.test(body) ? 'custom' : undefined);
    look.fill ??= readFill(body, ctx);
    look.stroke ??= ln?.[2] ? readFill(ln[2], ctx)?.slice(0, 7) : undefined;
    const width = Number(readAttr(ln?.[1] ?? '', 'w'));
    if (look.strokeWidth === undefined && width > 0) look.strokeWidth = Math.max(1, Math.min(8, Math.round(width / 12700)));

    // <p:style>: referințe în temă; idx 0 înseamnă „fără”.
    const style = sp.match(/<p:style\b[^>]*>([\s\S]*?)<\/p:style>/i)?.[1];
    if (!style) continue;
    const ref = (name: string) => {
      const m = style.match(new RegExp(`<a:${name}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</a:${name}>)`));
      return m ? { idx: readAttr(m[1], 'idx') ?? '', inner: m[2] ?? '' } : undefined;
    };
    const fillRef = ref('fillRef');
    if (fillRef) look.fill ??= fillRef.idx === '0' ? 'none' : fillColorOf(fillRef.inner, ctx);
    const lnRef = ref('lnRef');
    if (lnRef) {
      look.stroke ??= lnRef.idx === '0' ? 'none' : fillColorOf(lnRef.inner, ctx)?.slice(0, 7);
      // Grosimile din tema Office: 0,75 / 2 / 3 pt.
      if (lnRef.idx !== '0') look.strokeWidth ??= Math.max(1, Math.min(3, Number(lnRef.idx) || 1));
    }
    const fontRef = ref('fontRef');
    if (fontRef) {
      look.fontColor ??= resolveColor(fontRef.inner, ctx);
      look.font ??= fontRef.idx === 'major' ? ctx.theme.majorFont : fontRef.idx === 'minor' ? ctx.theme.minorFont : undefined;
    }
  }
  return look;
}

const visibleColor = (c: string | undefined): c is string => Boolean(c) && c !== 'none';

/** Textul simplu al unei forme: paragrafele și <a:br> devin rânduri. */
function shapePlainText(spXml: string): string {
  return [...spXml.matchAll(/<a:p\b[^>]*>([\s\S]*?)<\/a:p>/gi)]
    .map((p) =>
      [...p[1].matchAll(/<a:br\b|<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/gi)]
        .map((m) => (m[1] === undefined ? '\n' : decodeEntities(m[1])))
        .join(''),
    )
    .join('\n')
    .trim();
}

/** Textul unei forme scris de PatruFoi: fără font, 16 pt, centrat. Rămâne formă cu text simplu la redeschidere. */
function isPatruFoiShapeText(spXml: string): boolean {
  if (/<a:latin\b|<p:style\b|<p:ph\b/.test(spXml)) return false;
  const runs = spXml.match(/<a:rPr\b[^>]*>/g) ?? [];
  const paras = spXml.match(/<a:pPr\b[^>]*>/g) ?? [];
  return runs.length > 0 && runs.every((r) => /\bsz="1600"/.test(r)) && paras.every((p) => /\balgn="ctr"/.test(p));
}

/** Linie, săgeată, dreptunghi sau elipsă fără text formatat; null dacă forma nu se desenează așa. */
function parseGeomShape(
  spXml: string,
  look: ShapeLook,
  savedByPatruFoi: boolean,
  coords: BoxRect | null,
  defaultStrokeWidth: number,
  frame: EmuFrame,
): Omit<SlideShapeBox, 'id'> | null {
  const isLine = look.prst === 'line';
  const geometry = drawableGeometry(look.prst);
  if (!coords || (!isLine && !geometry)) return null;
  const text = shapePlainText(spXml);
  if (text && !isLine && !(savedByPatruFoi && isPatruFoiShapeText(spXml))) return null;
  const painted = visibleColor(look.fill) || visibleColor(look.stroke);
  if (!isLine && geometry !== 'ellipse' && !painted) return null;
  const isArrow = isLine && hasLineEnd(spXml, 'tailEnd');
  const f = readXfrm(spXml);
  const shape: SlideShapeBox['shape'] = isLine ? (isArrow ? 'arrow' : 'line') : geometry === 'ellipse' ? 'circle' : 'rect';
  return {
    kind: 'shape',
    shape,
    x: coords.x,
    y: isLine ? Math.max(0, coords.y - 20) : coords.y,
    w: coords.w,
    h: isLine ? Math.max(40, coords.h) : coords.h,
    fillColor: !isLine && visibleColor(look.fill) ? look.fill : 'none',
    strokeColor: visibleColor(look.stroke) ? look.stroke : 'none',
    // Fără contur vizibil grosimea nu înseamnă nimic (și nu s-ar păstra la salvare).
    strokeWidth: (visibleColor(look.stroke) ? look.strokeWidth : undefined) ?? defaultStrokeWidth,
    ...(geometry === 'rect' ? { cornerRadius: 0 } : {}),
    // 8 px e raza implicită a formelor din PatruFoi: lipsa câmpului înseamnă același lucru.
    ...(geometry === 'roundRect' && Math.round(cornerRadiusOf(spXml, coords) ?? 8) !== 8
      ? { cornerRadius: cornerRadiusOf(spXml, coords) }
      : {}),
    ...(text ? { text } : {}),
    ...(isLine && f ? lineGeometry(f, frame) : {}),
    ...(isLine && hasLineEnd(spXml, 'headEnd') ? { headArrow: true } : {}),
    ...(isLine ? {} : textTurn(spXml)),
  };
}

/** Raza colțurilor unui `roundRect` care și-o spune (`adj`, din latura scurtă), în px. Fără `adj` rămâne cea implicită. */
function cornerRadiusOf(spXml: string, coords: BoxRect | null): number | undefined {
  if (!coords || !/<a:prstGeom\b[^>]*\bprst="roundRect"/.test(spXml)) return undefined;
  const adj = spXml.match(/<a:gd\b[^>]*\bname="adj"[^>]*\bfmla="val (\d+)"/)?.[1];
  if (adj === undefined) return undefined;
  return Math.round((Math.min(50000, Number(adj)) / 100000) * Math.min(coords.w, coords.h) * 10) / 10;
}

function textBoxCorner(spXml: string, coords: BoxRect): { cornerRadius?: number } {
  const cornerRadius = cornerRadiusOf(spXml, coords);
  return cornerRadius === undefined ? {} : { cornerRadius };
}

/** Retragerea bulinelor, când toate cele din casetă au aceeași, agățată, alta decât cea implicită (0,375"). */
function bulletIndentOf(spXml: string, pxPerEmu: number): { bulletIndent?: number } {
  const bullets = (spXml.match(/<a:pPr\b[^>]*>/g) ?? []).filter((p) => /\bindent="-\d+"/.test(p));
  const marls = new Set(
    bullets.map((p) => {
      const marL = Number(p.match(/\bmarL="(\d+)"/)?.[1] ?? NaN);
      return marL === Math.abs(Number(p.match(/\bindent="(-\d+)"/)![1])) ? marL : NaN;
    }),
  );
  const [marL] = marls;
  if (marls.size !== 1 || !marL || Math.abs(marL - 342900) < 1000) return {};
  return { bulletIndent: Math.round(marL * pxPerEmu * 100) / 100 };
}

/** Câmpurile de umplere și contur ale unei casete cu text. */
function textBoxLook(look: ShapeLook): Pick<SlideTextBox, 'fillColor' | 'strokeColor' | 'strokeWidth' | 'geometry'> {
  const geometry = drawableGeometry(look.prst);
  const fill = visibleColor(look.fill) ? look.fill : undefined;
  const stroke = visibleColor(look.stroke) ? look.stroke : undefined;
  if (!geometry || (!fill && !stroke)) return {};
  return {
    ...(fill ? { fillColor: fill } : {}),
    ...(stroke ? { strokeColor: stroke, strokeWidth: look.strokeWidth ?? 1 } : {}),
    ...(geometry === 'rect' ? {} : { geometry }),
  };
}

function defaultRectForRole(role: 'title' | 'subtitle' | 'body', slideH: number): BoxRect {
  const rect = (y: number, h: number): BoxRect => ({
    x: 72,
    y: Math.round((y * slideH) / 720),
    w: 1136,
    h: Math.round((h * slideH) / 720),
  });
  if (role === 'title') return rect(40, 110);
  if (role === 'subtitle') return rect(165, 80);
  return rect(180, 460);
}

/** Lanțul de stiluri moștenite pentru un nivel de paragraf (1–9), de la cel mai specific la cel mai general. */
type InheritedChain = (level: number) => (PptxParaStyle | undefined)[];

interface ShapeTextStyling {
  ctx: PptxStyleContext;
  inherited: InheritedChain;
  /** Câți pixeli PatruFoi are un punct tipografic al prezentării (depinde de mărimea slide-ului). */
  pxPerPt: number;
  /**
   * Doar pentru fișierele salvate de PatruFoi: culorile și fontul temei, scrise pe fiecare bucată de text la export.
   * Nu le păstrăm ca alegeri explicite, ca schimbarea temei să recoloreze textul și după redeschidere.
   */
  themeDefaults?: { colors: Set<string>; font: string };
  /** `fontScale` din `normAutofit`. */
  fontScale?: number;
  /** Interlinia primului paragraf cu text (1 = un rând). */
  onLineSpacing?: (value: number) => void;
  /** Stilul dat de `fontRef`-ul formei; trece înaintea celui moștenit. */
  shapeStyle?: PptxParaStyle;
  /** Anunță un titlu cu text care nu e îngroșat. */
  onPlainTitle?: () => void;
}

function cssFontFamily(font: string): string {
  const clean = font.replace(/["'<>;\\]/g, '').trim();
  return `'${clean}', 'Segoe UI', Arial, sans-serif`;
}

function parseShapeBodyHtml(spXml: string, isTitle: boolean, styling?: ShapeTextStyling): string {
  const bodyMatch = spXml.match(/<p:txBody\b[^>]*>([\s\S]*?)<\/p:txBody>/i);
  if (!bodyMatch) return '';
  const bodyXml = bodyMatch[1];
  const ownLevels: PptxLevelStyles = styling
    ? parseLevelStyles(bodyXml.match(/<a:lstStyle\b[^>]*>([\s\S]*?)<\/a:lstStyle>/i)?.[1], styling.ctx)
    : new Map();
  const paraMatches = [...bodyXml.matchAll(/<a:p\b[^>]*>([\s\S]*?)<\/a:p>/gi)];
  const items: ParsedItem[] = [];
  let spacingSeen = false;
  const pxPerEmu = (styling?.pxPerPt ?? PX_PER_INCH / 72) / 12700;

  for (const pm of paraMatches) {
    const pXml = pm[1];
    // Primul <a:pPr> e cel al paragrafului (versiunile vechi de PatruFoi scriau câte unul la fiecare bucată).
    const pPrMatch = pXml.match(/<a:pPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:pPr>)/i);
    const pPrAttrs = pPrMatch?.[1] ?? '';
    const lvlRaw = Number(readAttr(pPrAttrs, 'lvl') ?? 0);
    const level = Number.isFinite(lvlRaw) ? Math.max(1, Math.min(9, lvlRaw + 1)) : 1;
    const paraChain: (PptxParaStyle | undefined)[] = styling
      ? [ownLevels.get(level), ...(styling.shapeStyle ? [styling.shapeStyle] : []), ...styling.inherited(level)]
      : [];
    const paraStyle = mergeStyles([
      ...(styling ? [readParaLayout(pPrAttrs, pPrMatch?.[2] ?? '', styling.ctx)] : []),
      ...paraChain,
    ]);
    const algn = readAttr(pPrAttrs, 'algn') ?? paraStyle.algn;
    const ownBullet = readBullet(pPrMatch?.[2] ?? '');
    const bullet = ownBullet.bullet ?? paraStyle.bullet ?? 'none';
    // `marL` scris pe un paragraf fără bulină. La un placeholder, indentarea moștenită îl poate anula,
    // așa că acolo îl luăm doar când paragraful spune `indent="0"`.
    const indent = readAttr(pPrAttrs, 'indent');
    const marL = Number(readAttr(pPrAttrs, 'marL') ?? 0);
    const emuPx = (v: number): number => Math.round((v / 12700) * (styling?.pxPerPt ?? PX_PER_INCH / 72));
    // Într-un fișier străin, paragraful fără bulină are marginea și retragerea moștenite, ca în PowerPoint.
    const inherited = bullet === 'none' && Boolean(styling) && !styling!.themeDefaults && (paraStyle.marL ?? 0) > 0;
    const marPx = inherited
      ? emuPx(paraStyle.marL!)
      : bullet === 'none' && marL > 0 && (indent === '0' || (indent === undefined && !/<p:ph\b/.test(spXml)))
        ? emuPx(marL)
        : 0;
    const indentPxOwn = inherited ? Math.max(-marPx, emuPx(paraStyle.indent ?? 0)) : 0;
    const textAlign =
      algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'just' || algn === 'dist' ? 'justify' : '';
    const css = [
      ...(textAlign ? [`text-align: ${textAlign}`] : []),
      ...(marPx > 0 ? [`margin-left: ${marPx}px`] : []),
      // Retragerea agățată: un Tab de pe primul rând ajunge până la margine.
      ...(indentPxOwn ? [`text-indent: ${indentPxOwn}px`, 'white-space: pre-wrap', `tab-size: ${Math.abs(indentPxOwn)}px`] : []),
    ];

    const runParts: string[] = [];
    let hasText = false;
    let first: { px: number; color?: string; font?: string } | undefined;
    // Runs, fields (a:fld, e.g. the slide number) and line breaks in document order; a field carries its cached text.
    for (const rm of pXml.matchAll(/<a:(r|fld|br)\b[^>]*?(?:\/>|>([\s\S]*?)<\/a:\1>)/gi)) {
      if (rm[1].toLowerCase() === 'br') {
        runParts.push('<br>');
        continue;
      }
      const rXml = rm[2] ?? '';
      const rPrAttrs = rXml.match(/<a:rPr\b([^>]*)>/i)?.[1] ?? '';
      const tMatches = [...rXml.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/gi)].map((m) =>
        decodeEntities(m[1]),
      );
      const rawText = fixCedillaDiacritics(tMatches.join(''));
      if (!rawText) continue;
      if (rawText.trim()) hasText = true;
      let frag = escapeHtml(rawText);
      const own = styling
        ? readRunProps(rXml.match(/<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>)/i)?.[0], styling.ctx)
        : {
            ...(readAttr(rPrAttrs, 'sz') ? { sz: Number(readAttr(rPrAttrs, 'sz')) } : {}),
            ...(readAttr(rPrAttrs, 'b') !== undefined ? { bold: readAttr(rPrAttrs, 'b') === '1' } : {}),
            ...(readAttr(rPrAttrs, 'i') !== undefined ? { italic: readAttr(rPrAttrs, 'i') === '1' } : {}),
          };
      const run = mergeStyles([own, ...paraChain]);
      if (run.bold) frag = `<strong>${frag}</strong>`;
      else if (isTitle && styling) styling.onPlainTitle?.();
      if (run.italic) frag = `<em>${frag}</em>`;
      const u = readAttr(rPrAttrs, 'u');
      if (u && u !== 'none') frag = `<u>${frag}</u>`;
      const pxPerPt = styling?.pxPerPt ?? PX_PER_INCH / 72;
      const fontScale = styling?.fontScale ?? 1;
      const defaultPx = isTitle ? [42] : [24, 26];
      const hasSize = Boolean(run.sz && Number.isFinite(run.sz));
      // Textul fără mărime proprie se micșorează și el, de la mărimea implicită a casetei.
      const basePx = hasSize ? (run.sz! / 100) * pxPerPt : fontScale < 1 ? defaultPx[0] : 0;
      const runPx = Math.round(basePx * fontScale);
      const css: string[] = [];
      // La fel și după micșorare: altfel redeschiderea ar da altă mărime decât prima deschidere.
      if (runPx > 0 && !defaultPx.some((d) => Math.abs(d - runPx) <= 1)) {
        css.push(`font-size: ${runPx}px`);
      }
      const td = styling?.themeDefaults;
      if (run.color && !td?.colors.has(run.color)) css.push(`color: #${run.color}`);
      if (run.outline) css.push(`-webkit-text-stroke: ${Math.round(run.outline.pt * pxPerPt * 100) / 100}px ${run.outline.color}`);
      if (run.spc) css.push(`letter-spacing: ${Math.round(run.spc * pxPerPt * 100) / 100}px`);
      if (run.font && run.font.toLowerCase() !== td?.font.toLowerCase()) {
        css.push(`font-family: ${cssFontFamily(run.font)}`);
      }
      // Majusculele din stil se afișează, fără să schimbe textul.
      if (!first && rawText.trim()) {
        first = {
          px: hasSize || basePx ? Math.round(basePx * fontScale) : Math.round(defaultPx[0] * fontScale),
          // Ca la text: culoarea și fontul temei aplicației nu sunt alegeri ale fișierului.
          ...(run.color && !styling?.themeDefaults?.colors.has(run.color) ? { color: `#${run.color}` } : {}),
          ...(run.font && run.font.toLowerCase() !== styling?.themeDefaults?.font.toLowerCase() ? { font: run.font } : {}),
        };
      }
      const cap = run.cap === 'all' || run.cap === 'small' ? run.cap : undefined;
      if (cap) css.push('text-transform: uppercase');
      if (css.length > 0) {
        frag = `<span style="${css.join('; ')}"${cap ? ` data-cap="${cap}"` : ''}>${frag}</span>`;
      }
      runParts.push(frag);
    }

    const joined = runParts.join('');
    const linePx = first?.px ?? 0;
    if (hasText && !spacingSeen) {
      spacingSeen = true;
      // Interlinia fixă în puncte devine multiplu al rândului de 1,2 × mărime.
      const own = readLineSpacing(pPrMatch?.[2] ?? '').lnSpc;
      const exact = paraStyle.lnPts && linePx ? (paraStyle.lnPts * (styling?.pxPerPt ?? PX_PER_INCH / 72)) / (1.2 * linePx) : undefined;
      styling?.onLineSpacing?.(own ?? exact ?? paraStyle.lnSpc ?? 1);
    }
    const spacingPx = (s: PptxSpacing | undefined): number =>
      Math.round(10 * (s?.pts !== undefined ? s.pts * (styling?.pxPerPt ?? PX_PER_INCH / 72) : (s?.pct ?? 0) * 1.2 * linePx)) / 10;
    // PowerPoint nu lasă spațiu înaintea primului paragraf din casetă.
    const before = hasText && items.some((i) => i.hasText) ? spacingPx(paraStyle.spcBef) : 0;
    const after = hasText ? spacingPx(paraStyle.spcAft) : 0;
    const spacing = [...(before > 0 ? [`margin-top: ${before}px`] : []), ...(after > 0 ? [`margin-bottom: ${after}px`] : [])];
    const boxStyle = [...css, ...spacing];
    const listed = hasText && bullet !== 'none';
    items.push({
      html: hasText || joined.includes('<br>') ? joined : '',
      align: boxStyle.length > 0 ? ` style="${boxStyle.join('; ')}"` : '',
      ...(listed && styling ? { bu: bulletAttributes(paraStyle, bullet, first, pxPerEmu, Boolean(styling.themeDefaults)) } : {}),
      level: level - 1,
      list: listed ? (bullet === 'number' ? 'ol' : 'ul') : undefined,
      startAt: ownBullet.startAt ?? paraStyle.startAt ?? 1,
      hasText,
    });
  }

  return buildBodyHtml(items, isTitle);
}

/** `data-bu` și stilul lui pentru un element de listă; nimic când fișierul nu spune decât „punct”. */
function bulletAttributes(
  style: PptxParaStyle,
  bullet: 'char' | 'number' | 'none',
  first: { px: number; color?: string; font?: string } | undefined,
  pxPerEmu: number,
  savedByPatruFoi: boolean,
): string {
  const kind = bullet === 'number' ? 'n' : style.buKind === 'i' && style.buValue?.startsWith('data:') ? 'i' : 'c';
  const value = style.buKind === kind ? style.buValue! : kind === 'n' ? 'arabicPeriod' : '•';
  const plain =
    !style.buColor &&
    (!style.buFont || (savedByPatruFoi && kind === 'n')) &&
    (style.buSize?.pct ?? 1) === 1 &&
    !style.buSize?.pts &&
    (value === '•' || value === 'arabicPeriod');
  // Listele scrise de PatruFoi (retragere agățată, egală cu marginea) rămân ale aplicației.
  const hanging = style.marL === undefined && style.indent === undefined;
  if (plain && (hanging || (savedByPatruFoi && style.marL === -(style.indent ?? 0)))) return '';
  const px = (emu: number | undefined) => (emu === undefined ? undefined : Math.round(emu * pxPerEmu * 10) / 10);
  const data: SlideBullet = {
    k: kind,
    v: value,
    ...(style.buFont ? { f: style.buFont } : {}),
    ...(style.buColor ? { col: style.buColor } : {}),
    ...(style.buSize?.pct !== undefined ? { pct: style.buSize.pct } : {}),
    ...(style.buSize?.pts !== undefined ? { pts: style.buSize.pts } : {}),
    // Mereu scrise: fără ele, PowerPoint ar lua la redeschidere retragerea implicită a prezentării.
    ml: px(style.marL) ?? 0,
    ind: px(style.indent) ?? 0,
    ...(first ? { px: style.buSize?.pts ? Math.round(style.buSize.pts * pxPerEmu * 12700 * 10) / 10 : first.px } : {}),
    ...(first?.font ? { tf: first.font } : {}),
    ...(first?.color ? { tc: first.color } : {}),
  };
  return ` data-bu="${escapeHtml(JSON.stringify(data))}" style="${escapeHtml(bulletCss(data))}"`;
}

interface ParsedItem {
  html: string;
  align: string;
  level: number;
  list?: 'ul' | 'ol';
  /** Atributele de pe `<li>` cu bulina din fișier. */
  bu?: string;
  startAt: number;
  hasText: boolean;
}

/** Paragrafe → HTML: liste imbricate, numerotare continuată, paragrafe goale păstrate doar între texte. */
function buildBodyHtml(items: ParsedItem[], isTitle: boolean): string {
  const first = items.findIndex((i) => i.hasText);
  if (first < 0) return '';
  let last = items.length - 1;
  while (!items[last].hasText) last--;

  let out = '';
  const open: ('ul' | 'ol')[] = [];
  let numbers: number[] = [];
  const closeTo = (depth: number) => {
    while (open.length > depth) out += `</li></${open.pop()}>`;
  };
  for (const item of items.slice(first, last + 1)) {
    if (!item.list) {
      closeTo(0);
      if (item.hasText) numbers = [];
      const tag = isTitle ? 'h2' : 'p';
      out += `<${tag}${item.align}>${item.html}</${tag}>`;
      continue;
    }
    // Un nivel nu poate sări peste cel de deasupra: lista ar avea un punct gol.
    const depth = Math.min(item.level, open.length);
    closeTo(depth + 1);
    numbers.length = depth + 1;
    numbers[depth] = item.list === 'ol' ? (numbers[depth] === undefined ? item.startAt : numbers[depth] + 1) : NaN;
    if (Number.isNaN(numbers[depth])) delete numbers[depth];
    if (open.length === depth + 1) {
      if (open[depth] === item.list) out += '</li>';
      else closeTo(depth);
    }
    if (open.length === depth) {
      open.push(item.list);
      const start = item.list === 'ol' && numbers[depth] > 1 ? ` start="${numbers[depth]}"` : '';
      out += `<${item.list}${start}>`;
    }
    out += `<li${item.bu ?? ''}><p${item.align}>${item.html}</p>`;
  }
  closeTo(0);
  return out;
}

interface ParsedBackground {
  backgroundColor?: string;
  backgroundImage?: string;
  backgroundFill?: SlideItem['backgroundFill'];
}

/** Imaginile cerute de o parte (`r:embed`), citite o singură dată pe fișier. */
type MediaLoader = (baseDir: string, rels: Record<string, string>, xml: string) => Promise<Map<string, PptxMedia>>;

function mediaLoader(zip: JSZip, renderMetafile: MetafileRenderer | undefined): MediaLoader {
  const cache = new Map<string, Promise<PptxMedia | null>>();
  const load = async (mediaPath: string): Promise<PptxMedia | null> => {
    const file = zip.file(mediaPath);
    if (!file) return null;
    const b64 = await file.async('base64');
    const meta = mediaPath.match(/\.(emf|wmf|emz|wmz)$/i)?.[1].toLowerCase();
    // Metafișierul își păstrează tipul, ca la salvare să ajungă în fișier cu extensia lui.
    const src = `data:${meta ? `image/x-${meta}` : mimeForImagePath(mediaPath)};base64,${b64}`;
    if (!meta || !renderMetafile) return { src };
    const png = await renderMetafile(Buffer.from(b64, 'base64'));
    return png ? { src: `data:image/png;base64,${png.toString('base64')}`, original: src } : { src };
  };
  return async (baseDir, rels, xml) => {
    const out = new Map<string, PptxMedia>();
    for (const [, rId] of xml.matchAll(/\br:embed="([^"]*)"/g)) {
      const target = rels[rId];
      if (!target || out.has(rId) || !/\/media\/|^media\//.test(target)) continue;
      const mediaPath = resolveRelTarget(baseDir, target);
      let loaded = cache.get(mediaPath);
      if (!loaded) cache.set(mediaPath, (loaded = load(mediaPath)));
      const media = await loaded;
      if (media) out.set(rId, media);
    }
    return out;
  };
}

/** `art` cu valorile de care ține cont bara de stil: cât timp nu se schimbă, se desenează și se scrie cel din fișier. */
function artLook(
  art: ArtResult,
  strokeWidth: number | undefined,
  extra: Partial<SlideArt> = {},
): Pick<SlideTextBox, 'fillColor' | 'strokeColor' | 'strokeWidth' | 'art'> {
  // Grosimea în puncte e cea a liniei desenate (din temă, când forma doar o cere prin `lnRef`).
  if (art.art.line) strokeWidth = Math.max(1, Math.round(art.art.line.width / (128 / 72)));
  const look = {
    ...(art.fill ? { fillColor: art.fill } : {}),
    ...(art.stroke ? { strokeColor: art.stroke, strokeWidth: strokeWidth ?? 1 } : {}),
  };
  const was = { fill: look.fillColor, stroke: look.strokeColor, strokeWidth: look.strokeWidth };
  return { ...look, art: { ...art.art, ...extra, was } };
}

/** La o formă fără text bara de stil cere culorile explicit („none” = fără). */
function shapeArtLook(art: ArtResult, strokeWidth: number | undefined, extra: Partial<SlideArt> = {}) {
  const fillColor = art.fill ?? 'none';
  const strokeColor = art.stroke ?? 'none';
  const width = strokeWidth ?? 1;
  return { fillColor, strokeColor, strokeWidth: width, art: { ...art.art, ...extra, was: { fill: fillColor, stroke: strokeColor, strokeWidth: width } } };
}

/**
 * Forma fără text formatat. Dreptunghiul, elipsa și linia simplă rămân cum erau; ce au în plus (degradeu,
 * umbră, liniuțe) stă în `art`. Orice altă geometrie devine o formă cu `art`.
 */
function shapeFrom(
  spXml: string,
  art: ArtResult,
  look: ShapeLook,
  legacy: Omit<SlideShapeBox, 'id'> | null,
  coords: BoxRect | null,
  savedByPatruFoi: boolean,
): Omit<SlideShapeBox, 'id'> | null {
  const turn = readXfrm(spXml)?.rot;
  if (legacy) {
    // Dintr-un fișier străin, și dreptunghiul sau elipsa se desenează exact ca în fișier (fără marginea
    // și colțurile formelor din PatruFoi).
    if (!art.rich && savedByPatruFoi && !spXml.includes(PF_ART_EXT)) return legacy;
    if (legacy.shape === 'line' || legacy.shape === 'arrow') return { ...legacy, ...shapeArtLook(art, legacy.strokeWidth) };
    const { rot: _rot, ...rest } = legacy;
    return { ...rest, ...(coords ?? {}), ...shapeArtLook(art, legacy.strokeWidth), ...(turn ? { rot: turn } : {}) };
  }
  if (!coords || !art.rich || !art.painted || shapePlainText(spXml)) return null;
  return { kind: 'shape', shape: 'rect', ...coords, ...shapeArtLook(art, look.strokeWidth), ...(turn ? { rot: turn } : {}) };
}

/** Cadrul exact din fișier (și cu poziții negative sau sub mărimea minimă a casetelor). */
function exactRect(spXml: string, slideCx: number, slideCy: number): BoxRect | null {
  return parseXfrmBox(spXml, slideCx, slideCy, 1, 1, true);
}

/** Caseta cu text a unei forme: aspectul din fișier când dreptunghiul simplu nu ajunge. */
function textBoxArtLook(spXml: string, art: ArtResult, look: ShapeLook, savedByPatruFoi: boolean) {
  // Dreptunghiul simplu cu text rămâne fundalul casetei: îl desenează CSS la fel de exact.
  const plain = !art.rich && ((savedByPatruFoi && !spXml.includes(PF_ART_EXT)) || art.art.prst === 'rect');
  if (plain || !art.painted) return textBoxLook(look);
  const merged = { ...textBoxLook(look), ...artLook(art, look.strokeWidth, readXfrm(spXml)?.flipV ? { textFlipped: true } : {}) };
  const was = { fill: merged.fillColor, stroke: merged.strokeColor, strokeWidth: merged.strokeWidth };
  return { ...merged, art: { ...merged.art!, was } };
}

/** Conector cotit sau curbat: caseta lui, lărgită cât să poată fi prins. */
function artConnector(el: TreeElement, art: ArtResult, slideCx: number, slideCy: number): Omit<SlideShapeBox, 'id'> | null {
  const f = readXfrm(el.xml);
  if (!f || !art.art.line) return null;
  const frame = emuFrame(slideCx, slideCy);
  const w = f.cx * frame.scale;
  const h = f.cy * frame.scale;
  const slack: [number, number] = [w < 16 ? (16 - w) / 2 : 0, h < 16 ? (16 - h) / 2 : 0];
  return {
    kind: 'shape',
    shape: art.art.line.tail ? 'arrow' : 'line',
    x: Math.round((frame.offsetX + f.x * frame.scale - slack[0]) * 100) / 100,
    y: Math.round((frame.offsetY + f.y * frame.scale - slack[1]) * 100) / 100,
    w: Math.round((w + 2 * slack[0]) * 100) / 100,
    h: Math.round((h + 2 * slack[1]) * 100) / 100,
    ...(f.rot ? { rot: f.rot } : {}),
    ...shapeArtLook(art, Math.max(1, Math.round(art.art.line.width)), { connector: true, slack }),
    fillColor: 'none',
    ...(art.art.line.head ? { headArrow: true } : {}),
  };
}

function connectorFrom(
  el: TreeElement,
  actx: ArtContext,
  slideCx: number,
  slideCy: number,
  savedByPatruFoi: boolean,
): Omit<SlideShapeBox, 'id'> | null {
  const legacy = parseConnector(el, actx.style, slideCx, slideCy);
  if (!legacy) return null;
  const art = readArt([el.xml], actx);
  art.fill = undefined;
  if (/^(bent|curved)Connector/.test(art.art.prst ?? '')) return artConnector(el, art, slideCx, slideCy) ?? legacy;
  if (!art.rich && savedByPatruFoi && !el.xml.includes(PF_ART_EXT)) return legacy;
  return { ...legacy, ...shapeArtLook(art, legacy.strokeWidth), fillColor: 'none' };
}

/** `p:pic` cu altă formă decât dreptunghiul, cu contur sau cu umbră. */
function pictureArt(picXml: string, actx: ArtContext) {
  const art = readArt([picXml], actx);
  const plain = (art.art.prst === 'rect' || !art.art.prst) && !art.art.custom && !art.art.line && !art.art.shadow;
  return plain ? {} : { art: { ...art.art, fill: undefined, was: {} } };
}

interface ParsedArtwork {
  boxes: SlideBox[];
  background: ParsedBackground;
  unsupportedCount: number;
  showMasterSp: boolean;
}

async function extractSlideBackground(
  xml: string | undefined,
  baseDir: string,
  rels: Record<string, string>,
  ctx: PptxStyleContext,
  zip: JSZip,
  actx: ArtContext,
): Promise<ParsedBackground> {
  if (!xml) return {};
  const bgMatch = xml.match(/<p:bg\b[^>]*>([\s\S]*?)<\/p:bg>/i);
  if (!bgMatch) return {};
  const bgXml = bgMatch[1];

  const read = readBackground(bgXml, actx);
  if (read) {
    const paint = read.fill.paint;
    const fill = backgroundFillOf(read.fill, read.color ?? '#ffffff');
    // Un metafișier pe fundal își păstrează originalul doar în umplerea din fișier.
    const converted = paint?.type === 'image' && read.fill.media?.[0] !== paint.src;
    if (paint?.type === 'image' && !fill && !converted) return { backgroundImage: paint.src };
    if (fill || converted) {
      const color = read.color ?? '#ffffff';
      return { backgroundColor: color, backgroundFill: fill ?? { paint: paint!, xml: read.fill.xml, media: read.fill.media, was: color } };
    }
    if (read.color) return { backgroundColor: read.color };
  }

  const blipFill = bgXml.match(/<a:blipFill\b[^>]*>([\s\S]*?)<\/a:blipFill>/i)?.[1];
  if (blipFill) {
    const blipAttrs = blipFill.match(/<a:blip\b([^>]*)\/?>/i)?.[1] ?? '';
    const rEmbed = readAttr(blipAttrs, 'r:embed');
    const relTarget = rEmbed ? rels[rEmbed] : undefined;
    if (relTarget) {
      const mediaPath = resolveRelTarget(baseDir, relTarget);
      const imgFile = zip.file(mediaPath);
      if (imgFile) {
        const b64 = await imgFile.async('base64');
        const mime = mimeForImagePath(mediaPath);
        return { backgroundImage: `data:${mime};base64,${b64}` };
      }
    }
  }

  const solidFill = bgXml.match(/<a:solidFill\b[^>]*>([\s\S]*?)<\/a:solidFill>/i)?.[1];
  if (solidFill) {
    const hex = resolveColor(solidFill, ctx);
    if (hex) return { backgroundColor: `#${hex}` };
  }

  const bgRef = bgXml.match(/<p:bgRef\b[^>]*>([\s\S]*?)<\/p:bgRef>/i)?.[1];
  if (bgRef) {
    const hex = resolveColor(bgRef, ctx);
    if (hex) return { backgroundColor: `#${hex}` };
  }

  return {};
}

async function extractNonPlaceholderArtwork(
  xml: string | undefined,
  baseDir: string,
  rels: Record<string, string>,
  ctx: PptxStyleContext,
  presDefault: PptxLevelStyles,
  slideCx: number,
  slideCy: number,
  pxPerPt: number,
  zip: JSZip,
  themeDefaults: { colors: Set<string>; font: string } | undefined,
  loadMedia: MediaLoader,
): Promise<ParsedArtwork> {
  const showMasterAttr = readAttr(xml?.match(/<p:(?:sldLayout|sld)\b([^>]*)>/i)?.[1] ?? '', 'showMasterSp');
  const showMasterSp = showMasterAttr !== '0';
  const actx: ArtContext = { style: ctx, scale: emuFrame(slideCx, slideCy).scale, media: await loadMedia(baseDir, rels, xml ?? '') };
  const background = await extractSlideBackground(xml, baseDir, rels, ctx, zip, actx);
  if (!xml) return { boxes: [], background, unsupportedCount: 0, showMasterSp };

  const boxes: SlideBox[] = [];
  let unsupportedCount = 0;
  let seq = 1;

  for (const el of walkSpTree(xml).elements) {
    const elemXml = el.xml;

    if (el.kind === 'pic') {
      const coords = elementRect(el, slideCx, slideCy, 2, 2);
      const blipAttrs = elemXml.match(/<a:blip\b([^>]*)\/?>/i)?.[1] ?? '';
      const rEmbed = readAttr(blipAttrs, 'r:embed');
      const relTarget = rEmbed ? rels[rEmbed] : undefined;
      const media = rEmbed ? actx.media?.get(rEmbed) : undefined;
      if (!coords || !relTarget || !media) continue;
      boxes.push({
        id: `tpl-img-${seq++}`,
        kind: 'image',
        ...coords,
        src: media.src,
        ...(media.original ? { original: media.original } : {}),
        alt: '',
        ...readCrop(elemXml),
        ...pictureTurn(elemXml),
        ...pictureArt(elemXml, actx),
      });
      continue;
    }

    if (el.kind === 'cxnSp') {
      const line = connectorFrom(el, actx, slideCx, slideCy, Boolean(themeDefaults));
      if (line) boxes.push({ id: `tpl-ln-${seq++}`, ...line });
      continue;
    }

    // Un model de slide nu poate ține la salvare tabele sau grafice.
    if (el.kind === 'graphicFrame') {
      unsupportedCount++;
      continue;
    }

    // <p:sp>: ignoră casetele placeholder (<p:ph>)
    if (/<p:ph\b/i.test(elemXml)) continue;

    const look = readShapeLook([elemXml], ctx);
    const coords = elementRect(el, slideCx, slideCy, 2, 2);
    if (!coords) continue;
    const art = readArt([elemXml], actx);
    const geom = shapeFrom(
      elemXml,
      art,
      look,
      parseGeomShape(elemXml, look, Boolean(themeDefaults), coords, 2, emuFrame(slideCx, slideCy)),
      exactRect(elemXml, slideCx, slideCy),
      Boolean(themeDefaults),
    );
    if (geom) {
      boxes.push({ id: `tpl-shp-${seq++}`, ...geom });
      continue;
    }

    if (art.rich && art.painted) Object.assign(coords, exactRect(elemXml, slideCx, slideCy));
    const bodyProps = readBodyProps([elemXml]);
    const html = parseShapeBodyHtml(elemXml, false, {
      ctx,
      fontScale: bodyProps.fontScale,
      inherited: (level) => [presDefault.get(level)],
      pxPerPt,
      ...(look.fontColor || look.font ? { shapeStyle: fontRefStyle(look) } : {}),
      ...(themeDefaults ? { themeDefaults } : {}),
    });
    if (!html) continue;
    const valign = parseBodyValign(elemXml);
    boxes.push({
      id: `tpl-tb-${seq++}`,
      kind: 'text',
      ...coords,
      role: 'body',
      html,
      insets: parseBodyInsets(bodyProps, slideCx, slideCy),
      ...(valign && valign !== 'top' ? { valign } : {}),
      ...noWrapFields(bodyProps),
      ...textBoxArtLook(elemXml, art, look, Boolean(themeDefaults)),
      ...textBoxCorner(elemXml, coords),
      ...textTurn(elemXml),
    });
  }

  return { boxes, background, unsupportedCount, showMasterSp };
}

/** Imports a `.pptx` file into a PatruFoi SlideDeck using `JSZip` (100% offline). */
export async function importPptxToDeck(
  filePath: string,
  options: { renderMetafile?: MetafileRenderer } = {},
): Promise<{ deck: SlideDeck; warnings: string[] }> {
  const buffer = await fs.readFile(filePath);
  const zip = await JSZip.loadAsync(buffer);
  const loadMedia = mediaLoader(zip, options.renderMetafile);

  const presXml = (await zip.file('ppt/presentation.xml')?.async('string')) ?? '';
  const presRelsXml = await zip.file('ppt/_rels/presentation.xml.rels')?.async('string');
  const presRels = parseRelsXml(presRelsXml);

  const sldSzMatch = presXml.match(/<p:sldSz\b([^>]*)\/?>/i);
  const emuSide = (name: string, fallback: number): number => {
    const value = Number(readAttr(sldSzMatch?.[1] ?? '', name) ?? fallback) || fallback;
    return Math.max(SLIDE_EMU_MIN, Math.min(SLIDE_EMU_MAX, Math.round(value)));
  };
  const slideCx = emuSide('cx', DEFAULT_CX);
  const slideCy = emuSide('cy', DEFAULT_CY);
  const slideHeight = slideHeightPx(slideCx, slideCy);
  const sizeType = readAttr(sldSzMatch?.[1] ?? '', 'type');
  const size =
    slideCx === DEFAULT_CX && slideCy === DEFAULT_CY
      ? undefined
      : { w: SLIDE_W_PX, h: slideHeight, cx: slideCx, cy: slideCy, ...(sizeType ? { type: sizeType } : {}) };

  let slidePaths: string[] = [];
  for (const m of presXml.matchAll(/<p:sldId\b([^>]*)\/?>/gi)) {
    const rId = readAttr(m[1] ?? '', 'r:id');
    const target = rId ? presRels[rId] : undefined;
    if (target) {
      const normalized = target.startsWith('/') ? target.slice(1) : `ppt/${target.replace(/^\.\.\//, '')}`;
      slidePaths.push(normalized);
    }
  }
  if (slidePaths.length === 0) {
    slidePaths = Object.keys(zip.files)
      .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
      .sort((a, b) => {
        const na = Number(a.match(/(\d+)\.xml$/)?.[1] ?? 0);
        const nb = Number(b.match(/(\d+)\.xml$/)?.[1] ?? 0);
        return na - nb;
      });
  }

  if (slidePaths.length === 0) {
    throw new Error('Fișierul .pptx nu conține slide-uri valide.');
  }

  const slides: SlideItem[] = [];
  let ignoredCount = 0;
  let fallbackCoordsCount = 0;
  const layoutCache = new Map<string, Map<string, BoxRect>>();

  const customPropsXml = await zip.file('docProps/custom.xml')?.async('string');
  const savedThemeMatch = customPropsXml?.match(
    /name="patrufoiThemeId"[^>]*>[\s\S]*?<vt:lpwstr>([^<]+)<\/vt:lpwstr>/i,
  );
  const savedThemeId = savedThemeMatch?.[1] as SlideThemeId | undefined;
  const resolvedThemeId: SlideThemeId =
    savedThemeId && savedThemeId in THEME_PPTX_COLORS ? savedThemeId : 'clean-white';

  const getLayoutPlaceholders = async (layoutPath: string): Promise<Map<string, BoxRect>> => {
    const cached = layoutCache.get(layoutPath);
    if (cached) return cached;
    const merged = new Map<string, BoxRect>();
    const layoutXml = await zip.file(layoutPath)?.async('string');
    const layoutDir = path.posix.dirname(layoutPath);
    const layoutFile = path.posix.basename(layoutPath);
    const layoutRels = parseRelsXml(
      await zip.file(`${layoutDir}/_rels/${layoutFile}.rels`)?.async('string'),
    );
    const masterRelTarget = Object.values(layoutRels).find((t) => /slideMaster/i.test(t));
    if (masterRelTarget) {
      const masterPath = resolveRelTarget(layoutDir, masterRelTarget);
      const masterXml = await zip.file(masterPath)?.async('string');
      for (const [k, v] of extractPlaceholderRects(masterXml, slideCx, slideCy)) {
        merged.set(k, v);
      }
    }
    for (const [k, v] of extractPlaceholderRects(layoutXml, slideCx, slideCy)) {
      merged.set(k, v);
    }
    layoutCache.set(layoutPath, merged);
    return merged;
  };

  const savedTheme = savedThemeId && savedThemeId in THEME_PPTX_COLORS ? THEME_PPTX_COLORS[savedThemeId] : undefined;
  const savedThemeDefaults = savedTheme
    ? {
        colors: new Set([savedTheme.titleColor.toLowerCase(), savedTheme.textColor.toLowerCase()]),
        font: savedTheme.fontFace,
      }
    : undefined;
  // 1 pt = 12700 EMU; aceeași scară ca pozițiile (parseXfrmBox), ca textul să nu iasă mai mare la 4:3.
  const pxPerPt = 12700 * Math.min(SLIDE_W_PX / slideCx, slideHeight / slideCy);
  const tableStyles = await zip.file('ppt/tableStyles.xml')?.async('string');
  const presDefaultXml = presXml.match(/<p:defaultTextStyle\b[^>]*>([\s\S]*?)<\/p:defaultTextStyle>/i)?.[1];
  const stylingCache = new Map<string, LayoutStyling>();
  /** Imaginea unei buline (`a:buBlip`) pusă direct în XML: relația ei nu ajunge până la paragraf. */
  const withBulletImages = async (xml: string | undefined, dir: string, rels: Record<string, string>): Promise<string | undefined> => {
    if (!xml?.includes('<a:buBlip>')) return xml;
    const media = await loadMedia(dir, rels, xml);
    return xml.replace(/(<a:buBlip>\s*<a:blip\b[^>]*?r:embed=")([^"]*)"/g, (_m, head: string, rId: string) => `${head}${media.get(rId)?.src ?? ''}"`);
  };
  const emptyStyling = (): LayoutStyling => {
    const ctx: PptxStyleContext = { theme: { colors: {} }, clrMap: parseClrMap(undefined) };
    return {
      ctx,
      layoutPh: new Map(),
      masterPh: new Map(),
      layoutPhValign: new Map(),
      masterPhValign: new Map(),
      layoutSp: new Map(),
      masterSp: new Map(),
      titleStyle: new Map(),
      bodyStyle: new Map(),
      presDefault: parseLevelStyles(presDefaultXml, ctx),
    };
  };
  const getLayoutStyling = async (layoutPath: string | undefined): Promise<LayoutStyling> => {
    const key = layoutPath ?? '';
    const cached = stylingCache.get(key);
    if (cached) return cached;
    if (!layoutPath) {
      const empty = emptyStyling();
      stylingCache.set(key, empty);
      return empty;
    }
    const layoutXml = await zip.file(layoutPath)?.async('string');
    const layoutDir = path.posix.dirname(layoutPath);
    const layoutRels = parseRelsXml(
      await zip.file(`${layoutDir}/_rels/${path.posix.basename(layoutPath)}.rels`)?.async('string'),
    );
    const masterTarget = Object.values(layoutRels).find((t) => /slideMaster/i.test(t));
    const masterPath = masterTarget ? resolveRelTarget(layoutDir, masterTarget) : undefined;
    const masterXml = masterPath ? await zip.file(masterPath)?.async('string') : undefined;
    let themeXml: string | undefined;
    let themePath: string | undefined;
    if (masterPath) {
      const masterDir = path.posix.dirname(masterPath);
      const masterRels = parseRelsXml(
        await zip.file(`${masterDir}/_rels/${path.posix.basename(masterPath)}.rels`)?.async('string'),
      );
      const themeTarget = Object.values(masterRels).find((t) => /theme\/theme/i.test(t));
      if (themeTarget) themePath = resolveRelTarget(masterDir, themeTarget);
      if (themePath) themeXml = await zip.file(themePath)?.async('string');
    }
    const ctx: PptxStyleContext = { theme: parseTheme(themeXml), clrMap: overrideClrMap(layoutXml, parseClrMap(masterXml)) };
    if (themePath) {
      const themeDir = path.posix.dirname(themePath);
      const themeRels = parseRelsXml(await zip.file(`${themeDir}/_rels/${path.posix.basename(themePath)}.rels`)?.async('string'));
      const loaded = await loadMedia(themeDir, themeRels, themeXml ?? '');
      ctx.theme.media = new Map([...loaded].map(([rId, media]) => [`theme:${rId}`, media]));
    }
    const layoutLevels = await withBulletImages(layoutXml, layoutDir, layoutRels);
    const masterLevels = masterPath
      ? await withBulletImages(
          masterXml,
          path.posix.dirname(masterPath),
          parseRelsXml(await zip.file(`${path.posix.dirname(masterPath)}/_rels/${path.posix.basename(masterPath)}.rels`)?.async('string')),
        )
      : masterXml;
    const styling: LayoutStyling = {
      ctx,
      layoutPh: extractPlaceholderLevelStyles(layoutLevels, ctx),
      masterPh: extractPlaceholderLevelStyles(masterLevels, ctx),
      layoutPhValign: extractPlaceholderValigns(layoutXml),
      masterPhValign: extractPlaceholderValigns(masterXml),
      layoutSp: extractPlaceholderShapes(layoutXml),
      masterSp: extractPlaceholderShapes(masterXml),
      titleStyle: parseLevelStyles(masterXml?.match(/<p:titleStyle>([\s\S]*?)<\/p:titleStyle>/i)?.[1], ctx),
      bodyStyle: parseLevelStyles(masterLevels?.match(/<p:bodyStyle>([\s\S]*?)<\/p:bodyStyle>/i)?.[1], ctx),
      presDefault: parseLevelStyles(presDefaultXml, ctx),
    };
    stylingCache.set(key, styling);
    return styling;
  };

  interface LayoutBackdropBundle {
    masterPath?: string;
    master: ParsedArtwork;
    layout: ParsedArtwork;
  }
  const masterArtworkCache = new Map<string, ParsedArtwork>();
  const layoutArtworkCache = new Map<string, LayoutBackdropBundle>();
  const countedUnsupportedSources = new Set<string>();

  const emptyArtwork = (): ParsedArtwork => ({
    boxes: [],
    background: {},
    unsupportedCount: 0,
    showMasterSp: true,
  });

  const getLayoutBackdrop = async (
    layoutPath: string | undefined,
    styling: LayoutStyling,
  ): Promise<LayoutBackdropBundle> => {
    const key = layoutPath ?? '';
    const cached = layoutArtworkCache.get(key);
    if (cached) return cached;
    if (!layoutPath) {
      const bundle: LayoutBackdropBundle = { master: emptyArtwork(), layout: emptyArtwork() };
      layoutArtworkCache.set(key, bundle);
      return bundle;
    }
    const layoutXml = await zip.file(layoutPath)?.async('string');
    const layoutDir = path.posix.dirname(layoutPath);
    const layoutRels = parseRelsXml(
      await zip.file(`${layoutDir}/_rels/${path.posix.basename(layoutPath)}.rels`)?.async('string'),
    );
    const masterTarget = Object.values(layoutRels).find((t) => /slideMaster/i.test(t));
    const masterPath = masterTarget ? resolveRelTarget(layoutDir, masterTarget) : undefined;

    let masterArt = emptyArtwork();
    if (masterPath) {
      const cachedMaster = masterArtworkCache.get(masterPath);
      if (cachedMaster) {
        masterArt = cachedMaster;
      } else {
        const masterXml = await zip.file(masterPath)?.async('string');
        const masterDir = path.posix.dirname(masterPath);
        const masterRels = parseRelsXml(
          await zip.file(`${masterDir}/_rels/${path.posix.basename(masterPath)}.rels`)?.async('string'),
        );
        masterArt = await extractNonPlaceholderArtwork(
          masterXml,
          masterDir,
          masterRels,
          styling.ctx,
          styling.presDefault,
          slideCx,
          slideCy,
          pxPerPt,
          zip,
          savedThemeDefaults,
          loadMedia,
        );
        masterArtworkCache.set(masterPath, masterArt);
      }
    }

    const layoutArt = await extractNonPlaceholderArtwork(
      layoutXml,
      layoutDir,
      layoutRels,
      styling.ctx,
      styling.presDefault,
      slideCx,
      slideCy,
      pxPerPt,
      zip,
      savedThemeDefaults,
      loadMedia,
    );

    const bundle: LayoutBackdropBundle = { masterPath, master: masterArt, layout: layoutArt };
    layoutArtworkCache.set(key, bundle);
    return bundle;
  };

  for (let sIdx = 0; sIdx < slidePaths.length; sIdx++) {
    const slidePath = slidePaths[sIdx];
    let xml = await zip.file(slidePath)?.async('string');
    if (!xml) continue;

    const slideDir = path.posix.dirname(slidePath);
    const slideFile = path.posix.basename(slidePath);
    const relsPath = `${slideDir}/_rels/${slideFile}.rels`;
    const rels = parseRelsXml(await zip.file(relsPath)?.async('string'));

    xml = (await withBulletImages(xml, slideDir, rels))!;

    const layoutTarget = Object.values(rels).find((t) => /slideLayout/i.test(t));
    const resolvedLayoutPath = layoutTarget ? resolveRelTarget(slideDir, layoutTarget) : undefined;
    const inheritedRects = resolvedLayoutPath
      ? await getLayoutPlaceholders(resolvedLayoutPath)
      : new Map<string, BoxRect>();
    const layoutStyling = await getLayoutStyling(resolvedLayoutPath);
    const backdropBundle = await getLayoutBackdrop(resolvedLayoutPath, layoutStyling);

    const slideShowMaster =
      readAttr(xml.match(/<p:sld\b([^>]*)>/i)?.[1] ?? '', 'showMasterSp') !== '0';
    const includeMaster = backdropBundle.layout.showMasterSp && slideShowMaster;

    if (includeMaster && backdropBundle.masterPath && backdropBundle.master.unsupportedCount > 0) {
      if (!countedUnsupportedSources.has(backdropBundle.masterPath)) {
        countedUnsupportedSources.add(backdropBundle.masterPath);
        ignoredCount += backdropBundle.master.unsupportedCount;
      }
    }
    if (slideShowMaster && resolvedLayoutPath && backdropBundle.layout.unsupportedCount > 0) {
      if (!countedUnsupportedSources.has(resolvedLayoutPath)) {
        countedUnsupportedSources.add(resolvedLayoutPath);
        ignoredCount += backdropBundle.layout.unsupportedCount;
      }
    }

    const rawBackdrop = [
      ...(includeMaster ? backdropBundle.master.boxes : []),
      // showMasterSp="0" pe slide ascunde și formele aranjamentului; pe aranjament, doar pe ale modelului.
      ...(slideShowMaster ? backdropBundle.layout.boxes : []),
    ];
    let bdSeq = 1;
    const backdrop: SlideBox[] = rawBackdrop.map((b) => ({
      ...b,
      id: `imp-bd-${sIdx + 1}-${bdSeq++}`,
    }));

    const actx: ArtContext = {
      style: layoutStyling.ctx,
      scale: emuFrame(slideCx, slideCy).scale,
      media: await loadMedia(slideDir, rels, xml),
    };
    const slideBg = await extractSlideBackground(xml, slideDir, rels, layoutStyling.ctx, zip, actx);
    const mergedBg: ParsedBackground =
      slideBg.backgroundImage || slideBg.backgroundColor
        ? slideBg
        : backdropBundle.layout.background.backgroundImage || backdropBundle.layout.background.backgroundColor
          ? backdropBundle.layout.background
          : backdropBundle.master.background;
    const backgroundImage = mergedBg.backgroundImage;
    const rawBgColor = mergedBg.backgroundColor;
    const backgroundColor =
      rawBgColor &&
      !(savedTheme && !backgroundImage && rawBgColor.toLowerCase() === `#${savedTheme.bg.toLowerCase()}`)
        ? rawBgColor
        : undefined;

    const boxes: SlideBox[] = [];
    let boxSeq = 1;

    const addPicture = async (el: TreeElement): Promise<void> => {
      const picXml = el.xml;
      const coords = elementRect(el, slideCx, slideCy);
      const blipAttrs = picXml.match(/<a:blip\b([^>]*)\/?>/i)?.[1] ?? '';
      const rEmbed = readAttr(blipAttrs, 'r:embed');
      const relTarget = rEmbed ? rels[rEmbed] : undefined;
      if (!coords || !relTarget) return;
      const media = rEmbed ? actx.media?.get(rEmbed) : undefined;
      if (!media) return;
      boxes.push({
        id: `imp-img-${sIdx + 1}-${boxSeq++}`,
        kind: 'image',
        ...coords,
        src: media.src,
        ...(media.original ? { original: media.original } : {}),
        alt: '',
        ...readCrop(picXml),
        ...pictureTurn(picXml),
        ...pictureArt(picXml, actx),
      });
    };

    // Toate obiectele slide-ului, în ordinea din fișier: ce vine mai târziu se desenează deasupra.
    const queue = [...walkSpTree(xml).elements];
    // Casetele ieșite dintr-un element țin minte grupul lui.
    let pending: { group?: string[]; from: number } | undefined;
    const tagGroup = () => {
      if (pending?.group) for (const made of boxes.slice(pending.from)) made.group = pending.group;
    };
    for (let at = 0; at < queue.length; at += 1) {
      const el = queue[at];
      tagGroup();
      pending = { group: el.group, from: boxes.length };
      if (el.kind === 'pic') {
        await addPicture(el);
        continue;
      }
      if (el.kind === 'cxnSp') {
        const line = connectorFrom(el, actx, slideCx, slideCy, Boolean(savedThemeDefaults));
        if (line) boxes.push({ id: `imp-ln-${sIdx + 1}-${boxSeq++}`, ...line });
        continue;
      }
      if (el.kind === 'graphicFrame') {
        const table = parseTableFrame(el, {
          ctx: layoutStyling.ctx,
          tableStyles,
          presDefault: layoutStyling.presDefault,
          slideCx,
          slideCy,
          pxPerPt,
          ...(savedThemeDefaults ? { themeDefaults: savedThemeDefaults } : {}),
        });
        if (table) {
          boxes.push({ id: `imp-tbl-${sIdx + 1}-${boxSeq++}`, ...table });
          continue;
        }
        const rect = elementRect(el, slideCx, slideCy, 2, 2);
        const chartId = el.xml.match(/<(?:c|cx):chart\b[^>]*\br:id="([^"]*)"/)?.[1];
        if (chartId && rect) {
          const target = rels[chartId];
          const part = target ? await zip.file(resolveRelTarget(slideDir, target))?.async('string') : undefined;
          let chart: SlideChartData | null = null;
          if (part && target) {
            const partPath = resolveRelTarget(slideDir, target);
            const dir = path.posix.dirname(partPath);
            const partRels = parseRelsXml(await zip.file(`${dir}/_rels/${path.posix.basename(partPath)}.rels`)?.async('string'));
            chart = readSlideChart(part, layoutStyling.ctx, {
              style: layoutStyling.ctx,
              scale: emuFrame(slideCx, slideCy).scale,
              media: await loadMedia(dir, partRels, part),
            });
          }
          boxes.push({ id: `imp-chart-${sIdx + 1}-${boxSeq++}`, kind: 'chart', ...rect, ...(chart ? { chart } : {}) });
          if (!chart) ignoredCount++;
          continue;
        }
        const diagram = rect ? await smartArtShapes(el, rels, slideDir, zip) : [];
        if (diagram.length === 0) {
          ignoredCount++;
          continue;
        }
        queue.splice(at + 1, 0, ...diagram);
        continue;
      }
      // `useBgFill`: forma ia fundalul slide-ului; o scriem ca umplere proprie.
      const spXml =
        /^<p:sp\b[^>]*\buseBgFill="(?:1|true)"/.test(el.xml) && /^#[0-9a-f]{6}$/i.test(mergedBg.backgroundColor ?? '#ffffff')
          ? el.xml.replace(/(<p:spPr\b[^>]*>(?:\s*<a:xfrm\b[\s\S]*?<\/a:xfrm>)?(?:\s*<a:(prstGeom|custGeom)\b(?:[^>]*\/>|[\s\S]*?<\/a:\2>))?)\s*(?:<a:noFill\/>|<a:solidFill>[\s\S]*?<\/a:solidFill>)?/, `$1<a:solidFill><a:srgbClr val="${(mergedBg.backgroundColor ?? '#ffffff').slice(1)}"/></a:solidFill>`)
          : el.xml;
      const phAttrs = spXml.match(/<p:ph\b([^>]*)\/?>/i)?.[1] ?? '';
      const phType = readAttr(phAttrs, 'type') ?? '';
      const phIdx = readAttr(phAttrs, 'idx') ?? '';
      const isTitle = phType === 'title' || phType === 'ctrTitle';
      const role = isTitle ? 'title' : phType === 'subTitle' ? 'subtitle' : 'body';

      const shapeChain = [spXml, ...(phAttrs ? placeholderShapeChain(layoutStyling, phType, phIdx) : [])];
      const look = readShapeLook(shapeChain, layoutStyling.ctx);
      const bodyProps = readBodyProps(shapeChain);
      const art = readArt(shapeChain, actx);
      // Un placeholder fără geometrie proprie sau moștenită este un dreptunghi.
      if (phAttrs) look.prst ??= 'rect';
      else {
        const rect = elementRect(el, slideCx, slideCy);
        const geom = shapeFrom(
          spXml,
          art,
          look,
          parseGeomShape(spXml, look, Boolean(savedThemeDefaults), rect, 3, emuFrame(slideCx, slideCy)),
          exactRect(spXml, slideCx, slideCy),
          Boolean(savedThemeDefaults),
        );
        if (geom) {
          boxes.push({ id: `imp-shp-${sIdx + 1}-${boxSeq++}`, ...geom });
          continue;
        }
      }

      // A slide-number placeholder holding only the slide-number field goes to the locked
      // backdrop with the ‹#› token, so the number follows the slide's position.
      const slideNumberOnly = phType === 'sldNum' && isSlideNumberFieldOnly(spXml);
      let plainTitle = false;
      let lineSpacing = 1;
      const html = parseShapeBodyHtml(
        slideNumberOnly ? withSlideNumberToken(spXml) : spXml,
        isTitle,
        {
          ctx: layoutStyling.ctx,
          fontScale: bodyProps.fontScale,
          onLineSpacing: (value) => {
            lineSpacing = value;
          },
          ...(look.fontColor || look.font ? { shapeStyle: fontRefStyle(look) } : {}),
          onPlainTitle: () => {
            plainTitle = true;
          },
          inherited: inheritedChainFor(layoutStyling, phType, phIdx, Boolean(phAttrs)),
          pxPerPt,
          ...(savedThemeDefaults ? { themeDefaults: savedThemeDefaults } : {}),
        },
      );
      if (!html) {
        // Un substituent fără text dar cu umplere sau contur se vede în PowerPoint: rămâne ca formă.
        const at_ = phAttrs && art.painted && !['dt', 'ftr', 'sldNum'].includes(phType)
          ? (elementRect(el, slideCx, slideCy) ??
            inheritedRects.get(`type:${phType}`) ??
            inheritedRects.get(`idx:${phIdx}`) ??
            null)
          : null;
        if (at_) {
          boxes.push({
            id: `imp-shp-${sIdx + 1}-${boxSeq++}`,
            kind: 'shape',
            shape: look.prst === 'ellipse' ? 'circle' : 'rect',
            ...at_,
            cornerRadius: 0,
            ...shapeArtLook(art, look.strokeWidth),
          });
        }
        continue;
      }

      let coords = (!phAttrs && art.rich && art.painted ? exactRect(spXml, slideCx, slideCy) : null) ?? elementRect(el, slideCx, slideCy);
      if (!coords && phAttrs) {
        coords =
          (phType ? inheritedRects.get(`type:${phType}`) : undefined) ??
          (phIdx ? inheritedRects.get(`idx:${phIdx}`) : undefined) ??
          null;
      }
      if (!coords) {
        coords = defaultRectForRole(role, slideHeight);
        fallbackCoordsCount++;
      }

      const resolvedValign =
        parseBodyValign(spXml) ?? inheritedValignFor(layoutStyling, phType, phIdx, Boolean(phAttrs));
      if (slideNumberOnly) {
        backdrop.push({
          id: `imp-bd-${sIdx + 1}-${bdSeq++}`,
          kind: 'text',
          ...coords,
          role: 'body',
          html,
          insets: parseBodyInsets(bodyProps, slideCx, slideCy),
          ...(resolvedValign && resolvedValign !== 'top' ? { valign: resolvedValign } : {}),
          ...noWrapFields(bodyProps),
          ...textBoxLook(look),
          ...textBoxCorner(spXml, coords),
          ...textTurn(spXml),
        });
        continue;
      }
      // O casetă creată în PatruFoi, salvată și redeschisă, rămâne cu marginile și interlinia aplicației.
      const nativeBox = Boolean(savedThemeDefaults) && isPatruFoiDefaultMargin(bodyProps);
      // `lnSpcReduction` scade puncte procentuale din interlinie (120% - 20% = 100%), nu o înmulțește.
      const lineFactor = Math.max(0.5, lineSpacing - bodyProps.lineReduction);
      boxes.push({
        id: `imp-tb-${sIdx + 1}-${boxSeq++}`,
        kind: 'text',
        ...coords,
        role,
        html,
        showOverflow: true,
        ...(nativeBox ? {} : { insets: parseBodyInsets(bodyProps, slideCx, slideCy, el.diagram) }),
        ...(el.diagram || savedThemeDefaults ? bulletIndentOf(spXml, emuFrame(slideCx, slideCy).scale) : {}),
        ...(nativeBox && lineFactor === 1 ? {} : { lineHeight: Math.round(1200 * lineFactor) / 1000 }),
        ...(resolvedValign && resolvedValign !== 'top' ? { valign: resolvedValign } : {}),
        ...(plainTitle ? { plainTitle } : {}),
        ...noWrapFields(bodyProps),
        ...textBoxArtLook(spXml, art, look, Boolean(savedThemeDefaults)),
        ...textBoxCorner(spXml, coords),
        ...textTurn(spXml),
      });
    }

    tagGroup();

    const { transition, transitionDuration } = extractSlideTransition(xml);
    const notesTarget = Object.values(rels).find((t) => /notesSlide/i.test(t));
    const notesXml = notesTarget ? await zip.file(resolveRelTarget(slideDir, notesTarget))?.async('string') : undefined;
    const notes = notesXml ? readSpeakerNotes(notesXml) : '';
    slides.push({
      id: `imp-slide-${sIdx + 1}`,
      layout: 'title-body',
      ...(transition ? { transition } : {}),
      ...(transitionDuration !== undefined ? { transitionDuration } : {}),
      ...(backdrop.length > 0 ? { backdrop } : {}),
      ...(backgroundColor ? { backgroundColor } : {}),
      ...(backgroundImage ? { backgroundImage } : {}),
      ...(mergedBg.backgroundFill && backgroundColor ? { backgroundFill: mergedBg.backgroundFill } : {}),
      boxes,
      ...(notes ? { notes } : {}),
    });
  }

  const warnings: string[] = [];
  if (ignoredCount > 0) {
    warnings.push(
      `Importul a simplificat ${ignoredCount} ${ignoredCount === 1 ? 'element complex (grafic, diagramă sau obiect încorporat)' : 'elemente complexe (grafice, diagrame sau obiecte încorporate)'}.`,
    );
  }
  if (fallbackCoordsCount > 0) {
    warnings.push(
      `Pentru ${fallbackCoordsCount} ${fallbackCoordsCount === 1 ? 'casetă fără poziție explicită' : 'casete fără poziție explicită'} s-au folosit poziții implicite.`,
    );
  }

  return {
    deck: {
      title: path.basename(filePath),
      themeId: resolvedThemeId,
      ...(size ? { size } : {}),
      slides,
    },
    warnings,
  };
}
