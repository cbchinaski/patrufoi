/** Ce intră în HTML altfel decât prin mammoth: grafice, linii orizontale și chenarul pentru ce nu se desenează. */
import type JSZip from 'jszip';
import { chartImage, chartStyle, type ChartStyle } from './docx-chart';

const EMU_PER_PX = 9525;

const escapeXml = (s: string) =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Rupe textul în rânduri care încap în lățimea dată. */
function wrap(text: string, max: number): string[] {
  const lines: string[] = [];
  for (const word of text.split(/\s+/)) {
    const last = lines[lines.length - 1];
    if (last !== undefined && last.length + word.length < max) lines[lines.length - 1] = `${last} ${word}`;
    else lines.push(word);
  }
  return lines;
}

/** Un chenar de mărimea obiectului, cu explicația în el, ca imagine SVG. */
export function placeholderImage(width: number, height: number, texts: string[]): string {
  const w = Math.max(24, width);
  const h = Math.max(16, height);
  const size = Math.max(7, Math.min(13, w / 24, h / 4));
  const lines = texts.flatMap((t) => wrap(t, Math.max(12, Math.floor(w / (size * 0.55)))));
  const top = h / 2 - ((lines.length - 1) * size * 1.3) / 2;
  const rows = lines
    .map(
      (line, i) =>
        `<text x="${w / 2}" y="${top + i * size * 1.3}" dominant-baseline="middle">${escapeXml(line)}</text>`,
    )
    .join('');
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">` +
    `<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="#f8fafc" stroke="#94a3b8" stroke-dasharray="4 3"/>` +
    `<g font-family="Segoe UI, sans-serif" font-size="${size}" fill="#475569" text-anchor="middle">${rows}</g></svg>`;
  return `data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}`;
}

export interface ChartPlaceholder {
  html: string;
}

interface ChartPart {
  /** Calea din pachet: `word/charts/chart1.xml`. */
  name: string;
  xml: string;
}

async function chartPart(zip: JSZip, rels: string, id: string | undefined): Promise<ChartPart | undefined> {
  const rel = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0]).find((t) => t.includes(`Id="${id}"`));
  const target = rel?.match(/\bTarget="([^"]+)"/)?.[1];
  if (!target) return undefined;
  const name = target.startsWith('/') ? target.slice(1) : `word/${target.replace(/^\.\//, '')}`;
  const xml = await zip.file(name)?.async('string');
  return xml ? { name, xml } : undefined;
}

function chartTitle(xml: string): string {
  const title = xml.match(/<(c|cx):title\b[\s\S]*?<\/\1:title>/)?.[0];
  if (!title) return '';
  return [...title.matchAll(/<(?:a:t|cx:v)>([^<]*)</g)]
    .map((m) => m[1])
    .join('')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .trim();
}

const DRAWING = /<w:drawing>(?:(?!<w:drawing>|<\/w:drawing>)[\s\S])*?<\/w:drawing>/g;
const ALTERNATE = /<mc:AlternateContent>(?:(?!<mc:AlternateContent>)[\s\S])*?<\/mc:AlternateContent>/g;
const CHART = /<(?:c|cx):chart\b[^>]*\br:id="([^"]+)"/;

/**
 * Pune în locul fiecărui grafic un semn de text, pe care HTML-ul îl primește înapoi ca imagine:
 * graficul desenat din valorile salvate sau, dacă nu-l putem desena fidel, chenarul cu explicația.
 */
export async function chartPlaceholders(
  zip: JSZip,
  docXml: string,
  /** Salvarea pornește din original: graficul rămâne în fișier. */
  kept = false,
): Promise<{ xml: string; list: ChartPlaceholder[] }> {
  if (!CHART.test(docXml)) return { xml: docXml, list: [] };
  const rels = (await zip.file('word/_rels/document.xml.rels')?.async('string')) ?? '';
  const themeName = Object.keys(zip.files).find((n) => /^word\/theme\/theme\d*\.xml$/.test(n));
  const style: ChartStyle = chartStyle(themeName ? await zip.file(themeName)!.async('string') : undefined);
  /** Toate graficele citite dinainte: înlocuirea din `document.xml` e sincronă. */
  const parts = new Map<string, ChartPart>();
  for (const [, id] of docXml.matchAll(new RegExp(CHART.source, 'g'))) {
    const part = parts.has(id) ? undefined : await chartPart(zip, rels, id);
    if (part) parts.set(id, part);
  }

  const list: ChartPlaceholder[] = [];
  const drawn = new Map<string, string | null>();
  /** `null` = lasă blocul cum e (imaginea de rezervă din fișier). */
  const mark = (drawing: string, fallbackImage: boolean): string | null => {
    const extent = drawing.match(/<wp:extent\b[^>]*>/)?.[0] ?? '';
    const width = Number(extent.match(/\bcx="(\d+)"/)?.[1] ?? 4572000) / EMU_PER_PX;
    const height = Number(extent.match(/\bcy="(\d+)"/)?.[1] ?? 2743200) / EMU_PER_PX;
    const part = parts.get(drawing.match(CHART)?.[1] ?? '');
    const key = `${part?.name}|${width}x${height}`;
    if (part && !drawn.has(key)) drawn.set(key, chartImage(part.xml, width, height, style));
    const svg = part ? drawn.get(key) : null;
    if (!svg && fallbackImage) return null;

    const title = part ? chartTitle(part.xml) : '';
    const name = title ? `Grafic „${title}”` : 'Grafic';
    const src =
      svg ??
      placeholderImage(Math.round(width), Math.round(height), [
        `${name}: PatruFoi nu îl poate desena,`,
        kept ? 'dar rămâne în document.' : 'și nu se păstrează la salvare.',
      ]);
    const note = kept ? (svg ? '' : ' (rămâne în document)') : ' (nu se păstrează la salvare)';
    // Cheia stabilă a imaginii: după ea salvarea regăsește desenul original, oricum ar arăta pe ecran.
    const original = part ? ` data-pf-original="pf-chart:${escapeXml(part.name)}"` : '';
    list.push({
      html: `<img alt="${escapeXml(`${name}${note}`)}" src="${src}"${original} width="${Math.round(width)}px" data-natural-width="${width}" data-natural-height="${height}" />`,
    });
    return `<w:t>\uE000PFC${list.length - 1}\uE000</w:t>`;
  };

  const xml = docXml
    .replace(ALTERNATE, (block) => {
      if (!CHART.test(block)) return block;
      const drawing = (block.match(DRAWING) ?? []).find((d) => CHART.test(d));
      if (!drawing) return block;
      // La graficele noi imaginea de rezervă doar spune „graficul nu e disponibil”.
      const fallback = block.match(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/)?.[0] ?? '';
      const picture = !/<cx:chart\b/.test(drawing) && /<(?:a:blip|v:imagedata)\b/.test(fallback);
      return mark(drawing, picture) ?? block;
    })
    .replace(DRAWING, (drawing) => (CHART.test(drawing) && !/<a:blip\b/.test(drawing) ? (mark(drawing, false) ?? drawing) : drawing));
  return { xml, list };
}

const COLOR_NAMES: Record<string, string> = {
  black: '#000000', silver: '#c0c0c0', gray: '#808080', white: '#ffffff', red: '#ff0000',
  green: '#008000', blue: '#0000ff', navy: '#000080', maroon: '#800000', yellow: '#ffff00',
};

const PICT = /<w:pict>(?:(?!<w:pict>|<\/w:pict>)[\s\S])*?<\/w:pict>/g;
const IS_RULE = /\bo:hr="t(?:rue)?"/;
/** Paragraful gol cu chenar numai jos: așa scrie Scriitorul o linie orizontală. */
const OWN_RULE =
  /(<w:p\b[^>]*>(?:<w:bookmarkStart\b[^>]*\/>)?<w:pPr><w:pBdr>(<w:bottom\b[^>]*\/>)<\/w:pBdr><\/w:pPr>)(<\/w:p>)/g;

/**
 * Liniile orizontale (VML `o:hr`, pe care mammoth le sare) primesc un semn de text, din care HTML-ul
 * face `<hr>`. `html` e elementul pus în loc.
 */
export function rulePlaceholders(docXml: string): { xml: string; list: string[] } {
  const list: string[] = [];
  const mark = (color: string | undefined, pt: number | undefined) => {
    const hex = color && (/^#[0-9a-f]{6}$/i.test(color) ? color.toLowerCase() : COLOR_NAMES[color.toLowerCase()]);
    const look = pt && pt > 0 ? ` data-pf-hr='${JSON.stringify({ ...(hex ? { color: hex } : {}), pt })}'` : '';
    list.push(`<hr${look}>`);
    return `<w:t>\uE000PFH${list.length - 1}\uE000</w:t>`;
  };
  const fromShape = (xml: string) => {
    const shape = xml.match(/<v:(?:rect|line|shape)\b[^>]*\bo:hr="[^"]*"[^>]*>/)?.[0] ?? '';
    const pt = Number(shape.match(/[";]\s*height\s*:\s*(\d+(?:\.\d+)?)pt/i)?.[1]);
    return mark(shape.match(/\bfillcolor="([^"\s]+)/)?.[1], pt);
  };
  const xml = docXml
    .replace(ALTERNATE, (block) => (IS_RULE.test(block) ? fromShape(block) : block))
    .replace(PICT, (pict) => (IS_RULE.test(pict) ? fromShape(pict) : pict))
    .replace(OWN_RULE, (_all, head: string, bottom: string, tail: string) => {
      const color = bottom.match(/\bw:color="([0-9a-fA-F]{6})"/)?.[1];
      const size = Number(bottom.match(/\bw:sz="(\d+)"/)?.[1] ?? 6);
      // Culoarea și grosimea de la butonul din aplicație nu se țin pe element.
      const plain = color?.toUpperCase() === 'CBD5E1' && size === 6;
      return `${head}<w:r>${mark(color && !plain ? `#${color}` : undefined, plain ? undefined : size / 8)}</w:r>${tail}`;
    });
  return { xml, list };
}

/** Semnul din HTML devine `<hr>`; paragraful numai cu el dispare. */
export function insertRules(html: string, list: string[]): string {
  if (list.length === 0) return html;
  const alone =
    /(<li>)?<p\b([^>]*)>(?:<(?:span|strong|em|u|mark)\b[^>]*>)*\uE000PFH(\d+)\uE000(?:<\/(?:span|strong|em|u|mark)>)*<\/p>/g;
  return (
    html
      // Într-un element de listă paragraful rămâne: elementul nu poate începe cu o linie.
      .replace(alone, (all, li: string | undefined, attrs: string, n: string) => {
        if (li) return `${all.replace(/\uE000PFH\d+\uE000/, '')}${list[Number(n)]}`;
        const from = attrs.match(/ data-pf-from="[^"]*"/)?.[0] ?? '';
        return (list[Number(n)] ?? '').replace(/^<hr/, `<hr${from}`);
      })
      // Linie lângă text: rămâne textul și linia vine după paragraful lui.
      .replace(/\uE000PFH(\d+)\uE000((?:(?!<\/p>|<\/h\d>)[\s\S])*<\/(?:p|h\d)>)/g, (_all, n: string, rest: string) =>
        `${rest}${list[Number(n)] ?? ''}`,
      )
  );
}
