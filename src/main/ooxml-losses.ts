import fs from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import { chartLosses, lostDetails, parseXml } from './ooxml-chart-losses';
import { readSlideChart } from './pptx-chart';
import { drawableGeometry } from './pptx-objects';
import { SLIDE_EMU_MAX, SLIDE_EMU_MIN } from '../shared/slide-size';

type Parts = { name: string; xml: string }[];

const count = (parts: Parts, re: RegExp): number =>
  parts.reduce((n, p) => n + (p.xml.match(re)?.length ?? 0), 0);
const has = (parts: Parts, re: RegExp): boolean => parts.some((p) => re.test(p.xml));

function counted(n: number, one: string, many: string): string[] {
  if (n <= 0) return [];
  const rest = n % 100;
  return [n === 1 ? one : `${n} ${n >= 20 && (rest === 0 || rest >= 20) ? 'de ' : ''}${many}`];
}

function plainText(xml: string, tag: string): string {
  return [...xml.matchAll(new RegExp(`<${tag}(?:\\s[^>]*)?>([^<]*)</${tag}>`, 'g'))]
    .map((m) => m[1])
    .join('')
    .trim();
}

async function readParts(zip: JSZip, re: RegExp): Promise<Parts> {
  const names = Object.keys(zip.files).filter((n) => re.test(n));
  return Promise.all(names.map(async (name) => ({ name, xml: await zip.files[name].async('string') })));
}

const UNDRAWN_SHAPES = 'săgețile, liniile și formele speciale';
/** Ce Tabelul arată din .xlsx, deși la o refacere s-ar pierde. */
const SHOWN_IN_SHEETS = /^(o imagine|\d+ (de )?imagini$|o formă sau casetă|\d+ (de )?forme și casete de text|un tabel Excel cu stil|\d+ (de )?tabele Excel cu stil|formatarea condiționată)/;

async function xlsxLosses(zip: JSZip): Promise<string[]> {
  const names = Object.keys(zip.files);
  const [sheets, drawings, charts, workbook, styles] = await Promise.all([
    readParts(zip, /^xl\/worksheets\/[^/]+\.xml$/i),
    readParts(zip, /^xl\/drawings\/drawing[^/]*\.xml$/i),
    readParts(zip, /^xl\/charts\/chart\d*\.xml$/i),
    readParts(zip, /^xl\/workbook\.xml$/i),
    readParts(zip, /^xl\/styles\.xml$/i),
  ]);
  const files = (re: RegExp) => names.filter((n) => re.test(n)).length;
  const out: string[] = [];
  out.push(...counted(count(drawings, /<xdr:pic\b/g), 'o imagine', 'imagini'));
  out.push(...counted(count(drawings, /<xdr:sp\b/g), 'o formă sau casetă de text', 'forme și casete de text'));
  // Pe lângă dreptunghiuri, elipse și casete de text, Tabelul nu desenează nicio formă.
  if (has(drawings, /<xdr:cxnSp\b|<a:custGeom\b|<a:prstGeom\b[^>]*\bprst="(?!rect"|ellipse"|roundRect")/)) out.push(UNDRAWN_SHAPES);
  const fromCharts = chartLosses(charts.map((p) => p.xml));
  out.push(...counted(fromCharts.lost + files(/^xl\/charts\/chartEx\d*\.xml$/i), 'un grafic', 'grafice'));
  if (fromCharts.details.length > 0) out.push(`detalii ale graficelor (${fromCharts.details.join(', ')})`);
  out.push(...counted(files(/^xl\/pivotTables\/pivotTable[^/]*\.xml$/i), 'un tabel pivot', 'tabele pivot'));
  out.push(...counted(files(/^xl\/tables\/table[^/]*\.xml$/i), 'un tabel Excel cu stil și filtru', 'tabele Excel cu stil și filtru'));
  if (has(sheets, /<(?:x14:)?conditionalFormatting\b/)) out.push('formatarea condiționată');
  if (has(sheets, /<(?:x14:)?dataValidation\b/)) out.push('listele și regulile de validare');
  if (files(/^xl\/(comments|threadedComments)/i) > 0) out.push('comentariile');
  if (has(sheets, /<hyperlink\b/)) out.push('linkurile');
  if (has(sheets, /<autoFilter\b/)) out.push('filtrele');
  if (has(sheets, /<pane\b/)) out.push('rândurile și coloanele înghețate');
  if (has(sheets, /<(?:row|col)\b[^>]*\boutlineLevel="[1-9]/)) out.push('gruparea rândurilor și coloanelor');
  if (has(workbook, /<sheet\b[^>]*\bstate="(?:hidden|veryHidden)"/)) out.push('ascunderea foilor (vor deveni vizibile)');
  if (has(sheets, /<sheetProtection\b/) || has(workbook, /<workbookProtection\b/)) out.push('protecția foilor');
  if (has(workbook, /<definedName\b(?![^>]*\bname="_xlnm\.)/)) out.push('numele definite pentru zone de celule');
  if (files(/^xl\/externalLinks\/externalLink[^/]*\.xml$/i) > 0) out.push('legăturile spre alte fișiere');
  if (usesTablesOrNames(sheets, workbook[0]?.xml ?? '')) {
    out.push('formulele care folosesc tabele sau nume definite (rămân doar valorile)');
  }

  const st = styles[0]?.xml ?? '';
  const look = cellLookLosses(st);
  const rich = [...sheets, ...(await readParts(zip, /^xl\/sharedStrings\.xml$/i))];
  if (has(rich, /<(?:si|is)>\s*<r>/)) look.push('formatările diferite din aceeași celulă');
  if (look.length > 0) out.push(`aspectul celulelor (${look.join(', ')})`);
  return out;
}

/** Formule cu `Tabel1[Preț]` sau cu un nume definit: `xlsx_ops.rs` le scrie ca valori. */
function usesTablesOrNames(sheets: Parts, workbook: string): boolean {
  const names = [...workbook.matchAll(/<definedName\b[^>]*\bname="([^"]+)"/g)]
    .map((m) => m[1].toLowerCase())
    .filter((n) => !n.startsWith('_xlnm'));
  const known = new Set(names);
  return sheets.some((sheet) =>
    [...sheet.xml.matchAll(/<f\b[^>]*>([^<]+)</g)].some(([, raw]) => {
      const formula = raw.replace(/&quot;/g, '"').replace(/"[^"]*"/g, '').toLowerCase();
      // `[1]Foaie!A1` e legătură spre alt fișier, anunțată separat.
      if (/\[(?!\d+\][^\s\[\]]*!)/.test(formula.replace(/'(?:[^']|'')*'!/g, ''))) return true;
      return known.size > 0 && (formula.match(/[\p{L}_\\][\p{L}\p{N}_.\\?]*(?!\s*\()/gu) ?? []).some((w) => known.has(w));
    }),
  );
}

/** Intrările unei liste din styles.xml („fonts”, „borders”…), fără cele ale formatării condiționate. */
function styleEntries(styles: string, list: string, item: string): string[] {
  const body = styles.match(new RegExp(`<${list}\\b[^>]*>([\\s\\S]*?)</${list}>`))?.[1] ?? '';
  return body.match(new RegExp(`<${item}\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${item}>)`, 'g')) ?? [];
}

/** Ce se pierde din aspectul folosit de celule (<cellXfs>); restul se păstrează. */
function cellLookLosses(styles: string): string[] {
  const xfs = styleEntries(styles, 'cellXfs', 'xf');
  const used = (entries: string[], attr: string) =>
    xfs.map((xf) => entries[Number(xf.match(new RegExp(`\\b${attr}="(\\d+)"`))?.[1] ?? 0)] ?? '');
  const look: string[] = [];
  const fonts = used(styleEntries(styles, 'fonts', 'font'), 'fontId');
  if (fonts.some((f) => /<(?:vertAlign|outline|shadow)\b|<u\b[^>]*\bval="(?:double|singleAccounting|doubleAccounting)"/.test(f))) {
    look.push('indicii, exponenții și sublinierea dublă');
  }
  const borders = used(styleEntries(styles, 'borders', 'border'), 'borderId');
  if (borders.some((b) => /<diagonal\b[^>]*\bstyle="(?!none)/.test(b))) look.push('chenarele diagonale');
  const fills = used(styleEntries(styles, 'fills', 'fill'), 'fillId');
  if (fills.some((f) => /<gradientFill\b|\bpatternType="(?!none"|solid"|gray125")/.test(f))) {
    look.push('umplerile cu degrade sau model');
  }
  const special =
    /\bhorizontal="(?:fill|justify|centerContinuous|distributed)"|\bvertical="(?:justify|distributed)"|\b(?:indent|textRotation)="(?!0")|\bshrinkToFit="(?:1|true)"/;
  if (xfs.some((xf) => special.test(xf))) {
    look.push('alinieri speciale: rotire, indentare, micșorare, distribuire');
  }
  return look;
}

/** Aldine, cursive, culori, liste sau linkuri în caseta de note: se salvează doar textul. */
function hasNoteFormatting(xml: string): boolean {
  return [...xml.matchAll(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/g)]
    .filter(([sp]) => /<p:ph\b[^>]*\btype="body"/.test(sp))
    .some(([sp]) =>
      [...sp.matchAll(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g)]
        .filter(([p]) => /<a:t(?:\s[^>]*)?>\s*[^<\s]/.test(p))
        .some(
          ([p]) =>
            /<a:rPr\b[^>]*\s(?:b="(?:1|true)"|i="(?:1|true)"|u="(?!none")|strike="(?!noStrike")|baseline="(?!0")|sz=")/.test(p) ||
            /<a:(?:solidFill|highlight|latin|hlinkClick|buChar|buAutoNum)\b|<a:pPr\b[^>]*\slvl="[1-9]"/.test(
              p.replace(/<a:endParaRPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:endParaRPr>)/g, ''),
            ),
        ),
    );
}

/** Graficele și diagramele: ce dispare cu totul și ce pierd cele păstrate. */
async function pptxChartLosses(zip: JSZip, slides: Parts): Promise<string[]> {
  const [charts, drawings] = await Promise.all([
    readParts(zip, /^ppt\/charts\/chart\d*\.xml$/i),
    readParts(zip, /^ppt\/diagrams\/drawing\d*\.xml$/i),
  ]);
  const noTheme = { theme: { colors: {} }, clrMap: {} };
  const kept = charts.filter((p) => readSlideChart(p.xml, noTheme) !== null);
  const out: string[] = [];
  const total = count(slides, /<c:chart\b|<cx:chart\b[^>]*\br:id=/g);
  out.push(...counted(Math.max(0, total - kept.length), 'un grafic', 'grafice'));
  if (total > 0 && kept.length > 0) {
    // Culorile seriilor se păstrează.
    const details = kept.flatMap((p) => lostDetails(parseXml(p.xml))).filter((d) => d !== 'culorile alese manual');
    if (has(kept, /<c:pivotSource\b/)) details.push('legătura cu tabelul pivot');
    // Fundalul graficului se păstrează; o imagine fără fișier în pachet nu are ce scrie la loc.
    const pictures = await readParts(zip, /^ppt\/charts\/_rels\/chart\d*\.xml\.rels$/i);
    const backed = kept.some((p) => {
      if (!/<\/c:chart>\s*<c:spPr>\s*<a:blipFill\b/.test(p.xml)) return false;
      const rels = pictures.find((r) => r.name === p.name.replace(/([^/]+)$/, '_rels/$1.rels'));
      return !rels?.xml.includes('/relationships/image');
    });
    if (backed) details.push('fundalul graficului');
    details.push('fonturile, umbrele și degradeurile, culoarea și grosimea liniilor');
    out.push(`detalii ale graficelor (${[...new Set(details)].join(', ')})`);
  }
  const diagrams = count(slides, /<dgm:relIds\b/g);
  const drawn = Math.min(diagrams, drawings.filter((p) => /<dsp:sp\b/.test(p.xml)).length);
  out.push(...counted(diagrams - drawn, 'o diagramă SmartArt', 'diagrame SmartArt'));
  out.push(...counted(drawn, 'o diagramă SmartArt (devine un grup de forme obișnuite)', 'diagrame SmartArt (devin grupuri de forme obișnuite)'));
  return out;
}

/** Ce se pierde din conectori și tabele. Geometria, umplerile și contururile se scriu la loc. */
function pptxShapeLosses(slides: Parts): string[] {
  const out: string[] = [];
  const blocks = (re: RegExp) => slides.flatMap((p) => [...p.xml.matchAll(re)].map((m) => m[0]));
  const connectors = blocks(/<p:cxnSp\b[\s\S]*?<\/p:cxnSp>/g);
  const some = (list: string[], re: RegExp) => list.some((x) => re.test(x));

  if (some(connectors, /<a:(?:stCxn|endCxn)\b/)) out.push('legăturile conectorilor cu formele');
  if (has(slides, /<a:tcPr\b[^>]*\bvert="(?!horz)/)) out.push('textul vertical din tabele (devine orizontal)');
  if (has(slides, /<a:tableStyleId>/)) out.push('stilul tabelelor (rămâne ca formatare a celulelor)');
  if (has(slides, /<a:(?:lnTlToBr|lnBlToTr)\b[^>]*>(?!\s*<a:noFill)/)) out.push('liniile diagonale din tabele');
  return out;
}

async function pptxLosses(zip: JSZip): Promise<string[]> {
  const [slides, notes, comments, pres] = await Promise.all([
    readParts(zip, /^ppt\/slides\/slide\d+\.xml$/i),
    readParts(zip, /^ppt\/notesSlides\/notesSlide\d+\.xml$/i),
    readParts(zip, /^ppt\/(comments|modernComments)\/[^/]+\.xml$/i),
    readParts(zip, /^ppt\/presentation\.xml$/i),
  ]);
  const out: string[] = [];
  out.push(...(await pptxChartLosses(zip, slides)));
  if (has(slides, /<p:sp\b[^>]*\buseBgFill="(?:1|true)"/)) out.push('umplerea „ca fundalul” a formelor (rămâne culoarea de acum)');
  // Grupurile se refac la salvare; se pierd doar efectele puse pe grupul întreg.
  if (has(slides, /<p:grpSpPr\b[^>]*>(?:(?!<\/p:grpSpPr>)[\s\S])*?<a:effectLst>/)) out.push('efectele aplicate pe grupuri');
  out.push(...pptxShapeLosses(slides));
  // Textul din caseta de note se păstrează; ce e scris în altă parte a paginii de note se pierde.
  const elsewhere = notes.filter(
    (n) =>
      plainText(
        n.xml
          .replace(/<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/g, (sp) => (/<p:ph\b[^>]*\btype="(?:body|sldNum|hdr|ftr|dt)"/.test(sp) ? '' : sp))
          .replace(/<a:fld\b[\s\S]*?<\/a:fld>/g, ''),
        'a:t',
      ) !== '',
  );
  if (elsewhere.length > 0) out.push(`notele vorbitorului (la ${elsewhere.length === 1 ? 'un slide' : counted(elsewhere.length, '', 'slide-uri')[0]})`);
  if (notes.some((n) => hasNoteFormatting(n.xml))) out.push('formatarea notelor vorbitorului');
  if (has(slides, /\bpresetClass="/)) out.push('animațiile');
  if (has(slides, /<a:hlinkClick\b[^>]*\br:id="[^"]+"/)) out.push('linkurile');
  if (has(slides, /<a:(?:videoFile|audioFile)\b|<p14:media\b/)) out.push('sunetul și filmele');
  if (has(slides, /<p:oleObj\b/)) out.push('obiectele încorporate');
  if (comments.length > 0) out.push('comentariile');
  const size = pres[0]?.xml.match(/<p:sldSz\b[^>]*>/)?.[0] ?? '';
  const cx = Number(size.match(/\bcx="(\d+)"/)?.[1]);
  const cy = Number(size.match(/\bcy="(\d+)"/)?.[1]);
  // Orice raport se păstrează; doar laturile în afara limitelor PowerPoint sunt aduse în ele.
  if ([cx, cy].some((v) => v > 0 && (v < SLIDE_EMU_MIN || v > SLIDE_EMU_MAX))) {
    out.push('dimensiunea slide-urilor (e în afara limitelor PowerPoint)');
  }
  return out;
}

/**
 * Desene și forme VML fără imagine: se pierd la salvare (textul din casete rămâne). Liniile
 * orizontale se păstrează, iar graficele și diagramele sunt numărate separat.
 */
function drawnShapes(body: Parts): number {
  let found = 0;
  for (const { xml } of body) {
    for (const [block] of xml.matchAll(/<w:(drawing|pict)>(?:(?!<w:(?:drawing|pict)>)[\s\S])*?<\/w:\1>/g)) {
      const shape = /<wps:wsp\b|<v:(?:shape|rect|roundrect|oval|line|polyline|arc|curve)\b/.test(block);
      if (shape && !/<a:blip\b|<v:imagedata\b|\bo:hr="t|<(?:c|cx):chart\b|<dgm:relIds\b/.test(block)) found += 1;
    }
  }
  return found;
}

async function docxLosses(zip: JSZip): Promise<string[]> {
  const [docs, headers, footers] = await Promise.all([
    readParts(zip, /^word\/document\.xml$/i),
    readParts(zip, /^word\/header\d*\.xml$/i),
    readParts(zip, /^word\/footer\d*\.xml$/i),
  ]);
  // Word writes modern shapes twice (Choice + Fallback).
  const body: Parts = docs.map((d) => ({
    ...d,
    xml: d.xml.replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, ''),
  }));
  // Cele din corpul documentului se scriu înapoi; se pierd doar cele din antet, subsol și note.
  const rels = await readParts(zip, /^word\/_rels\/document\.xml\.rels$/i);
  const inBody = new Set(rels.flatMap((p) => [...p.xml.matchAll(/Target="(?:\/word\/)?(media\/[^"]+)"/g)].map((m) => `word/${m[1]}`)));
  const oldImages = Object.keys(zip.files).filter(
    (n) => /^word\/media\/.*\.(wmf|emf|pict|pct)$/i.test(n) && !inBody.has(n),
  ).length;
  const out: string[] = [];
  out.push(...counted(oldImages, 'o imagine în format vechi (WMF, EMF sau PICT)', 'imagini în format vechi (WMF, EMF sau PICT)'));
  out.push(...counted(count(body, /<c:chart\b|<cx:chart\b/g), 'un grafic', 'grafice'));
  out.push(...counted(drawnShapes(body), 'o formă sau casetă desenată', 'forme și casete desenate'));
  out.push(...counted(count(body, /<dgm:relIds\b/g), 'o diagramă SmartArt', 'diagrame SmartArt'));
  out.push(...counted(count(body, /<w:commentReference\b/g), 'un comentariu', 'comentarii'));
  out.push(...counted(count(body, /<w:(?:footnote|endnote)Reference\b/g), 'o notă de subsol (devine text la final)', 'note de subsol (devin text la final)'));
  out.push(...counted(count(body, /<m:oMath>|<m:oMath\s/g), 'o ecuație', 'ecuații'));
  if (has(body, /<w:(?:ins|del)\s[^>]*w:author=/)) out.push('modificările urmărite');
  const fields = body.flatMap((p) => [
    ...[...p.xml.matchAll(/<w:instrText\b[^>]*>([^<]*)</g)].map((m) => m[1]),
    ...[...p.xml.matchAll(/<w:fldSimple\b[^>]*\bw:instr="([^"]*)"/g)].map((m) => m[1]),
  ]).map((s) => s.trim().split(/\s+/)[0]?.toUpperCase() ?? '');
  if (has(body, /<w:tblpPr\b/)) out.push('poziția liberă a tabelelor (rămân în șirul textului)');
  if (fields.includes('TOC')) out.push('cuprinsul automat (devine text)');
  if (fields.some((f) => /^FORM(CHECKBOX|TEXT|DROPDOWN)$/.test(f)) || has(body, /<w14:checkbox\b/)) {
    out.push('câmpurile de formular');
  }
  const written = (parts: Parts) => new Set(parts.map((p) => plainText(p.xml, 'w:t')).filter(Boolean)).size;
  if (written(headers) > 1 || written(footers) > 1) out.push('anteturile și subsolurile diferite de la o secțiune la alta');
  return out;
}

/** What PatruFoi would drop from this Office file when saving over it, in Romanian. */
export async function listOoxmlLosses(buffer: Buffer, ext: string): Promise<string[]> {
  const zip = await JSZip.loadAsync(buffer);
  switch (ext.toLowerCase()) {
    case '.xlsx':
    case '.xlsm':
      return xlsxLosses(zip);
    case '.pptx':
      return pptxLosses(zip);
    case '.docx':
      return docxLosses(zip);
    default:
      return [];
  }
}

let lastScan: { key: string; losses: string[] } | undefined;

/** Reads the file on disk; an unreadable or non-Office file has nothing to report. */
export async function listFileLosses(filePath: string): Promise<string[]> {
  try {
    const ext = path.extname(filePath);
    if (!/^\.(xlsx|xlsm|pptx|docx)$/i.test(ext)) return [];
    const st = await fs.stat(filePath);
    const key = `${filePath}|${st.mtimeMs}|${st.size}`;
    if (lastScan?.key !== key) {
      lastScan = { key, losses: await listOoxmlLosses(await fs.readFile(filePath), ext) };
    }
    return lastScan.losses;
  } catch {
    return [];
  }
}

/** Ce e doar simplificat pe ecran: cu originalul păstrat nu se pierde și nici nu e „nevăzut”. */
const SHOWN_SIMPLIFIED = /^(detalii ale graficelor|aspectul celulelor|formulele care folosesc)/;

/** Mesajul de la deschidere când salvarea pornește din original: informare, nu pierdere. */
export function keptWarning(losses: string[]): string[] {
  const kept = losses
    .filter((l) => !SHOWN_SIMPLIFIED.test(l) && !SHOWN_IN_SHEETS.test(l))
    .map((l) => l.replace('(vor deveni vizibile)', '(aici se văd)'));
  return kept.length > 0 ? [`Nu se văd în PatruFoi, dar rămân în fișier: ${kept.join(', ')}.`] : [];
}

/**
 * La .docx: ce se vede oricum (note, cuprins, câmpuri, tabele, grafice, comentarii) nu se mai anunță;
 * un grafic care nu se poate desena o spune în chenarul lui.
 */
export function keptDocxWarning(losses: string[]): string[] {
  const hidden = losses
    .filter((l) => !/note? de subsol|^cuprinsul|^poziția|^câmpurile|imagine în format|imagini în format|grafic|comentari/.test(l))
    .map((l) => l.replace(/ \([^)]*\)$/, ''));
  return hidden.length > 0 ? [`Nu se văd în PatruFoi, dar se păstrează în fișier: ${hidden.join(', ')}.`] : [];
}

export function lossWarning(losses: string[]): string[] {
  return losses.length > 0 ? [`La salvare se pierd: ${losses.join(', ')}.`] : [];
}
