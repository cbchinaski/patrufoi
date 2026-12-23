/**
 * Ce pierde mammoth din aspectul unui .docx. Fiecare paragraf și fiecare secvență de text primesc în
 * copia din memorie un semn de carte numerotat; mammoth îl scrie ca `<a id>`, așa că formatarea ajunge
 * exact la blocul ei, fără căutare după text. Semnele noastre se scot apoi din HTML.
 */
import JSZip from 'jszip';
import {
  declarationsToCss,
  flowText,
  fontCss,
  paraCssDeclarations,
  type DocListLevel,
  type DocBandStyle,
  type DocHeadingLevel,
  type DocParaFormat,
  type DocStyle,
  type DocTextStyle,
} from '../shared/doc-style';
import {
  DocxStyleSheet,
  attr,
  findAll,
  kid,
  mergeTabs,
  overPara,
  parseThemeFonts,
  parseXmlTree,
  readParaProps,
  readRunProps,
  type ParaProps,
  type RunProps,
  type XmlEl,
} from './docx-styles';
import { LIST_LEVELS, parseLists, publicLevels, type ListInfo } from './docx-lists';
import { markComments, readComments } from './docx-comments';
import { chartPlaceholders, insertRules, rulePlaceholders, type ChartPlaceholder } from './docx-placeholder';
import { compatibilityMode, resolveTable, type TableCellInfo } from './docx-tables';

/**
 * `generic`: document străin, cu toate stilurile rezolvate. `app`: făcut de PatruFoi, se citește doar
 * formatarea directă și arată ca aplicația. `legacy`: PatruFoi de dinainte, fără font în fișier.
 */
export type DocxFlavor = 'generic' | 'app' | 'legacy';

export const APP_ASPECT_PROPERTY = 'PatruFoiAspect';
const MARK = '_pfm_';
/** Mărimea și fontul lui Word când fișierul nu spune nimic. */
const WORD_FONT = 'Times New Roman';
const WORD_SIZE = 10;

interface RunInfo {
  props: RunProps;
  hasText: boolean;
  /** Are și litere, nu doar rupturi de rând. */
  printable: boolean;
}

interface ParagraphInfo {
  styleId?: string;
  resolved: ParaProps;
  direct: ParaProps;
  /** Semnul de paragraf, rezolvat. */
  mark: RunProps;
  runs: number[];
  styleJc?: string;
  /** Celula în care stă direct paragraful. */
  cell?: TableCellInfo;
  /** Paragraf numerotat: unde începe textul nivelului (pt). */
  textLeft?: number;
  /** `tblInd` (pt) al tabelului celui mai apropiat, dacă e aliniat la stânga și nu plutește. */
  tableIndent?: number;
  list?: ListMembership;
}

interface ListMembership {
  key: string;
  level: number;
  /** Numărul pe care i-l dă Word. */
  number: number;
  /** Doar ce diferă de nivel. */
  left?: number;
  first?: number;
  /** Numerotare din stil pe care mammoth n-o vede: se scrie pe paragraf în copia lui. */
  inject?: string;
}

export interface PreparedDocx {
  /** Copia cu semne, numai pentru mammoth. */
  buffer: Buffer;
  flavor: DocxFlavor;
  docStyle?: DocStyle;
  headerStyle?: DocBandStyle;
  footerStyle?: DocBandStyle;
  finish(html: string): string;
}

async function read(zip: JSZip, name: string): Promise<string | undefined> {
  return zip.file(name)?.async('string');
}

async function detectFlavor(zip: JSZip, stylesXml: string, numberingXml: string | undefined): Promise<DocxFlavor> {
  const [app, custom, core] = await Promise.all([
    read(zip, 'docProps/app.xml'),
    read(zip, 'docProps/custom.xml'),
    read(zip, 'docProps/core.xml'),
  ]);
  if (/<Application>\s*[^<\s]/.test(app ?? '')) return 'generic';
  const sheet = new DocxStyleSheet(stylesXml, {});
  const { r, p } = sheet.docDefaults;
  if (custom?.includes(`name="${APP_ASPECT_PROPERTY}"`)) {
    const untouched = r.font === 'Calibri' && r.sizePt === 11 && p.after === 7 && p.line === 1.15;
    return untouched ? 'app' : 'generic';
  }
  const fromOurLibrary = /<dc:creator>Un-named<\/dc:creator>/.test(core ?? '') && !r.font && !r.sizePt;
  const ourTraits = /<w:lang w:val="ro-RO"/.test(stylesXml) || /<w:lvlText w:val="%1\."/.test(numberingXml ?? '');
  return fromOurLibrary && ourTraits ? 'legacy' : 'generic';
}

function textStyle(r: RunProps, p: ParaProps): DocTextStyle {
  const out: DocTextStyle = {
    font: r.font ?? WORD_FONT,
    sizePt: r.sizePt ?? WORD_SIZE,
    before: p.before ?? 0,
    after: p.after ?? 0,
    line: p.line ?? 1,
    lineRule: p.lineRule ?? 'auto',
  };
  if (r.color && r.color !== 'auto') out.color = r.color;
  if (r.bold) out.bold = true;
  if (r.italic) out.italic = true;
  if (p.autoBefore) out.autoBefore = true;
  if (p.autoAfter) out.autoAfter = true;
  return out;
}

/** Titlurile documentului; unul nedefinit ia aspectul din Scriitor, pe fontul documentului. */
function buildDocStyle(sheet: DocxStyleSheet, derived: Set<DocHeadingLevel>): DocStyle {
  const normal = sheet.paragraphStyle(undefined);
  const base = textStyle(normal.r, normal.p);
  const scale: Record<DocHeadingLevel, number> = { '1': 2, '2': 1.5, '3': 1.2, '4': 1.08, '5': 1.15 };
  const headings: DocStyle['headings'] = {};
  for (const level of ['1', '2', '3', '4', '5'] as const) {
    const id =
      level === '5'
        ? sheet.findByName('subtitle')
        : (sheet.findByName(`heading ${level}`) ?? (level === '1' ? sheet.findByName('title') : undefined));
    if (id) {
      const st = sheet.paragraphStyle(id);
      headings[level] = textStyle(st.r, st.p);
    } else {
      derived.add(level);
      headings[level] = {
        ...base,
        sizePt: Math.round((base.sizePt ?? WORD_SIZE) * scale[level] * 2) / 2,
        ...(level === '5' ? { italic: true } : { bold: true }),
      };
    }
  }
  return { base, headings };
}

/** Pune semnele în XML; ordinea lor e ordinea elementelor din arborele parcurs la rezolvare. */
function markXml(xml: string, paragraphs: ParagraphInfo[]): string {
  let p = 0;
  let r = 0;
  return xml.replace(
    /<w:(p|r)((?:\s(?:"[^"]*"|'[^']*'|[^>"'])*?)?)(\/?)>(\s*<w:pPr>(?:\s*<w:pStyle\b[^>]*\/>)?)?/g,
    (_full, kind: 'p' | 'r', attrs: string, selfClosing: string, pPr: string | undefined) => {
      const index = kind === 'p' ? p++ : r++;
      const mark = `<w:bookmarkStart w:id="${900000 + index}${kind === 'p' ? 0 : 1}" w:name="${MARK}${kind}_${index}"/>`;
      if (kind === 'r') return `${mark}<w:r${attrs}${selfClosing}>${pPr ?? ''}`;
      if (selfClosing) return `<w:p${attrs}>${mark}</w:p>${pPr ?? ''}`;
      const inject = paragraphs[index]?.list?.inject;
      if (inject) return `<w:p${attrs}>${mark}${pPr ? `${pPr}${inject}` : `<w:pPr>${inject}</w:pPr>`}`;
      return `<w:p${attrs}>${mark}${pPr ?? ''}`;
    },
  );
}

const isLineBreak = (c: XmlEl) => c.name === 'w:br' && (attr(c, 'w:type') ?? 'textWrapping') === 'textWrapping';

function isPrintable(run: XmlEl): boolean {
  return run.children.some(
    (c) => (c.name === 'w:t' && c.text.length > 0) || c.name === 'w:sym' || c.name === 'w:tab',
  );
}

interface ResolveContext {
  sheet: DocxStyleSheet;
  flavor: DocxFlavor;
  lists: (numId: string | undefined) => ListInfo | undefined;
  compatMode: number;
}

const isHeadingStyle = (sheet: DocxStyleSheet, styleId: string | undefined) =>
  Boolean(legacyHeadingTag(styleId)) || /^(heading \d|title|subtitle)$/.test(sheet.styleName(styleId));

function collectParagraphs(docXml: string, ctx: ResolveContext) {
  const { sheet, flavor } = ctx;
  const paragraphs: ParagraphInfo[] = [];
  const runs: RunInfo[] = [];
  const cellMap = new Map<XmlEl, TableCellInfo>();
  const listLevels: Record<string, DocListLevel[]> = {};
  const listKeys = new Map<string, string>();
  const counters = new Map<string, number[]>();
  const restarted = new Set<string>();

  const membership = (
    styleId: string | undefined,
    direct: ParaProps,
    style: ParaProps,
  ): ListMembership | undefined => {
    const numId = direct.numId ?? style.numId;
    const info = ctx.lists(numId);
    const fromStyle = direct.numId === undefined;
    if (!info || (fromStyle && isHeadingStyle(sheet, styleId))) return undefined;
    const linked = info.levels.findIndex((l) => l.styleId !== undefined && l.styleId === styleId);
    const level = Math.min(LIST_LEVELS - 1, direct.ilvl ?? style.ilvl ?? Math.max(0, linked));
    const def = info.levels[level];
    // Numerotarea de pe paragraf trece peste stil; cea din stil lasă retragerea stilului.
    const pick = (own: number | undefined, styled: number | undefined, listed: number) =>
      own ?? (fromStyle || !def.hasInd ? (styled ?? listed) : listed);
    const left = pick(direct.left, style.left, def.left);
    const first = pick(direct.first, style.first, def.first);

    const count = counters.get(info.counterKey) ?? [];
    const override = info.startOverrides.get(level);
    if (override !== undefined && !restarted.has(`${numId}:${level}`)) {
      restarted.add(`${numId}:${level}`);
      count[level] = override;
    } else {
      count[level] = count[level] === undefined ? def.start : count[level] + 1;
    }
    count.length = level + 1;
    counters.set(info.counterKey, count);

    const levels = publicLevels(info.levels);
    const signature = JSON.stringify(levels);
    let key = listKeys.get(signature);
    if (!key) {
      key = `L${listKeys.size + 1}`;
      listKeys.set(signature, key);
      listLevels[key] = levels;
    }
    const out: ListMembership = { key, level, number: count[level] };
    if (!approx(left, def.left)) out.left = left;
    if (!approx(first, def.first)) out.first = first;
    if (fromStyle && linked < 0) {
      out.inject = `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr>`;
    }
    return out;
  };

  /** Unde începe textul unui paragraf numerotat; la PatruFoi retragerea directă trece peste listă. */
  const textLeft = (direct: ParaProps, style: ParaProps): number | undefined => {
    const info = ctx.lists(direct.numId ?? style.numId);
    if (!info) return undefined;
    const def = info.levels[Math.min(LIST_LEVELS - 1, direct.ilvl ?? style.ilvl ?? 0)];
    return direct.left ?? (direct.numId === undefined || !def.hasInd ? (style.left ?? def.left) : def.left);
  };

  const walk = (
    node: XmlEl,
    tableIndent: number | undefined,
    para: ParagraphInfo | undefined,
    table: string | null,
    cell: TableCellInfo | undefined,
    parent: string,
  ) => {
    let curPara = para;
    let curTable = table;
    let curCell = cell;
    let curIndent = tableIndent;
    if (node.name === 'w:tbl') {
      const tblPr = kid(node, 'w:tblPr');
      const jc = attr(kid(tblPr, 'w:jc'), 'w:val');
      const ind = Number(attr(kid(tblPr, 'w:tblInd'), 'w:w'));
      curIndent = ind > 0 && !kid(tblPr, 'w:tblpPr') && jc !== 'center' && jc !== 'right' && jc !== 'end' ? ind / 20 : undefined;
      curTable = attr(kid(kid(node, 'w:tblPr'), 'w:tblStyle'), 'w:val') ?? '';
      if (flavor === 'generic') {
        for (const [tc, info] of resolveTable(node, sheet, ctx.compatMode)) cellMap.set(tc, info);
      }
    }
    if (node.name === 'w:tc') curCell = cellMap.get(node);
    if (node.name === 'w:p') {
      const pPr = kid(node, 'w:pPr');
      const styleId = attr(kid(pPr, 'w:pStyle'), 'w:val');
      const direct = readParaProps(pPr);
      const markDirect = readRunProps(kid(pPr, 'w:rPr'), sheet.theme);
      const style = sheet.paragraphStyle(styleId, curTable, curCell?.conditions);
      curPara = {
        styleId,
        direct,
        resolved: flavor === 'generic' ? overPara(style.p, direct) : direct,
        mark: flavor === 'generic' ? { ...style.r, ...markDirect } : markDirect,
        runs: [],
        cell: parent === 'w:tc' || parent === 'w:sdtContent' ? curCell : undefined,
        list: flavor === 'generic' ? membership(styleId, direct, style.p) : undefined,
        tableIndent: curIndent,
      };
      const member = curPara.list;
      curPara.textLeft =
        flavor === 'generic'
          ? member && (member.left ?? listLevels[member.key][member.level].left)
          : textLeft(direct, style.p);
      paragraphs.push(curPara);
    }
    if (node.name === 'w:r') {
      const rPr = kid(node, 'w:rPr');
      const own = readRunProps(rPr, sheet.theme);
      let props = own;
      if (flavor === 'generic') {
        const charStyle = attr(kid(rPr, 'w:rStyle'), 'w:val') ?? sheet.defaultStyleId('character');
        props = {
          ...sheet.paragraphStyle(curPara?.styleId, curTable, curCell?.conditions).r,
          ...sheet.chain(charStyle).r,
          ...own,
        };
      } else if (flavor === 'legacy') {
        // Ca până acum: din stilul paragrafului se iau doar mărimea, culoarea și evidențierea.
        const st = curPara?.styleId ? sheet.chain(curPara.styleId).r : {};
        props = {
          ...(st.sizePt ? { sizePt: st.sizePt } : {}),
          ...(st.color ? { color: st.color } : {}),
          ...(st.highlight ? { highlight: st.highlight } : {}),
          ...own,
        };
      }
      curPara?.runs.push(runs.length);
      const printable = isPrintable(node);
      runs.push({ props, printable, hasText: printable || node.children.some(isLineBreak) });
    }
    for (const c of node.children) walk(c, curIndent, curPara, curTable, curCell, node.name);
  };
  walk(parseXmlTree(docXml), undefined, undefined, null, undefined, '');
  return { paragraphs, runs, listLevels };
}

const BLOCK_TAG = /^(p|h[1-6]|li|pre)$/;
const VOID_TAG = /^(br|img|hr|input|col)$/;

interface Token {
  text: string;
  /** Lipsă la textul dintre etichete. */
  tag?: string;
  closing?: boolean;
  /** Ce se adaugă înaintea, respectiv după token. */
  before?: string;
  after?: string;
  /** Paragraf fără semn mutat în elementul de listă de dinaintea lui. */
  continuation?: boolean;
}

interface Block {
  open: number;
  close: number;
  /** Primul copil care e listă, la elementele de listă. */
  list: number;
  tag: string;
  para?: number;
  inQuote: boolean;
  inLink: boolean;
  /** Lista în care stă un element de listă. */
  parent: number;
  /** Câte liste îl cuprind. */
  depth: number;
  continuation?: boolean;
}

/**
 * Un element de nivel 2 fără părinte de nivel 1 ajunge de la mammoth într-un element gol, pe care
 * editorul l-ar arăta ca bulină în plus. Listele lui urcă în locul părintelui; nivelul din fișier
 * rămâne pe paragraf (`levelOffset`).
 */
function liftOrphanItems(input: Token[]): Token[] {
  let tokens = input;
  const isList = (t: Token | undefined) => Boolean(t && (t.tag === 'ul' || t.tag === 'ol'));
  for (;;) {
    const closeOf = new Map<number, number>();
    const stack: number[] = [];
    tokens.forEach((t, i) => {
      if (!isList(t) && t.tag !== 'li') return;
      if (t.closing) closeOf.set(stack.pop()!, i);
      else stack.push(i);
    });
    const drop = new Set<number>();
    const reopen = new Map<number, Token>();
    let done = 0;
    for (const list of [...closeOf.keys()].sort((a, b) => a - b)) {
      const li = list + 1;
      if (list < done || !isList(tokens[list]) || tokens[li]?.tag !== 'li' || !closeOf.has(li)) continue;
      const liEnd = closeOf.get(li)!;
      // Gol: în el sunt numai liste, una după alta.
      let at = li + 1;
      while (at < liEnd && isList(tokens[at]) && !tokens[at].closing) at = closeOf.get(at)! + 1;
      if (at !== liEnd || liEnd === li + 1) continue;
      const listEnd = closeOf.get(list)!;
      drop.add(list).add(li);
      // Ce urmează după elementul gol își reia lista, după cele ridicate.
      if (liEnd + 1 === listEnd) drop.add(liEnd).add(listEnd);
      else reopen.set(liEnd, { ...tokens[list] });
      done = listEnd;
    }
    if (drop.size === 0) return tokens;
    tokens = tokens.flatMap((t, i) => (drop.has(i) ? [] : [reopen.get(i) ?? t]));
  }
}

interface Element {
  open: Token;
  kids: (Element | Token)[];
  close?: Token;
}

const isElement = (n: Element | Token): n is Element => 'open' in n;
const listTag = (n: Element | Token | undefined): string | undefined => {
  const tag = n && isElement(n) ? n.open.tag : undefined;
  return tag === 'ul' || tag === 'ol' ? tag : undefined;
};

/** Primul semn de paragraf din element, fără listele și tabelele din el. */
function ownParagraph(element: Element, lists = false): number | undefined {
  for (const kid of element.kids) {
    if (!isElement(kid)) continue;
    if (kid.open.tag === 'a') {
      const mark = markRe.exec(kid.open.text);
      if (mark?.[1] === 'p') return Number(mark[2]);
    } else if ((lists || !listTag(kid)) && kid.open.tag !== 'table') {
      const found = ownParagraph(kid, lists);
      if (found !== undefined) return found;
    }
  }
  return undefined;
}

/** Două liste despărțite doar de ce a intrat în prima redevin una, cum le-ar fi dat mammoth fără ele. */
function mergeLists(into: Element, next: Element): void {
  for (const item of next.kids) {
    const last = [...into.kids].reverse().find(isElement);
    if (last && isElement(item) && item.kids.length > 0 && item.kids.every((k) => listTag(k))) {
      for (const sub of item.kids as Element[]) {
        const end = last.kids[last.kids.length - 1];
        if (listTag(end) === sub.open.tag) mergeLists(end as Element, sub);
        else last.kids.push(sub);
      }
    } else into.kids.push(item);
  }
}

/**
 * Word nu are „al doilea paragraf al elementului”: e un paragraf fără numerotare, retras cât textul
 * elementului, ori un tabel cu aceeași retragere. Imediat după un element de listă, intră în el.
 */
function joinListContinuations(tokens: Token[], paragraphs: ParagraphInfo[], sheetHeading: (styleId: string | undefined) => boolean): Token[] {
  const root: Element = { open: { text: '' }, kids: [] };
  const stack = [root];
  for (const token of tokens) {
    const top = stack[stack.length - 1];
    if (!token.tag) top.kids.push(token);
    else if (token.closing) {
      if (stack.length > 1) stack.pop()!.close = token;
    } else if (VOID_TAG.test(token.tag) || token.text.endsWith('/>')) top.kids.push(token);
    else {
      const element: Element = { open: token, kids: [] };
      top.kids.push(element);
      stack.push(element);
    }
  }

  const tableParagraph = (table: Element): number | undefined => {
    for (const kid of table.kids) {
      if (!isElement(kid) || kid.open.tag === 'table') continue;
      const found = kid.open.tag === 'td' || kid.open.tag === 'th' ? ownParagraph(kid, true) : tableParagraph(kid);
      if (found !== undefined) return found;
    }
    return undefined;
  };
  const near = (a: number, b: number) => Math.abs(a - b) <= 1;
  /** Pune blocul în cel mai adânc element deschis al listei, dacă are retragerea textului lui. */
  const attach = (list: Element, block: Element): boolean => {
    const table = block.open.tag === 'table';
    if (!table && block.open.tag !== 'p') return false;
    const index = table ? tableParagraph(block) : ownParagraph(block);
    const info = index === undefined ? undefined : paragraphs[index];
    if (!info) return false;
    if (!table && (info.textLeft !== undefined || sheetHeading(info.styleId) || Math.abs(info.resolved.first ?? 0) > 0.05)) return false;
    const left = table ? info.tableIndent : info.resolved.left;
    if (!left) return false;
    const open: Element[] = [];
    for (let node: Element | Token | undefined = list; listTag(node); ) {
      const item: Element | undefined = [...(node as Element).kids].reverse().find(isElement);
      if (!item) break;
      open.unshift(item);
      node = item.kids[item.kids.length - 1];
    }
    for (const item of open) {
      const marker = ownParagraph(item);
      const text = marker === undefined ? undefined : paragraphs[marker]?.textLeft;
      if (text === undefined || !near(left, text)) continue;
      if (!table) block.open.continuation = true;
      item.kids.push(block);
      return true;
    }
    return false;
  };

  const join = (element: Element): void => {
    for (const kid of element.kids) if (isElement(kid)) join(kid);
    for (let i = 0; i < element.kids.length; i++) {
      const list = element.kids[i] as Element;
      if (!listTag(list)) continue;
      let joined = false;
      for (;;) {
        const next = element.kids[i + 1];
        if (!next || !isElement(next)) break;
        if (joined && listTag(next) === list.open.tag) mergeLists(list, next);
        else if (attach(list, next)) joined = true;
        else break;
        element.kids.splice(i + 1, 1);
      }
    }
  };
  join(root);

  const out: Token[] = [];
  const flat = (node: Element | Token) => {
    if (!isElement(node)) {
      out.push(node);
      return;
    }
    out.push(node.open);
    node.kids.forEach(flat);
    if (node.close) out.push(node.close);
  };
  root.kids.forEach(flat);
  return out;
}

const approx = (a: number | undefined, b: number | undefined) => Math.abs((a ?? 0) - (b ?? 0)) < 0.01;

const same = (a: string | undefined, b: string | undefined) => (a ?? '').toLowerCase() === (b ?? '').toLowerCase();

function legacyHeadingTag(styleId: string | undefined): string | undefined {
  const s = (styleId ?? '').toLowerCase().replace(/[\s_-]+/g, '');
  if (s === 'title' || s === 'maintitle' || s === 'titlu' || s === 'heading1' || s === 'tocheading') return 'h1';
  if (s === 'subtitle' || s === 'subtitlu' || s === 'heading2') return 'h2';
  if (/^heading[3-6]$/.test(s)) return 'h3';
  return undefined;
}

function alignment(jc: string | undefined): string | undefined {
  if (jc === 'both') return 'justify';
  if (jc === 'end') return 'right';
  return jc === 'left' || jc === 'center' || jc === 'right' || jc === 'justify' ? jc : undefined;
}

/** `lineHeight` al butoanelor din Scriitor, din valoarea scrisă în fișier. */
const lineValue = (line: number) => line.toFixed(2).replace(/0$/, '');

/** Spațierea pe care o scrie Scriitorul singur, pe tip de bloc (puncte). */
function automaticSpacing(tag: string, inQuote: boolean): { before?: number; after?: number } {
  if (tag.startsWith('h')) return { before: 12, after: 6 };
  if (tag === 'li') return { after: 4 };
  if (inQuote) return { before: 6, after: 6 };
  return {};
}

interface BlockOutput {
  format: DocParaFormat;
  lineHeight?: string;
  indentLevel?: number;
}

function ownFormat(info: ParagraphInfo, block: Block, flavor: DocxFlavor): BlockOutput {
  // Retragerea unui paragraf rămas în elementul de listă o dă lista.
  const p = block.continuation ? { ...info.direct, left: undefined } : info.direct;
  const out: BlockOutput = { format: {} };
  const auto = automaticSpacing(block.tag, block.inQuote);
  const listOrQuote = block.tag === 'li' || block.inQuote;
  if (p.line !== undefined && (p.lineRule ?? 'auto') === 'auto') {
    // Versiunile vechi scriau 1,15 la orice paragraf obișnuit: nu era o alegere.
    const automatic = flavor === 'legacy' && !block.tag.startsWith('h') && !listOrQuote && approx(p.line, 1.15);
    if (!automatic) out.lineHeight = lineValue(p.line);
  }
  if (flavor === 'app') {
    if (p.before !== undefined && !approx(p.before, auto.before)) out.format.before = p.before;
    if (p.after !== undefined && !approx(p.after, auto.after)) out.format.after = p.after;
  }
  if (!listOrQuote && p.left) {
    const level = (p.left * 20) / 576;
    if (Math.abs(level - Math.round(level)) < 0.01 && level <= 6) out.indentLevel = Math.round(level);
    else if (flavor === 'app') out.format.left = p.left;
  }
  if (!info.runs.length && info.mark.sizePt) out.format.markSize = info.mark.sizePt;
  return out;
}

function foreignFormat(
  info: ParagraphInfo,
  block: Block,
  base: DocTextStyle,
  texts: RunProps[],
  printable: boolean,
): BlockOutput {
  const p = info.resolved;
  const f: DocParaFormat = {};
  if (!approx(p.before, base.before)) f.before = p.before ?? 0;
  if (!approx(p.after, base.after)) f.after = p.after ?? 0;
  if (p.autoBefore && !base.autoBefore) f.autoBefore = true;
  if (p.autoAfter && !base.autoAfter) f.autoAfter = true;
  const rule = p.lineRule ?? 'auto';
  if (!approx(p.line ?? 1, base.line ?? 1) || rule !== (base.lineRule ?? 'auto')) {
    f.line = p.line ?? 1;
    f.lineRule = rule;
  }
  if (p.contextual) f.contextual = true;
  const tabs = mergeTabs(p.tabs);
  if (tabs.length > 0) f.tabs = tabs;
  if (block.tag === 'li' && info.list) {
    // Retragerea o dă nivelul din numerotare; pe paragraf rămâne doar ce diferă.
    f.list = info.list.key;
    if (info.list.left !== undefined) f.left = info.list.left;
    if (info.list.first !== undefined) f.first = info.list.first;
  } else {
    if (p.left && !(block.inQuote && approx(p.left, 36))) f.left = p.left;
    if (p.first) f.first = p.first;
  }
  if (p.right) f.right = p.right;

  const uniform = <K extends 'sizePt' | 'font'>(key: K) => {
    const values = (texts.length > 0 ? texts : [info.mark]).map((r) => r[key]);
    return values.every((v) => v === values[0]) ? values[0] : undefined;
  };
  const size = uniform('sizePt') ?? (texts.length ? undefined : WORD_SIZE);
  // Cu text mai mare rândul crește singur; cu text mai mic, sau fără text, îl ține semnul de paragraf.
  if (size !== undefined && !approx(size, base.sizePt) && (!printable || size < (base.sizePt ?? WORD_SIZE))) {
    f.markSize = size;
  }
  const font = uniform('font');
  if (font && !same(font, base.font)) f.markFont = font;
  // Ce stilul face aldin sau cursiv, dar textul anulează: paragraful iese din stil, secvențele marcate revin.
  if (base.bold && texts.some((r) => !r.bold)) f.noBold = true;
  if (base.italic && texts.some((r) => !r.italic)) f.noItalic = true;
  return { format: f };
}

interface Wrap {
  css: string;
  colorOnly: boolean;
  highlight?: string;
  tags: string[];
}

function runWrap(r: RunProps, base: DocTextStyle | undefined, inLink: boolean): Wrap {
  const css: string[] = [];
  const tags: string[] = [];
  if (r.font && !same(r.font, base?.font)) css.push(`font-family: ${fontCss(r.font).replace(/"/g, "'")}`);
  if (r.sizePt && !(base && approx(r.sizePt, base.sizePt))) css.push(`font-size: ${r.sizePt}pt`);
  let color = r.color === 'auto' ? undefined : r.color;
  if (base) {
    const baseColor = base.color ?? '#000000';
    color = (color ?? '#000000') === baseColor ? undefined : (color ?? '#000000');
    if (r.bold && !base.bold) tags.push('strong');
    if (r.italic && !base.italic) tags.push('em');
  }
  const colorOnly = css.length === 0;
  if (color) css.push(`color: ${color}`);
  if (r.underline && !inLink) tags.push('u');
  return {
    css: css.join('; '),
    colorOnly: colorOnly && !r.highlight && !r.underline,
    highlight: r.highlight || undefined,
    tags,
  };
}

function wrapText(text: string, w: Wrap): string {
  if (!w.css && !w.highlight && w.tags.length === 0) return text;
  let lead = '';
  let trail = '';
  let inner = text;
  if (w.colorOnly) {
    lead = /^\s*/.exec(text)![0];
    trail = text.length > lead.length ? /\s*$/.exec(text)![0] : '';
    inner = text.slice(lead.length, text.length - trail.length);
    if (!inner) return text;
  }
  if (w.css) inner = `<span style="${w.css}">${inner}</span>`;
  if (w.highlight) inner = `<mark data-color="${w.highlight}" style="background-color: ${w.highlight}">${inner}</mark>`;
  for (const tag of w.tags) inner = `<${tag}>${inner}</${tag}>`;
  return lead + inner + trail;
}

function tokenize(html: string): Token[] {
  const out: Token[] = [];
  for (const m of html.matchAll(/<(\/?)([a-zA-Z][\w-]*)(?:\s(?:"[^"]*"|'[^']*'|[^>"'])*)?\/?>|[^<]+|</g)) {
    out.push(m[2] ? { text: m[0], tag: m[2].toLowerCase(), closing: m[1] === '/' } : { text: m[0] });
  }
  return out;
}

interface FinishContext {
  /** Titlurile pe care fișierul nu le definește. */
  derived: Set<DocHeadingLevel>;
  flavor: DocxFlavor;
  docStyle?: DocStyle;
  paragraphs: ParagraphInfo[];
  runs: RunInfo[];
  isHeading: (styleId: string | undefined) => boolean;
  charts: ChartPlaceholder[];
  rules: string[];
  tag?: string;
}

const markRe = new RegExp(`^<a id="[^"]*${MARK}(p|r|fn|en)_(\\d+)">$`);

/** Atributul cu un obiect JSON, pentru o etichetă din HTML. */
const jsonAttr = (name: string, value: unknown) =>
  `${name}='${JSON.stringify(value).replace(/&/g, '&amp;').replace(/'/g, '&#39;')}'`;

const addAttrs = (token: Token, attrs: string) => {
  token.text = token.text.replace(/\/?>$/, ` ${attrs}>`);
};

function applyToHtml(html: string, ctx: FinishContext): string {
  // Căsuțele de formular: editorul n-are unde să le țină, rămân ca semne în text.
  const parsed = tokenize(
    html.replace(/<input\b[^>]*type="checkbox"[^>]*>/g, (tag) => (/\schecked\b/.test(tag) ? '☒' : '☐')),
  );
  const joined = joinListContinuations(parsed, ctx.paragraphs, ctx.isHeading);
  const tokens = ctx.flavor === 'generic' ? liftOrphanItems(joined) : joined;
  const blocks: Block[] = [];
  const open: Block[] = [];
  const texts: { token: number; run: number; block: Block }[] = [];
  let quoteDepth = 0;
  let linkDepth = 0;
  let run: number | undefined;
  const lists: number[] = [];
  /** Cheia paragrafului din fișier, pe tokenul blocului. */
  const sources = new Map<number, string>();
  let breakDiv: number | undefined;
  const tables: { token: number; done: boolean }[] = [];
  const rows: { token: number; done: boolean }[] = [];
  const cells: { token: number; done: boolean }[] = [];

  const tableMark = (info: ParagraphInfo | undefined) => {
    const cell = cells[cells.length - 1];
    if (!info?.cell || !cell || cell.done) return;
    cell.done = true;
    const { format, row, table, colwidth } = info.cell;
    addAttrs(tokens[cell.token], `${jsonAttr('data-pf-cell', format)} colwidth="${colwidth.join(',')}"`);
    const tr = rows[rows.length - 1];
    if (tr && !tr.done) {
      tr.done = true;
      addAttrs(tokens[tr.token], jsonAttr('data-pf-row', row));
    }
    const tbl = tables[tables.length - 1];
    if (tbl && !tbl.done) {
      tbl.done = true;
      addAttrs(tokens[tbl.token], jsonAttr('data-pf-table', table));
    }
  };

  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    const top = open[open.length - 1];
    if (!t.tag) {
      if (run !== undefined && top) texts.push({ token: i, run, block: { ...top, inLink: linkDepth > 0 } });
      continue;
    }
    const mark = !t.closing && t.tag === 'a' ? markRe.exec(t.text) : null;
    if (mark) {
      if (mark[1] === 'r') run = Number(mark[2]);
      else {
        const key = mark[1] === 'p' ? mark[2] : `${mark[1]}.${mark[2]}`;
        const at = breakDiv ?? top?.open;
        if (ctx.tag && at !== undefined && !sources.has(at)) sources.set(at, `data-pf-from="${ctx.tag}-${key}"`);
        if (mark[1] === 'p') {
          if (top) top.para = Number(mark[2]);
          tableMark(ctx.paragraphs[Number(mark[2])]);
        }
        run = undefined;
      }
      t.text = '';
      if (tokens[i + 1]?.tag === 'a' && tokens[i + 1].closing) tokens[++i].text = '';
      continue;
    }
    if (t.tag === 'a') linkDepth += t.closing ? -1 : 1;
    if (t.tag === 'div') breakDiv = !t.closing && t.text.includes('pf-docx-page-break') ? i : undefined;
    const stack =
      t.tag === 'table' ? tables : t.tag === 'tr' ? rows : t.tag === 'td' || t.tag === 'th' ? cells : undefined;
    if (stack) {
      if (t.closing) stack.pop();
      else stack.push({ token: i, done: false });
    }
    if (t.tag === 'ul' || t.tag === 'ol') {
      if (t.closing) lists.pop();
      else lists.push(i);
    }
    if (t.tag === 'blockquote') quoteDepth += t.closing ? -1 : 1;
    // Textul elementului se închide înaintea primului bloc din el.
    if (/^(ul|ol|p|table)$/.test(t.tag) && !t.closing && top?.tag === 'li' && top.list < 0) top.list = i;
    if (!BLOCK_TAG.test(t.tag) || VOID_TAG.test(t.tag)) continue;
    run = undefined;
    if (!t.closing) {
      const block: Block = {
        open: i,
        close: -1,
        list: -1,
        tag: t.tag,
        inQuote: quoteDepth > 0,
        inLink: false,
        parent: t.tag === 'li' ? (lists[lists.length - 1] ?? -1) : -1,
        depth: lists.length,
        continuation: t.continuation,
      };
      blocks.push(block);
      open.push(block);
    } else if (top) {
      top.close = i;
      open.pop();
    }
  }

  const { docStyle, flavor, derived } = ctx;
  const baseFor = (tag: string, inQuote: boolean): DocTextStyle | undefined => {
    if (!docStyle) return undefined;
    if (/^h[1-5]$/.test(tag)) {
      const level = tag[1] as DocHeadingLevel;
      const heading = docStyle.headings[level];
      // Titlu nedefinit în fișier: mărimea din text se păstrează mereu pe text, nu în aspectul presupus.
      return derived.has(level) && heading ? { ...heading, sizePt: undefined } : heading;
    }
    return inQuote ? { ...docStyle.base, italic: true, color: '#475569' } : docStyle.base;
  };
  const tagOf = new Map<number, string>();
  const formatOf = new Map<number, DocParaFormat>();
  /** Numărul așteptat al următorului element, pe listă. */
  const expected = new Map<number, number>();

  for (const block of blocks) {
    const info = block.para === undefined ? undefined : ctx.paragraphs[block.para];
    const source = sources.get(block.open);
    if (!info || block.close < 0 || block.tag === 'pre') {
      // Notele și blocurile de cod primesc doar legătura cu fișierul.
      if (source && block.close >= 0) {
        if (block.tag === 'li') {
          tokens[block.open].after = `<p ${source}>`;
          const end = tokens[block.list >= 0 ? block.list : block.close];
          end.before = `</p>${end.before ?? ''}`;
        } else addAttrs(tokens[block.open], source);
      }
      continue;
    }
    const outTag = block.tag === 'p' ? (legacyHeadingTag(info.styleId) ?? 'p') : block.tag;
    tagOf.set(block.open, outTag);
    const runProps = info.runs.filter((r) => ctx.runs[r].hasText).map((r) => ctx.runs[r].props);
    const printable = info.runs.some((r) => ctx.runs[r].printable);
    const out =
      flavor === 'generic'
        ? foreignFormat(info, block, baseFor(outTag, block.inQuote)!, runProps, printable)
        : ownFormat(info, block, flavor);
    if (block.tag === 'li' && info.list && block.parent >= 0 && tokens[block.parent].tag === 'ol') {
      const next = expected.get(block.parent);
      const { number } = info.list;
      if (next === undefined) {
        if (number !== 1) addAttrs(tokens[block.parent], `start="${number}"`);
      } else if (next !== number) {
        // Numerotarea sare: altă listă în Word, deși mammoth le-a lipit.
        tokens[block.open].before = `</ol><ol${number !== 1 ? ` start="${number}"` : ''}>`;
      }
      expected.set(block.parent, number + 1);
    }

    if (out.format.list && info.list!.level !== block.depth - 1) {
      out.format.levelOffset = info.list!.level - (block.depth - 1);
    }

    formatOf.set(block.open, out.format);
    const decls: string[] = [];
    const data: string[] = source ? [source] : [];
    const align = alignment(flavor === 'app' ? info.direct.jc : info.resolved.jc ?? legacyJc(info, ctx));
    if (align && !(flavor === 'generic' && align === 'left')) decls.push(`text-align: ${align}`);
    if (out.lineHeight) {
      data.push(`data-line-height="${out.lineHeight}"`);
      decls.push(`line-height: ${out.lineHeight}`);
    }
    if (out.indentLevel) {
      data.push(`data-indent="${out.indentLevel}"`);
    }
    const { pageBefore, keepNext, keepLines } = info.resolved;
    const flow = { ...(pageBefore ? { page: true } : {}), ...(keepNext ? { next: true } : {}), ...(keepLines ? { lines: true } : {}) };
    if (flavor === 'generic' && Object.keys(flow).length > 0) data.push(`data-pf-flow="${flowText(flow)}"`);
    if (Object.keys(out.format).length > 0) {
      data.push(`data-pf-para='${JSON.stringify(out.format).replace(/&/g, '&amp;').replace(/'/g, '&#39;')}'`);
      decls.push(declarationsToCss(paraCssDeclarations(out.format)));
    } else if (out.indentLevel) {
      decls.push(`margin-left: ${out.indentLevel * 36}px`);
    }
    const attrs = `${data.length ? ` ${data.join(' ')}` : ''}${decls.length ? ` style="${decls.join('; ')}"` : ''}`;

    const openToken = tokens[block.open];
    if (block.tag === 'li') {
      // Atributele stau pe paragraful din elementul de listă, nu pe element.
      if (attrs) {
        openToken.after = `<p${attrs}>`;
        const end = tokens[block.list >= 0 ? block.list : block.close];
        end.before = `</p>${end.before ?? ''}`;
      }
    } else {
      openToken.text = `<${outTag}${openToken.text.slice(block.tag.length + 1, -1)}${attrs}>`;
      tokens[block.close].text = `</${outTag}>`;
    }
  }

  for (const [at, source] of sources) if (tokens[at].tag === 'div') addAttrs(tokens[at], source);

  // Secvențele vecine cu același aspect primesc o singură îmbrăcare.
  let group: { first: number; last: number; wrap: Wrap; key: string } | undefined;
  const flush = () => {
    if (!group) return;
    let joined = '';
    for (let i = group.first; i <= group.last; i++) {
      joined += tokens[i].text;
      tokens[i].text = '';
    }
    tokens[group.first].text = wrapText(joined, group.wrap);
    group = undefined;
  };
  const adjacent = (from: number, to: number) => {
    for (let i = from + 1; i < to; i++) {
      if (tokens[i].text || tokens[i].before || tokens[i].after) return false;
    }
    return true;
  };
  for (const { token, run: index, block } of texts) {
    const info = ctx.runs[index];
    if (!info || block.tag === 'pre') continue;
    let base = baseFor(tagOf.get(block.open) ?? block.tag, block.inQuote);
    const format = formatOf.get(block.open);
    if (base && format?.noBold) base = { ...base, bold: false };
    if (base && format?.noItalic) base = { ...base, italic: false };
    const wrap = runWrap(info.props, base, block.inLink);
    const key = JSON.stringify(wrap);
    if (group && group.key === key && adjacent(group.last, token)) group.last = token;
    else {
      flush();
      group = { first: token, last: token, wrap, key };
    }
  }
  flush();

  const out = tokens
    .map((t) => `${t.before ?? ''}${t.text}${t.after ?? ''}`)
    .join('')
    .replace(/\uE000PFC(\d+)\uE000/g, (_, n: string) => ctx.charts[Number(n)]?.html ?? '');
  return insertRules(out, ctx.rules);
}

/** La documentele vechi ale aplicației alinierea putea veni și din stilul paragrafului. */
function legacyJc(info: ParagraphInfo, ctx: FinishContext): string | undefined {
  return ctx.flavor === 'legacy' ? info.styleJc : undefined;
}

/** Antetul sau subsolul secțiunii folosite: cel trimis prin `headerReference`, cu moștenire. */
export async function sectionBandXml(zip: JSZip, docXml: string, kind: 'header' | 'footer'): Promise<string | undefined> {
  const sections = [...docXml.matchAll(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)].map((m) => m[0]);
  const rels = (await read(zip, 'word/_rels/document.xml.rels')) ?? '';
  for (let i = sections.length - 1; i >= 0; i--) {
    const refs = [...sections[i].matchAll(new RegExp(`<w:${kind}Reference\\b[^>]*>`, 'g'))].map((m) => m[0]);
    const ref = refs.find((t) => /\bw:type="default"/.test(t)) ?? refs.find((t) => !/\bw:type=/.test(t));
    const id = ref?.match(/\br:id="([^"]+)"/)?.[1];
    if (!id) continue;
    const rel = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0]).find((t) => t.includes(`Id="${id}"`));
    const target = rel?.match(/\bTarget="([^"]+)"/)?.[1];
    if (!target) return undefined;
    return read(zip, target.startsWith('/') ? target.slice(1) : `word/${target.replace(/^\.\//, '')}`);
  }
  return undefined;
}

function bandStyle(xml: string | undefined, sheet: DocxStyleSheet): DocBandStyle | undefined {
  if (!xml) return undefined;
  const paragraphs = findAll(parseXmlTree(xml), 'w:p');
  const hasContent = (n: XmlEl) =>
    findAll(n, 'w:t').some((t) => t.text.trim()) || findAll(n, 'w:instrText').length > 0 || findAll(n, 'w:fldSimple').length > 0;
  const paragraph = paragraphs.find(hasContent);
  if (!paragraph) return undefined;
  const pPr = kid(paragraph, 'w:pPr');
  const styleId = attr(kid(pPr, 'w:pStyle'), 'w:val');
  const style = sheet.paragraphStyle(styleId);
  const jc = alignment(readParaProps(pPr).jc ?? style.p.jc);
  const runs = findAll(paragraph, 'w:r');
  const first = runs.find((r) => kid(r, 'w:t')?.text.trim()) ?? runs[0];
  const rPr = kid(first, 'w:rPr');
  const r: RunProps = {
    ...style.r,
    ...sheet.chain(attr(kid(rPr, 'w:rStyle'), 'w:val')).r,
    ...readRunProps(rPr, sheet.theme),
  };
  const out: DocBandStyle = {
    align: jc === 'center' || jc === 'right' ? jc : 'left',
    font: r.font ?? WORD_FONT,
    sizePt: r.sizePt ?? WORD_SIZE,
  };
  if (r.color && r.color !== 'auto') out.color = r.color;
  return out;
}

/** Semnele paragrafelor din note, ca trimiterea lor să ajungă în editor. */
async function markNotes(zip: JSZip): Promise<void> {
  for (const [kind, name] of [['fn', 'word/footnotes.xml'], ['en', 'word/endnotes.xml']]) {
    const xml = await read(zip, name);
    if (!xml) continue;
    let n = 0;
    zip.file(
      name,
      xml.replace(/<w:p(\s(?:"[^"]*"|'[^']*'|[^>"'])*?)?(\/?)>(\s*<w:pPr>[\s\S]*?<\/w:pPr>)?/g, (all, attrs = '', selfClosing, pPr = '') => {
        const mark = `<w:bookmarkStart w:id="${950000 + n}" w:name="${MARK}${kind}_${n++}"/>`;
        return selfClosing ? all : `<w:p${attrs}>${pPr}${mark}`;
      }),
    );
  }
}

export async function prepareDocxStyles(buffer: Buffer, tag?: string): Promise<PreparedDocx> {
  const plain: PreparedDocx = { buffer, flavor: 'legacy', finish: (html) => html };
  try {
    const zip = await JSZip.loadAsync(buffer);
    const docXml = await read(zip, 'word/document.xml');
    if (!docXml) return plain;
    const [stylesXml, themeXml, numberingXml] = await Promise.all([
      read(zip, 'word/styles.xml'),
      read(zip, 'word/theme/theme1.xml'),
      read(zip, 'word/numbering.xml'),
    ]);
    const flavor = await detectFlavor(zip, stylesXml ?? '', numberingXml);
    const sheet = new DocxStyleSheet(stylesXml ?? '', parseThemeFonts(themeXml));
    const { paragraphs, runs, listLevels } = collectParagraphs(docXml, {
      sheet,
      flavor,
      lists: parseLists(numberingXml, sheet),
      compatMode: compatibilityMode(parseXmlTree((await read(zip, 'word/settings.xml')) ?? '')),
    });
    for (const info of paragraphs) {
      if (flavor === 'legacy' && info.styleId) info.styleJc = sheet.chain(info.styleId).p.jc;
    }
    const derived = new Set<DocHeadingLevel>();
    const docStyle = flavor === 'generic' ? buildDocStyle(sheet, derived) : undefined;
    if (docStyle && Object.keys(listLevels).length > 0) docStyle.lists = listLevels;
    let headerStyle: DocBandStyle | undefined;
    let footerStyle: DocBandStyle | undefined;
    if (flavor === 'generic') {
      headerStyle = bandStyle(await sectionBandXml(zip, docXml, 'header'), sheet);
      footerStyle = bandStyle(await sectionBandXml(zip, docXml, 'footer'), sheet);
    }
    const charts = await chartPlaceholders(zip, markXml(docXml, paragraphs), Boolean(tag));
    const rules = rulePlaceholders(charts.xml);
    // Comentariile se arată doar când salvarea pornește din original, unde rămân.
    const rootIds = tag ? await readComments(zip).then((c) => c.rootIds, () => []) : [];
    const commented = markComments(rules.xml, rootIds).xml;
    zip.file('word/document.xml', commented);
    if (tag) await markNotes(zip);
    return {
      buffer: await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' }),
      flavor,
      docStyle,
      headerStyle,
      footerStyle,
      finish: (html) => applyToHtml(html, { flavor, docStyle, derived, paragraphs, runs, isHeading: (id) => isHeadingStyle(sheet, id), charts: charts.list, rules: rules.list, tag }),
    };
  } catch {
    return plain;
  }
}
