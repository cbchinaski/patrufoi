/** Numerotarea unui .docx: nivelurile listelor, cu `lvlOverride`, `numStyleLink` și numerotarea din stil. */
import type { DocListLevel } from '../shared/doc-style';
import { attr, kid, parseXmlTree, readParaProps, readRunProps, type DocxStyleSheet, type XmlEl } from './docx-styles';

export const LIST_LEVELS = 6;

export interface ListLevel extends DocListLevel {
  /** Nivelul are retragere proprie; altfel cea a stilului de paragraf rămâne. */
  hasInd: boolean;
  start: number;
  styleId?: string;
}

export interface ListInfo {
  /** Listele cu aceeași definiție abstractă numără împreună. */
  counterKey: string;
  levels: ListLevel[];
  startOverrides: Map<number, number>;
}

const val = (node: XmlEl | undefined) => attr(node, 'w:val');

function readLevel(lvl: XmlEl, sheet: DocxStyleSheet): ListLevel {
  const i = Number(attr(lvl, 'w:ilvl') ?? 0);
  const p = readParaProps(kid(lvl, 'w:pPr'));
  const r = readRunProps(kid(lvl, 'w:rPr'), sheet.theme);
  const fmt = val(kid(lvl, 'w:numFmt')) ?? 'decimal';
  const suff = val(kid(lvl, 'w:suff'));
  const level: ListLevel = {
    fmt,
    text: decode(val(kid(lvl, 'w:lvlText')) ?? ''),
    left: p.left ?? 36 * (i + 1),
    first: p.first ?? -18,
    start: Number(val(kid(lvl, 'w:start')) ?? 1),
    hasInd: p.left !== undefined,
    styleId: val(kid(lvl, 'w:pStyle')),
  };
  if (r.font) level.font = r.font;
  if (r.sizePt) level.sizePt = r.sizePt;
  if (r.color && r.color !== 'auto') level.color = r.color;
  if (r.bold) level.bold = true;
  if (r.italic) level.italic = true;
  if (suff === 'space' || suff === 'nothing') level.suff = suff;
  return level;
}

function decode(raw: string): string {
  return raw
    .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, '&');
}

const fallbackLevel = (i: number): ListLevel => ({
  fmt: 'decimal',
  text: `%${i + 1}.`,
  left: 36 * (i + 1),
  first: -18,
  start: 1,
  hasInd: true,
});

export function parseLists(xml: string | undefined, sheet: DocxStyleSheet): (numId: string | undefined) => ListInfo | undefined {
  const root = kid(parseXmlTree(xml ?? ''), 'w:numbering');
  const abstracts = new Map<string, XmlEl>();
  const nums = new Map<string, XmlEl>();
  for (const node of root?.children ?? []) {
    if (node.name === 'w:abstractNum') abstracts.set(attr(node, 'w:abstractNumId') ?? '', node);
    else if (node.name === 'w:num') nums.set(attr(node, 'w:numId') ?? '', node);
  }
  const cache = new Map<string, ListInfo | undefined>();

  const build = (numId: string, seen: Set<string>): ListInfo | undefined => {
    const num = nums.get(numId);
    if (!num || seen.has(numId)) return undefined;
    seen.add(numId);
    const abstractId = val(kid(num, 'w:abstractNumId')) ?? '';
    const abstract = abstracts.get(abstractId);
    if (!abstract) return undefined;
    let levels: ListLevel[] | undefined;
    let counterKey = abstractId;
    const link = val(kid(abstract, 'w:numStyleLink'));
    if (link) {
      // Definiția stă în stilul de listă, care trimite la altă numerotare.
      const target = [...sheet.elementChain(link)]
        .reverse()
        .map((s) => val(kid(kid(kid(s, 'w:pPr'), 'w:numPr'), 'w:numId')))
        .find(Boolean);
      const linked = target ? build(target, seen) : undefined;
      if (linked) {
        levels = [...linked.levels];
        counterKey = linked.counterKey;
      }
    }
    if (!levels) {
      levels = Array.from({ length: LIST_LEVELS }, (_, i) => fallbackLevel(i));
      for (const lvl of abstract.children.filter((c) => c.name === 'w:lvl')) {
        const i = Number(attr(lvl, 'w:ilvl') ?? 0);
        if (i < LIST_LEVELS) levels[i] = readLevel(lvl, sheet);
      }
    }
    const startOverrides = new Map<number, number>();
    for (const override of num.children.filter((c) => c.name === 'w:lvlOverride')) {
      const i = Number(attr(override, 'w:ilvl') ?? 0);
      if (i >= LIST_LEVELS) continue;
      const own = kid(override, 'w:lvl');
      if (own) levels[i] = readLevel(own, sheet);
      const start = val(kid(override, 'w:startOverride'));
      if (start !== undefined) startOverrides.set(i, Number(start));
    }
    return { counterKey, levels, startOverrides };
  };

  return (numId) => {
    if (!numId || numId === '0') return undefined;
    if (!cache.has(numId)) cache.set(numId, build(numId, new Set()));
    return cache.get(numId);
  };
}

/** Definiția care ajunge în `DocStyle.lists`: fără ce folosește doar citirea. */
export function publicLevels(levels: ListLevel[]): DocListLevel[] {
  return levels.map(({ hasInd: _hasInd, styleId: _styleId, start, ...level }, i) =>
    i > 0 && start !== 1 ? { ...level, start } : level,
  );
}
