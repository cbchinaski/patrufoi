/** Formatarea condiționată (clasică și x14), stilurile diferențiale și stilurile de tabel din .xlsx. */
import type {
  CellArea,
  CfDataBar,
  CfRule,
  CfStyle,
  CfValue,
} from '../shared/sheet-extras';
import type { SheetBorders, SheetBorderStyle } from '../shared/types';
import { decodeXml, els, type XEl } from './xml-tree';
import { attr, child, children, local, path, sheetColor, truthy, type SheetPalette } from './sheet-extras-color';

export const textOf = (n: XEl | undefined): string =>
  n ? decodeXml(n.kids.map((k) => (typeof k === 'string' ? k : textOf(k))).join('')) : '';

const cellPos = (ref: string): { row: number; col: number } | null => {
  const m = /^\$?([A-Z]{0,3})\$?(\d*)$/i.exec(ref);
  if (!m || (!m[1] && !m[2])) return null;
  let col = 0;
  for (const ch of m[1].toUpperCase()) col = col * 26 + ch.charCodeAt(0) - 64;
  return { row: m[2] ? Number(m[2]) - 1 : -1, col: col - 1 };
};

/** `A1:B5 D:D` → zone; coloanele și rândurile întregi iau limitele foii. */
export function parseRanges(sqref: string): CellArea[] {
  const out: CellArea[] = [];
  for (const part of sqref.trim().split(/\s+/)) {
    const [a, b = a] = part.split(':');
    const from = cellPos(a);
    const to = cellPos(b);
    if (!from || !to) continue;
    out.push({
      minRow: from.row < 0 ? 0 : Math.min(from.row, to.row),
      maxRow: from.row < 0 ? 1_048_575 : Math.max(from.row, to.row),
      minCol: from.col < 0 ? 0 : Math.min(from.col, to.col),
      maxCol: from.col < 0 ? 16_383 : Math.max(from.col, to.col),
    });
  }
  return out;
}

export function readDxf(dxf: XEl, palette: SheetPalette): CfStyle {
  const style: CfStyle = {};
  const font = child(dxf, 'font');
  if (font) {
    const flag = (name: 'b' | 'i' | 'strike') => {
      const n = child(font, name);
      return n ? truthy(attr(n, 'val'), true) : undefined;
    };
    const bold = flag('b');
    const italic = flag('i');
    const strike = flag('strike');
    const u = child(font, 'u');
    if (bold !== undefined) style.bold = bold;
    if (italic !== undefined) style.italic = italic;
    if (strike !== undefined) style.strike = strike;
    if (u) style.underline = attr(u, 'val') !== 'none';
    const color = sheetColor(child(font, 'color'), palette);
    if (color) style.color = color;
  }
  const code = attr(child(dxf, 'numFmt'), 'formatCode');
  if (code) style.numFmtCode = code;
  const pattern = path(dxf, 'fill', 'patternFill');
  if (pattern && attr(pattern, 'patternType') !== 'none') {
    const fg = sheetColor(child(pattern, 'fgColor'), palette);
    const bg = sheetColor(child(pattern, 'bgColor'), palette);
    // În dxf Excel arată `bgColor`, chiar și când umplerea plină are și `fgColor`.
    const fill = bg ?? fg;
    if (fill) style.fill = fill;
  }
  const gradient = children(path(dxf, 'fill', 'gradientFill'), 'stop')[0];
  if (gradient) style.fill = sheetColor(child(gradient, 'color'), palette);
  const border = child(dxf, 'border');
  if (border) {
    const borders: SheetBorders = {};
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const edge = child(border, side);
      const kind = attr(edge, 'style');
      if (kind && kind !== 'none') {
        borders[side] = { style: kind as SheetBorderStyle, color: sheetColor(child(edge, 'color'), palette) };
      }
    }
    if (Object.keys(borders).length) style.borders = borders;
  }
  return style;
}

const cfValue = (n: XEl): CfValue => {
  const val = attr(n, 'val') ?? (child(n, 'f') ? textOf(child(n, 'f')) : undefined);
  return {
    type: attr(n, 'type') ?? 'num',
    ...(val !== undefined ? { val } : {}),
    ...(truthy(attr(n, 'gte'), true) ? {} : { gte: false }),
  };
};

interface X14Bar {
  bar: XEl;
}

function dataBarExtras(bar: XEl, palette: SheetPalette): Partial<CfDataBar> {
  const color = (name: string) => sheetColor(child(bar, name), palette);
  const sameAsPositive = truthy(attr(bar, 'negativeBarColorSameAsPositive'), false);
  const out: Partial<CfDataBar> = {
    extended: true,
    minLength: Number(attr(bar, 'minLength') ?? 0),
    maxLength: Number(attr(bar, 'maxLength') ?? 100),
    gradient: truthy(attr(bar, 'gradient'), true),
    axisPosition: (attr(bar, 'axisPosition') as CfDataBar['axisPosition']) ?? 'automatic',
    rightToLeft: attr(bar, 'direction') === 'rightToLeft',
  };
  if (truthy(attr(bar, 'border'), false)) out.border = color('borderColor');
  if (!sameAsPositive) out.negativeColor = color('negativeFillColor') ?? '#ff0000';
  if (out.border && !truthy(attr(bar, 'negativeBarBorderColorSameAsPositive'), true)) {
    out.negativeBorder = color('negativeBorderColor');
  }
  out.axisColor = color('axisColor') ?? '#000000';
  const values = children(bar, 'cfvo').map(cfValue);
  if (values.length === 2) [out.min, out.max] = values;
  const fill = color('fillColor');
  if (fill) out.color = fill;
  return out;
}

function readRule(
  node: XEl,
  ranges: CellArea[],
  dxfs: CfStyle[],
  palette: SheetPalette,
  x14: Map<string, X14Bar>,
): CfRule | null {
  const type = attr(node, 'type') ?? '';
  const rule: CfRule = {
    ranges,
    type,
    priority: Number(attr(node, 'priority') ?? 1),
    formulas: els(node)
      .filter((c) => local(c.name) === 'formula' || local(c.name) === 'f')
      .map(textOf),
  };
  const num = (name: string) => (attr(node, name) === undefined ? undefined : Number(attr(node, name)));
  if (truthy(attr(node, 'stopIfTrue'), false)) rule.stopIfTrue = true;
  const operator = attr(node, 'operator');
  if (operator) rule.operator = operator;
  const text = attr(node, 'text');
  if (text !== undefined) rule.text = text;
  const timePeriod = attr(node, 'timePeriod');
  if (timePeriod) rule.timePeriod = timePeriod;
  if (num('rank') !== undefined) rule.rank = num('rank');
  if (truthy(attr(node, 'percent'), false)) rule.percent = true;
  if (truthy(attr(node, 'bottom'), false)) rule.bottom = true;
  if (!truthy(attr(node, 'aboveAverage'), true)) rule.aboveAverage = false;
  if (truthy(attr(node, 'equalAverage'), false)) rule.equalAverage = true;
  if (num('stdDev') !== undefined) rule.stdDev = num('stdDev');

  const dxfId = num('dxfId');
  const inline = child(node, 'dxf');
  if (dxfId !== undefined) rule.style = dxfs[dxfId];
  else if (inline) rule.style = readDxf(inline, palette);

  const scale = child(node, 'colorScale');
  if (scale) {
    rule.colorScale = {
      values: children(scale, 'cfvo').map(cfValue),
      colors: children(scale, 'color').map((c) => sheetColor(c, palette) ?? '#ffffff'),
    };
  }
  const bar = child(node, 'dataBar');
  if (bar) {
    const [min, max] = children(bar, 'cfvo').map(cfValue);
    const extId = textOf(children(child(node, 'extLst'), 'ext').map((e) => child(e, 'id')).find(Boolean));
    const extra = x14.get(extId);
    rule.dataBar = {
      min: min ?? { type: 'min' },
      max: max ?? { type: 'max' },
      color: sheetColor(child(bar, 'color'), palette) ?? '#638ec6',
      showValue: truthy(attr(bar, 'showValue'), true),
      minLength: Number(attr(bar, 'minLength') ?? 10),
      maxLength: Number(attr(bar, 'maxLength') ?? 90),
      gradient: true,
      axisPosition: 'none',
      extended: false,
      ...(extra ? dataBarExtras(extra.bar, palette) : {}),
    };
  }
  const icons = child(node, 'iconSet');
  if (icons) {
    const custom = children(icons, 'cfIcon').map((c) => ({
      set: attr(c, 'iconSet') ?? '3TrafficLights1',
      index: Number(attr(c, 'iconId') ?? 0),
    }));
    rule.iconSet = {
      set: attr(icons, 'iconSet') ?? '3TrafficLights1',
      values: children(icons, 'cfvo').map(cfValue),
      showValue: truthy(attr(icons, 'showValue'), true),
      reverse: truthy(attr(icons, 'reverse'), false),
      ...(custom.length ? { custom } : {}),
    };
  }
  return rule;
}

/** Toate regulile unei foi; `root` este `<worksheet>` fără `sheetData`. */
export function readRules(root: XEl, dxfs: CfStyle[], palette: SheetPalette): CfRule[] {
  const x14Formats = children(child(root, 'extLst'), 'ext')
    .flatMap((ext) => children(child(ext, 'conditionalFormattings'), 'conditionalFormatting'));
  const classic = children(root, 'conditionalFormatting');

  const classicIds = new Set<string>();
  for (const format of classic) {
    for (const node of children(format, 'cfRule')) {
      for (const ext of children(child(node, 'extLst'), 'ext')) {
        const id = textOf(child(ext, 'id'));
        if (id) classicIds.add(id);
      }
    }
  }
  const x14 = new Map<string, X14Bar>();
  const alone: { node: XEl; ranges: CellArea[] }[] = [];
  for (const format of x14Formats) {
    const ranges = parseRanges(textOf(child(format, 'sqref')));
    for (const node of children(format, 'cfRule')) {
      const id = attr(node, 'id') ?? '';
      const bar = child(node, 'dataBar');
      if (classicIds.has(id)) {
        if (bar) x14.set(id, { bar });
      } else alone.push({ node, ranges });
    }
  }

  const rules: CfRule[] = [];
  const add = (node: XEl, ranges: CellArea[]) => {
    if (!ranges.length) return;
    const rule = readRule(node, ranges, dxfs, palette, x14);
    if (rule) rules.push(rule);
  };
  for (const format of classic) {
    const ranges = parseRanges(attr(format, 'sqref') ?? '');
    for (const node of children(format, 'cfRule')) add(node, ranges);
  }
  for (const { node, ranges } of alone) {
    add(node, ranges);
    // O bară de date doar x14 are totul în elementul ei.
    const bar = child(node, 'dataBar');
    const last = rules[rules.length - 1];
    if (bar && last?.type === 'dataBar' && last.dataBar) {
      last.dataBar = { ...last.dataBar, color: '#638ec6', ...dataBarExtras(bar, palette) };
    }
  }
  return rules.sort((a, b) => a.priority - b.priority);
}

/** Stilurile de tabel definite în fișier: nume → element → aspect. */
export function readCustomTableStyles(styles: XEl | undefined, dxfs: CfStyle[]): Map<string, Record<string, CfStyle>> {
  const out = new Map<string, Record<string, CfStyle>>();
  for (const style of children(child(styles, 'tableStyles'), 'tableStyle')) {
    const elements: Record<string, CfStyle> = {};
    for (const element of children(style, 'tableStyleElement')) {
      const dxf = dxfs[Number(attr(element, 'dxfId') ?? -1)];
      if (dxf) elements[attr(element, 'type') ?? ''] = dxf;
    }
    out.set(attr(style, 'name') ?? '', elements);
  }
  return out;
}
