/** Culorile din SpreadsheetML și DrawingML, rezolvate la #rrggbb. */
import { els, getAttr, kidOf, type XEl } from './xml-tree';

export const local = (name: string) => name.slice(name.indexOf(':') + 1);
export const child = (n: XEl | undefined, name: string): XEl | undefined =>
  els(n).find((c) => local(c.name) === name);
export const children = (n: XEl | undefined, name: string): XEl[] =>
  els(n).filter((c) => local(c.name) === name);
export const path = (n: XEl | undefined, ...names: string[]): XEl | undefined =>
  names.reduce<XEl | undefined>((at, name) => child(at, name), n);
export const attr = getAttr;
export { kidOf };

export const truthy = (v: string | undefined, fallback: boolean) =>
  v === undefined ? fallback : v !== '0' && v !== 'false';

const INDEXED =
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(
    ' ',
  );

export const DEFAULT_THEME = [
  '#ffffff', '#000000', '#eeece1', '#1f497d', '#4f81bd', '#c0504d', '#9bbb59', '#8064a2',
  '#4bacc6', '#f79646', '#0000ff', '#800080',
];

/** Ordinea indicilor din styles.xml: lt1, dk1, lt2, dk2, accent1–6, linkuri. */
const SCHEME = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const ALIAS: Record<string, string> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };

export function readTheme(root: XEl | undefined): string[] {
  const scheme = path(root && els(root)[0], 'themeElements', 'clrScheme');
  return SCHEME.map((name, i) => {
    const color = els(child(scheme, name))[0];
    const hex = attr(color, local(color?.name ?? '') === 'sysClr' ? 'lastClr' : 'val');
    return hex ? `#${hex.toLowerCase()}` : DEFAULT_THEME[i];
  });
}

const channels = (hex: string) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
export const rgbHex = (rgb: number[]) =>
  `#${rgb.map((v) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0')).join('')}`;

function toHsl(hex: string): [number, number, number] {
  const [r, g, b] = channels(hex);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  const d = max - min;
  if (d === 0) return [0, 0, l];
  const s = d / (1 - Math.abs(2 * l - 1));
  const h = max === r ? (((g - b) / d) % 6 + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h, s, l];
}

function fromHsl(h: number, s: number, l: number): string {
  const c = (1 - Math.abs(2 * l - 1)) * s;
  const x = c * (1 - Math.abs((h % 2) - 1));
  const m = l - c / 2;
  const base = [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][Math.floor(h) % 6];
  return rgbHex(base.map((v) => v + m));
}

/** Nuanța din Excel: luminozitatea urcă spre alb sau coboară spre negru. */
export function tint(hex: string, amount: number): string {
  if (!amount) return hex;
  const [h, s, l] = toHsl(hex);
  return fromHsl(h, s, Math.min(1, Math.max(0, amount < 0 ? l * (1 + amount) : l * (1 - amount) + amount)));
}

export interface SheetPalette {
  theme: string[];
  indexed: string[];
}

export function makePalette(theme: string[], styles: XEl | undefined): SheetPalette {
  const indexed = INDEXED.map((h) => `#${h.toLowerCase()}`);
  const own = children(path(styles, 'colors', 'indexedColors'), 'rgbColor');
  own.forEach((c, i) => {
    const rgb = attr(c, 'rgb');
    if (rgb && i < indexed.length) indexed[i] = `#${rgb.slice(-6).toLowerCase()}`;
  });
  return { theme, indexed };
}

/** Un `<color>`, `<fgColor>`, `<bgColor>` din SpreadsheetML; `auto` și culorile de sistem lipsesc. */
export function sheetColor(n: XEl | undefined, palette: SheetPalette): string | undefined {
  if (!n || truthy(attr(n, 'auto'), false)) return undefined;
  const rgb = attr(n, 'rgb');
  const theme = attr(n, 'theme');
  const indexed = attr(n, 'indexed');
  const base = rgb
    ? `#${rgb.slice(-6).toLowerCase()}`
    : theme !== undefined
      ? palette.theme[Number(theme)]
      : indexed !== undefined
        ? palette.indexed[Number(indexed)]
        : undefined;
  return base && tint(base, Number(attr(n, 'tint') ?? 0));
}

const PRESET: Record<string, string> = {
  black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff',
  yellow: '#ffff00', gray: '#808080', orange: '#ffa500',
};

/** O culoare DrawingML (`a:srgbClr`, `a:schemeClr`, …) cu modificatorii ei. */
export function drawingColor(
  n: XEl | undefined,
  palette: SheetPalette,
  placeholder?: string,
): string | undefined {
  if (!n) return undefined;
  const kind = local(n.name);
  const val = attr(n, 'val') ?? '';
  let hex: string | undefined;
  if (kind === 'srgbClr') hex = `#${val.toLowerCase()}`;
  else if (kind === 'sysClr') hex = `#${(attr(n, 'lastClr') ?? (val === 'window' ? 'ffffff' : '000000')).toLowerCase()}`;
  else if (kind === 'prstClr') hex = PRESET[val];
  else if (kind === 'schemeClr') hex = val === 'phClr' ? placeholder : palette.theme[SCHEME.indexOf(ALIAS[val] ?? val)];
  if (!hex) return undefined;
  for (const mod of els(n)) {
    const v = Number(attr(mod, 'val') ?? 0) / 100000;
    const name = local(mod.name);
    const [h, s, l] = toHsl(hex);
    if (name === 'lumMod') hex = fromHsl(h, s, Math.min(1, l * v));
    else if (name === 'lumOff') hex = fromHsl(h, s, Math.min(1, l + v));
    else if (name === 'shade') hex = rgbHex(channels(hex).map((c) => c * v));
    else if (name === 'tint') hex = rgbHex(channels(hex).map((c) => c * v + (1 - v)));
  }
  return hex;
}
