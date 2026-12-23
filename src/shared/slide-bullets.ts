/** Bulina unui element de listă importat, ținută în `data-bu` pe `<li>`. */
export interface SlideBullet {
  /** caracter, număr automat sau imagine */
  k: 'c' | 'n' | 'i';
  /** Caracterul, tipul `buAutoNum` sau imaginea (data URL). */
  v: string;
  /** `buFont` / `buClr` (`#rrggbb`); fără ele, ca primul fragment de text. */
  f?: string;
  col?: string;
  /** `buSzPct` (1 = 100%) sau `buSzPts` (puncte). */
  pct?: number;
  pts?: number;
  /** `marL` și `indent`, în px de planșă. */
  ml?: number;
  ind?: number;
  /** Doar la afișare: mărimea (px), fontul și culoarea primului fragment de text. */
  px?: number;
  tf?: string;
  tc?: string;
}

const SYMBOL_FONT = /^(wingdings|webdings|symbol)/i;

const NUMBER_STYLE: [RegExp, string][] = [
  [/^alphaLc/, 'lower-alpha'],
  [/^alphaUc/, 'upper-alpha'],
  [/^romanLc/, 'lower-roman'],
  [/^romanUc/, 'upper-roman'],
  [/^/, 'decimal'],
];

const cssString = (s: string): string =>
  `'${[...s].map((c) => (/[A-Za-z0-9 .()\-]/.test(c) ? c : `\\${c.codePointAt(0)!.toString(16)} `)).join('')}'`;

const cssFont = (s: string): string => `'${s.replace(/["'<>;\\{}]/g, '')}'`;

/** Declarațiile CSS (variabile) din care se desenează bulina; vezi `li[data-bu]` în globals.css. */
export function bulletCss(b: SlideBullet): string {
  const out: string[] = [];
  const font = b.f || b.tf;
  if (b.k === 'n') {
    const counter = `counter(list-item, ${NUMBER_STYLE.find(([re]) => re.test(b.v))![1]})`;
    const content = /ParenBoth$/.test(b.v)
      ? `'(' ${counter} ')'`
      : /ParenR$/.test(b.v)
        ? `${counter} ')'`
        : /Plain$/.test(b.v)
          ? counter
          : `${counter} '.'`;
    out.push(`--pf-bu: ${content}`);
  } else if (b.k === 'i') {
    out.push(`--pf-bu: '\\a0 '`);
    if (/^data:image\/[\w.+-]+;base64,[A-Za-z0-9+/=]+$/.test(b.v)) out.push(`--pf-bu-img: url(${b.v})`);
  } else {
    // Fonturile de simboluri din Windows își au semnele la U+F0xx.
    const code = b.v.codePointAt(0) ?? 0x2022;
    const shown = font && SYMBOL_FONT.test(font) && code < 0x100 ? String.fromCodePoint(0xf000 + code) : b.v;
    out.push(`--pf-bu: ${cssString(shown)}`);
  }
  if (font) out.push(`--pf-bu-font: ${cssFont(font)}`);
  const color = b.col || b.tc;
  if (color && /^#[0-9a-f]{6}$/i.test(color)) out.push(`--pf-bu-color: ${color}`);
  if (b.px) out.push(`--pf-bu-size: ${Math.round((b.pts ? b.px : b.px * (b.pct ?? 1)) * 10) / 10}px`);
  if (b.ml !== undefined || b.ind !== undefined) {
    out.push(`--pf-bu-mar: ${b.ml ?? 0}px`, `--pf-bu-ind: ${b.ind ?? 0}px`, `--pf-bu-hang: ${Math.max(0, -(b.ind ?? 0))}px`);
  }
  return out.join('; ');
}

export function readBulletData(raw: string | null | undefined): SlideBullet | undefined {
  if (!raw) return undefined;
  try {
    const b = JSON.parse(raw) as SlideBullet;
    return b && (b.k === 'c' || b.k === 'n' || b.k === 'i') && typeof b.v === 'string' ? b : undefined;
  } catch {
    return undefined;
  }
}
