const CEDILLA_MAP: Record<string, string> = {
  '\u015E': '\u0218', // Ş -> Ș
  '\u015F': '\u0219', // ş -> ș
  '\u0162': '\u021A', // Ţ -> Ț
  '\u0163': '\u021B', // ţ -> ț
};

const CEDILLA_RE = /[\u015E\u015F\u0162\u0163]/g;

export interface RomanianDiacriticDef {
  lower: string;
  upper: string;
  shortcut: string;
  code: string;
}

export const RO_DIACRITICS: readonly RomanianDiacriticDef[] = [
  { lower: 'ă', upper: 'Ă', shortcut: 'Alt+A', code: 'KeyA' },
  { lower: 'â', upper: 'Â', shortcut: 'Alt+Q', code: 'KeyQ' },
  { lower: 'î', upper: 'Î', shortcut: 'Alt+I', code: 'KeyI' },
  { lower: 'ș', upper: 'Ș', shortcut: 'Alt+S', code: 'KeyS' },
  { lower: 'ț', upper: 'Ț', shortcut: 'Alt+T', code: 'KeyT' },
] as const;

export const RO_DIACRITIC_SHORTCUTS: Record<string, { lower: string; upper: string }> =
  Object.fromEntries(RO_DIACRITICS.map((d) => [d.code, { lower: d.lower, upper: d.upper }]));

/** Replace legacy cedilla Romanian letters (Ş/ş/Ţ/ţ) with standard comma-below (Ș/ș/Ț/ț). */
export function fixCedillaDiacritics(input: string): string {
  return input.replace(CEDILLA_RE, (ch) => CEDILLA_MAP[ch] ?? ch);
}

/** Replace legacy cedilla letters and return the fixed string together with replacement count. */
export function fixCedillaDiacriticsWithCount(input: string): { text: string; count: number } {
  let count = 0;
  const text = input.replace(CEDILLA_RE, (ch) => {
    count += 1;
    return CEDILLA_MAP[ch] ?? ch;
  });
  return { text, count };
}
