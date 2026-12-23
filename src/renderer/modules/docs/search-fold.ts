const COMBINING_MARKS = /[\u0300-\u036f]/g;

/**
 * Fold one UTF-16 code unit: lowercase it, then drop combining diacritics.
 * If either step changes the number of code units the character cannot be
 * folded safely, so the input unit is kept as is. Example: 'İ' (U+0130)
 * lowercases to 'i' + U+0307 (two units), so it is rejected and 'İ' is kept.
 */
function foldCharacter(ch: string): string {
  const lower = ch.toLowerCase();
  if (lower.length !== 1) {
    return ch;
  }
  const base = lower.normalize('NFD').replace(COMBINING_MARKS, '');
  if (base.length === 1) {
    return base;
  }
  return lower;
}

/**
 * Pregătește textul pentru căutare. Cu `caseSensitive === true` întoarce textul neschimbat.
 * Altfel: litere mici și fără diacritice („Peștii” → „pestii”), păstrând exact lungimea textului,
 * ca pozițiile găsite să corespundă caracterelor din document.
 */
export function foldForSearch(text: string, caseSensitive: boolean): string {
  if (caseSensitive) {
    return text;
  }
  let folded = '';
  for (let i = 0; i < text.length; i++) {
    folded += foldCharacter(text[i]);
  }
  return folded;
}
