/**
 * Curăță căile de fișier DOAR pentru afișare (lista „Fișiere recente” de pe
 * ecranul de start). Calea reală, cea folosită la deschiderea fișierului, nu
 * este atinsă de această funcție.
 *
 * Fișierul nu are niciun import (nici node:path): rulează identic în procesul
 * principal și în interfață (renderer), unde API-urile Node nu există.
 */

/** Prefixul tehnic de cale lungă pentru resurse UNC: `\\?\UNC\` (8 caractere). */
const LONG_PATH_UNC_PREFIX = '\\\\?\\UNC\\';

/** Prefixul tehnic de cale lungă pentru căi locale: `\\?\` (4 caractere). */
const LONG_PATH_PREFIX = '\\\\?\\';

/** Prefixul de resursă UNC fără prefixul tehnic: `\\`. */
const UNC_ROOT = '\\\\';

/** `C:\Users\<nume>` sau `c:\users\<nume>`; doar segmentul cu numele contului. */
const USER_PROFILE_SEGMENT = /^([A-Za-z]:\\users\\)[^\\]+/i;

/** Mască pentru numele contului: ellipsis (U+2026), un singur caracter. */
const ACCOUNT_MASK = '…';

/**
 * Curăță o cale de fișier pentru afișare (nu pentru deschidere):
 * 1. scoate prefixul de cale lungă: `\\?\UNC\server\...` devine `\\server\...`,
 *    iar `\\?\C:\...` devine `C:\...`;
 * 2. ascunde numele contului: `C:\Users\<orice nume>` devine `C:\Users\…`
 *    (litera discului oricare, „Users” fără să conteze majusculele; numele
 *    poate avea spații). Restul căii rămâne neschimbat.
 *
 * Ordinea pașilor este obligatorie: prefixul `\\?\UNC\` se verifică ÎNAINTEA
 * lui `\\?\`, altfel ar fi tăiat greșit și ar lipsi rădăcina `\\`.
 */
export function cleanDisplayPath(filePath: string): string {
  if (typeof filePath !== 'string' || filePath.length === 0) {
    return filePath;
  }

  let cleaned = filePath;

  // Pasul 1: prefixul de cale lungă (UNC înaintea căilor locale).
  if (cleaned.startsWith(LONG_PATH_UNC_PREFIX)) {
    cleaned = UNC_ROOT + cleaned.slice(LONG_PATH_UNC_PREFIX.length);
  } else if (cleaned.startsWith(LONG_PATH_PREFIX)) {
    cleaned = cleaned.slice(LONG_PATH_PREFIX.length);
  }

  // Pasul 2: mascarea numelui contului de Windows din `C:\Users\<nume>`.
  return cleaned.replace(USER_PROFILE_SEGMENT, '$1' + ACCOUNT_MASK);
}
