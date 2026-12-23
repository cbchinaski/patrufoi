/**
 * Așteaptă ca `work` să se termine (cu succes sau cu eroare), dar cel mult `timeoutMs`.
 * Întoarce `true` dacă s-a terminat la timp, `false` dacă a expirat timpul.
 * Folosit la ieșirea din aplicație: scrierile din profil apucă să se încheie, iar ieșirea nu se blochează.
 */
export function settleWithin(work: Promise<unknown>, timeoutMs: number): Promise<boolean> {
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve(false), Math.max(0, timeoutMs));
    work.then(
      () => {
        clearTimeout(timer);
        resolve(true);
      },
      () => {
        clearTimeout(timer);
        resolve(true);
      },
    );
  });
}
