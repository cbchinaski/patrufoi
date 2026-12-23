/** SUBTOTAL și AGGREGATE: calculele peste valorile rămase după ce s-au scos rândurile ascunse. */

const sum = (v: number[]): number => v.reduce((a, b) => a + b, 0);

function variance(v: number[], sample: boolean): number | null {
  const n = v.length - (sample ? 1 : 0);
  if (n < 1) return null;
  const mean = sum(v) / v.length;
  return sum(v.map((x) => (x - mean) ** 2)) / n;
}

/** Valoarea de la poziția fracționară `at` (de la 0) din lista ordonată. */
function between(sorted: number[], at: number): number {
  const low = Math.floor(at);
  const next = sorted[low + 1];
  return next === undefined ? sorted[low] : sorted[low] + (at - low) * (next - sorted[low]);
}

function percentile(v: number[], p: number, exclusive: boolean): number | null {
  if (v.length === 0 || p < 0 || p > 1) return null;
  const sorted = [...v].sort((a, b) => a - b);
  if (!exclusive) return between(sorted, p * (v.length - 1));
  const at = p * (v.length + 1);
  return at < 1 || at > v.length ? null : between(sorted, at - 1);
}

/** Valoarea cea mai deasă; la egalitate, prima întâlnită. */
function mode(v: number[]): number | null {
  const seen = new Map<number, number>();
  for (const x of v) seen.set(x, (seen.get(x) ?? 0) + 1);
  let best: number | null = null;
  let most = 1;
  for (const [x, n] of seen) if (n > most) [best, most] = [x, n];
  return best;
}

/**
 * Funcția `fn` din SUBTOTAL (1–11) sau AGGREGATE (1–19). `filled` = câte celule nu sunt goale;
 * `k` = al patrulea argument, la 14–19. Un text întors e codul erorii.
 */
export function aggregate(fn: number, v: number[], filled: number, k = NaN): number | string {
  const or = (value: number | null, error: string) => value ?? error;
  const root = (value: number | null) => (value === null ? null : Math.sqrt(value));
  switch (fn) {
    case 1:
      return v.length ? sum(v) / v.length : '#DIV/0!';
    case 2:
      return v.length;
    case 3:
      return filled;
    case 4:
      return v.reduce((a, b) => Math.max(a, b), v.length ? -Infinity : 0);
    case 5:
      return v.reduce((a, b) => Math.min(a, b), v.length ? Infinity : 0);
    case 6:
      return v.length ? v.reduce((a, b) => a * b, 1) : 0;
    case 7:
      return or(root(variance(v, true)), '#DIV/0!');
    case 8:
      return or(root(variance(v, false)), '#DIV/0!');
    case 9:
      return sum(v);
    case 10:
      return or(variance(v, true), '#DIV/0!');
    case 11:
      return or(variance(v, false), '#DIV/0!');
    case 12:
      return or(percentile(v, 0.5, false), '#NUM!');
    case 13:
      return or(mode(v), '#N/A');
    case 14:
    case 15: {
      const at = Math.ceil(k);
      if (!(at >= 1 && at <= v.length)) return '#NUM!';
      const sorted = [...v].sort((a, b) => a - b);
      return sorted[fn === 14 ? v.length - at : at - 1];
    }
    case 16:
      return or(percentile(v, k, false), '#NUM!');
    case 17:
      return or(percentile(v, Math.trunc(k) / 4, false), '#NUM!');
    case 18:
      return or(percentile(v, k, true), '#NUM!');
    case 19:
      return or(percentile(v, Math.trunc(k) / 4, true), '#NUM!');
    default:
      return '#VALUE!';
  }
}
