export const MONTHS = [
  'ianuarie', 'februarie', 'martie', 'aprilie', 'mai', 'iunie',
  'iulie', 'august', 'septembrie', 'octombrie', 'noiembrie', 'decembrie',
];

export const capitalize = (s: string): string => s.charAt(0).toUpperCase() + s.slice(1);

/** „decembrie 2026” */
export const monthYear = (d: Date): string => `${MONTHS[d.getMonth()]} ${d.getFullYear()}`;

/** Anul școlar în curs, de la septembrie la august: „2026–2027”. */
export function schoolYear(d: Date): string {
  const start = d.getMonth() >= 8 ? d.getFullYear() : d.getFullYear() - 1;
  return `${start}–${start + 1}`;
}

/** Ziua de calendar ca număr de zi Excel. */
export function excelSerial(year: number, month: number, day: number): number {
  return Math.round(Date.UTC(year, month, day) / 86_400_000) + 25_569;
}
