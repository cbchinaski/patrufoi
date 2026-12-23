/** Codurile de eroare Excel (și #CIRC! intern). Un text oarecare care începe cu „#” nu e eroare. */
const FORMULA_ERROR_CODES = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#CIRC!',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#UNKNOWN!',
  '#CONNECT!',
  '#BUSY!',
]);

export function isFormulaErrorValue(value: unknown): value is string {
  return typeof value === 'string' && FORMULA_ERROR_CODES.has(value.trim().toUpperCase());
}
