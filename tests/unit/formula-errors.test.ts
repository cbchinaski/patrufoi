import { describe, expect, it } from 'vitest';
import { isFormulaErrorValue } from '../../src/renderer/modules/sheets/formula-errors';

describe('isFormulaErrorValue', () => {
  it('recunoaște codurile de eroare Excel, indiferent de majuscule și spații', () => {
    for (const v of ['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#NULL!', '#CIRC!', ' #n/a ', '#value!']) {
      expect(isFormulaErrorValue(v)).toBe(true);
    }
  });

  it('textul care doar începe cu „#” nu e eroare (se afișează normal, intră în grafice)', () => {
    for (const v of ['#tema 3', '#1 elev', '#', '#VALUE', '#N/A!', 'VALUE!', '']) {
      expect(isFormulaErrorValue(v)).toBe(false);
    }
  });

  it('valorile care nu sunt text nu sunt erori', () => {
    for (const v of [0, 42, true, null, undefined]) {
      expect(isFormulaErrorValue(v)).toBe(false);
    }
  });
});
