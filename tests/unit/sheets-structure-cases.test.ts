import { describe, expect, it } from 'vitest';
import {
  adjustFormulaForStructureChangeIn,
  breakSheetReferences,
  renameSheetInFormulas,
  renameSheetsInFormulas,
  type StructureOp,
} from '../../src/renderer/modules/sheets/sheet-formula-refs';
import cases from '../fixtures/xlsx-structure-cases.json';

type Case = {
  formula: string;
  formulaSheet: string;
  expected: string;
  changedSheet?: string;
  op?: StructureOp;
  rename?: { old: string; new: string };
  remove?: string;
};

function apply(c: Case): string {
  if (c.rename) return renameSheetInFormulas(c.formula, c.rename.old, c.rename.new);
  if (c.remove !== undefined) return breakSheetReferences(c.formula, c.remove);
  return adjustFormulaForStructureChangeIn(c.formula, c.op!, {
    formulaSheetName: c.formulaSheet,
    changedSheetName: c.changedSheet!,
  });
}

describe('cazurile comune cu motorul (xlsx-structure-cases.json)', () => {
  it('are cel puțin 60 de cazuri', () => {
    expect(cases.length).toBeGreaterThanOrEqual(60);
  });

  it.each(cases as Case[])('$formula → $expected', (c) => {
    expect(apply(c)).toBe(c.expected);
  });

  it('referințele 3D nu se mută la rânduri, dar urmează redenumirea', () => {
    const op: StructureOp = { axis: 'row', kind: 'insert', index: 0, count: 1 };
    const ctx = { formulaSheetName: 'Foaie1', changedSheetName: 'Foaie3' };
    expect(adjustFormulaForStructureChangeIn('=SUM(Foaie1:Foaie3!A1)', op, ctx)).toBe(
      '=SUM(Foaie1:Foaie3!A1)',
    );
    expect(renameSheetInFormulas('=SUM(Foaie1:Foaie3!A1)', 'Foaie3', 'Ultima foaie')).toBe(
      "=SUM('Foaie1:Ultima foaie'!A1)",
    );
  });

  it('două foi își pot schimba numele între ele', () => {
    const swap = new Map([
      ['a', 'B'],
      ['b', 'A'],
    ]);
    expect(renameSheetsInFormulas('=A!A1-B!A1', swap)).toBe('=B!A1-A!A1');
  });
});
