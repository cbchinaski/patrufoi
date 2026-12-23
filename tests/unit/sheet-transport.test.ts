import { describe, expect, it } from 'vitest';
import {
  applyStructureChangeToWorkbook,
  cloneCellForCopy,
} from '../../src/renderer/modules/sheets/sheets-engine';
import { buildTransportWorkbook } from '../../src/renderer/modules/sheets/sheet-transport';
import {
  brokenFormulasMessage,
  unreadableLosses,
  unreadableWarnings,
  withSavedRaw,
} from '../../src/shared/sheet-transport';
import { keptWarning } from '../../src/main/ooxml-losses';
import type { SheetWorkbook } from '../../src/shared/types';

const atOpen: SheetWorkbook = {
  title: 't',
  sheets: [
    {
      id: 'sheet-1',
      name: 'Date',
      cells: {
        '0,0': { raw: '10', value: 10 },
        '1,0': { raw: '=SUM(A1, 5)', value: 15 },
        '2,0': { raw: '=2*3', value: 6 },
        // Referință structurată: motorul nostru ține valoarea din fișier.
        '3,0': { raw: '=SUM(Vanzari[Pret])', value: 77 },
      },
    },
    { id: 'sheet-2', name: 'Total', cells: { '0,0': { raw: '=Date!A2', value: 15 } } },
  ],
};

function edited(cells: SheetWorkbook['sheets'][number]['cells']): SheetWorkbook {
  return {
    ...atOpen,
    sheets: [{ ...atOpen.sheets[0], cells: { ...atOpen.sheets[0].cells, ...cells } }, atOpen.sheets[1]],
  };
}

describe('modelul de transport', () => {
  it('pune `saveRaw` și lasă `raw` neatins', () => {
    const cells = buildTransportWorkbook(atOpen, atOpen).sheets[0].cells;
    expect(cells['1,0']).toEqual({ raw: '=SUM(A1, 5)', saveRaw: '=SUM(A1,5)', value: 15 });
    expect(cells['2,0']).toEqual({ raw: '=2*3', value: 6 });
    expect(cells['3,0']).toEqual({ raw: '=SUM(Vanzari[Pret])', value: 77 });
  });

  it('`valueChanged` doar la formulele neschimbate cu alt rezultat, și între foi', () => {
    const out = buildTransportWorkbook(edited({ '0,0': { raw: '20', value: 20 } }), atOpen);
    expect(out.sheets[0].cells['1,0']).toMatchObject({ value: 25, valueChanged: true });
    expect(out.sheets[0].cells['2,0'].valueChanged).toBeUndefined();
    expect(out.sheets[1].cells['0,0']).toMatchObject({ value: 25, valueChanged: true });
    // Formula rescrisă de om nu e „neschimbată”.
    const rewritten = buildTransportWorkbook(edited({ '2,0': { raw: '=2*4' } }), atOpen);
    expect(rewritten.sheets[0].cells['2,0']).toEqual({ raw: '=2*4', value: 8 });
    // Fără original nu există bază de comparație.
    const noBase = buildTransportWorkbook(edited({ '0,0': { raw: '20' } }));
    expect(noBase.sheets[0].cells['1,0'].valueChanged).toBeUndefined();
  });

  it('pentru `xlsx write`, `raw` primește `saveRaw`, iar câmpurile de transport dispar', () => {
    const plain = withSavedRaw(buildTransportWorkbook(edited({ '0,0': { raw: '20' } }), atOpen));
    expect(plain.sheets[0].cells['1,0']).toEqual({ raw: '=SUM(A1,5)', value: 25 });
  });

  it('inserarea și ștergerea se trec în listă doar pe foaia atinsă, în ordine', () => {
    const first = { axis: 'row', kind: 'insert', index: 0, count: 2 } as const;
    const second = { axis: 'col', kind: 'delete', index: 1, count: 1 } as const;
    const once = applyStructureChangeToWorkbook(atOpen.sheets, 0, first);
    const twice = applyStructureChangeToWorkbook(once, 0, second);
    expect(twice.map((s) => s.structureOps)).toEqual([[first, second], undefined]);
    expect(twice.map((s) => s.structureEdited)).toEqual([undefined, undefined]);
    // Instantaneele de Undo și Redo rămân cum erau, iar copia de recuperare (JSON) duce lista.
    expect(atOpen.sheets[0].structureOps).toBeUndefined();
    expect(once[0].structureOps).toEqual([first]);
    expect(JSON.parse(JSON.stringify(twice))[0].structureOps).toEqual([first, second]);
  });

  it('o copie veche cu `structureEdited` fără listă nu primește listă parțială', () => {
    const legacy = { ...atOpen.sheets[0], structureEdited: true as const };
    const [next] = applyStructureChangeToWorkbook([legacy], 0, { axis: 'row', kind: 'insert', index: 0, count: 1 });
    expect(next.structureEdited).toBe(true);
    expect(next.structureOps).toBeUndefined();
  });
});

describe('transportul după mutări de structură și de foi', () => {
  const moved = (op: Parameters<typeof applyStructureChangeToWorkbook>[2], idx = 0) => ({
    ...atOpen,
    sheets: applyStructureChangeToWorkbook(atOpen.sheets, idx, op),
  });

  it('formula mutată fără alt rezultat nu e marcată; cu alt rezultat este', () => {
    const inserted = moved({ axis: 'row', kind: 'insert', index: 0, count: 1 });
    const out = buildTransportWorkbook(inserted, atOpen);
    expect(out.sheets[0].cells['2,0']).toMatchObject({ raw: '=SUM(A2, 5)', value: 15 });
    expect(out.sheets[0].cells['2,0'].valueChanged).toBeUndefined();
    expect(out.sheets[1].cells['0,0']).toEqual({ raw: '=Date!A3', value: 15 });

    // Rândul cu 10 dispare: =Date!A2 devine =Date!A1 și suma se schimbă.
    const deleted = buildTransportWorkbook(moved({ axis: 'row', kind: 'delete', index: 0, count: 1 }), atOpen);
    expect(deleted.sheets[0].cells['0,0']).toMatchObject({ raw: '=SUM(#REF!, 5)' });
    expect(deleted.sheets[0].cells['0,0'].valueChanged).toBe(true);
    expect(deleted.sheets[1].cells['0,0']).toMatchObject({ raw: '=Date!A1', valueChanged: true });
    expect(deleted.sheets[0].cells['1,0'].valueChanged).toBeUndefined();
  });

  it('celula de dedesubt nu e comparată cu alta de la aceeași adresă', () => {
    const inserted = moved({ axis: 'row', kind: 'insert', index: 2, count: 1 });
    // La adresa A4 a ajuns formula din A3 (=2*3), neschimbată.
    const out = buildTransportWorkbook(inserted, atOpen);
    expect(out.sheets[0].cells['3,0']).toEqual({ raw: '=2*3', value: 6 });
  });

  it('formula cu referință structurată își păstrează valoarea din fișier când se mută', () => {
    const inserted = moved({ axis: 'row', kind: 'insert', index: 0, count: 1 });
    expect(inserted.sheets[0].cells['4,0']).toEqual({ raw: '=SUM(Vanzari[Pret])', value: 77 });
    expect(buildTransportWorkbook(inserted, atOpen).sheets[0].cells['4,0'].valueChanged).toBeUndefined();
  });

  it('foaia redenumită și mutată: formula neschimbată ca rezultat nu e marcată', () => {
    const renamed: SheetWorkbook = {
      ...atOpen,
      sheets: [
        { ...atOpen.sheets[0], name: 'Intrări' },
        { ...atOpen.sheets[1], cells: { '0,0': { raw: '=Intrări!A2', value: 15 } } },
      ],
    };
    expect(buildTransportWorkbook(renamed, atOpen).sheets[1].cells['0,0'].valueChanged).toBeUndefined();

    const removed: SheetWorkbook = {
      ...atOpen,
      sheets: [{ ...atOpen.sheets[1], cells: { '0,0': { raw: '=#REF!' } } }],
    };
    expect(buildTransportWorkbook(removed, atOpen).sheets[0].cells['0,0'].valueChanged).toBe(true);
  });
});

describe('avertismentul de la deschidere cu originalul păstrat', () => {
  it('spune ce rămâne în fișier și lasă deoparte ce e doar simplificat', () => {
    expect(
      keptWarning([
        'o imagine',
        'detalii ale graficelor (axe)',
        'ascunderea foilor (vor deveni vizibile)',
        'formulele care folosesc tabele sau nume definite (rămân doar valorile)',
        'aspectul celulelor (chenarele diagonale)',
      ]),
    ).toEqual([
      // Imaginile se desenează acum în Tabel, deci nu mai sunt anunțate ca nevăzute.
      'Nu se văd în PatruFoi, dar rămân în fișier: ascunderea foilor (aici se văd).',
    ]);
    expect(keptWarning(['aspectul celulelor (chenarele diagonale)'])).toEqual([]);
    expect(keptWarning([])).toEqual([]);
  });
});

describe('formule greșite și foi necitite', () => {
  const ref = (cell: string, sheet = 'A') => ({ sheet, cell });

  it('mesajul numește celulele, cu foaia doar când nu e cea activă', () => {
    expect(brokenFormulasMessage([], 0, 'A')).toBeNull();
    expect(brokenFormulasMessage(undefined, undefined, 'A')).toBeNull();
    expect(brokenFormulasMessage([ref('B2')], 1, 'A')).toBe(
      'Salvat. Formula din B2 e greșită și a rămas ca text.',
    );
    expect(brokenFormulasMessage([ref('B2'), ref('C3', 'Note')], 2, 'A')).toBe(
      'Salvat. Formulele din B2 și C3 (foaia „Note”) sunt greșite și au rămas ca text.',
    );
    const six = ['B2', 'C3', 'D4', 'E5', 'F6', 'G7'].map((c) => ref(c));
    expect(brokenFormulasMessage(six, 6, 'A')).toBe(
      'Salvat. Formulele din B2, C3 și încă 4 sunt greșite și au rămas ca text.',
    );
  });

  it('foaia necitită e anunțată la deschidere și trecută la pierderi', () => {
    const sheets = [
      { id: 'sheet-1', name: 'A', cells: {} },
      { id: 'sheet-2', name: 'Note', cells: {}, unreadable: true as const },
    ];
    expect(unreadableWarnings(sheets)).toEqual([
      'Foaia «Note» nu a putut fi citită și apare goală. Rămâne neschimbată în fișier.',
    ]);
    expect(unreadableLosses(sheets)).toEqual(['foaia «Note», care nu a putut fi citită']);
  });

  it('un text care începe cu `=` rămâne text la transport, la inserare de rânduri și la copiere', () => {
    const cell = { raw: '=SUM(A1', isText: true };
    const sheet = { id: 'sheet-1', name: 'A', cells: { '1,0': cell } };
    expect(buildTransportWorkbook({ title: 't', sheets: [sheet] }).sheets[0].cells['1,0']).toBe(cell);
    expect(cloneCellForCopy(cell, 3, 0)).toEqual(cell);
    const moved = applyStructureChangeToWorkbook([sheet], 0, { axis: 'row', kind: 'insert', index: 0, count: 1 });
    expect(moved[0].cells['2,0']).toEqual(cell);
  });
});
