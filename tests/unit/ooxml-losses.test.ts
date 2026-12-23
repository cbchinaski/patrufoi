import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { exportDocToDocx } from '../../src/main/docx-io';
import { listFileLosses, listOoxmlLosses, lossWarning } from '../../src/main/ooxml-losses';
import { exportSlidesToPptx } from '../../src/main/pptx-io';
import type { SlideDeck } from '../../src/shared/types';

async function losses(ext: string, parts: Record<string, string>): Promise<string[]> {
  const zip = new JSZip();
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml);
  return listOoxmlLosses(await zip.generateAsync({ type: 'nodebuffer' }), ext);
}

describe('ooxml-losses: what a save would drop from the original file (V094 A5)', () => {
  it('names the losses of an .xlsx file', async () => {
    expect(
      await losses('.xlsx', {
        'xl/workbook.xml':
          '<workbook><sheets><sheet name="A" state="hidden"/></sheets><definedNames><definedName name="Zona">A!$A$1</definedName></definedNames></workbook>',
        'xl/worksheets/sheet1.xml':
          '<worksheet><sheetData><row r="1" ht="40" customHeight="1"/></sheetData><conditionalFormatting/><dataValidations count="1"><dataValidation/></dataValidations></worksheet>',
        'xl/drawings/drawing1.xml': '<xdr:wsDr><xdr:pic><a/></xdr:pic><xdr:pic/><xdr:sp macro=""/></xdr:wsDr>',
        'xl/charts/chart1.xml': '<c:chart><c:barChart/></c:chart>',
        'xl/charts/chart2.xml': '<c:chart><c:radarChart/></c:chart>',
        'xl/pivotTables/pivotTable1.xml': '<p/>',
        'xl/styles.xml':
          '<styleSheet><fonts count="2"><font><sz val="11"/></font><font><sz val="20"/></font></fonts><borders><border><left style="thin"/></border></borders><cellXfs><xf><alignment wrapText="1"/></xf></cellXfs></styleSheet>',
      }),
    ).toEqual([
      '2 imagini',
      'o formă sau casetă de text',
      'un grafic',
      'un tabel pivot',
      'formatarea condiționată',
      'listele și regulile de validare',
      'ascunderea foilor (vor deveni vizibile)',
      'numele definite pentru zone de celule',
    ]);
  });

  it('announces formulas that will be kept only as values', async () => {
    const said = 'formulele care folosesc tabele sau nume definite (rămân doar valorile)';
    const of = async (formula: string, names = '<definedName name="Cota">A!$B$1</definedName>') =>
      (
        await losses('.xlsx', {
          'xl/workbook.xml': `<workbook><definedNames>${names}</definedNames></workbook>`,
          'xl/worksheets/sheet1.xml': `<worksheet><sheetData><row><c><f>${formula}</f></c></row></sheetData></worksheet>`,
        })
      ).includes(said);
    for (const f of ['SUM(Tabel1[Preț])', '[@Preț]*2', 'A1*COTA']) expect(await of(f), f).toBe(true);
    for (const f of ['SUM(A1:A3)', '[1]Foaie1!A1', "'[1]Foaie mare'!A1", 'A1&amp;&quot;cota&quot;', 'A1*Cota2']) {
      expect(await of(f), f).toBe(false);
    }
    expect(await of('A1+1', '<definedName name="_xlnm.Print_Area">A!$A$1</definedName>')).toBe(false);
  });

  it('names only the cell looks that are still lost in .xlsx', async () => {
    const styles = (xfs: string) =>
      '<styleSheet><fonts><font><sz val="11"/></font><font><u val="double"/></font></fonts>' +
      '<fills><fill/><fill><gradientFill/></fill></fills>' +
      '<borders><border/><border diagonalUp="1"><left style="thin"/><diagonal style="thin"/></border></borders>' +
      `<cellStyleXfs><xf><alignment indent="1"/></xf></cellStyleXfs><cellXfs>${xfs}</cellXfs>` +
      '<dxfs><dxf><alignment textRotation="90"/></dxf></dxfs></styleSheet>';
    // Neaplicate niciunei celule: nimic de anunțat.
    expect(await losses('.xlsx', { 'xl/styles.xml': styles('<xf fontId="0" borderId="0"/>') })).toEqual([]);
    expect(
      await losses('.xlsx', {
        'xl/styles.xml': styles('<xf fontId="1" fillId="1" borderId="1"/>'),
        'xl/sharedStrings.xml': '<sst><si><r><t>a</t></r><r><rPr><b/></rPr><t>b</t></r></si></sst>',
      }),
    ).toEqual([
      'aspectul celulelor (indicii, exponenții și sublinierea dublă, chenarele diagonale, umplerile cu degrade sau model, formatările diferite din aceeași celulă)',
    ]);
    for (const alignment of [
      'horizontal="fill"',
      'horizontal="justify"',
      'horizontal="centerContinuous"',
      'horizontal="distributed"',
      'vertical="justify"',
      'vertical="distributed"',
      'indent="2"',
      'textRotation="45"',
      'shrinkToFit="1"',
    ]) {
      expect(
        await losses('.xlsx', { 'xl/styles.xml': styles(`<xf fontId="0"><alignment ${alignment}/></xf>`) }),
        alignment,
      ).toEqual(['aspectul celulelor (alinieri speciale: rotire, indentare, micșorare, distribuire)']);
    }
    expect(
      await losses('.xlsx', {
        'xl/styles.xml': styles('<xf><alignment horizontal="center" vertical="top" indent="0" textRotation="0"/></xf>'),
      }),
    ).toEqual([]);
  });

  it('is silent about what PatruFoi keeps in .xlsx', async () => {
    expect(
      await losses('.xlsx', {
        'xl/workbook.xml':
          '<workbook><definedNames><definedName name="_xlnm.Print_Area">A!$A$1</definedName></definedNames></workbook>',
        'xl/worksheets/sheet1.xml': '<worksheet><cols><col min="1" max="1" width="20" customWidth="1"/></cols><sheetData><row r="1" ht="40" customHeight="1"/></sheetData><mergeCells><mergeCell ref="A1:B1"/></mergeCells></worksheet>',
        'xl/charts/chart1.xml': '<c:chart><c:pieChart/></c:chart>',
        'xl/styles.xml':
          '<styleSheet><fonts><font><sz val="11"/></font><font><b/><sz val="11"/></font></fonts><borders><border><left/></border></borders><cellXfs><xf><alignment wrapText="1" vertical="top"/></xf></cellXfs></styleSheet>',
      }),
    ).toEqual([]);
  });

  it('counts only the charts that cannot be kept (V094 D3)', async () => {
    const line = (grouping: string) => `<c:plotArea><c:lineChart><c:grouping val="${grouping}"/></c:lineChart></c:plotArea>`;
    const scatter = (spPr: string) =>
      `<c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:marker><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:marker>${spPr}<c:yVal><c:f>A!B2</c:f></c:yVal></c:ser></c:scatterChart></c:plotArea>`;
    const kept = [
      '<c:areaChart/>',
      '<c:doughnutChart/>',
      line('standard'),
      scatter('<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>'),
    ];
    const lost = [
      '<c:bar3DChart/>',
      '<c:barChart/><c:lineChart/>',
      line('percentStacked'),
      scatter(''),
    ];
    const parts = (list: string[]) =>
      Object.fromEntries(list.map((body, i) => [`xl/charts/chart${i + 1}.xml`, `<c:chart>${body}</c:chart>`]));
    expect(await losses('.xlsx', parts(kept))).toEqual([]);
    expect(await losses('.xlsx', parts(lost))).toEqual(['4 grafice']);
  });

  describe('charts (V094 D3-R1)', () => {
    const num = (f: string) => `<c:numRef><c:f>${f}</c:f></c:numRef>`;
    const ser = (extra = '', values = num('A!$B$2:$B$4')) => `<c:ser>${extra}<c:val>${values}</c:val></c:ser>`;
    const xy = (x: string, extra = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>') =>
      `<c:ser>${extra}<c:xVal>${num(x)}</c:xVal><c:yVal>${num('A!$B$2:$B$4')}</c:yVal></c:ser>`;
    const chart = (plot: string) => `<c:chartSpace><c:chart><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`;
    const of = (type: string, body: string) => chart(`<c:${type}>${body}</c:${type}>`);
    const read = (...list: string[]) =>
      losses('.xlsx', Object.fromEntries(list.map((xml, i) => [`xl/charts/chart${i + 1}.xml`, xml])));
    /** Același XML cu alt prefix sau fără prefix. */
    const prefixes = (xml: string) => [xml, xml.replace(/(<\/?)c:/g, '$1'), xml.replace(/(<\/?)c:/g, '$1zz:')];

    const lost: Record<string, string> = {
      'numbers typed in the chart': of('barChart', ser('', '<c:numLit><c:pt><c:v>1</c:v></c:pt></c:numLit>')),
      'a series without values': of('barChart', ser() + '<c:ser><c:idx val="1"/></c:ser>'),
      'a defined name instead of cells': of('barChart', ser('', num('Registru!Vanzari'))),
      'scatter with another X per series': of('scatterChart', xy('A!$A$2:$A$4') + xy('A!$C$2:$C$4')),
      'scatter joined by lines': of('scatterChart', xy('A!$A$2:$A$4', '')),
      'stacked line': of('lineChart', `<c:grouping val='stacked'/>${ser()}`),
      '3D': of('bar3DChart', ser()),
      combined: chart(`<c:barChart>${ser()}</c:barChart><c:lineChart>${ser()}</c:lineChart>`),
    };
    it.each(Object.entries(lost))('warns that %s is lost, whatever the prefix', async (_name, xml) => {
      for (const variant of prefixes(xml)) expect(await read(variant)).toEqual(['un grafic']);
    });

    it('stays quiet for what Excel draws by default', async () => {
      const off = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>';
      const theme = '<c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr>';
      const excel = chart(
        `<c:barChart>${ser(theme)}${off}</c:barChart><c:catAx><c:spPr><a:srgbClr val="D9D9D9"/></c:spPr></c:catAx><c:valAx/>`,
      );
      const scatter = of('scatterChart', xy('A!$A$2:$A$4') + xy('A!$A$2:$A$4'));
      const labelled = of('barChart', ser('<c:dLbls><c:showVal val="1"/></c:dLbls>').repeat(2));
      for (const xml of [excel, scatter, labelled].flatMap(prefixes)) expect(await read(xml)).toEqual([]);
    });

    it('names once each detail that a kept chart would lose', async () => {
      const color = '<c:dPt><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>';
      const cases: [string, string][] = [
        [of('barChart', ser(color)), 'culorile alese manual'],
        [chart(`<c:barChart>${ser()}</c:barChart><c:valAx><c:title/></c:valAx>`), 'titlurile axelor'],
        [of('lineChart', ser('<c:trendline/>')), 'liniile de tendință'],
        [of('lineChart', ser('<c:errBars/>')), 'barele de eroare'],
        [of('pieChart', ser('<c:dLbls><c:showPercent val="1"/></c:dLbls>')), 'etichetele cu procente'],
        [of('pieChart', ser('<c:dLbls><c:showCatName/></c:dLbls>')), 'etichetele cu nume'],
        [of('barChart', ser('<c:dLbls><c:showVal val="1"/></c:dLbls>') + ser()), 'etichetele puse doar pe unele valori'],
        [
          of('barChart', ser('<c:dLbls><c:dLbl><c:idx val="0"/><c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>')),
          'etichetele puse doar pe unele valori',
        ],
      ];
      for (const [xml, detail] of cases) {
        for (const variant of prefixes(xml)) {
          expect(await read(variant, variant)).toEqual([`detalii ale graficelor (${detail})`]);
        }
      }
      expect(await read(cases[0][0], cases[1][0])).toEqual([
        'detalii ale graficelor (culorile alese manual, titlurile axelor)',
      ]);
    });
  });

  it('names the losses of a .pptx file and ignores empty notes', async () => {
    const note = (text: string) =>
      `<p:notes><a:p><a:r><a:t>${text}</a:t></a:r><a:fld type="slidenum"><a:t>1</a:t></a:fld></a:p></p:notes>`;
    expect(
      await losses('.pptx', {
        'ppt/presentation.xml': '<p:presentation><p:sldSz cx="9144000" cy="6858000"/></p:presentation>',
        'ppt/slides/slide1.xml':
          '<p:sld><p:graphicFrame><c:chart r:id="rId2"/></p:graphicFrame><p:graphicFrame><a:tbl><a:tblPr/></a:tbl></p:graphicFrame><p:grpSp/><p:timing><p:cTn presetClass="entr"/></p:timing></p:sld>',
        'ppt/notesSlides/notesSlide1.xml': note('Nu uita exemplul'),
        'ppt/notesSlides/notesSlide2.xml': note(' '),
      }),
    ).toEqual([
      'un grafic',
      'notele vorbitorului (la un slide)',
      'animațiile',
    ]);
  });

  it('announces a slide size only when PowerPoint would not accept it (B6)', async () => {
    const size = (cx: number, cy: number) => ({
      'ppt/presentation.xml': `<p:presentation><p:sldSz cx="${cx}" cy="${cy}"/></p:presentation>`,
    });
    expect(await losses('.pptx', size(6858000, 9906000))).toEqual([]);
    for (const [cx, cy] of [[900000, 6858000], [9144000, 60000000]]) {
      expect(await losses('.pptx', size(cx, cy))).toEqual([
        'dimensiunea slide-urilor (e în afara limitelor PowerPoint)',
      ]);
    }
  });

  it('o imagine EMF sau WMF din corpul documentului nu mai e pierdere: se scrie înapoi', async () => {
    expect(
      await losses('.docx', {
        'word/document.xml': '<w:document/>',
        'word/_rels/document.xml.rels': '<Relationships><Relationship Id="rId1" Target="media/image1.wmf"/></Relationships>',
        'word/media/image1.wmf': 'x',
      }),
    ).toEqual([]);
  });

  it('names the losses of a .docx file, counting Choice/Fallback copies once', async () => {
    const chart = '<c:chart r:id="rId1"/>';
    expect(
      await losses('.docx', {
        'word/document.xml': `<w:document><mc:AlternateContent><mc:Choice>${chart}</mc:Choice><mc:Fallback>${chart}</mc:Fallback></mc:AlternateContent><w:commentReference w:id="0"/><w:footnoteReference w:id="2"/><w:instrText> TOC \\o "1-3" </w:instrText><w:instrText> FORMCHECKBOX </w:instrText></w:document>`,
        'word/header1.xml': '<w:hdr><w:t>Unu</w:t></w:hdr>',
        'word/header2.xml': '<w:hdr><w:t>Doi</w:t></w:hdr>',
        'word/media/image1.wmf': 'x',
      }),
    ).toEqual([
      'o imagine în format vechi (WMF, EMF sau PICT)',
      'un grafic',
      'un comentariu',
      'o notă de subsol (devine text la final)',
      'cuprinsul automat (devine text)',
      'câmpurile de formular',
      'anteturile și subsolurile diferite de la o secțiune la alta',
    ]);
  });

  it('uses „de” for counts from 20 up and builds one warning line', async () => {
    const pics = (n: number) => ({ 'xl/drawings/drawing1.xml': '<xdr:pic/>'.repeat(n) });
    expect(await losses('.xlsx', pics(19))).toEqual(['19 imagini']);
    expect(await losses('.xlsx', pics(20))).toEqual(['20 de imagini']);
    expect(await losses('.xlsx', pics(103))).toEqual(['103 imagini']);
    const notes = Object.fromEntries(
      Array.from({ length: 32 }, (_, i) => [`ppt/notesSlides/notesSlide${i + 1}.xml`, '<a:p><a:r><a:t>Notă</a:t></a:r></a:p>']),
    );
    expect(await losses('.pptx', notes)).toEqual(['notele vorbitorului (la 32 de slide-uri)']);
    expect(lossWarning(['un grafic', 'linkurile'])).toEqual(['La salvare se pierd: un grafic, linkurile.']);
    expect(lossWarning([])).toEqual([]);
  });

  it('finds nothing to lose in files written by PatruFoi, and re-reads a changed file', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'pf-losses-'));
    try {
      const pptx = path.join(dir, 'a.pptx');
      const deck: SlideDeck = {
        title: 'a',
        themeId: 'classic-blue',
        slides: [
          {
            id: 's1',
            layout: 'title-body',
            boxes: [{ id: 'b1', kind: 'text', role: 'title', x: 40, y: 40, w: 600, h: 90, html: '<h2>Titlu</h2>' }],
          },
        ],
      } as SlideDeck;
      await exportSlidesToPptx(pptx, deck);
      expect(await listFileLosses(pptx)).toEqual([]);

      const docx = path.join(dir, 'a.docx');
      await exportDocToDocx(docx, {
        doc: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Text' }] }] },
        headerText: 'Antet',
        footerText: 'Subsol',
        showPageNumbers: true,
        hideFirstPageNumber: true,
      });
      expect(await listFileLosses(docx)).toEqual([]);

      const zip = await JSZip.loadAsync(await fs.readFile(docx));
      zip.file('word/media/x.emf', 'x');
      await fs.writeFile(docx, await zip.generateAsync({ type: 'nodebuffer' }));
      expect(await listFileLosses(docx)).toHaveLength(1);
      expect(await listFileLosses(path.join(dir, 'lipsa.docx'))).toEqual([]);
    } finally {
      await fs.rm(dir, { recursive: true, force: true });
    }
  });
});
