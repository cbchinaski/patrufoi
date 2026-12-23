/** Un .xlsx mic cu rânduri și coloane ascunse, o celulă unită peste ele, un grafic și o foaie filtrată. */
import JSZip from 'jszip';

const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const rels = (items: [string, string, string][]) =>
  `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items
    .map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`)
    .join('')}</Relationships>`;
const text = (ref: string, value: string) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
const num = (ref: string, value: number) => `<c r="${ref}"><v>${value}</v></c>`;
const formula = (ref: string, f: string, value: number) => `<c r="${ref}"><f>${f}</f><v>${value}</v></c>`;

/** Rândurile 4–6 și 9 (cele cu 30, 40, 50 și 80 în B) sunt ascunse, ca și coloana C. */
const HIDDEN = [4, 5, 6, 9];

function dataSheet(): string {
  const rows = [`<row r="1">${text('A1', 'Luna')}${text('B1', 'Suma')}${text('C1', 'Ascuns')}${text('D1', 'Note')}</row>`];
  for (let r = 2; r <= 12; r++) {
    const own = HIDDEN.includes(r) ? ' ht="21" hidden="1" customHeight="1" outlineLevel="1"' : '';
    const merged = r === 9 ? text('D9', 'Unită') : '';
    rows.push(`<row r="${r}"${own}>${text(`A${r}`, `L${r}`)}${num(`B${r}`, (r - 1) * 10)}${num(`C${r}`, r)}${merged}</row>`);
  }
  rows.push(
    `<row r="13">${text('A13', 'Total')}${formula('B13', 'SUBTOTAL(9,B2:B12)', 660)}${formula('D13', 'SUBTOTAL(109,B2:B12)', 460)}${formula('E13', '_xlfn.AGGREGATE(9,5,B2:B12)', 460)}</row>`,
  );
  return `${HEAD}<worksheet ${MAIN}><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="12.7109375" customWidth="1"/><col min="3" max="3" width="20.7109375" hidden="1" customWidth="1"/><col min="4" max="4" width="12.7109375" customWidth="1"/></cols><sheetData>${rows.join('')}</sheetData><mergeCells count="1"><mergeCell ref="D9:E10"/></mergeCells><drawing r:id="rId1"/></worksheet>`;
}

function filteredSheet(): string {
  const rows = [`<row r="1">${text('A1', 'Zona')}${text('B1', 'Suma')}</row>`];
  for (let r = 2; r <= 9; r++) {
    const hidden = r % 2 === 1 ? ' hidden="1"' : '';
    rows.push(`<row r="${r}"${hidden}>${text(`A${r}`, r % 2 ? 'Sud' : 'Nord')}${num(`B${r}`, r)}</row>`);
  }
  rows.push(`<row r="11">${formula('B11', 'SUBTOTAL(9,B2:B9)', 20)}</row>`);
  return `${HEAD}<worksheet ${MAIN}><sheetFormatPr defaultRowHeight="15"/><sheetData>${rows.join('')}</sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"><filters><filter val="Nord"/></filters></filterColumn></autoFilter></worksheet>`;
}

function chart(): string {
  const ref = (kind: string, tag: string, f: string) => `<c:${kind}><c:${tag}><c:f>${f}</c:f></c:${tag}></c:${kind}>`;
  return `${HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>${ref('tx', 'strRef', 'Date!$B$1')}<c:invertIfNegative val="0"/>${ref('cat', 'strRef', 'Date!$A$2:$A$12')}${ref('val', 'numRef', 'Date!$B$2:$B$12')}</c:ser><c:gapWidth val="100"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart><c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1002"/></c:catAx><c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1001"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

export async function sheetHiddenXlsx(): Promise<Buffer> {
  const zip = new JSZip();
  const part = (name: string, type: string) => `<Override PartName="/xl/${name}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`;
  zip.file(
    '[Content_Types].xml',
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${part('workbook.xml', 'spreadsheetml.sheet.main')}${part('worksheets/sheet1.xml', 'spreadsheetml.worksheet')}${part('worksheets/sheet2.xml', 'spreadsheetml.worksheet')}${part('styles.xml', 'spreadsheetml.styles')}${part('drawings/drawing1.xml', 'drawing')}${part('charts/chart1.xml', 'drawingml.chart')}</Types>`,
  );
  zip.file('_rels/.rels', rels([['rId1', 'officeDocument', 'xl/workbook.xml']]));
  zip.file(
    'xl/workbook.xml',
    `${HEAD}<workbook ${MAIN}><sheets><sheet name="Date" sheetId="1" r:id="rId1"/><sheet name="Filtrat" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">Filtrat!$A$1:$B$9</definedName></definedNames></workbook>`,
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'worksheet', 'worksheets/sheet2.xml'], ['rId3', 'styles', 'styles.xml']]),
  );
  zip.file(
    'xl/styles.xml',
    `${HEAD}<styleSheet ${MAIN}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`,
  );
  zip.file('xl/worksheets/sheet1.xml', dataSheet());
  zip.file('xl/worksheets/sheet2.xml', filteredSheet());
  zip.file('xl/charts/chart1.xml', chart());
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels([['rId1', 'drawing', '../drawings/drawing1.xml']]));
  zip.file('xl/drawings/_rels/drawing1.xml.rels', rels([['rId1', 'chart', '../charts/chart1.xml']]));
  zip.file(
    'xl/drawings/drawing1.xml',
    `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Grafic 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
