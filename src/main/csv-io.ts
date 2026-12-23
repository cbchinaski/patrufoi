import type { SheetCellData, SheetTabData, SheetWorkbook } from '../shared/types';
import { fixCedillaDiacritics } from '../shared/diacritics';

function detectCsvDelimiter(firstLine: string): ',' | ';' | '\t' {
  let commas = 0;
  let semis = 0;
  let tabs = 0;
  let inQuotes = false;
  for (let i = 0; i < firstLine.length; i++) {
    const ch = firstLine[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
    } else if (!inQuotes) {
      if (ch === ',') commas++;
      else if (ch === ';') semis++;
      else if (ch === '\t') tabs++;
    }
  }
  if (tabs > commas && tabs > semis) return '\t';
  if (semis > commas) return ';';
  return ',';
}

function parseCsvRows(text: string, delimiter: string): string[][] {
  const clean = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (inQuotes) {
      if (ch === '"') {
        if (clean[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = '';
    } else if (ch === '\r') {
      if (clean[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

/** Decodes a CSV buffer as UTF-8, falling back to Windows-1250 if UTF-8 is invalid. */
export function decodeCsvBuffer(buf: Buffer): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buf);
  } catch {
    return fixCedillaDiacritics(new TextDecoder('windows-1250').decode(buf));
  }
}

/** Parses a CSV string into a single-sheet `SheetWorkbook` (auto-detects `,`, `;` or `\t`). */
export function parseCsvToWorkbook(csvText: string, title = 'Tabel'): SheetWorkbook {
  const firstNewline = csvText.search(/\r?\n/);
  const firstLine = firstNewline >= 0 ? csvText.slice(0, firstNewline) : csvText;
  const delimiter = detectCsvDelimiter(firstLine);
  const rows = parseCsvRows(csvText, delimiter);

  const cells: Record<string, SheetCellData> = {};
  for (let r = 0; r < rows.length; r++) {
    const cols = rows[r];
    for (let c = 0; c < cols.length; c++) {
      const rawCell = cols[c];
      if (rawCell === '') continue;
      const trimmed = rawCell.trim();
      const looksNumeric = Number.isFinite(Number(trimmed)) || /^[+-]?\d+(,\d+)?$/.test(trimmed);
      if (trimmed.length > 1 && /^[=+\-@]/.test(trimmed) && !looksNumeric) {
        // Un CSV nu are formule: textul care începe cu = + - @ rămâne text (protecție la formula injection).
        const safeText = `'${rawCell}`;
        cells[`${r},${c}`] = { raw: safeText, value: safeText };
        continue;
      }
      const isLeadingZero = /^[+-]?0\d/.test(trimmed);
      let normalizedRaw = rawCell;
      if (delimiter === ';' && !isLeadingZero && /^-?\d+,\d+$/.test(trimmed)) {
        normalizedRaw = trimmed.replace(',', '.');
      }
      const num = !isLeadingZero ? Number(normalizedRaw) : NaN;
      const isNum = trimmed !== '' && Number.isFinite(num);
      cells[`${r},${c}`] = {
        raw: normalizedRaw,
        value: isNum ? num : rawCell,
      };
    }
  }

  const sheet: SheetTabData = {
    id: 'sheet-1',
    name: 'Foaia 1',
    cells,
    csvDelimiter: delimiter,
  };
  return { title, sheets: [sheet] };
}

function escapeCsvField(value: string, delimiter: string): string {
  if (
    value.includes(delimiter) ||
    value.includes('"') ||
    value.includes('\n') ||
    value.includes('\r')
  ) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

/** Serializes the first sheet of a `SheetWorkbook` to UTF-8 CSV (with BOM for Romanian Excel). */
export function serializeWorkbookToCsv(workbook: SheetWorkbook, sheetIndex = 0): string {
  const sheet = workbook.sheets[sheetIndex] ?? workbook.sheets[0];
  if (!sheet) return '\uFEFF';
  const delimiter = sheet.csvDelimiter ?? ';';

  let maxRow = -1;
  let maxCol = -1;
  for (const [key, cell] of Object.entries(sheet.cells)) {
    // Celulele goale doar cu stil nu adaugă rânduri sau coloane în CSV.
    if (cell.raw === '') continue;
    const [rStr, cStr] = key.split(',');
    const r = Number(rStr);
    const c = Number(cStr);
    if (Number.isInteger(r) && Number.isInteger(c)) {
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    }
  }
  if (maxRow < 0 || maxCol < 0) return '\uFEFF';

  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r++) {
    const rowCols: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const cell = sheet.cells[`${r},${c}`];
      let out =
        cell === undefined
          ? ''
          : cell.value !== undefined && cell.value !== null
            ? String(cell.value)
            : !cell.isText && cell.raw.startsWith('=')
              ? ''
              : cell.raw;
      if (delimiter === ';' && cell && typeof cell.value === 'number') {
        out = String(cell.value).replace('.', ',');
      } else if (delimiter === ';' && cell && /^-?\d+\.\d+$/.test(out.trim())) {
        out = out.trim().replace('.', ',');
      }
      rowCols.push(escapeCsvField(out, delimiter));
    }
    lines.push(rowCols.join(delimiter));
  }
  return '\uFEFF' + lines.join('\r\n');
}
