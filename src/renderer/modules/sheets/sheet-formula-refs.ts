/**
 * Mutarea referințelor din formule la operații de structură și de foi, ca în Excel. Aceleași reguli sunt în
 * motorul Rust; cazurile comune: `tests/fixtures/xlsx-structure-cases.json`.
 */

export type StructureOp = {
  axis: 'row' | 'col';
  kind: 'insert' | 'delete';
  index: number;
  count: number;
};

/** Limitele foii Excel, nu ale grilei PatruFoi. */
export const EXCEL_MAX_ROWS = 1_048_576;
export const EXCEL_MAX_COLS = 16_384;

const colName = (col: number): string => {
  let n = col + 1;
  let name = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
};

const colIndex = (name: string): number => {
  let col = 0;
  for (const ch of name.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col - 1;
};

const UNQUOTED_SHEET_NAME_RE = /^[\p{L}_][\p{L}\p{N}_.]*$/u;
const CELL_LIKE_SHEET_RE = /^[A-Za-z]{1,3}\d+$/;
const R1C1_LIKE_SHEET_RE = /^(?=.)(R\d*)?(C\d*)?$/i;

export function formatSheetPrefix(name: string): string {
  const upper = name.toUpperCase();
  if (
    UNQUOTED_SHEET_NAME_RE.test(name) &&
    !CELL_LIKE_SHEET_RE.test(name) &&
    !R1C1_LIKE_SHEET_RE.test(name) &&
    upper !== 'TRUE' &&
    upper !== 'FALSE'
  ) {
    return `${name}!`;
  }
  return `'${name.replace(/'/g, "''")}'!`;
}

/** Un capăt de referință; `col`/`row` lipsesc la rândurile, respectiv coloanele întregi. */
type End = { colAbs: boolean; col: number | null; rowAbs: boolean; row: number | null };

type Ref = { text: string; ends: End[] };

const AFTER = String.raw`(?![\p{L}\p{N}_.$(\[!])`;
const CELL = String.raw`(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})`;
const CELL_RANGE_RE = new RegExp(`^${CELL}:${CELL}${AFTER}`, 'u');
const COL_RANGE_RE = new RegExp(String.raw`^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})${AFTER}`, 'u');
const ROW_RANGE_RE = new RegExp(String.raw`^(\$?)(\d{1,7}):(\$?)(\d{1,7})${AFTER}`, 'u');
const CELL_RE = new RegExp(`^${CELL}${AFTER}`, 'u');

function cellEnd(colAbs: string, col: string, rowAbs: string, row: string): End {
  return { colAbs: colAbs === '$', col: colIndex(col), rowAbs: rowAbs === '$', row: Number(row) - 1 };
}

const inSheet = (e: End) =>
  (e.col === null || (e.col >= 0 && e.col < EXCEL_MAX_COLS)) &&
  (e.row === null || (e.row >= 0 && e.row < EXCEL_MAX_ROWS));

function readRef(s: string): Ref | null {
  let m: RegExpExecArray | null;
  let ends: End[] | null = null;
  if ((m = CELL_RANGE_RE.exec(s))) {
    ends = [cellEnd(m[1], m[2], m[3], m[4]), cellEnd(m[5], m[6], m[7], m[8])];
  } else if ((m = COL_RANGE_RE.exec(s))) {
    ends = [
      { colAbs: m[1] === '$', col: colIndex(m[2]), rowAbs: false, row: null },
      { colAbs: m[3] === '$', col: colIndex(m[4]), rowAbs: false, row: null },
    ];
  } else if ((m = ROW_RANGE_RE.exec(s))) {
    ends = [
      { colAbs: false, col: null, rowAbs: m[1] === '$', row: Number(m[2]) - 1 },
      { colAbs: false, col: null, rowAbs: m[3] === '$', row: Number(m[4]) - 1 },
    ];
  } else if ((m = CELL_RE.exec(s))) {
    ends = [cellEnd(m[1], m[2], m[3], m[4])];
  }
  return m && ends && ends.every(inSheet) ? { text: m[0], ends } : null;
}

const endText = (e: End): string =>
  (e.col === null ? '' : `${e.colAbs ? '$' : ''}${colName(e.col)}`) +
  (e.row === null ? '' : `${e.rowAbs ? '$' : ''}${e.row + 1}`);

/** Referința după operație: textul nou, `#REF!` sau `null` dacă nu se mișcă. */
function shiftRef(ref: Ref, op: StructureOp): string | null {
  const axis = op.axis;
  const max = axis === 'row' ? EXCEL_MAX_ROWS : EXCEL_MAX_COLS;
  const coords = ref.ends.map((e) => e[axis]);
  if (coords.some((c) => c === null)) return null;
  const values = coords as number[];
  const last = op.index + op.count - 1;
  const loAt = values.length > 1 && values[1] < values[0] ? 1 : 0;
  const lo = values[loAt];
  const hi = values[values.length - 1 - loAt];
  let nextLo = lo;
  let nextHi = hi;
  if (op.kind === 'insert') {
    if (lo >= op.index) nextLo = lo + op.count;
    if (hi >= op.index) nextHi = hi + op.count;
    if (nextLo >= max) return '#REF!';
    nextHi = Math.min(nextHi, max - 1);
  } else {
    if (lo >= op.index && hi <= last) return '#REF!';
    if (lo > last) nextLo = lo - op.count;
    else if (lo >= op.index) nextLo = op.index;
    if (hi > last) nextHi = hi - op.count;
    else if (hi >= op.index) nextHi = op.index - 1;
  }
  if (nextLo === lo && nextHi === hi) return null;
  return ref.ends
    .map((e, i) => endText({ ...e, [axis]: values.length === 1 || i === loAt ? nextLo : nextHi }))
    .join(':');
}

type Token = {
  /** `sheet` = `Foaie!`, `span` = referință 3D `Foaie1:Foaie3!`, `external` = alt registru. */
  kind: 'local' | 'sheet' | 'span' | 'external';
  /** Numele foii (la 3D, ambele capete). */
  sheets: string[];
  /** Prefixul exact, cu `!`. */
  prefix: string;
  /** Referința de după prefix, dacă e una. */
  ref: Ref | null;
  /** Numele de după prefix, dacă nu e referință. */
  name: string;
};

const ERROR_RE = /^#(REF!|N\/A|NAME\?|DIV\/0!|VALUE!|NUM!|NULL!|SPILL!|CALC!)/i;
const WORD_RE = /^[\p{L}\p{N}_.$\\?]+/u;
const SPAN_RE = /^([\p{L}_][\p{L}\p{N}_.]*):([\p{L}_][\p{L}\p{N}_.]*)!/u;
const EXTERNAL_TAIL_RE = /^[\p{L}\p{N}_.]*(?::[\p{L}\p{N}_.]+)?!/u;

function quotedEnd(body: string, start: number, quote: string): number {
  let i = start + 1;
  while (i < body.length) {
    if (body[i] !== quote) i++;
    else if (body[i + 1] === quote) i += 2;
    else return i + 1;
  }
  return body.length;
}

/** `[...]` cu tot cu cele imbricate; `'` e caracterul de scăpare din referințele structurate. */
function bracketEnd(body: string, start: number): number {
  let depth = 0;
  for (let i = start; i < body.length; i++) {
    if (body[i] === "'" && depth > 0) i++;
    else if (body[i] === '[') depth++;
    else if (body[i] === ']' && --depth === 0) return i + 1;
  }
  return body.length;
}

/** Parcurge formula și lasă `visit` să înlocuiască fiecare referință (prefix cu tot); `null` = neatinsă. */
function mapReferences(raw: string, visit: (t: Token) => string | null): string {
  if (!raw.startsWith('=')) return raw;
  const body = raw.slice(1);
  let out = '=';
  let i = 0;
  const copy = (end: number) => {
    out += body.slice(i, end);
    i = end;
  };
  const prefixed = (kind: Token['kind'], sheets: string[], prefix: string) => {
    const rest = body.slice(i + prefix.length);
    const ref = readRef(rest);
    const name = ref ? '' : (WORD_RE.exec(rest)?.[0] ?? '');
    const whole = prefix + (ref ? ref.text : name);
    out += visit({ kind, sheets, prefix, ref, name }) ?? whole;
    i += whole.length;
  };

  while (i < body.length) {
    const ch = body[i];
    if (ch === '"') {
      copy(quotedEnd(body, i, '"'));
    } else if (ch === '#') {
      const error = ERROR_RE.exec(body.slice(i))?.[0] ?? '#';
      copy(i + error.length);
      // `#REF!A1`: ce urmează unei erori nu mai e referință vie.
      if (error.toUpperCase() === '#REF!') copy(i + (readRef(body.slice(i))?.text.length ?? 0));
    } else if (ch === '[') {
      copy(bracketEnd(body, i));
      const tail = EXTERNAL_TAIL_RE.exec(body.slice(i))?.[0];
      if (tail) {
        copy(i + tail.length);
        copy(i + (readRef(body.slice(i))?.text.length ?? 0));
      }
    } else if (ch === "'") {
      const end = quotedEnd(body, i, "'");
      if (body[end] !== '!') {
        copy(end);
        continue;
      }
      const name = body.slice(i + 1, end - 1).replace(/''/g, "'");
      const kind = name.includes('[') ? 'external' : name.includes(':') ? 'span' : 'sheet';
      prefixed(kind, kind === 'span' ? name.split(':') : [name], body.slice(i, end + 1));
    } else {
      const span = SPAN_RE.exec(body.slice(i));
      if (span) {
        prefixed('span', [span[1], span[2]], span[0]);
        continue;
      }
      const word = WORD_RE.exec(body.slice(i))?.[0];
      if (!word) {
        copy(i + 1);
      } else if (body[i + word.length] === '!') {
        prefixed('sheet', [word], `${word}!`);
      } else {
        const ref = readRef(body.slice(i));
        if (ref) {
          out += visit({ kind: 'local', sheets: [], prefix: '', ref, name: '' }) ?? ref.text;
          i += ref.text.length;
        } else {
          copy(i + word.length);
        }
      }
    }
  }
  return out;
}

export function adjustFormulaForStructureChangeIn(
  raw: string,
  op: StructureOp,
  ctx: { formulaSheetName: string; changedSheetName: string },
): string {
  if (op.count <= 0) return raw;
  const changed = ctx.changedSheetName.toLowerCase();
  const sameSheet = ctx.formulaSheetName.toLowerCase() === changed;
  return mapReferences(raw, (t) => {
    const applies =
      t.kind === 'local' ? sameSheet : t.kind === 'sheet' && t.sheets[0].toLowerCase() === changed;
    if (!applies || !t.ref) return null;
    const next = shiftRef(t.ref, op);
    if (next === null) return null;
    return next === '#REF!' ? next : t.prefix + next;
  });
}

export function adjustFormulaForStructureChange(raw: string, op: StructureOp): string {
  return adjustFormulaForStructureChangeIn(raw, op, {
    formulaSheetName: '__self__',
    changedSheetName: '__self__',
  });
}

/** Redenumiri făcute toate deodată (A↔B); cheile sunt numele vechi cu litere mici. */
export function renameSheetsInFormulas(raw: string, renames: ReadonlyMap<string, string>): string {
  return mapReferences(raw, (t) => {
    if (t.kind !== 'sheet' && t.kind !== 'span') return null;
    const next = t.sheets.map((s) => renames.get(s.toLowerCase()));
    if (next.every((n) => n === undefined)) return null;
    const names = t.sheets.map((s, i) => next[i] ?? s);
    const prefixes = names.map(formatSheetPrefix);
    const prefix =
      names.length === 1
        ? prefixes[0]
        : prefixes.some((p) => p.startsWith("'"))
          ? `'${names.map((n) => n.replace(/'/g, "''")).join(':')}'!`
          : `${names.join(':')}!`;
    return prefix + (t.ref ? t.ref.text : t.name);
  });
}

export function renameSheetInFormulas(raw: string, oldName: string, newName: string): string {
  return renameSheetsInFormulas(raw, new Map([[oldName.toLowerCase(), newName]]));
}

export function breakSheetReferences(raw: string, deletedName: string): string {
  const deleted = deletedName.toLowerCase();
  return mapReferences(raw, (t) =>
    t.kind === 'sheet' && t.sheets[0].toLowerCase() === deleted ? '#REF!' : null,
  );
}
