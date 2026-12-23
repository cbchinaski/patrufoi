/** Forma în care tabelele pivot ajung la modulul nativ (`xlsx pivot`). */

export interface PivotFileItem {
  x: number;
  /** Ascuns. */
  h?: boolean;
  /** Nume afișat în locul celui din cache. */
  n?: string;
}

export interface PivotFileAxisItem {
  t?: 'grand' | 'default';
  r?: number;
  i?: number;
  x: number[];
}

/** O valoare din cache: litera elementului XML (`s`, `n`, `d`, `b`, `e`, `m`) și textul. */
export type PivotFileValue = [string, string];

export interface PivotFileSpec {
  sheet: string;
  name: string;
  location: {
    ref: string;
    firstHeaderRow: number;
    firstDataRow: number;
    firstDataCol: number;
    pageCount: number;
  };
  source: { sheet: string; ref: string };
  cacheFields: {
    name: string;
    numFmtId: number;
    shared?: Record<string, string>;
    items?: PivotFileValue[];
    /** Câmpul derivat care îl grupează. */
    par?: number;
    group?: {
      base: number;
      by: 'months' | 'quarters' | 'years';
      startDate: string;
      endDate: string;
      items: string[];
    };
  }[];
  /** Pe înregistrare, câte o valoare pentru fiecare coloană: indice în `items` sau valoarea însăși. */
  records: (number | PivotFileValue)[][];
  pivotFields: {
    axis?: 'row' | 'col' | 'page';
    data?: boolean;
    items?: PivotFileItem[];
    noSubtotal?: boolean;
    multi?: boolean;
    sortType?: 'ascending' | 'descending';
    sortRef?: number;
  }[];
  rowFields: number[];
  colFields: number[];
  pageFields: { fld: number; item?: number }[];
  dataFields: { name: string; fld: number; subtotal?: string; showDataAs?: string; numFmtId?: number }[];
  rowItems: PivotFileAxisItem[];
  colItems: PivotFileAxisItem[];
  rowGrand: boolean;
  colGrand: boolean;
}

export interface PivotFileJob {
  /** Tabele de scris. */
  add: PivotFileSpec[];
  /** Tabele neschimbate din fișier, de scris doar dacă fișierul se reface. */
  keep: PivotFileSpec[];
  /** Părțile `xl/pivotTables/…` de scos din original. */
  remove: string[];
  /** Părțile pe care `keep` și `add` le refac: la o rescriere nu se numără la pierderi. */
  keepParts: string[];
}
