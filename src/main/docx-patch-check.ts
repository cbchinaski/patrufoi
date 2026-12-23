/**
 * Spațiile de nume ale părților peticite și controalele de dinainte de scriere: tot ce PatruFoi ar citi
 * liniștit, dar Word numește „fișier corupt”.
 */
import { PPR_ORDER, RPR_ORDER } from './docx-patch-para';
import { els, findEls, getAttr, isEl, setAttr, type XEl } from './xml-tree';

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
/** Extensiile pe care un Word mai vechi are voie să le ignore. */
const EXTENSION = /^(w14|w15|w16\w*|wp14)$/;
export const TCPR_ORDER = [
  'w:cnfStyle', 'w:tcW', 'w:gridSpan', 'w:hMerge', 'w:vMerge', 'w:tcBorders', 'w:shd', 'w:noWrap', 'w:tcMar',
  'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark', 'w:headers', 'w:cellIns', 'w:cellDel',
  'w:cellMerge', 'w:tcPrChange',
] as const;
const ORDERS: Record<string, readonly string[]> = { 'w:pPr': PPR_ORDER, 'w:rPr': RPR_ORDER, 'w:tcPr': TCPR_ORDER };

const attrNames = (e: XEl) => [...e.attrs.matchAll(/([\w.-]+(?::[\w.-]+)?)\s*=\s*(?:"[^"]*"|'[^']*')/g)].map((m) => m[1]);

/** Prefixele folosite de elemente și atribute fără o declarație deasupra lor (în afara celor din `known`). */
function missingPrefixes(node: XEl, known: Set<string>, out: Set<string>): void {
  const names = attrNames(node);
  const own = names.filter((n) => n.startsWith('xmlns:')).map((n) => n.slice(6));
  const scope = own.length ? new Set([...known, ...own]) : known;
  for (const name of [node.name, ...names]) {
    const colon = name.indexOf(':');
    const prefix = name.slice(0, colon);
    if (colon > 0 && prefix !== 'xmlns' && prefix !== 'xml' && !scope.has(prefix)) out.add(prefix);
  }
  for (const list of ['mc:Ignorable', 'Requires']) {
    if (list === 'Requires' && node.name !== 'mc:Choice') continue;
    for (const prefix of getAttr(node, list)?.split(/\s+/) ?? []) if (prefix && !scope.has(prefix)) out.add(prefix);
  }
  for (const kid of els(node)) missingPrefixes(kid, scope, out);
}

const missingIn = (root: XEl) => {
  const out = new Set<string>();
  missingPrefixes(root, new Set(), out);
  return out;
};

/** Declară pe rădăcina părții prefixele aduse cu elementele generate, cu URI-ul din sursă. */
export function declareNamespaces(root: XEl, sources: XEl[]): void {
  for (const prefix of missingIn(root)) {
    const uri = sources.map((s) => getAttr(s, `xmlns:${prefix}`)).find(Boolean);
    if (!uri) continue;
    setAttr(root, `xmlns:${prefix}`, uri);
    if (!EXTENSION.test(prefix)) continue;
    if (!getAttr(root, 'xmlns:mc')) setAttr(root, 'xmlns:mc', MC_NS);
    const ignorable = getAttr(root, 'mc:Ignorable')?.split(/\s+/).filter(Boolean) ?? [];
    if (!ignorable.includes(prefix)) setAttr(root, 'mc:Ignorable', [...ignorable, prefix].join(' '));
  }
}

/** Un prefix care în sursă înseamnă altceva decât în țintă se declară chiar pe elementul adus. */
export function keepNamespaces(element: XEl, from: XEl, to: XEl): void {
  for (const node of [element, ...findEls(element, () => true)]) {
    for (const name of [node.name, ...attrNames(node)]) {
      const prefix = name.split(':')[0];
      const theirs = getAttr(from, `xmlns:${prefix}`);
      const ours = getAttr(to, `xmlns:${prefix}`);
      if (theirs && ours && theirs !== ours) setAttr(element, `xmlns:${prefix}`, theirs);
    }
  }
}

/** Ce ar face Word să refuze partea; se compară cu originalul, ca să nu blocăm ciudățeniile lui. */
export function problems(doc: XEl): string[] {
  const root = els(doc)[0];
  const out = [...missingIn(root)].map((prefix) => `spațiul de nume „${prefix}” nu e declarat`);
  const seen = new Set<string>();
  const unique = (kind: string, id: string | undefined) => {
    const key = `${kind} ${id}`;
    if (seen.has(key)) out.push(`${kind} apare de două ori`);
    seen.add(key);
  };
  let numbered = false;
  for (const node of [root, ...findEls(root, () => true)]) {
    const order = ORDERS[node.name];
    if (order) {
      let last = -1;
      for (const kid of node.kids) {
        const at = isEl(kid) ? order.indexOf(kid.name) : -1;
        if (at < 0) continue;
        if (at < last) out.push(`ordine greșită în ${node.name}`);
        last = Math.max(last, at);
      }
    }
    if (node.name === 'w:abstractNum') {
      unique('w:abstractNumId', getAttr(node, 'w:abstractNumId'));
      if (numbered) out.push('o definiție de listă vine după numerotări');
    } else if (node.name === 'w:num') {
      numbered = true;
      unique('w:numId', getAttr(node, 'w:numId'));
    } else if (node.name === 'w:style') unique('w:styleId', getAttr(node, 'w:styleId'));
    else if (node.name === 'Override') unique('PartName', getAttr(node, 'PartName')?.toLowerCase());
    else if (node.name === 'w:tc') {
      const blocks = els(node).filter((e) => /^w:(p|tbl|sdt|customXml)$/.test(e.name));
      if (blocks.length === 0 || blocks[blocks.length - 1].name === 'w:tbl') out.push('o celulă de tabel nu se încheie cu paragraf');
    }
  }
  return out;
}
