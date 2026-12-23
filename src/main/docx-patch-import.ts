/**
 * Pachetul în care se face peticul și aducerea conținutului generat de exportul obișnuit în el:
 * relații, imagini, tipuri de conținut, stiluri (după nume) și numerotări (cu id-uri noi).
 */
import JSZip from 'jszip';
import { PPR_ORDER } from './docx-patch-para';
import { keepNamespaces } from './docx-patch-check';
import { clone, el, els, findEls, getAttr, kidOf, parseXml, serializeXml, setAttr, setChild, type XEl } from './xml-tree';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MEDIA: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
  emf: 'image/x-emf', wmf: 'image/x-wmf', pict: 'image/pict', tiff: 'image/tiff',
};

export const rootEl = (doc: XEl): XEl => els(doc)[0];

/** Părțile XML citite o dată; la sfârșit se scriu doar cele care s-au schimbat. */
export class Package {
  private parts = new Map<string, { doc: XEl; before: string }>();

  private constructor(readonly zip: JSZip) {}

  static async load(data: Buffer): Promise<Package> {
    return new Package(await JSZip.loadAsync(data));
  }

  /** Citește dinainte părțile de care e nevoie, ca restul să meargă fără `await`. */
  async read(...names: (string | RegExp)[]): Promise<void> {
    for (const wanted of names) {
      const found =
        typeof wanted === 'string' ? (this.zip.file(wanted) ? [wanted] : []) : Object.keys(this.zip.files).filter((n) => !this.zip.files[n].dir && wanted.test(n));
      for (const name of found) {
        if (this.parts.has(name)) continue;
        const text = await this.zip.file(name)!.async('string');
        this.parts.set(name, { doc: parseXml(text), before: text });
      }
    }
  }

  part(name: string): XEl | undefined {
    return this.parts.get(name)?.doc;
  }

  /** Textul părții de la deschidere; gol pentru o parte nouă. */
  before(name: string): string {
    return this.parts.get(name)?.before ?? '';
  }

  create(name: string, xml: string, contentType: string): XEl {
    const doc = parseXml(xml);
    this.parts.set(name, { doc, before: '' });
    this.contentType(name, contentType);
    return doc;
  }

  has(name: string): boolean {
    return this.parts.has(name) || Boolean(this.zip.file(name));
  }

  /** Numele libere pentru o parte nouă. */
  freeName(make: (n: number) => string): string {
    for (let n = 1; ; n++) if (!this.has(make(n))) return make(n);
  }

  private contentType(name: string, type: string): void {
    const types = rootEl(this.part('[Content_Types].xml')!);
    types.kids.push(el('Override', { PartName: `/${name}`, ContentType: type }));
  }

  mediaType(ext: string): void {
    const types = rootEl(this.part('[Content_Types].xml')!);
    if (els(types).some((e) => e.name === 'Default' && getAttr(e, 'Extension')?.toLowerCase() === ext)) return;
    types.kids.unshift(el('Default', { Extension: ext, ContentType: MEDIA[ext] ?? 'application/octet-stream' }));
  }

  rels(part: string): XEl {
    const name = part.replace(/([^/]+)$/, '_rels/$1.rels');
    let doc = this.part(name);
    if (!doc) {
      doc = parseXml('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
      this.parts.set(name, { doc, before: '' });
    }
    return rootEl(doc);
  }

  relation(part: string, id: string): XEl | undefined {
    return els(this.rels(part)).find((r) => getAttr(r, 'Id') === id);
  }

  addRelation(part: string, type: string, target: string, external = false): string {
    const root = this.rels(part);
    const used = new Set(els(root).map((r) => getAttr(r, 'Id')));
    let n = 1;
    while (used.has(`rIdPf${n}`)) n++;
    const id = `rIdPf${n}`;
    root.kids.push(el('Relationship', { Id: id, Type: `${REL}${type}`, Target: target, ...(external ? { TargetMode: 'External' } : {}) }));
    root.empty = false;
    return id;
  }

  changed(): string[] {
    return [...this.parts].filter(([, p]) => serializeXml(p.doc) !== p.before).map(([name]) => name);
  }

  /** Copie a unei părți (grafic), cu părțile ei (foaia de date, stilul), sub nume libere. */
  async copyPart(name: string): Promise<string> {
    const copy = this.freeName((n) => name.replace(/\d*(\.[^./]+)$/, `${n}$1`));
    this.zip.file(copy, await this.zip.file(name)!.async('nodebuffer'), { createFolders: false });
    const types = rootEl(this.part('[Content_Types].xml')!);
    const type = els(types).find((e) => e.name === 'Override' && getAttr(e, 'PartName') === `/${name}`);
    if (type) this.contentType(copy, getAttr(type, 'ContentType')!);
    const relsOf = (part: string) => part.replace(/([^/]+)$/, '_rels/$1.rels');
    const file = this.zip.file(relsOf(name));
    if (file) {
      const rels = parseXml(await file.async('string'));
      for (const relation of els(rootEl(rels))) {
        if (getAttr(relation, 'TargetMode') === 'External') continue;
        const target = resolvePart(name, getAttr(relation, 'Target')!);
        if (!this.zip.file(target)) continue;
        setAttr(relation, 'Target', `/${await this.copyPart(target)}`);
      }
      this.zip.file(relsOf(copy), serializeXml(rels), { createFolders: false });
    }
    return copy;
  }

  /** Scoate semnătura digitală: părțile ei, relația din pachet și tipurile de conținut. */
  async unsign(): Promise<void> {
    await this.read('_rels/.rels', '[Content_Types].xml');
    for (const name of Object.keys(this.zip.files)) if (name.startsWith('_xmlsignatures/')) this.zip.remove(name);
    const drop = (name: string, gone: (e: XEl) => boolean) => {
      const doc = this.part(name);
      if (doc) rootEl(doc).kids = rootEl(doc).kids.filter((k) => typeof k === 'string' || !gone(k));
    };
    drop('_rels/.rels', (e) => (getAttr(e, 'Type') ?? '').includes('/digital-signature/'));
    drop('[Content_Types].xml', (e) => (getAttr(e, 'ContentType') ?? '').includes('digital-signature'));
  }

  async build(): Promise<Buffer> {
    for (const name of this.changed()) this.zip.file(name, serializeXml(this.parts.get(name)!.doc), { createFolders: false });
    return this.zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  }
}

const resolvePart = (from: string, target: string): string =>
  new URL(target, `file:///${from}`).pathname.slice(1);

const styleName = (style: XEl) => (getAttr(kidOf(style, 'w:name'), 'w:val') ?? '').toLowerCase().replace(/\s+/g, '');
const styleList = (pkg: Package) => {
  const doc = pkg.part('word/styles.xml');
  return doc ? els(rootEl(doc)).filter((e) => e.name === 'w:style') : [];
};

export class Importer {
  private styleIds = new Map<string, string>();
  private numIds = new Map<string, string>();
  private media = new Map<string, string>();
  private drawingId = 0;

  constructor(
    private target: Package,
    private source: Package | undefined,
  ) {}

  /** Id-ul stilului cu numele dat în fișier; dacă lipsește, îl aduce din pachetul generat. */
  style(name: string): string | undefined {
    const wanted = name.toLowerCase().replace(/\s+/g, '');
    const own = styleList(this.target).find((s) => styleName(s) === wanted);
    if (own) return getAttr(own, 'w:styleId');
    const theirs = this.source && styleList(this.source).find((s) => styleName(s) === wanted);
    return theirs ? this.addStyle(theirs) : undefined;
  }

  listStyle(id: string | undefined): { name: string; numbered: boolean } {
    const list = styleList(this.target);
    const byId = new Map(list.map((s) => [getAttr(s, 'w:styleId'), s]));
    let style = byId.get(id);
    const name = style ? styleName(style) : '';
    let numbered = false;
    for (let n = 0; style && !numbered && n < 12; n++) {
      numbered = Boolean(kidOf(kidOf(style, 'w:pPr'), 'w:numPr'));
      style = byId.get(getAttr(kidOf(style, 'w:basedOn'), 'w:val'));
    }
    return { name, numbered };
  }

  private sourceStyle(id: string): string | undefined {
    const cached = this.styleIds.get(id);
    if (cached) return cached;
    const theirs = styleList(this.source!).find((s) => getAttr(s, 'w:styleId') === id);
    if (!theirs) return undefined;
    const own = styleList(this.target).find((s) => styleName(s) === styleName(theirs));
    const found = own ? getAttr(own, 'w:styleId')! : this.addStyle(theirs);
    if (found) this.styleIds.set(id, found);
    return found;
  }

  private addStyle(style: XEl): string | undefined {
    const doc = this.target.part('word/styles.xml');
    if (!doc) return undefined;
    const taken = new Set(styleList(this.target).map((s) => getAttr(s, 'w:styleId')));
    const original = getAttr(style, 'w:styleId')!;
    let id = original;
    for (let n = 1; taken.has(id); n++) id = `${original}Pf${n}`;
    const copy = clone(style);
    setAttr(copy, 'w:styleId', id);
    setAttr(copy, 'w:default', undefined);
    keepNamespaces(copy, rootEl(this.source!.part('word/styles.xml')!), rootEl(doc));
    rootEl(doc).kids.push(copy);
    this.styleIds.set(original, id);
    for (const name of ['w:basedOn', 'w:next', 'w:link']) {
      const ref = kidOf(copy, name);
      const to = ref && (getAttr(ref, 'w:val') === original ? id : this.sourceStyle(getAttr(ref, 'w:val')!));
      if (ref && to) setAttr(ref, 'w:val', to);
    }
    return id;
  }

  private numbering(): XEl {
    let doc = this.target.part('word/numbering.xml');
    if (!doc) {
      doc = this.target.create(
        'word/numbering.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W_NS}"></w:numbering>`,
        `${WML}numbering+xml`,
      );
      this.target.addRelation('word/document.xml', 'numbering', 'numbering.xml');
    }
    const root = rootEl(doc);
    root.empty = false;
    return root;
  }

  private numId(id: string): string {
    const cached = this.numIds.get(id);
    if (cached) return cached;
    const theirs = rootEl(this.source!.part('word/numbering.xml')!);
    const num = els(theirs).find((e) => e.name === 'w:num' && getAttr(e, 'w:numId') === id);
    const abstractId = getAttr(kidOf(num, 'w:abstractNumId'), 'w:val');
    const abstract = els(theirs).find((e) => e.name === 'w:abstractNum' && getAttr(e, 'w:abstractNumId') === abstractId);
    if (!num || !abstract) return id;
    const root = this.numbering();
    const next = (name: string, attr: string) =>
      Math.max(0, ...els(root).filter((e) => e.name === name).map((e) => Number(getAttr(e, attr)) || 0)) + 1;
    const newAbstract = next('w:abstractNum', 'w:abstractNumId');
    const newNum = next('w:num', 'w:numId');
    const abstractCopy = clone(abstract);
    setAttr(abstractCopy, 'w:abstractNumId', newAbstract);
    // Același `nsid` ar lega lista nouă de una existentă.
    abstractCopy.kids = abstractCopy.kids.filter((k) => typeof k === 'string' || k.name !== 'w:nsid');
    keepNamespaces(abstractCopy, theirs, root);
    const numCopy = clone(num);
    setAttr(numCopy, 'w:numId', newNum);
    setAttr(kidOf(numCopy, 'w:abstractNumId')!, 'w:val', newAbstract);
    const firstNum = root.kids.findIndex((e) => typeof e !== 'string' && e.name === 'w:num');
    root.kids.splice(firstNum < 0 ? root.kids.length : firstNum, 0, abstractCopy);
    const cleanup = root.kids.findIndex((e) => typeof e !== 'string' && e.name === 'w:numIdMacAtCleanup');
    root.kids.splice(cleanup < 0 ? root.kids.length : cleanup, 0, numCopy);
    this.numIds.set(id, String(newNum));
    return String(newNum);
  }

  private relationId(from: string, to: string, id: string): string {
    const key = `${from}|${to}|${id}`;
    const cached = this.media.get(key);
    if (cached) return cached;
    const rel = this.source!.relation(from, id);
    if (!rel) return id;
    const target = getAttr(rel, 'Target')!;
    const type = getAttr(rel, 'Type')!.slice(REL.length);
    let made: string;
    if (getAttr(rel, 'TargetMode') === 'External') made = this.target.addRelation(to, type, target, true);
    else {
      const ext = target.split('.').pop()!.toLowerCase();
      const name = this.target.freeName((n) => `word/media/pf${n}.${ext}`);
      const bytes = this.source!.zip.file(`word/${target.replace(/^\.\//, '')}`);
      if (!bytes) return id;
      this.target.zip.file(name, bytes.async('uint8array'), { createFolders: false });
      this.target.mediaType(ext);
      made = this.target.addRelation(to, type, name.slice('word/'.length));
    }
    this.media.set(key, made);
    return made;
  }

  /** Copii ale elementelor generate, cu toate trimiterile mutate în fișierul nostru. */
  adopt(elements: XEl[], sourcePart = 'word/document.xml', targetPart = 'word/document.xml'): XEl[] {
    return elements.map((element) => {
      const copy = clone(element);
      for (const node of [copy, ...findEls(copy, () => true)]) {
        if (/^w:(pStyle|rStyle|tblStyle)$/.test(node.name)) {
          const id = this.sourceStyle(getAttr(node, 'w:val')!);
          if (id) setAttr(node, 'w:val', id);
        }
        if (node.name === 'w:numId') setAttr(node, 'w:val', this.numId(getAttr(node, 'w:val')!));
        for (const name of ['r:embed', 'r:id', 'r:link']) {
          const id = getAttr(node, name);
          if (id) setAttr(node, name, this.relationId(sourcePart, targetPart, id));
        }
        if (node.name === 'wp:docPr') setAttr(node, 'id', this.nextDrawingId());
      }
      this.inheritNothing(copy);
      const from = this.source?.part(sourcePart);
      const to = this.target.part(targetPart);
      if (from && to) keepNamespaces(copy, rootEl(from), rootEl(to));
      return copy;
    });
  }

  /** Un obiect copiat din fișier își ia alt id; Word cere ca id-urile desenelor să fie diferite. */
  async uniqueDrawings(): Promise<void> {
    const doc = this.target.part('word/document.xml')!;
    const ids = (root: XEl) => findEls(root, (e) => e.name === 'wp:docPr');
    const count = (list: XEl[]) => {
      const out = new Map<string, number>();
      for (const e of list) out.set(getAttr(e, 'id')!, (out.get(getAttr(e, 'id')!) ?? 0) + 1);
      return out;
    };
    // Ramura `mc:Fallback` și dublurile deja din fișier rămân cum sunt.
    const before = this.target.before('word/document.xml');
    const had = count(before ? ids(parseXml(before)) : []);
    const seen = new Map<string, number>();
    for (const node of ids(doc)) {
      const id = getAttr(node, 'id')!;
      const n = (seen.get(id) ?? 0) + 1;
      seen.set(id, n);
      if (n > Math.max(1, had.get(id) ?? 0)) setAttr(node, 'id', this.nextDrawingId());
    }
    // Word nu deschide un fișier în care două desene arată spre același grafic: copia își ia partea ei.
    const charts = (root: XEl) => findEls(root, (e) => /^(c|cx):chart$/.test(e.name) && getAttr(e, 'r:id') !== undefined);
    const known = count(before ? charts(parseXml(before)).map((e) => ({ ...e, attrs: ` id="${getAttr(e, 'r:id')}"` })) : []);
    const used = new Map<string, number>();
    for (const node of charts(doc)) {
      const id = getAttr(node, 'r:id')!;
      const n = (used.get(id) ?? 0) + 1;
      used.set(id, n);
      const relation = this.target.relation('word/document.xml', id);
      if (n <= Math.max(1, known.get(id) ?? 0) || !relation) continue;
      const copy = await this.target.copyPart(resolvePart('word/document.xml', getAttr(relation, 'Target')!));
      const root = this.target.rels('word/document.xml');
      const next = clone(relation);
      let free = 1;
      while (this.target.relation('word/document.xml', `rIdPf${free}`)) free++;
      setAttr(next, 'Id', `rIdPf${free}`);
      setAttr(next, 'Target', `/${copy}`);
      root.kids.push(next);
      setAttr(node, 'r:id', `rIdPf${free}`);
    }
  }

  private nextDrawingId(): number {
    if (!this.drawingId) {
      const doc = this.target.part('word/document.xml')!;
      this.drawingId = Math.max(1000, ...findEls(doc, (e) => e.name === 'wp:docPr').map((e) => Number(getAttr(e, 'id')) || 0));
    }
    return ++this.drawingId;
  }

  /**
   * Generat fără aliniere înseamnă „la stânga” pe ecran; dacă în fișier stilul ar alinia altfel, se scrie
   * explicit, ca paragraful nou să nu moștenească „justify”.
   */
  private inheritNothing(element: XEl): void {
    const styles = this.target.part('word/styles.xml');
    if (!styles) return;
    const list = styleList(this.target);
    const byId = new Map(list.map((s) => [getAttr(s, 'w:styleId'), s]));
    const fallback = list.find((s) => getAttr(s, 'w:type') === 'paragraph' && ['1', 'true'].includes(getAttr(s, 'w:default') ?? ''));
    const jcOf = (pPr: XEl | undefined) => getAttr(kidOf(pPr, 'w:jc'), 'w:val');
    const defaults = jcOf(kidOf(kidOf(kidOf(rootEl(styles), 'w:docDefaults'), 'w:pPrDefault'), 'w:pPr'));
    const paragraphs = element.name === 'w:p' ? [element] : findEls(element, (e) => e.name === 'w:p');
    for (const p of paragraphs) {
      let pPr = kidOf(p, 'w:pPr');
      if (jcOf(pPr)) continue;
      const id = getAttr(kidOf(pPr, 'w:pStyle'), 'w:val');
      let style = id ? byId.get(id) : fallback;
      let jc: string | undefined;
      for (let n = 0; style && !jc && n < 12; n++) {
        jc = jcOf(kidOf(style, 'w:pPr'));
        style = byId.get(getAttr(kidOf(style, 'w:basedOn'), 'w:val'));
      }
      jc ??= defaults;
      if (!jc || jc === 'left' || jc === 'start') continue;
      if (!pPr) p.kids.unshift((pPr = el('w:pPr')));
      setChild(pPr, 'w:jc', el('w:jc', { 'w:val': 'left' }), PPR_ORDER);
      p.empty = false;
    }
  }
}
