/**
 * Parcursul unic al unui `spTree` din .pptx: elementele în ordinea din fișier, cu grupurile desfăcute.
 * Elementele din grupuri primesc coordonatele lor pe slide (și umplerea grupului, pentru `grpFill`).
 * Funcții pure pe XML, fără acces la fișiere.
 */

export type TreeKind = 'sp' | 'pic' | 'cxnSp' | 'graphicFrame';

export interface TreeElement {
  /** Forma vine din desenul unei diagrame SmartArt. */
  diagram?: boolean;
  kind: TreeKind;
  xml: string;
  /** Dintr-un grup: poate fi oricât de mic. */
  grouped: boolean;
  /** Grupurile în care stă, de la cel mai din afară: `cheie:nume`. Lipsă = în niciunul. */
  group?: string[];
}

/** Geometria unui `xfrm`: poziția și mărimea în EMU, rotirea în grade. */
export interface Xfrm {
  x: number;
  y: number;
  cx: number;
  cy: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

export interface GroupXfrm {
  x: number;
  y: number;
  cx: number;
  cy: number;
  chX: number;
  chY: number;
  chCx: number;
  chCy: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

const KINDS: Record<string, TreeKind> = {
  'p:sp': 'sp',
  'p:pic': 'pic',
  'p:cxnSp': 'cxnSp',
  'p:graphicFrame': 'graphicFrame',
};

interface Child {
  name: string;
  xml: string;
}

/** Comentariu sau tag; bucățile dintre ghilimele se iau întregi, nu caracter cu caracter. */
const TAGS = /<!--[\s\S]*?-->|<(\/?)([A-Za-z_][\w.:-]*)((?:[^>"'/]+(?![^>"'/])|"[^"]*"|'[^']*'|\/(?!>))*)(\/?)>/g;

/** Citirea unei forme cere de multe ori copiii aceluiași fragment (umplere, contur, efecte). */
const seen = new Map<string, Child[]>();
const SEEN_MAX = 400;

/** Copiii direcți ai unui fragment XML, fiecare cu tot cu tagurile lui. Lista întoarsă nu se modifică. */
export function childElements(inner: string): Child[] {
  const known = seen.get(inner);
  if (known) return known;
  const out: Child[] = [];
  const tags = new RegExp(TAGS);
  let depth = 0;
  let start = 0;
  let name = '';
  for (let m = tags.exec(inner); m; m = tags.exec(inner)) {
    const [token, closing, tag, , selfClosing] = m;
    if (tag === undefined) continue;
    if (closing) {
      if (depth === 0) continue;
      depth--;
      if (depth === 0) out.push({ name, xml: inner.slice(start, m.index + token.length) });
    } else if (selfClosing) {
      if (depth === 0) out.push({ name: tag, xml: token });
    } else {
      if (depth === 0) {
        start = m.index;
        name = tag;
      }
      depth++;
    }
  }
  if (seen.size >= SEEN_MAX) seen.clear();
  seen.set(inner, out);
  return out;
}

/** Ce e între tagul de deschidere și cel de închidere. */
export function innerXml(xml: string): string {
  const open = xml.indexOf('>');
  const close = xml.lastIndexOf('</');
  return open >= 0 && close > open ? xml.slice(open + 1, close) : '';
}

const attrOf = (tag: string, name: string): string | undefined =>
  tag.match(new RegExp(`(?:^|\\s)${name}\\s*=\\s*"([^"]*)"`))?.[1];

const XFRM = /<(a|p):xfrm\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1:xfrm>)/;

/** Primul `xfrm` din fragment; null dacă nu are poziție și mărime. */
export function readXfrm(xml: string): Xfrm | null {
  const m = xml.match(XFRM);
  if (!m) return null;
  const off = m[3]?.match(/<a:off\b([^>]*?)\/?>/)?.[1];
  const ext = m[3]?.match(/<a:ext\b(?=[^>]*\bc[xy]=)([^>]*?)\/?>/)?.[1];
  if (off === undefined || ext === undefined) return null;
  const flag = (name: string) => ['1', 'true'].includes(attrOf(m[2], name) ?? '');
  return {
    x: Number(attrOf(off, 'x') ?? 0),
    y: Number(attrOf(off, 'y') ?? 0),
    cx: Number(attrOf(ext, 'cx') ?? 0),
    cy: Number(attrOf(ext, 'cy') ?? 0),
    rot: normalizeDeg(Number(attrOf(m[2], 'rot') ?? 0) / 60000),
    flipH: flag('flipH'),
    flipV: flag('flipV'),
  };
}

export function normalizeDeg(deg: number): number {
  const d = ((deg % 360) + 360) % 360;
  return Math.round(d * 100) / 100 === 360 ? 0 : Math.round(d * 100) / 100;
}

function readGroupXfrm(grpSpPr: string): GroupXfrm | null {
  const base = readXfrm(grpSpPr);
  if (!base) return null;
  const chOff = grpSpPr.match(/<a:chOff\b([^>]*?)\/?>/)?.[1];
  const chExt = grpSpPr.match(/<a:chExt\b([^>]*?)\/?>/)?.[1];
  return {
    ...base,
    chX: Number(attrOf(chOff ?? '', 'x') ?? base.x),
    chY: Number(attrOf(chOff ?? '', 'y') ?? base.y),
    chCx: Number(attrOf(chExt ?? '', 'cx') ?? base.cx),
    chCy: Number(attrOf(chExt ?? '', 'cy') ?? base.cy),
  };
}

/** Coordonatele unui copil al grupului `g`, aduse în sistemul în care stă grupul. */
export function applyGroup(el: Xfrm, g: GroupXfrm): Xfrm {
  const sx = g.chCx ? g.cx / g.chCx : 1;
  const sy = g.chCy ? g.cy / g.chCy : 1;
  let x = g.x + (el.x + el.cx / 2 - g.chX) * sx;
  let y = g.y + (el.y + el.cy / 2 - g.chY) * sy;
  // Un copil rotit aproape de 90° își întinde lățimea pe verticală: scările se schimbă între ele.
  const turned = (el.rot >= 45 && el.rot < 135) || (el.rot >= 225 && el.rot < 315);
  const cx = el.cx * (turned ? sy : sx);
  const cy = el.cy * (turned ? sx : sy);
  let { rot, flipH, flipV } = el;
  const gx = g.x + g.cx / 2;
  const gy = g.y + g.cy / 2;
  if (g.flipH) {
    x = 2 * gx - x;
    flipH = !flipH;
    rot = -rot;
  }
  if (g.flipV) {
    y = 2 * gy - y;
    flipV = !flipV;
    rot = -rot;
  }
  if (g.rot) {
    const a = (g.rot * Math.PI) / 180;
    const dx = x - gx;
    const dy = y - gy;
    x = gx + dx * Math.cos(a) - dy * Math.sin(a);
    y = gy + dx * Math.sin(a) + dy * Math.cos(a);
    rot += g.rot;
  }
  return { x: x - cx / 2, y: y - cy / 2, cx, cy, rot: normalizeDeg(rot), flipH, flipV };
}

function withXfrm(xml: string, f: Xfrm): string {
  return xml.replace(XFRM, (_m, prefix: string) => {
    const attrs = `${f.rot ? ` rot="${Math.round(f.rot * 60000)}"` : ''}${f.flipH ? ' flipH="1"' : ''}${f.flipV ? ' flipV="1"' : ''}`;
    return `<${prefix}:xfrm${attrs}><a:off x="${Math.round(f.x)}" y="${Math.round(f.y)}"/><a:ext cx="${Math.round(f.cx)}" cy="${Math.round(f.cy)}"/></${prefix}:xfrm>`;
  });
}

function sizePaths(xml: string, own: Xfrm): string {
  return xml.replace(/<a:pathLst\b[\s\S]*?<\/a:pathLst>/, (list) =>
    list.replace(/<a:path\b([^>]*?)(\/?)>/g, (_m, attrs: string, slash: string) => {
      const add = `${/\sw="/.test(attrs) ? '' : ` w="${Math.round(own.cx)}"`}${/\sh="/.test(attrs) ? '' : ` h="${Math.round(own.cy)}"`}`;
      return `<a:path${add}${attrs}${slash}>`;
    }),
  );
}

/** Umplerea unui grup (din `grpSpPr`), pentru copiii cu `grpFill`. */
function groupFill(grpSpPr: string, inherited: string | undefined): string | undefined {
  for (const child of childElements(innerXml(grpSpPr))) {
    if (child.name === 'a:grpFill') return inherited;
    if (/^a:(?:solidFill|gradFill|noFill|blipFill|pattFill)$/.test(child.name)) return child.xml;
  }
  return inherited;
}

export interface SpTreeWalk {
  elements: TreeElement[];
  groups: number;
}

/** `outer` = grupurile în care stă deja tot arborele, de la cel mai din afară spre interior. */
export function walkTree(inner: string, outer: GroupXfrm[] = []): SpTreeWalk {
  const elements: TreeElement[] = [];
  let groups = 0;

  const visit = (fragment: string, chain: GroupXfrm[], fill: string | undefined, grouped: boolean, path: string[] = []): void => {
    for (const { name, xml } of childElements(fragment)) {
      const kind = KINDS[name];
      if (kind) {
        let out = xml;
        if (fill) out = out.replace(/<a:grpFill\s*\/>/g, () => fill);
        if (chain.length > 0) {
          let geo = readXfrm(out);
          if (geo) {
            for (let i = chain.length - 1; i >= 0; i--) geo = applyGroup(geo, chain[i]);
            // Traseele fără `w`/`h` sunt în EMU-ii formei: după scalare le-ar citi la altă mărime.
            out = sizePaths(out, readXfrm(out)!);
            out = withXfrm(out, geo);
          }
        }
        elements.push({ kind, xml: out, grouped, ...(path.length > 0 ? { group: path } : {}) });
      } else if (name === 'p:grpSp') {
        groups++;
        const body = innerXml(xml);
        const props = childElements(body).find((c) => c.name === 'p:grpSpPr')?.xml ?? '';
        const geo = readGroupXfrm(props);
        const label = body.match(/<p:cNvPr\b[^>]*?\sname="([^"]*)"/)?.[1] ?? '';
        visit(body, geo ? [...chain, geo] : chain, groupFill(props, fill), true, [...path, `${groups}:${label}`]);
      } else if (name === 'mc:AlternateContent') {
        visit(innerXml(pickAlternate(xml)), chain, fill, grouped, path);
      }
    }
  };

  visit(inner, outer, undefined, outer.length > 0);
  return { elements, groups };
}

/**
 * O singură variantă din `mc:AlternateContent`: cea de rezervă, afară de cazul când ea ar pierde ce știm
 * să citim din prima (textul unei casete cu ecuații, un grafic de tip nou).
 */
function pickAlternate(xml: string): string {
  const parts = childElements(innerXml(xml));
  const choice = parts.find((p) => p.name === 'mc:Choice')?.xml;
  const fallback = parts.find((p) => p.name === 'mc:Fallback')?.xml;
  if (!choice) return fallback ?? '';
  if (!fallback || /<cx:chart\b/.test(choice)) return choice;
  const written = (s: string) => [...s.matchAll(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)].some((m) => m[1].trim());
  return written(choice) && !written(fallback) ? choice : fallback;
}

/**
 * Pune la loc grupurile în XML-ul scris de pptxgenjs: `of[i]` e traseul obiectului al i-lea din `spTree`.
 * Copiii au deja coordonatele de pe slide, deci grupul are `chOff` = `off` și `chExt` = `ext`.
 */
export function regroup(xml: string, of: (string[] | undefined)[]): string {
  const open = xml.search(/<p:spTree\b/);
  const close = xml.lastIndexOf('</p:spTree>');
  if (open < 0 || close < 0 || !of.some(Boolean)) return xml;
  const start = xml.indexOf('>', open) + 1;
  const all = childElements(xml.slice(start, close));
  const head = all.filter((c) => !KINDS[c.name]).map((c) => c.xml);
  const items = all.filter((c) => KINDS[c.name]).map((c, i) => ({ xml: c.xml, path: of[i] ?? [] }));
  let next = 5000;
  const wrap = (list: typeof items, depth: number): string => {
    let out = '';
    for (let i = 0; i < list.length; ) {
      const key = list[i].path[depth];
      let j = i + 1;
      while (key !== undefined && j < list.length && list[j].path[depth] === key) j++;
      const run = list.slice(i, j);
      i = j;
      if (key === undefined) out += run[0].xml;
      else out += groupXml(next++, key.slice(key.indexOf(':') + 1), wrap(run, depth + 1));
    }
    return out;
  };
  return `${xml.slice(0, start)}${head.join('')}${wrap(items, 0)}${xml.slice(close)}`;
}

function groupXml(id: number, name: string, children: string): string {
  const boxes = [...children.matchAll(/<(?:a|p):xfrm\b[^>]*>[\s\S]*?<\/(?:a|p):xfrm>/g)].map((m) => readXfrm(m[0])).filter((b): b is Xfrm => b !== null);
  if (boxes.length === 0) return children;
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  const cx = Math.max(...boxes.map((b) => b.x + b.cx)) - x;
  const cy = Math.max(...boxes.map((b) => b.y + b.cy)) - y;
  return (
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></p:grpSpPr>` +
    `${children}</p:grpSp>`
  );
}

/** `spTree`-ul unui slide, aranjament sau model. */
export function walkSpTree(xml: string): SpTreeWalk {
  const open = xml.search(/<p:spTree\b/);
  const close = xml.lastIndexOf('</p:spTree>');
  if (open < 0 || close < 0) return { elements: [], groups: 0 };
  return walkTree(xml.slice(xml.indexOf('>', open) + 1, close));
}

/**
 * Formele desenate ale unei diagrame SmartArt (`dsp:drawing`), ca un grup așezat în cadrul diagramei.
 */
export function smartArtElements(drawingXml: string, frame: Xfrm): TreeElement[] {
  const xml = drawingXml.replace(/<(\/?)dsp:/g, '<$1p:');
  const open = xml.search(/<p:spTree\b/);
  const close = xml.lastIndexOf('</p:spTree>');
  if (open < 0 || close < 0) return [];
  const group: GroupXfrm = { ...frame, chX: 0, chY: 0, chCx: frame.cx, chCy: frame.cy };
  return walkTree(xml.slice(xml.indexOf('>', open) + 1, close), [group]).elements.map((el) =>
    // Formele diagramei rămân un singur obiect (grup) la salvare.
    turnVerticalText({ ...el, diagram: true, group: ['d:Diagramă', ...(el.group ?? [])], xml: flattenBulletLevel(el.xml) }),
  );
}

/**
 * Diagramele scriu toate bulinele unei casete pe nivelul 1 sau mai adânc; fără nivelul de deasupra lor,
 * ele sunt de fapt nivelul de bază.
 */
function flattenBulletLevel(xml: string): string {
  const paras = xml.match(/<a:p>[\s\S]*?<\/a:p>/g)?.filter((p) => /<a:t>[^<]/.test(p)) ?? [];
  const levels = paras.map((p) => Number(p.match(/<a:pPr\b[^>]*\blvl="(\d)"/)?.[1] ?? 0));
  const least = levels.length > 0 ? Math.min(...levels) : 0;
  if (least === 0) return xml;
  return xml.replace(/(<a:pPr\b[^>]*\blvl=")(\d)"/g, (_m, head: string, lvl: string) => `${head}${Math.max(0, Number(lvl) - least)}"`);
}

/**
 * Textul vertical dintr-o diagramă: nu avem text vertical, dar un dreptunghi culcat și rotit arată la fel
 * și rămâne așa la salvare.
 */
function turnVerticalText(el: TreeElement): TreeElement {
  const vert = el.xml.match(/<a:bodyPr\b[^>]*\bvert="(vert270|vert)"/)?.[1];
  const f = vert ? readXfrm(el.xml) : null;
  if (!f || f.rot || f.flipH || f.flipV || !/\bprst="(?:rect|roundRect)"/.test(el.xml)) return el;
  const turned = { ...f, x: f.x + (f.cx - f.cy) / 2, y: f.y + (f.cy - f.cx) / 2, cx: f.cy, cy: f.cx };
  return { ...el, grouped: true, xml: withXfrm(el.xml, { ...turned, rot: vert === 'vert270' ? 270 : 90 }) };
}
