/**
 * Comentariile unui .docx, numai pentru citire: textul lor pentru panou și semnele de interval, pe care
 * HTML-ul le primește înapoi ca `<span data-pf-comment>`. În fișier nu se schimbă nimic.
 */
import type JSZip from 'jszip';
import type { DocComment, DocCommentReply } from '../shared/types';
import { decodeXml, findEls, getAttr, isEl, parseXml, type XEl } from './xml-tree';

const MARK = '\uE001';
const MARKERS = /\uE001([SE])(\d+)\uE001/g;

function plainText(node: XEl): string {
  if (node.name === 'w:t') return decodeXml(node.kids.filter((k): k is string => !isEl(k)).join(''));
  if (node.name === 'w:tab') return '\t';
  if (node.name === 'w:br' || node.name === 'w:cr') return '\n';
  if (node.name === 'w:drawing' || node.name === 'w:pict') return '[imagine]';
  if (node.name === 'mc:Choice' || node.name === 'w:del' || node.name === 'w:pPr') return '';
  return node.kids.filter(isEl).map(plainText).join('');
}

interface Entry extends DocCommentReply {
  id: string;
  paraId?: string;
  parent?: string;
  done: boolean;
}

async function readEntries(zip: JSZip): Promise<Entry[]> {
  const xml = await zip.file('word/comments.xml')?.async('string');
  if (!xml) return [];
  const extended = await zip.file('word/commentsExtended.xml')?.async('string');
  const extra = new Map(
    extended
      ? findEls(parseXml(extended), (e) => e.name === 'w15:commentEx').map((e) => [
          getAttr(e, 'w15:paraId'),
          { parent: getAttr(e, 'w15:paraIdParent'), done: ['1', 'true'].includes(getAttr(e, 'w15:done') ?? '') },
        ])
      : [],
  );
  return findEls(parseXml(xml), (e) => e.name === 'w:comment').map((comment) => {
    const paragraphs = findEls(comment, (e) => e.name === 'w:p');
    // Legătura cu răspunsurile e pe ultimul paragraf al comentariului.
    const paraId = getAttr(paragraphs[paragraphs.length - 1], 'w14:paraId');
    const found = paraId ? extra.get(paraId) : undefined;
    return {
      id: getAttr(comment, 'w:id') ?? '',
      author: getAttr(comment, 'w:author') ?? '',
      date: getAttr(comment, 'w:date'),
      text: paragraphs.map(plainText).join('\n').trim(),
      paraId,
      parent: found?.parent,
      done: found?.done ?? false,
    };
  });
}

/** Unde stă în `document.xml` fiecare comentariu. */
const positionOf = (xml: string, kind: 'commentRangeStart' | 'commentRangeEnd' | 'commentReference', id: string) =>
  xml.search(new RegExp(`<w:${kind}\\b[^>]*\\bw:id="${id.replace(/[^\w-]/g, '')}"`));

/**
 * Pune semnele de interval în textul de lângă `commentRangeStart/End`; fără interval (sau cu unul gol),
 * pe cuvântul de lângă trimitere. `anchored` = comentariile care au primit semne.
 */
export function markComments(docXml: string, ids: string[]): { xml: string; anchored: Set<string> } {
  const anchored = new Set<string>();
  if (ids.length === 0) return { xml: docXml, anchored };
  // Mammoth citește doar `mc:Fallback`.
  const hidden = [...docXml.matchAll(/<mc:Choice\b[\s\S]*?<\/mc:Choice>/g)].map((m) => [m.index, m.index + m[0].length]);
  const texts = [...docXml.matchAll(/(<w:t(?:\s[^>]*)?(?<!\/)>)([^<]+)<\/w:t>/g)]
    .map((m) => ({ from: m.index + m[1].length, to: m.index + m[1].length + m[2].length, content: m[2] }))
    .filter((t) => !hidden.some(([a, b]) => t.from > a && t.from < b));
  const inserts: { at: number; mark: string }[] = [];
  // Semnele poartă doar id-uri numerice, ca în Word.
  for (const id of ids.filter((i) => /^\d+$/.test(i))) {
    const start = positionOf(docXml, 'commentRangeStart', id);
    const end = positionOf(docXml, 'commentRangeEnd', id);
    const reference = positionOf(docXml, 'commentReference', id);
    let from: number | undefined;
    let to: number | undefined;
    if (start >= 0 && end > start) {
      const inside = texts.filter((t) => t.from > start && t.to < end);
      from = inside[0]?.from;
      to = inside[inside.length - 1]?.to;
    }
    if (from === undefined || to === undefined) {
      const at = reference >= 0 ? reference : start;
      if (at < 0) continue;
      const paragraph = Math.max(docXml.lastIndexOf('<w:p ', at), docXml.lastIndexOf('<w:p>', at));
      const before = texts.filter((t) => t.to < at && t.from > paragraph).pop();
      if (before) {
        const word = before.content.search(/\S+\s*$/);
        from = before.from + Math.max(0, word);
        to = before.to;
      } else {
        const after = texts.find((t) => t.from > at);
        if (!after) continue;
        from = after.from;
        to = after.from + (after.content.match(/^\s*\S+/)?.[0].length ?? after.content.length);
      }
      // O tăietură în mijlocul unei entități ar strica XML-ul.
      if (/&[^;<]*$/.test(docXml.slice(Math.max(0, from - 10), from))) continue;
    }
    anchored.add(id);
    inserts.push({ at: from, mark: `${MARK}S${id}${MARK}` }, { at: to, mark: `${MARK}E${id}${MARK}` });
  }
  inserts.sort((a, b) => a.at - b.at);
  let xml = '';
  let last = 0;
  for (const { at, mark } of inserts) {
    xml += docXml.slice(last, at) + mark;
    last = at;
  }
  return { xml: xml + docXml.slice(last), anchored };
}

/** Semnele din HTML devin `<span data-pf-comment>` în jurul textului și al imaginilor dintre ele. */
export function wrapComments(html: string): string {
  if (!html.includes(MARK)) return html;
  const open: string[] = [];
  const wrap = (part: string) =>
    open.reduceRight((inner, id) => `<span data-pf-comment="${id}">${inner}</span>`, part);
  return html.replace(/<(?:"[^"]*"|'[^']*'|[^>"'])*>|[^<]+/g, (token) => {
    if (token[0] === '<') {
      const clean = token.replace(MARKERS, '');
      return /^<img\b/.test(clean) && open.length > 0 ? wrap(clean) : clean;
    }
    let out = '';
    let last = 0;
    for (const m of token.matchAll(MARKERS)) {
      const before = token.slice(last, m.index);
      if (before) out += wrap(before);
      if (m[1] === 'S') open.push(m[2]);
      else if (open.includes(m[2])) open.splice(open.lastIndexOf(m[2]), 1);
      last = m.index + m[0].length;
    }
    const rest = token.slice(last);
    return rest ? out + wrap(rest) : out;
  });
}

/** Comentariile de arătat, în ordinea documentului, cu răspunsurile sub cel la care răspund. */
export async function readComments(zip: JSZip): Promise<{ comments: DocComment[]; rootIds: string[] }> {
  const entries = await readEntries(zip);
  if (entries.length === 0) return { comments: [], rootIds: [] };
  const docXml = (await zip.file('word/document.xml')?.async('string')) ?? '';
  const others = await Promise.all(
    zip.file(/^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/).map((f) => f.async('string')),
  );
  const at = (id: string) => {
    const found = [positionOf(docXml, 'commentRangeStart', id), positionOf(docXml, 'commentReference', id)].filter((p) => p >= 0);
    if (found.length) return Math.min(...found);
    // Pomenit doar în antet sau note: la sfârșit. Nepomenit nicăieri: Word nu-l arată.
    return others.some((xml) => positionOf(xml, 'commentReference', id) >= 0) ? docXml.length : -1;
  };
  const byPara = new Map(entries.filter((e) => e.paraId).map((e) => [e.paraId!, e]));
  const rootOf = (entry: Entry): Entry => {
    const seen = new Set<Entry>();
    let node = entry;
    while (node.parent && byPara.has(node.parent) && !seen.has(node)) {
      seen.add(node);
      node = byPara.get(node.parent)!;
    }
    return node;
  };
  const roots = entries
    .filter((e) => rootOf(e) === e)
    .map((e) => ({ entry: e, at: at(e.id) }))
    .filter((r) => r.at >= 0)
    .sort((a, b) => a.at - b.at);
  const comments: DocComment[] = roots.map(({ entry }) => ({
    id: entry.id,
    author: entry.author,
    date: entry.date,
    text: entry.text,
    done: entry.done,
    anchored: false,
    replies: entries
      .filter((e) => e !== entry && rootOf(e) === entry)
      .map(({ author, date, text }) => ({ author, date, text })),
  }));
  const { anchored } = markComments(docXml, comments.map((c) => c.id));
  for (const comment of comments) comment.anchored = anchored.has(comment.id);
  return { comments, rootIds: comments.map((c) => c.id) };
}
