import fs from 'node:fs/promises';
import path from 'node:path';
import { writeFileAtomic } from './fs-safe';
import MarkdownIt from 'markdown-it';
import TurndownService from 'turndown';
import { gfm } from 'turndown-plugin-gfm';
import type { DocxSavePayload } from '../shared/types';

const FRONTMATTER_RE = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/;

const IMAGE_MIME_BY_EXT: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.bmp': 'image/bmp',
};

const MAX_INLINE_IMAGE_BYTES = 10 * 1024 * 1024;

export function isMarkdownPath(filePath: string): boolean {
  return /\.(md|markdown)$/i.test(filePath);
}

function createMarkdownParser() {
  const md = new MarkdownIt({
    html: false,
    linkify: false,
    typographer: false,
    breaks: false,
  });

  // MD.1 (1): prevent markdown-it's reference rule from consuming [^id]: footnote definitions
  const ruler = md.block.ruler as unknown as {
    __rules__: Array<{
      name: string;
      fn: (state: unknown, startLine: number, endLine: number, silent: boolean) => boolean;
    }>;
  };
  const refRule = ruler.__rules__.find((r) => r.name === 'reference');
  if (refRule) {
    const origRef = refRule.fn;
    md.block.ruler.at('reference', (state, startLine, endLine, silent) => {
      const pos = state.bMarks[startLine] + state.tShift[startLine];
      const max = state.eMarks[startLine];
      if (state.src.slice(pos, Math.min(pos + 2, max)) === '[^') {
        return false;
      }
      return origRef(state, startLine, endLine, silent);
    });
  }

  // MD.1 (1) + MD.2 + MD.3: keep each [^id]: footnote definition (including continuation lines) as its own block,
  // stopping wherever a paragraph would stop
  md.block.ruler.before('paragraph', 'footnote_def', (state, startLine, endLine, silent) => {
    if (state.sCount[startLine] - state.blkIndent >= 4) return false;
    const pos = state.bMarks[startLine] + state.tShift[startLine];
    const max = state.eMarks[startLine];
    const firstLine = state.src.slice(pos, max);
    if (!/^\[\^[^\s\]]+\]:/.test(firstLine)) return false;
    if (silent) return true;

    const terminatorRules = state.md.block.ruler.getRules('paragraph');
    const oldParentType = state.parentType;
    state.parentType = 'paragraph';

    const lines = [firstLine];
    let nextLine = startLine + 1;
    for (; nextLine < endLine && !state.isEmpty(nextLine); nextLine++) {
      const nextPos = state.bMarks[nextLine] + state.tShift[nextLine];
      const nextMax = state.eMarks[nextLine];
      const nextText = state.src.slice(nextPos, nextMax);

      if (state.sCount[nextLine] - state.blkIndent <= 3) {
        if (/^\[\^[^\s\]]+\]:/.test(nextText)) break;
        if (state.sCount[nextLine] >= 0) {
          let terminate = false;
          for (let i = 0; i < terminatorRules.length; i++) {
            if (terminatorRules[i](state, nextLine, endLine, true)) {
              terminate = true;
              break;
            }
          }
          if (terminate) break;
        }
      }

      lines.push(nextText);
    }

    const open = state.push('paragraph_open', 'p', 1);
    open.map = [startLine, nextLine];
    const inline = state.push('inline', '', 0);
    inline.content = lines.join('\n');
    inline.map = [startLine, nextLine];
    inline.children = [];
    state.push('paragraph_close', 'p', -1);

    state.parentType = oldParentType;
    state.line = nextLine;
    return true;
  });

  return md;
}

const ALIGN_MARKER_MAP: Record<string, string> = {
  left: ':--',
  center: ':-:',
  right: '--:',
};

interface DomLikeNode {
  nodeType?: number;
  nodeName?: string;
  textContent?: string | null;
  parentNode?: DomLikeNode | null;
  previousSibling?: DomLikeNode | null;
  nextSibling?: DomLikeNode | null;
  firstChild?: DomLikeNode | null;
  childNodes?: ArrayLike<DomLikeNode>;
  getAttribute?(name: string): string | null;
}

function getElementChildren(node: DomLikeNode | null | undefined): DomLikeNode[] {
  if (!node?.childNodes) return [];
  const list: DomLikeNode[] = [];
  for (let i = 0; i < node.childNodes.length; i++) {
    const child = node.childNodes[i];
    if (child && child.nodeType === 1) list.push(child);
  }
  return list;
}

function isHeadingTableRow(tr: DomLikeNode): boolean {
  const parent = tr.parentNode;
  if (!parent) return false;
  const parentTag = parent.nodeName?.toUpperCase();
  if (parentTag === 'THEAD') return true;
  const rowSiblings = getElementChildren(parent);
  const isFirstRow = rowSiblings[0] === tr;
  const prev = parent.previousSibling;
  const isFirstTbody =
    parentTag === 'TBODY' &&
    (!prev || (prev.nodeName?.toUpperCase() === 'THEAD' && /^\s*$/.test(prev.textContent ?? '')));
  if (!isFirstRow || (parentTag !== 'TABLE' && !isFirstTbody)) return false;
  const cells = getElementChildren(tr);
  return cells.length > 0 && cells.every((c) => c.nodeName?.toUpperCase() === 'TH');
}

function getCellAlignment(cell: DomLikeNode): string {
  const style = cell.getAttribute?.('style') || '';
  const styleMatch = style.match(/text-align\s*:\s*(left|center|right)/i);
  if (styleMatch) return styleMatch[1].toLowerCase();
  const attr = (cell.getAttribute?.('align') || '').trim().toLowerCase();
  return attr;
}

function formatTableCell(content: string, node: unknown): string {
  const el = node as { parentNode?: { childNodes?: ArrayLike<{ nodeType?: number }> } | null };
  const childNodes = el.parentNode?.childNodes;
  let index = 0;
  if (childNodes) {
    let cellIdx = 0;
    for (let i = 0; i < childNodes.length; i++) {
      const child = childNodes[i];
      if (child === el) {
        index = cellIdx;
        break;
      }
      if (child && child.nodeType === 1) {
        cellIdx += 1;
      }
    }
  }
  const prefix = index === 0 ? '| ' : ' ';
  const singleLine = content.replace(/\n+/g, ' ').trim();
  const escaped = singleLine.replace(/\\\|/g, '|').replace(/\|/g, '\\|');
  return `${prefix}${escaped} |`;
}

function createTurndownService(): TurndownService {
  const td = new TurndownService({
    headingStyle: 'atx',
    hr: '---',
    bulletListMarker: '-',
    codeBlockStyle: 'fenced',
    emDelimiter: '*',
    strongDelimiter: '**',
  });
  td.use(gfm);

  // T1 (M1): markdown-it requires ~~text~~ (turndown-plugin-gfm emits ~text~)
  td.addRule('strikethrough', {
    filter(node) {
      const tag = node.nodeName.toUpperCase();
      return tag === 'DEL' || tag === 'S' || tag === 'STRIKE';
    },
    replacement(content) {
      return `~~${content}~~`;
    },
  });

  // T2 (M2): escape literal | inside table cells as \|
  td.addRule('tableCell', {
    filter: ['th', 'td'],
    replacement(content, node) {
      return formatTableCell(content, node);
    },
  });

  // T3 (M3): preserve column alignment from style="text-align:..." or align="..."
  td.addRule('tableRow', {
    filter: 'tr',
    replacement(content, node) {
      const tr = node as unknown as DomLikeNode;
      let borderCells = '';
      if (isHeadingTableRow(tr)) {
        for (const cell of getElementChildren(tr)) {
          const align = getCellAlignment(cell);
          const border = ALIGN_MARKER_MAP[align] || '---';
          borderCells += formatTableCell(border, cell);
        }
      }
      return `\n${content}${borderCells ? `\n${borderCells}` : ''}`;
    },
  });

  // Preserve relative Markdown image path when edited in WYSIWYG
  td.addRule('patrufoiImage', {
    filter: 'img',
    replacement(_content, node) {
      const el = node as unknown as { getAttribute(name: string): string | null };
      const rawSrc = el.getAttribute('data-md-src') || el.getAttribute('src') || '';
      if (!rawSrc) return '';
      const alt = (el.getAttribute('alt') || '').replace(/\]/g, '\\]');
      const title = el.getAttribute('title');
      const titlePart = title ? ` "${title.replace(/"/g, '\\"')}"` : '';
      return `![${alt}](${rawSrc}${titlePart})`;
    },
  });

  // PageBreakNode renders <div data-page-break="true" class="pf-manual-break">
  td.addRule('patrufoiPageBreak', {
    filter(node) {
      const el = node as unknown as {
        nodeName: string;
        getAttribute?(name: string): string | null;
      };
      const tag = el.nodeName.toUpperCase();
      if (tag !== 'DIV' && tag !== 'SPAN') return false;
      return (
        el.getAttribute?.('data-page-break') === 'true' ||
        el.getAttribute?.('data-type') === 'page-break'
      );
    },
    replacement() {
      return '\n\n---\n\n';
    },
  });

  // R1.2: avoid trailing space on blank lines inside blockquotes (emit ">" instead of "> ")
  td.addRule('blockquote', {
    filter: 'blockquote',
    replacement(content) {
      const trimmed = content.replace(/^\n+|\n+$/g, '');
      const quoted = trimmed
        .split('\n')
        .map((line) => (line.length === 0 ? '>' : `> ${line}`))
        .join('\n');
      return `\n\n${quoted}\n\n`;
    },
  });

  // T7 (M6/noise): single-space bullet (- ) and ordered (n. ) markers with marker-width indent
  td.addRule('listItem', {
    filter: 'li',
    replacement(content, node, options) {
      const el = node as unknown as DomLikeNode;
      const parent = el.parentNode;
      let prefix = `${options.bulletListMarker || '-'} `;
      let hasNextSibling = Boolean(el.nextSibling);
      if (parent) {
        const siblings = getElementChildren(parent);
        const index = siblings.indexOf(el);
        if (index !== -1) {
          hasNextSibling = index < siblings.length - 1;
        }
        if (parent.nodeName?.toUpperCase() === 'OL') {
          const start = parent.getAttribute?.('start');
          const num = start ? Number(start) + Math.max(0, index) : Math.max(0, index) + 1;
          prefix = `${num}. `;
        }
      }
      const isParagraph = /\n$/.test(content);
      let normalized = content.replace(/^\n+/, '').replace(/\n+$/, '') + (isParagraph ? '\n' : '');
      const indent = ' '.repeat(prefix.length);
      normalized = normalized.replace(/\n(?!\n|$)/gm, `\n${indent}`);
      return `${prefix}${normalized}${hasNextSibling ? '\n' : ''}`;
    },
  });

  // MD.1 (1): keep consecutive [^id]: footnote definitions on separate single-newline lines
  const isFootnoteDefNode = (n: DomLikeNode | null | undefined): boolean =>
    Boolean(
      n &&
        n.nodeType === 1 &&
        n.nodeName?.toUpperCase() === 'P' &&
        /^\[\^[^\s\]]+\]:/.test((n.textContent ?? '').trim()),
    );
  td.addRule('footnoteParagraph', {
    filter(node) {
      return isFootnoteDefNode(node as unknown as DomLikeNode);
    },
    replacement(content, node) {
      const el = node as unknown as DomLikeNode;
      const prevIsFn = isFootnoteDefNode(el.previousSibling);
      const nextIsFn = isFootnoteDefNode(el.nextSibling);
      const lead = prevIsFn ? '\n' : '\n\n';
      const trail = nextIsFn ? '\n' : '\n\n';
      return `${lead}${content}${trail}`;
    },
  });

  const defaultEscape = td.escape.bind(td);
  // T4/T5 (M4, M5): keep default escaping except task-list markers, footnotes, and word-internal underscores
  td.escape = (str: string): string => {
    let escaped = defaultEscape(str);
    escaped = escaped.replace(/^\\\[([ xX])\\\](?=\s|$)/, '[$1]');
    escaped = escaped.replace(/\\\[(\^[^\s\]]+)\\\]/g, '[$1]');
    escaped = escaped.replace(/(?<=[\p{L}\p{N}])\\_(?=[\p{L}\p{N}])/gu, '_');
    return escaped;
  };

  return td;
}

async function resolveRelativeImagesInHtml(
  html: string,
  baseDir: string,
  warnings: string[],
): Promise<string> {
  const imgSrcRe = /<img\b([^>]*?)\bsrc="([^"]+)"([^>]*)>/gi;
  const matches = [...html.matchAll(imgSrcRe)];
  if (matches.length === 0) return html;

  let result = html;
  for (const m of matches) {
    const fullTag = m[0];
    const before = m[1];
    const src = m[2];
    const after = m[3];

    if (/^(data:|https?:|file:|app:)/i.test(src)) continue;

    let decodedSrc = src;
    try {
      decodedSrc = decodeURIComponent(src);
    } catch {
      decodedSrc = src;
    }

    // R16: block UNC/SMB network paths and any traversal outside baseDir
    if (decodedSrc.startsWith('//') || decodedSrc.startsWith('\\\\')) {
      warnings.push(`Imaginea din rețea nu este permisă offline: ${src}`);
      continue;
    }

    const resolvedBase = path.resolve(baseDir);
    const absPath = path.resolve(resolvedBase, decodedSrc);
    const rel = path.relative(resolvedBase, absPath);
    if (!rel || rel.startsWith('..') || path.isAbsolute(rel)) {
      warnings.push(`Imaginea din afara folderului documentului nu este permisă: ${src}`);
      continue;
    }
    const ext = path.extname(absPath).toLowerCase();
    const mime = IMAGE_MIME_BY_EXT[ext];
    if (!mime) {
      warnings.push(`Imagine nesuportată sau format necunoscut: ${src}`);
      continue;
    }

    try {
      const stat = await fs.stat(absPath);
      if (stat.size > MAX_INLINE_IMAGE_BYTES) {
        warnings.push(`Imagine prea mare (>10 MB) pentru previzualizare: ${src}`);
        continue;
      }
      const buf = await fs.readFile(absPath);
      const dataUri = `data:${mime};base64,${buf.toString('base64')}`;
      const escapedOriginal = src.replace(/"/g, '&quot;');
      const replacement = `<img${before}src="${dataUri}" data-md-src="${escapedOriginal}"${after}>`;
      result = result.replace(fullTag, replacement);
    } catch {
      warnings.push(`Imaginea nu a fost găsită pe disc: ${src}`);
    }
  }
  return result;
}

export function convertHtmlToMarkdownText(html: string, frontmatter?: string): string {
  const td = createTurndownService();
  const normalizedHtml = (html || '<p></p>')
    .replace(/&nbsp;/g, ' ')
    .replace(/<colgroup\b[\s\S]*?<\/colgroup>/gi, '');
  const mdBody = td.turndown(normalizedHtml).replace(/\r\n/g, '\n').trimEnd();

  const parts: string[] = [];
  if (frontmatter && frontmatter.trim().length > 0) {
    parts.push(frontmatter.replace(/\r\n/g, '\n').trimEnd());
  }
  if (mdBody.length > 0) {
    parts.push(mdBody);
  }
  return parts.length > 0 ? `${parts.join('\n\n')}\n` : '';
}

export async function convertMarkdownTextToHtml(
  markdownText: string,
  filePath?: string,
): Promise<{
  html: string;
  warnings: string[];
  markdownFrontmatter?: string;
}> {
  let raw = markdownText;
  if (raw.charCodeAt(0) === 0xfeff) {
    raw = raw.slice(1);
  }

  let markdownFrontmatter: string | undefined;
  let body = raw;
  const fmMatch = raw.match(FRONTMATTER_RE);
  if (fmMatch) {
    markdownFrontmatter = fmMatch[0].replace(/\r\n/g, '\n').trimEnd();
    body = raw.slice(fmMatch[0].length);
  }

  const md = createMarkdownParser();
  const warnings: string[] = [];
  let html = md.render(body);
  if (filePath) {
    html = await resolveRelativeImagesInHtml(html, path.dirname(filePath), warnings);
  }

  if (!html.trim()) {
    html = '<p></p>';
  }
  if (markdownFrontmatter) {
    warnings.push('Metadatele YAML (frontmatter) de la începutul fișierului sunt păstrate la salvare.');
  }

  return { html, warnings, markdownFrontmatter };
}

export async function importMarkdownToHtml(filePath: string): Promise<{
  html: string;
  warnings: string[];
  markdownFrontmatter?: string;
}> {
  const raw = await fs.readFile(filePath, 'utf8');
  return convertMarkdownTextToHtml(raw, filePath);
}

export async function exportHtmlToMarkdown(
  filePath: string,
  payload: DocxSavePayload,
): Promise<void> {
  const output =
    payload.rawMarkdown !== undefined
      ? payload.rawMarkdown.replace(/\r\n/g, '\n')
      : convertHtmlToMarkdownText(payload.html ?? '<p></p>', payload.markdownFrontmatter);

  await writeFileAtomic(filePath, output, 'utf8');
}
