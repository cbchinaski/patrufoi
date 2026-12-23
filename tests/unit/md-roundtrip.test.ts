import { describe, expect, it } from 'vitest';
import MarkdownIt from 'markdown-it';
import {
  convertHtmlToMarkdownText,
  convertMarkdownTextToHtml,
} from '../../src/main/md-io';

const md = new MarkdownIt({
  html: false,
  linkify: false,
  typographer: false,
  breaks: false,
});

function normHtml(h: string): string {
  return h.replace(/\s+/g, ' ').replace(/> </g, '><').trim();
}

async function roundTrip(src: string): Promise<string> {
  const { html } = await convertMarkdownTextToHtml(src);
  return convertHtmlToMarkdownText(html).trimEnd();
}

interface ProbeCase {
  name: string;
  src: string;
  byteIdentical?: boolean;
  /** Render-equivalence skipped only when input uses syntax markdown-it with html:false does not parse as HTML/special syntax. */
  skipRenderEq?: boolean;
}

const CASES: ProbeCase[] = [
  { name: 'bold/italic', src: 'Text cu **aldin** și *cursiv* și ***ambele***.', byteIdentical: true },
  // normalization accepted: __x__ -> **x** and _x_ -> *x*
  { name: 'bold underscore', src: 'Text __aldin__ și _cursiv_.', byteIdentical: false },
  { name: 'strike', src: 'Text ~~tăiat~~ aici.', byteIdentical: true },
  { name: 'inline code', src: 'Rulează `npm test` acum.', byteIdentical: true },
  // normalization accepted: setext heading -> ATX #
  { name: 'heading setext', src: 'Titlu\n=====', byteIdentical: false },
  { name: 'headings atx', src: '# H1\n\n## H2\n\n### H3', byteIdentical: true },
  // normalization accepted: * bullet -> - bullet
  { name: 'bullets *', src: '* unu\n* doi', byteIdentical: false },
  { name: 'bullets -', src: '- unu\n- doi', byteIdentical: true },
  { name: 'nested list', src: '- unu\n  - unu.a\n  - unu.b\n- doi', byteIdentical: true },
  { name: 'ordered from 3', src: '3. trei\n4. patru', byteIdentical: true },
  { name: 'ordered with nested bullet', src: '1. a\n   - b', byteIdentical: true },
  { name: 'task list', src: '- [ ] de făcut\n- [x] făcut', byteIdentical: true },
  { name: 'blockquote nested', src: '> nivel 1\n>\n> > nivel 2', byteIdentical: true },
  { name: 'blockquote blank line', src: '> a\n>\n> b', byteIdentical: true },
  { name: 'code fence lang', src: '```python\nprint("x")\n```', byteIdentical: true },
  { name: 'hard break (2 spaces)', src: 'linia unu  \nlinia doi', byteIdentical: true },
  // normalization accepted: backslash hard break -> 2 spaces
  { name: 'hard break (backslash)', src: 'linia unu\\\nlinia doi', byteIdentical: false },
  { name: 'link + title', src: '[site](https://exemplu.ro "Titlu")', byteIdentical: true },
  // normalization accepted: reference link -> inline link
  { name: 'reference link', src: '[site][ref]\n\n[ref]: https://exemplu.ro', byteIdentical: false },
  // normalization accepted: <url> autolink -> [url](url)
  { name: 'autolink', src: '<https://exemplu.ro>', byteIdentical: false },
  // normalization accepted: turndown-plugin-gfm pads separator cells with spaces (| :-- | --: |)
  { name: 'table aligned', src: '| A | B |\n|:--|--:|\n| 1 | 2 |', byteIdentical: false },
  { name: 'table aligned (spaced)', src: '| A | B |\n| :-- | --: |\n| 1 | 2 |', byteIdentical: true },
  { name: 'table with pipe', src: '| A | B |\n| --- | --- |\n| a \\| b | c |', byteIdentical: true },
  { name: 'escaped chars', src: 'Preț 5\\*3 și \\_nu\\_ cursiv, 1\\. nu listă' },
  { name: 'underscore in word', src: 'fisier_nume_lung.md și snake_case', byteIdentical: true },
  { name: 'numbered at line start', src: '2026. A fost un an bun.' },
  { name: 'hash at line start', src: '#hashtag fără spațiu' },
  { name: 'inline html', src: 'Text cu <br> și <u>sub</u>.' },
  { name: 'html comment', src: '<!-- notă ascunsă -->\n\nText' },
  { name: 'footnote', src: 'Text[^1]\n\n[^1]: Notă de subsol.', byteIdentical: true },
  { name: 'footnote single word', src: 'Text[^1]\n\n[^1]: Notă.', byteIdentical: true },
  { name: 'footnote url', src: 'Text[^1]\n\n[^1]: https://sursa.ro/pagina', byteIdentical: true },
  {
    name: 'footnote consecutive',
    src: 'Vezi[^1] si[^2].\n\n[^1]: Unu doi.\n[^2]: Trei patru.',
    byteIdentical: true,
  },
  { name: 'loose list', src: '- a\n\n- b', byteIdentical: true },
  { name: 'emoji shortcode', src: 'Bravo :tada:' },
  { name: 'math', src: 'Formula $a^2+b^2$' },
  // normalization accepted: *** hr -> ---
  { name: 'hr ***', src: 'sus\n\n***\n\njos', byteIdentical: false },
  { name: 'diacritice', src: 'ăâîșț ĂÂÎȘȚ', byteIdentical: true },
];

describe('md-io round-trip fidelity', () => {
  it.each(CASES)('$name', async ({ src, byteIdentical, skipRenderEq }) => {
    const out1 = await roundTrip(src);
    const out2 = await roundTrip(out1);

    // 1. Stability: second pass produces identical output
    expect(out2).toBe(out1);

    // 2. Render-equivalence: markdown-it HTML of input equals output
    if (!skipRenderEq) {
      expect(normHtml(md.render(out1))).toBe(normHtml(md.render(src)));
    }

    // 3. Byte-identity for whitelisted constructs
    if (byteIdentical) {
      expect(out1).toBe(src.trimEnd());
    }
  });

  it('list continuation with blank line has no space-only lines', async () => {
    const src = '- unu\n\n  continuare\n- doi';
    const out = await roundTrip(src);
    expect(out.split('\n').some((line) => /^ +$/.test(line))).toBe(false);
    expect(await roundTrip(out)).toBe(out);
    expect(normHtml(md.render(out))).toBe(normHtml(md.render(src)));
  });

  it('multi-line footnote definitions stay intact without becoming code blocks', async () => {
    const indented = 'Text[^1]\n\n[^1]: Prima linie\n    continuare indentata.';
    const outIndented = await roundTrip(indented);
    expect(outIndented).toBe('Text[^1]\n\n[^1]: Prima linie continuare indentata.');
    expect(outIndented).not.toContain('```');

    const lazy = 'Text[^1]\n\n[^1]: Prima linie\ncontinuare lenesa.';
    const outLazy = await roundTrip(lazy);
    expect(outLazy).toBe('Text[^1]\n\n[^1]: Prima linie continuare lenesa.');

    const twoDefs = '[^1]: Unu.\n[^2]: Doi.';
    expect(await roundTrip(twoDefs)).toBe(twoDefs);
  });

  it('footnote definition stops where a paragraph would stop', async () => {
    const withHeading = 'Text[^1]\n\n[^1]: Nota.\n## Capitol nou';
    expect(await roundTrip(withHeading)).toBe('Text[^1]\n\n[^1]: Nota.\n\n## Capitol nou');

    const withList = 'Text[^1]\n\n[^1]: Nota.\n- element de lista';
    expect(await roundTrip(withList)).toBe('Text[^1]\n\n[^1]: Nota.\n\n- element de lista');

    const withFence = 'Text[^1]\n\n[^1]: Nota.\n```\ncod\n```';
    expect(await roundTrip(withFence)).toBe('Text[^1]\n\n[^1]: Nota.\n\n```\ncod\n```');

    const withQuote = 'Text[^1]\n\n[^1]: Nota.\n> citat';
    expect(await roundTrip(withQuote)).toBe('Text[^1]\n\n[^1]: Nota.\n\n> citat');
  });

  it('indented footnote-like line is a continuation, not a code block', async () => {
    const src = 'Text[^1]\n\n[^1]: Prima\n    [^2]: indentat';
    const out1 = await roundTrip(src);
    expect(out1).not.toContain('```');
    expect(out1.split('\n').some((line) => line.startsWith('    '))).toBe(false);
    expect(await roundTrip(out1)).toBe(out1);
  });

  it('blockquote with lists has no trailing spaces on blank lines', async () => {
    const src = '> - unu\n>\n> - doi';
    const out = await roundTrip(src);
    expect(out.split('\n').some((line) => / +$/.test(line))).toBe(false);
    expect(await roundTrip(out)).toBe(out);
    expect(normHtml(md.render(out))).toBe(normHtml(md.render(src)));
  });

  it.each([
    { name: 'strong', html: '<p>a <strong>aldin</strong> b</p>', expected: 'a **aldin** b' },
    { name: 'em', html: '<p>a <em>cursiv</em> b</p>', expected: 'a *cursiv* b' },
    { name: 's', html: '<p>a <s>tăiat</s> b</p>', expected: 'a ~~tăiat~~ b' },
    {
      name: 'link around bold',
      html: '<p><a href="https://x.ro"><strong>tare</strong></a></p>',
      expected: '[**tare**](https://x.ro)',
    },
    {
      name: 'bold inside word',
      html: '<p>cu<strong>vânt</strong>ul</p>',
      expected: 'cu**vânt**ul',
    },
    {
      name: 'bold with trailing space',
      html: '<p>a <strong>aldin </strong>b</p>',
      expected: 'a **aldin** b',
    },
  ])('visual HTML: $name', ({ html, expected }) => {
    expect(convertHtmlToMarkdownText(html).trimEnd()).toBe(expected);
  });
});
