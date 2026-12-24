import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { MAX_TEXT_BYTES, decodeText, encodeText, exportDocToText, importTextToHtml } from '../../src/main/txt-io';
import { docToPlainText, plainTextToHtml, splitTextLines } from '../../src/shared/plain-text';
import type { ProseMirrorNode } from '../../src/shared/types';

const docOf = (text: string): ProseMirrorNode => ({
  type: 'doc',
  content: splitTextLines(text).map((line) => ({
    type: 'paragraph',
    ...(line ? { content: [{ type: 'text', text: line }] } : {}),
  })),
});

const utf16be = (text: string) => Buffer.from(`\ufeff${text}`, 'utf16le').swap16();

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-txt-unit-'));
});
afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

describe('plain text files', () => {
  const cases: [string, Buffer][] = [
    ['UTF-8, CRLF, final newline', Buffer.from('Știință\r\n\r\n  două  spații\t|\r\n')],
    ['UTF-8, LF, no final newline', Buffer.from('a\nb')],
    ['UTF-8 with BOM', Buffer.from('\ufeffă\r\nî')],
    ['UTF-16 LE', Buffer.from('\ufeffșase\r\nșapte', 'utf16le')],
    ['UTF-16 BE', utf16be('șase\r\nșapte')],
    ['Windows-1250', Buffer.from([0xba, 0x69, 0x0d, 0x0a, 0xfe, 0x61, 0xe3])],
    ['old Mac line ends', Buffer.from('a\rb\r')],
    ['empty file', Buffer.alloc(0)],
    ['HTML and Markdown characters', Buffer.from('<b>&amp;</b>\n# titlu\n- x\n')],
  ];

  it.each(cases)('T1: saving without changes keeps every byte: %s', async (_name, bytes) => {
    const file = path.join(dir, 'a.txt');
    fs.writeFileSync(file, bytes);
    await exportDocToText(file, docOf(decodeText(bytes).text), file);
    expect(fs.readFileSync(file).equals(bytes)).toBe(true);
  });

  it('T2: Windows-1250 text reads correctly and moves to UTF-8 only when a letter does not fit', () => {
    const { text, format } = decodeText(Buffer.from([0xba, 0x69, 0x20, 0xe3]));
    expect(text).toBe('şi ă');
    expect(format.encoding).toBe('windows-1250');
    expect(encodeText('ţă', format)).toEqual(Buffer.from([0xfe, 0xe3]));
    expect(encodeText('ță', format)).toEqual(Buffer.from('ță', 'utf8'));
  });

  it('T3: a copy keeps the format of the source file; a missing source means UTF-8', async () => {
    const source = path.join(dir, 'sursa.txt');
    const copy = path.join(dir, 'copie.txt');
    fs.writeFileSync(source, Buffer.from('\ufeffa\nb', 'utf16le'));
    await exportDocToText(copy, docOf('a\nc'), source);
    expect(fs.readFileSync(copy)).toEqual(Buffer.from('\ufeffa\nc', 'utf16le'));
    await exportDocToText(copy, docOf('ș\nc'), path.join(dir, 'lipsa.txt'));
    expect(fs.readFileSync(copy, 'utf8')).toBe('ș\r\nc');
  });

  it('T4: binary and very large files are refused with a clear message', async () => {
    const file = path.join(dir, 'b.txt');
    fs.writeFileSync(file, Buffer.from([0x50, 0x4b, 0, 0, 1]));
    await expect(importTextToHtml(file)).rejects.toThrow('nu conține text simplu');
    fs.writeFileSync(file, Buffer.alloc(MAX_TEXT_BYTES + 1, 'a'));
    await expect(importTextToHtml(file)).rejects.toThrow('prea mare');
  });

  it('T5: lines become paragraphs, with markup shown as text', () => {
    expect(plainTextToHtml('<b>\n\n&')).toBe('<p>&lt;b&gt;</p><p></p><p>&amp;</p>');
    expect(docToPlainText(docOf('a\n\nb\n'))).toBe('a\n\nb\n');
  });
});
