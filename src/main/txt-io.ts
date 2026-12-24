import fs from 'node:fs/promises';
import type { ProseMirrorNode } from '../shared/types';
import { docToPlainText, plainTextToHtml, splitTextLines } from '../shared/plain-text';
import { writeFileAtomic } from './fs-safe';

type TextEncodingName = 'utf8' | 'utf16le' | 'utf16be' | 'windows-1250';

export interface TextFormat {
  encoding: TextEncodingName;
  bom: boolean;
  eol: '\r\n' | '\n' | '\r';
}

const DEFAULT_FORMAT: TextFormat = { encoding: 'utf8', bom: false, eol: '\r\n' };

/** Peste atât, așezarea pe pagini ar bloca fereastra. */
export const MAX_TEXT_BYTES = 2 * 1024 * 1024;

const NOT_TEXT = 'Fișierul nu conține text simplu, deși numele se termină în .txt. Poate a fost redenumit greșit.';
const TOO_BIG = 'Fișierul text e prea mare pentru Scriitor (peste 2 MB). Deschide-l cu Notepad.';

/** Sfârșitul de rând cel mai des întâlnit; un fișier cu un singur rând îl primește pe cel din Windows. */
function dominantEol(text: string): TextFormat['eol'] {
  const count = { '\r\n': 0, '\n': 0, '\r': 0 };
  for (const m of text.match(/\r\n|\n|\r/g) ?? []) count[m as TextFormat['eol']] += 1;
  if (count['\n'] > count['\r\n'] && count['\n'] >= count['\r']) return '\n';
  if (count['\r'] > count['\r\n']) return '\r';
  return '\r\n';
}

export function decodeText(buf: Buffer): { text: string; format: TextFormat } {
  let text: string;
  let encoding: TextEncodingName = 'utf8';
  let bom = false;
  if (buf[0] === 0xff && buf[1] === 0xfe) {
    encoding = 'utf16le';
    bom = true;
    text = buf.subarray(2).toString('utf16le');
  } else if (buf[0] === 0xfe && buf[1] === 0xff) {
    encoding = 'utf16be';
    bom = true;
    const body = Buffer.from(buf.subarray(2, buf.length - (buf.length % 2)));
    text = body.swap16().toString('utf16le');
  } else {
    bom = buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf;
    const body = bom ? buf.subarray(3) : buf;
    try {
      text = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(body);
    } catch {
      encoding = 'windows-1250';
      bom = false;
      text = new TextDecoder('windows-1250').decode(buf);
    }
  }
  if (text.includes('\0')) throw new Error(NOT_TEXT);
  return { text, format: { encoding, bom, eol: dominantEol(text) } };
}

let ansiBytes: Map<string, number> | null = null;

/** `null` când textul are un caracter care nu există în Windows-1250 (de exemplu „ș” cu virgulă). */
function encodeAnsi(text: string): Buffer | null {
  if (!ansiBytes) {
    const all = new TextDecoder('windows-1250').decode(Uint8Array.from({ length: 256 }, (_, i) => i));
    ansiBytes = new Map([...all].map((ch, i) => [ch, i]));
  }
  const out = Buffer.alloc(text.length);
  for (let i = 0; i < text.length; i++) {
    const byte = ansiBytes.get(text[i]);
    if (byte === undefined) return null;
    out[i] = byte;
  }
  return out;
}

export function encodeText(text: string, format: TextFormat): Buffer {
  const body = splitTextLines(text).join(format.eol);
  if (format.encoding === 'windows-1250') return encodeAnsi(body) ?? Buffer.from(body, 'utf8');
  if (format.encoding === 'utf8') return Buffer.from(format.bom ? `\ufeff${body}` : body, 'utf8');
  const wide = Buffer.from(format.bom ? `\ufeff${body}` : body, 'utf16le');
  return format.encoding === 'utf16be' ? wide.swap16() : wide;
}

export async function importTextToHtml(filePath: string): Promise<string> {
  const { size } = await fs.stat(filePath);
  if (size > MAX_TEXT_BYTES) throw new Error(TOO_BIG);
  return plainTextToHtml(decodeText(await fs.readFile(filePath)).text);
}

/** Codarea și sfârșiturile de rând se iau din fișierul de unde vine textul, așa cum e el pe disc. */
export async function exportDocToText(
  targetPath: string,
  doc: ProseMirrorNode | undefined,
  sourcePath: string | undefined,
): Promise<void> {
  let format = DEFAULT_FORMAT;
  if (sourcePath) {
    try {
      format = decodeText(await fs.readFile(sourcePath)).format;
    } catch {
      // Fișierul a fost mutat sau șters între timp: rămâne UTF-8.
    }
  }
  await writeFileAtomic(targetPath, encodeText(docToPlainText(doc), format));
}
