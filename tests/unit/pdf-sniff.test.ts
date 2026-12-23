import { describe, expect, it } from 'vitest';
import { sniffPdf } from '../../src/main/pdf-sniff';

describe('pdf-sniff: quick completeness check', () => {
  it('S1: returns ok for a minimal complete PDF', () => {
    const data = Buffer.from(
      '%PDF-1.4\n1 0 obj\n<<>>\nendobj\ntrailer\n<<>>\n%%EOF\n',
    );
    expect(sniffPdf(data)).toBe('ok');
  });

  it('S2: returns not-pdf for a renamed text file', () => {
    const data = Buffer.from('Acesta nu este un PDF.');
    expect(sniffPdf(data)).toBe('not-pdf');
  });

  it('S3: returns not-pdf for an empty buffer', () => {
    const data = Buffer.alloc(0);
    expect(sniffPdf(data)).toBe('not-pdf');
  });

  it('S4: returns truncated for a half downloaded PDF without EOF marker', () => {
    const data = Buffer.from('%PDF-1.4\n' + 'x'.repeat(5000));
    expect(sniffPdf(data)).toBe('truncated');
  });

  it('S5: returns ok when the header starts within the first 1024 bytes', () => {
    const data = Buffer.from(' '.repeat(500) + '%PDF-1.7\nobj\n%%EOF');
    expect(sniffPdf(data)).toBe('ok');
  });

  it('S6: returns not-pdf when the header starts after the first 1024 bytes', () => {
    const data = Buffer.from(' '.repeat(1100) + '%PDF-1.7\nobj\n%%EOF');
    expect(sniffPdf(data)).toBe('not-pdf');
  });

  it('S7: returns ok when trailing padding follows the EOF marker', () => {
    const data = Buffer.concat([
      Buffer.from('%PDF-1.4\nobj\n%%EOF'),
      Buffer.alloc(100),
    ]);
    expect(sniffPdf(data)).toBe('ok');
  });

  it('S8: returns truncated when the EOF marker sits outside the last 2048 bytes', () => {
    const data = Buffer.from(
      '%PDF-1.4\n' + 'a'.repeat(100) + '%%EOF' + 'b'.repeat(10000),
    );
    expect(sniffPdf(data)).toBe('truncated');
  });

  it('S9: returns ok for CRLF line endings', () => {
    const data = Buffer.from('%PDF-1.4\r\nobj\r\n%%EOF\r\n');
    expect(sniffPdf(data)).toBe('ok');
  });

  it('S10: returns ok for a subarray view with a non zero byteOffset', () => {
    const data = Buffer.from('XXXXXXXXXX%PDF-1.4\nobj\n%%EOF').subarray(10);
    expect(sniffPdf(data)).toBe('ok');
  });

  it('S11: returns truncated for a view cut before the EOF marker', () => {
    const data = Buffer.from('%PDF-1.4\nobj\n%%EOFZZZZZZZZZZ').subarray(0, 14);
    expect(sniffPdf(data)).toBe('truncated');
  });
});
