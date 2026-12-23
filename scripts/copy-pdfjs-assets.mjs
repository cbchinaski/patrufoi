import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');
const srcBase = path.join(root, 'node_modules', 'pdfjs-dist');
const dstBase = path.join(root, 'dist', 'pdfjs');

for (const folder of ['cmaps', 'standard_fonts']) {
  const src = path.join(srcBase, folder);
  const dst = path.join(dstBase, folder);
  if (fs.existsSync(src)) {
    fs.mkdirSync(dst, { recursive: true });
    fs.cpSync(src, dst, { recursive: true });
  }
}

console.log('Copied pdf.js cmaps and standard_fonts into dist/pdfjs/.');
