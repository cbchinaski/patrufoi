import esbuild from 'esbuild';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');

const mainResult = await esbuild.build({
  entryPoints: [path.join(root, 'src/main/index.ts')],
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node20',
  outfile: path.join(root, 'dist-electron/main.cjs'),
  external: ['electron', 'mammoth', 'docx'],
  sourcemap: true,
  metafile: true,
});

const preloadResult = await esbuild.build({
  entryPoints: [path.join(root, 'src/preload/index.ts')],
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node20',
  outfile: path.join(root, 'dist-electron/preload.cjs'),
  external: ['electron'],
  sourcemap: true,
  metafile: true,
});

const packages = new Map();
for (const meta of [mainResult.metafile, preloadResult.metafile]) {
  for (const inputPath of Object.keys(meta?.inputs ?? {})) {
    const absPath = path.resolve(root, inputPath).replace(/\\/g, '/');
    const marker = '/node_modules/';
    const idx = absPath.lastIndexOf(marker);
    if (idx === -1) continue;
    const rest = absPath.slice(idx + marker.length);
    const parts = rest.split('/');
    const pkgName = parts[0].startsWith('@') ? `${parts[0]}/${parts[1]}` : parts[0];
    if (!pkgName || pkgName === 'electron') continue;
    const pkgDir = absPath.slice(0, idx + marker.length) + pkgName;
    const relDir = path.relative(root, pkgDir).replace(/\\/g, '/');
    packages.set(relDir, pkgName);
  }
}

const entries = [...packages.entries()]
  .map(([pkgPath, name]) => ({ name, path: pkgPath }))
  .sort((a, b) => a.name.localeCompare(b.name) || a.path.localeCompare(b.path));

fs.mkdirSync(path.join(root, 'dist-electron'), { recursive: true });
fs.writeFileSync(
  path.join(root, 'dist-electron/.bundled-packages.json'),
  JSON.stringify(entries, null, 2) + '\n',
  'utf8',
);

console.log('Built Electron main & preload bundles.');
