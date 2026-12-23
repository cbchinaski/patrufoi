import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');

const LICENCE_FILE_RE = /^(LICENSE|LICENCE|COPYING|NOTICE)/i;

const UPSTREAM_LICENCE_FILES = {
  isarray: 'resources/licenses/upstream/isarray-MIT.txt',
  'alloc-no-stdlib': 'resources/licenses/upstream/alloc-no-stdlib-BSD-3-Clause.txt',
  'alloc-stdlib': 'resources/licenses/upstream/alloc-no-stdlib-BSD-3-Clause.txt',
};

function resolveUpstreamLicenceFiles(pkgName) {
  const relPath = pkgName.startsWith('@tiptap/')
    ? 'resources/licenses/upstream/tiptap-MIT.txt'
    : UPSTREAM_LICENCE_FILES[pkgName];
  if (!relPath) return [];
  const fullPath = path.join(root, relPath);
  if (!fs.existsSync(fullPath)) return [];
  return [
    {
      filename: path.basename(relPath),
      content: normalizeNewlines(fs.readFileSync(fullPath, 'utf8')).trimEnd(),
    },
  ];
}

function normalizeNewlines(text) {
  return text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
}

function normalizeRepoUrl(repo, homepage) {
  let raw = '';
  if (typeof repo === 'string') {
    raw = repo;
  } else if (repo && typeof repo === 'object' && typeof repo.url === 'string') {
    raw = repo.url;
  }
  if (!raw && typeof homepage === 'string') {
    raw = homepage;
  }
  if (!raw) return '';
  raw = raw.trim();
  raw = raw.replace(/^git\+/, '');
  if (raw.startsWith('git://')) {
    raw = 'https://' + raw.slice('git://'.length);
  }
  if (raw.startsWith('ssh://git@github.com/')) {
    raw = 'https://github.com/' + raw.slice('ssh://git@github.com/'.length);
  }
  if (/^[\w.-]+\/[\w.-]+$/.test(raw)) {
    raw = 'https://github.com/' + raw;
  }
  if (raw.startsWith('github:')) {
    raw = 'https://github.com/' + raw.slice('github:'.length);
  }
  raw = raw.replace(/\.git(#.*)?$/, '');
  return raw;
}

function formatNpmLicense(lic) {
  if (typeof lic === 'string' && lic.trim()) return lic.trim();
  if (lic && typeof lic === 'object' && typeof lic.type === 'string') return lic.type.trim();
  if (Array.isArray(lic)) {
    const types = lic.map((item) => formatNpmLicense(item)).filter(Boolean);
    if (types.length) return types.join(' OR ');
  }
  return 'UNKNOWN';
}

function readLicenceFiles(dir) {
  if (!fs.existsSync(dir)) return [];
  const entries = fs.readdirSync(dir, { withFileTypes: true });
  const files = entries
    .filter((e) => e.isFile() && LICENCE_FILE_RE.test(e.name))
    .map((e) => e.name)
    .sort((a, b) => a.localeCompare(b));
  return files.map((filename) => ({
    filename,
    content: normalizeNewlines(fs.readFileSync(path.join(dir, filename), 'utf8')).trimEnd(),
  }));
}

function fencedBlock(text) {
  const matches = text.match(/`+/g) || [];
  const maxRun = matches.reduce((m, s) => Math.max(m, s.length), 0);
  const fence = '`'.repeat(Math.max(3, maxRun + 1));
  return `${fence}text\n${text}\n${fence}`;
}

function readNpmEntry(pkgDir) {
  const pkgJsonPath = path.join(pkgDir, 'package.json');
  const pkg = JSON.parse(fs.readFileSync(pkgJsonPath, 'utf8'));
  const licenceFiles = readLicenceFiles(pkgDir);
  return {
    name: pkg.name,
    version: pkg.version,
    license: formatNpmLicense(pkg.license ?? pkg.licenses),
    sourceUrl: normalizeRepoUrl(pkg.repository, pkg.homepage),
    licenceFiles: licenceFiles.length > 0 ? licenceFiles : resolveUpstreamLicenceFiles(pkg.name),
  };
}

function loadBundledManifest(relPath) {
  const fullPath = path.join(root, relPath);
  if (!fs.existsSync(fullPath)) {
    console.error(`Missing ${relPath}. Run "npm run build" before "npm run notices".`);
    process.exit(1);
  }
  return JSON.parse(fs.readFileSync(fullPath, 'utf8'));
}

function resolveNodeModule(name, fromDir) {
  let dir = fromDir;
  while (true) {
    const cand = path.join(dir, 'node_modules', name, 'package.json');
    if (fs.existsSync(cand)) return path.dirname(cand);
    const parent = path.dirname(dir);
    if (parent === dir) break;
    dir = parent;
  }
  return null;
}

function collectExternalProdTree(roots) {
  const seen = new Map();
  const queue = roots.map((name) => [name, root]);
  while (queue.length > 0) {
    const [name, fromDir] = queue.shift();
    const pkgDir = resolveNodeModule(name, fromDir);
    if (!pkgDir) continue;
    const pkg = JSON.parse(fs.readFileSync(path.join(pkgDir, 'package.json'), 'utf8'));
    const key = `${pkg.name}@${pkg.version}`;
    if (seen.has(key)) continue;
    seen.set(key, pkgDir);
    for (const dep of Object.keys(pkg.dependencies ?? {})) {
      queue.push([dep, pkgDir]);
    }
    for (const optDep of Object.keys(pkg.optionalDependencies ?? {})) {
      if (resolveNodeModule(optDep, pkgDir)) {
        queue.push([optDep, pkgDir]);
      }
    }
  }
  return [...seen.values()];
}

function collectCargoNormalDeps() {
  const manifestPath = path.join(root, 'native/patrufoi-core/Cargo.toml');
  const raw = execFileSync(
    'cargo',
    [
      'metadata',
      '--format-version',
      '1',
      '--manifest-path',
      manifestPath,
      '--filter-platform',
      'x86_64-pc-windows-msvc',
    ],
    { encoding: 'utf8', maxBuffer: 32 * 1024 * 1024 },
  );
  const metadata = JSON.parse(raw);
  const nodeById = new Map(metadata.resolve.nodes.map((n) => [n.id, n]));
  const pkgById = new Map(metadata.packages.map((p) => [p.id, p]));
  const rootId = metadata.resolve.root;

  const seen = new Set();
  const queue = [rootId];
  while (queue.length > 0) {
    const id = queue.shift();
    if (seen.has(id)) continue;
    seen.add(id);
    const node = nodeById.get(id);
    if (!node) continue;
    for (const dep of node.deps ?? []) {
      const hasNormal = (dep.dep_kinds ?? []).some((k) => k.kind === null || k.kind === 'normal');
      if (hasNormal) {
        queue.push(dep.pkg);
      }
    }
  }
  seen.delete(rootId);

  const entries = [];
  for (const id of seen) {
    const pkg = pkgById.get(id);
    if (!pkg) continue;
    const crateDir = path.dirname(pkg.manifest_path);
    const licenceFiles = readLicenceFiles(crateDir);
    entries.push({
      name: pkg.name,
      version: pkg.version,
      license: pkg.license || pkg.license_file || 'UNKNOWN',
      sourceUrl: normalizeRepoUrl(pkg.repository, pkg.homepage),
      licenceFiles: licenceFiles.length > 0 ? licenceFiles : resolveUpstreamLicenceFiles(pkg.name),
    });
  }
  entries.sort((a, b) => a.name.localeCompare(b.name) || a.version.localeCompare(b.version));
  return entries;
}

function formatEntry(entry) {
  const lines = [];
  lines.push(`### ${entry.name} (${entry.version})`);
  lines.push('');
  lines.push(`- **Licence:** \`${entry.license}\``);
  if (entry.sourceUrl) {
    lines.push(`- **Source:** ${entry.sourceUrl}`);
  }
  lines.push('');
  if (entry.licenceFiles.length === 0) {
    const suffix = entry.sourceUrl ? ` — see ${entry.sourceUrl}` : '';
    lines.push(`licence file missing${suffix}`);
    lines.push('');
  } else {
    for (const file of entry.licenceFiles) {
      if (entry.licenceFiles.length > 1) {
        lines.push(`#### ${file.filename}`);
        lines.push('');
      }
      lines.push(fencedBlock(file.content));
      lines.push('');
    }
  }
  return lines.join('\n');
}

function dedupeAndSortEntries(entries) {
  const byKey = new Map();
  for (const entry of entries) {
    const key = `${entry.name}@${entry.version}`;
    if (!byKey.has(key)) {
      byKey.set(key, entry);
    }
  }
  return [...byKey.values()].sort(
    (a, b) => a.name.localeCompare(b.name) || a.version.localeCompare(b.version),
  );
}

function buildDocument() {
  const rendererManifest = loadBundledManifest('dist/.bundled-packages.json');
  const rendererEntries = dedupeAndSortEntries(
    rendererManifest.map((item) => readNpmEntry(path.join(root, item.path))),
  );

  const mainManifest = loadBundledManifest('dist-electron/.bundled-packages.json');
  const mainBundledDirs = mainManifest.map((item) => path.join(root, item.path));
  const mainExternalDirs = collectExternalProdTree(['mammoth', 'docx']);
  const mainEntries = dedupeAndSortEntries(
    [...mainBundledDirs, ...mainExternalDirs].map((dir) => readNpmEntry(dir)),
  );

  const rustEntries = collectCargoNormalDeps();

  const pdfjsCmapsLicense = normalizeNewlines(
    fs.readFileSync(path.join(root, 'node_modules/pdfjs-dist/cmaps/LICENSE'), 'utf8'),
  ).trimEnd();
  const pdfjsFoxitLicense = normalizeNewlines(
    fs.readFileSync(path.join(root, 'node_modules/pdfjs-dist/standard_fonts/LICENSE_FOXIT'), 'utf8'),
  ).trimEnd();
  const pdfjsLiberationLicense = normalizeNewlines(
    fs.readFileSync(
      path.join(root, 'node_modules/pdfjs-dist/standard_fonts/LICENSE_LIBERATION'),
      'utf8',
    ),
  ).trimEnd();

  const nonPermissiveTexts = [
    {
      title: 'Mozilla Public License Version 2.0 (MPL-2.0)',
      file: 'resources/licenses/MPL-2.0.txt',
      source: 'https://www.mozilla.org/media/MPL/2.0/index.txt',
    },
    {
      title: 'Mozilla Public License Version 1.1 (MPL-1.1)',
      file: 'resources/licenses/MPL-1.1.txt',
      source: 'https://www.mozilla.org/media/MPL/1.1/index.txt',
    },
    {
      title: 'GNU Lesser General Public License Version 2.1 (LGPL-2.1)',
      file: 'resources/licenses/LGPL-2.1.txt',
      source: 'https://www.gnu.org/licenses/old-licenses/lgpl-2.1.txt',
    },
  ];

  const out = [];
  out.push('# Third-Party Notices');
  out.push('');
  out.push(
    'This file is generated by `scripts/generate-third-party-notices.mjs` (`npm run notices`) and lists the third-party software components and data files distributed with PatruFoi.',
  );
  out.push('');
  out.push('## 1. Renderer (bundled by Vite)');
  out.push('');
  out.push(`Total packages: ${rendererEntries.length}`);
  out.push('');
  for (const entry of rendererEntries) {
    out.push(formatEntry(entry));
  }

  out.push('## 2. Main process (bundled by esbuild + external node_modules)');
  out.push('');
  out.push(`Total packages: ${mainEntries.length}`);
  out.push('');
  for (const entry of mainEntries) {
    out.push(formatEntry(entry));
  }

  out.push('## 3. Native sidecar (Rust — `patrufoi-core`)');
  out.push('');
  out.push(`Total crates: ${rustEntries.length}`);
  out.push('');
  for (const entry of rustEntries) {
    out.push(formatEntry(entry));
  }

  out.push('## 4. Data files and runtime');
  out.push('');
  out.push('### pdfjs-dist `cmaps`');
  out.push('');
  out.push('- **Licence:** `Apache-2.0` (Adobe CMap resources)');
  out.push('- **Source:** `node_modules/pdfjs-dist/cmaps/LICENSE`');
  out.push('');
  out.push(fencedBlock(pdfjsCmapsLicense));
  out.push('');

  out.push('### pdfjs-dist `standard_fonts`');
  out.push('');
  out.push('- **Licence:** Foxit PDF SDK / Liberation Fonts (`GPL-2.0-only WITH Font-exception-2.0` / OFL-equivalent; see files below)');
  out.push('- **Source:** `node_modules/pdfjs-dist/standard_fonts/LICENSE_FOXIT`, `node_modules/pdfjs-dist/standard_fonts/LICENSE_LIBERATION`');
  out.push('');
  out.push('#### LICENSE_FOXIT');
  out.push('');
  out.push(fencedBlock(pdfjsFoxitLicense));
  out.push('');
  out.push('#### LICENSE_LIBERATION');
  out.push('');
  out.push(fencedBlock(pdfjsLiberationLicense));
  out.push('');

  out.push('### Spell-check dictionaries (`resources/dictionaries/`)');
  out.push('');
  out.push(
    '- Romanian (`ro-RO-3-0.bdic`, MPL-1.1 / LGPL-2.1 / GPL-2.0), French (`fr-FR-3-0.bdic`, MPL-2.0), English US & UK (`en-US-10-2.bdic`, `en-GB-10-2.bdic`, SCOWL MIT-like + Ispell BSD): see [resources/dictionaries/LICENSES.md](resources/dictionaries/LICENSES.md).',
  );
  out.push('');

  out.push('### Electron and Chromium');
  out.push('');
  out.push(
    '- Electron and Chromium licences are shipped alongside `PatruFoi.exe` by `electron-builder` in `LICENSE.electron.txt` and `LICENSES.chromium.html`.',
  );
  out.push('');

  out.push('## 5. Full licence texts (non-permissive licences)');
  out.push('');
  for (const item of nonPermissiveTexts) {
    const fullPath = path.join(root, item.file);
    const text = normalizeNewlines(fs.readFileSync(fullPath, 'utf8')).trimEnd();
    out.push(`### ${item.title}`);
    out.push('');
    out.push(`- **Official source:** ${item.source}`);
    out.push(`- **Local copy:** [${item.file}](${item.file})`);
    out.push('');
    out.push(fencedBlock(text));
    out.push('');
  }

  return normalizeNewlines(out.join('\n').trimEnd() + '\n');
}

const isCheck = process.argv.includes('--check');
const outputPath = path.join(root, 'THIRD_PARTY_NOTICES.md');
const generated = buildDocument();

if (isCheck) {
  if (!fs.existsSync(outputPath)) {
    console.error('THIRD_PARTY_NOTICES.md does not exist. Run "npm run notices".');
    process.exit(1);
  }
  const existing = normalizeNewlines(fs.readFileSync(outputPath, 'utf8'));
  if (existing !== generated) {
    console.error('THIRD_PARTY_NOTICES.md is out of date. Run "npm run notices".');
    process.exit(1);
  }
  console.log('THIRD_PARTY_NOTICES.md is up to date.');
  process.exit(0);
}

fs.writeFileSync(outputPath, generated, 'utf8');
console.log(`Generated ${path.relative(root, outputPath)} (${Buffer.byteLength(generated, 'utf8')} bytes).`);
