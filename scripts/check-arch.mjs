import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');
const releaseDir = path.join(root, 'release');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf-8'));
const version = pkg.version;

function readPeMachine(filePath) {
  if (!fs.existsSync(filePath)) {
    throw new Error(`Fișier lipsă: ${filePath}`);
  }
  const fd = fs.openSync(filePath, 'r');
  try {
    const dos = Buffer.alloc(64);
    fs.readSync(fd, dos, 0, 64, 0);
    if (dos[0] !== 0x4d || dos[1] !== 0x5a) {
      throw new Error(`${filePath} nu este un executabil PE valid.`);
    }
    const peOffset = dos.readUInt32LE(0x3c);
    const peHeader = Buffer.alloc(6);
    fs.readSync(fd, peHeader, 0, 6, peOffset);
    if (peHeader.subarray(0, 4).toString('ascii') !== 'PE\0\0') {
      throw new Error(`Antet PE invalid în ${filePath}.`);
    }
    return peHeader.readUInt16LE(4);
  } finally {
    fs.closeSync(fd);
  }
}

const CHECKS = [
  { arch: 'x64', unpackedDir: 'win-unpacked', expectedMachine: 0x8664 },
  { arch: 'ia32', unpackedDir: 'win-ia32-unpacked', expectedMachine: 0x014c },
];

for (const { arch, unpackedDir, expectedMachine } of CHECKS) {
  const dir = path.join(releaseDir, unpackedDir);
  if (!fs.existsSync(dir)) {
    throw new Error(`Folder despachetat lipsă: ${dir}`);
  }

  // 1. Verify PatruFoi.exe and patrufoi-core.exe PE architecture match
  for (const rel of ['PatruFoi.exe', path.join('resources', 'native', 'patrufoi-core.exe')]) {
    const full = path.join(dir, rel);
    const machine = readPeMachine(full);
    if (machine !== expectedMachine) {
      throw new Error(
        `Nepotrivire arhitectură PE pentru ${full}: așteptat 0x${expectedMachine.toString(16)}, primit 0x${machine.toString(16)}`,
      );
    }
  }

  // 1b. Verify patrufoi-core.exe uses static CRT (no VCRUNTIME140.dll dependency)
  const nativeExe = path.join(dir, 'resources', 'native', 'patrufoi-core.exe');
  if (fs.readFileSync(nativeExe).toString('latin1').toLowerCase().includes('vcruntime140.dll')) {
    throw new Error(`${nativeExe} importă încă VCRUNTIME140.dll (+crt-static lipsește).`);
  }

  // 2. Verify bundled offline dictionaries exist
  for (const dict of ['ro-RO-3-0.bdic', 'fr-FR-3-0.bdic', 'LICENSES.md']) {
    const p = path.join(dir, 'resources', 'dictionaries', dict);
    if (!fs.existsSync(p)) {
      throw new Error(`Dicționar offline lipsă din pachet: ${p}`);
    }
  }

  // 3. Verify portable.txt is NOT in unpacked dir (only in ZIP!)
  if (fs.existsSync(path.join(dir, 'portable.txt'))) {
    throw new Error(`portable.txt NU trebuie să existe în ${dir}!`);
  }

  // 4. Verify installer and ZIP artifacts exist
  const installer = path.join(releaseDir, `PatruFoi-${version}-${arch}-instalare.exe`);
  const zipPath = path.join(releaseDir, `PatruFoi-${version}-${arch}.zip`);
  if (!fs.existsSync(installer)) {
    throw new Error(`Installer lipsă: ${installer}`);
  }
  if (!fs.existsSync(zipPath)) {
    throw new Error(`Arhivă ZIP lipsă: ${zipPath}`);
  }

  // 5. Verify portable.txt IS at root of ZIP
  const zip = await JSZip.loadAsync(fs.readFileSync(zipPath));
  if (!zip.file('portable.txt')) {
    throw new Error(`portable.txt lipsește din rădăcina ${zipPath}!`);
  }

  console.log(
    `[check-arch] OK ${arch}: PE=0x${expectedMachine.toString(16)}, installer=${(
      fs.statSync(installer).size /
      1024 /
      1024
    ).toFixed(1)} MB, zip=${(fs.statSync(zipPath).size / 1024 / 1024).toFixed(1)} MB`,
  );
}
