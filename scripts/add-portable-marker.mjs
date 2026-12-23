import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');
const releaseDir = path.join(root, 'release');

if (!fs.existsSync(releaseDir)) {
  throw new Error(`Folderul release/ nu există: ${releaseDir}`);
}

const zipFiles = fs
  .readdirSync(releaseDir)
  .filter((name) => /^PatruFoi-.*\.zip$/i.test(name))
  .map((name) => path.join(releaseDir, name));

if (zipFiles.length === 0) {
  throw new Error('Nu a fost găsită nicio arhivă release/PatruFoi-*.zip.');
}

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'patrufoi-portable-'));
const markerPath = path.join(tmpDir, 'portable.txt');
fs.writeFileSync(
  markerPath,
  'Datele aplicației PatruFoi (setări, fișiere recente, auto-save) se păstrează în folderul "date", lângă acest fișier.\r\n',
  'utf-8',
);

try {
  for (const zipPath of zipFiles) {
    execFileSync(
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-Command',
        `$ProgressPreference = 'SilentlyContinue'; Compress-Archive -Path '${markerPath.replace(/'/g, "''")}' -DestinationPath '${zipPath.replace(/'/g, "''")}' -Update`,
      ],
      { stdio: 'inherit' },
    );
    console.log(`[add-portable-marker] Injectat portable.txt în ${path.basename(zipPath)}`);
  }
} finally {
  fs.rmSync(tmpDir, { recursive: true, force: true });
}
