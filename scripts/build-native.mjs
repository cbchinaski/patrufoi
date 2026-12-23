import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');
const crateDir = path.join(root, 'native', 'patrufoi-core');
const manifestPath = path.join(crateDir, 'Cargo.toml');

const TARGETS = [
  { arch: 'x64', triple: 'x86_64-pc-windows-msvc', expectedMachine: 0x8664 },
  { arch: 'ia32', triple: 'i686-pc-windows-msvc', expectedMachine: 0x014c },
];

function readPeMachine(filePath) {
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

function assertNoDynamicVcrt(filePath) {
  const buf = fs.readFileSync(filePath);
  if (buf.toString('latin1').toLowerCase().includes('vcruntime140.dll')) {
    throw new Error(
      `${filePath} importă încă VCRUNTIME140.dll (verifică .cargo/config.toml cu +crt-static).`,
    );
  }
}

for (const { arch, triple, expectedMachine } of TARGETS) {
  console.log(`\n[build-native] Building patrufoi-core (${arch} / ${triple})...`);
  execFileSync('cargo', ['build', '--release', '--target', triple], {
    stdio: 'inherit',
    cwd: crateDir,
  });

  const builtBin = path.join(crateDir, 'target', triple, 'release', 'patrufoi-core.exe');
  if (!fs.existsSync(builtBin)) {
    throw new Error(`Binarul așteptat nu a fost generat: ${builtBin}`);
  }

  const machine = readPeMachine(builtBin);
  if (machine !== expectedMachine) {
    throw new Error(
      `Arhitectură PE incorectă pentru ${builtBin}: așteptat 0x${expectedMachine.toString(16)}, primit 0x${machine.toString(16)}`,
    );
  }

  assertNoDynamicVcrt(builtBin);

  const outDir = path.join(crateDir, 'dist', arch);
  fs.mkdirSync(outDir, { recursive: true });
  const destBin = path.join(outDir, 'patrufoi-core.exe');
  fs.copyFileSync(builtBin, destBin);
  console.log(
    `[build-native] OK ${arch}: ${destBin} (${(fs.statSync(destBin).size / 1024 / 1024).toFixed(2)} MB, PE=0x${machine.toString(16)})`,
  );
}
