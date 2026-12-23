import { defineConfig, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';
import fs from 'node:fs';
import path from 'node:path';

function bundledPackagesPlugin(): Plugin {
  const outDir = path.resolve(__dirname, 'dist');
  return {
    name: 'patrufoi-bundled-packages',
    generateBundle() {
      const packages = new Map<string, string>();
      for (const rawId of this.getModuleIds()) {
        if (rawId.startsWith('\0')) continue;
        const cleanId = rawId.split('?')[0].replace(/\\/g, '/');
        const marker = '/node_modules/';
        const idx = cleanId.lastIndexOf(marker);
        if (idx === -1) continue;
        const rest = cleanId.slice(idx + marker.length);
        const parts = rest.split('/');
        const pkgName = parts[0].startsWith('@') ? `${parts[0]}/${parts[1]}` : parts[0];
        if (!pkgName) continue;
        const pkgDir = cleanId.slice(0, idx + marker.length) + pkgName;
        const relDir = path.relative(__dirname, pkgDir).replace(/\\/g, '/');
        packages.set(relDir, pkgName);
      }
      const entries = [...packages.entries()]
        .map(([pkgPath, name]) => ({ name, path: pkgPath }))
        .sort((a, b) => a.name.localeCompare(b.name) || a.path.localeCompare(b.path));
      fs.mkdirSync(outDir, { recursive: true });
      fs.writeFileSync(
        path.join(outDir, '.bundled-packages.json'),
        JSON.stringify(entries, null, 2) + '\n',
        'utf8',
      );
    },
  };
}

export default defineConfig({
  root: path.resolve(__dirname, 'src/renderer'),
  base: './',
  plugins: [react(), tailwindcss(), bundledPackagesPlugin()],
  resolve: {
    alias: {
      '@shared': path.resolve(__dirname, 'src/shared'),
      '@renderer': path.resolve(__dirname, 'src/renderer'),
    },
  },
  server: {
    host: '127.0.0.1',
    port: 5173,
    strictPort: true,
  },
  build: {
    outDir: path.resolve(__dirname, 'dist'),
    emptyOutDir: true,
  },
});
