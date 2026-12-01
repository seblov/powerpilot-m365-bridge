import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createZipBytes } from '../extension/shared/mini-zip.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const extDir = path.join(rootDir, 'extension');
const distDir = path.join(rootDir, 'dist');

const manifest = JSON.parse(fs.readFileSync(path.join(extDir, 'manifest.json'), 'utf8'));
const version = manifest.version || '1.0.0';
const outZipPath = path.join(distDir, `PowerPilot-M365-Bridge-store-v${version}.zip`);

fs.mkdirSync(distDir, { recursive: true });

const files = [];

function addDirectory(diskDir, zipPrefix = '') {
  for (const entry of fs.readdirSync(diskDir, { withFileTypes: true })) {
    if (entry.name.startsWith('.') || entry.name === 'node_modules') continue;
    const full = path.join(diskDir, entry.name);
    const rel = zipPrefix ? `${zipPrefix}/${entry.name}` : entry.name;
    if (entry.isDirectory()) {
      addDirectory(full, rel);
    } else {
      files.push({
        path: rel.replace(/\\/g, '/'),
        content: new Uint8Array(fs.readFileSync(full))
      });
    }
  }
}

// Chrome Web Store & Microsoft Edge Add-ons require manifest.json at the ZIP root
addDirectory(extDir);

const zipBytes = createZipBytes(files);
fs.writeFileSync(outZipPath, zipBytes);

console.log(`Packaged Chrome/Edge Store ZIP (${files.length} files, manifest.json at root) -> ${outZipPath} (${(zipBytes.length / 1024).toFixed(1)} KB)`);
