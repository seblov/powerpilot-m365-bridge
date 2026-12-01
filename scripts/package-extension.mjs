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
const bundleRoot = `PowerPilot-M365-Bridge-v${version}`;
const outZipPath = path.join(distDir, `${bundleRoot}.zip`);

fs.mkdirSync(distDir, { recursive: true });

const files = [];

function addFile(diskPath, zipRelPath) {
  files.push({
    path: `${bundleRoot}/${zipRelPath.replace(/\\/g, '/')}`,
    content: new Uint8Array(fs.readFileSync(diskPath))
  });
}

function addDirectory(diskDir, zipPrefix) {
  for (const entry of fs.readdirSync(diskDir, { withFileTypes: true })) {
    if (entry.name.startsWith('.') || entry.name === 'node_modules') continue;
    const full = path.join(diskDir, entry.name);
    const rel = `${zipPrefix}/${entry.name}`;
    if (entry.isDirectory()) {
      addDirectory(full, rel);
    } else {
      addFile(full, rel);
    }
  }
}

// Include colleague quickstart, M365 Copilot agent instructions, and the full unpacked extension/
addFile(path.join(rootDir, 'QUICKSTART.md'), 'QUICKSTART.md');
addFile(
  path.join(rootDir, 'copilot-agent-instructions/M365_COPILOT_AGENT_INSTRUCTIONS.md'),
  'M365_COPILOT_AGENT_INSTRUCTIONS.md'
);
addDirectory(extDir, 'extension');

const zipBytes = createZipBytes(files);
fs.writeFileSync(outZipPath, zipBytes);

console.log(`Packaged ${files.length} files -> ${outZipPath} (${(zipBytes.length / 1024).toFixed(1)} KB)`);
