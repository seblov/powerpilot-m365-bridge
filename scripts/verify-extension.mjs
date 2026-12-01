import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { parseCopilotOutput } from '../extension/shared/parser.js';
import { lintPowerPilotPlan } from '../extension/shared/m365-linter.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const extDir = path.join(rootDir, 'extension');

const manifestPath = path.join(extDir, 'manifest.json');
const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));

let failures = 0;
function assert(cond, msg) {
  if (!cond) {
    console.error(`FAIL: ${msg}`);
    failures++;
  } else {
    console.log(`PASS: ${msg}`);
  }
}

assert(manifest.manifest_version === 3, 'manifest_version is 3');
assert((manifest.description || '').length <= 132, `manifest.description <= 132 chars (got ${(manifest.description || '').length})`);
assert(Boolean(manifest.side_panel?.default_path), 'side_panel.default_path configured');

// Verify all referenced files exist
const referencedFiles = new Set([
  ...Object.values(manifest.icons || {}),
  ...Object.values(manifest.action?.default_icon || {}),
  manifest.side_panel?.default_path,
  manifest.background?.service_worker
]);

for (const cs of manifest.content_scripts || []) {
  for (const f of cs.js || []) referencedFiles.add(f);
  for (const f of cs.css || []) referencedFiles.add(f);
}

for (const rel of referencedFiles) {
  if (!rel) continue;
  const full = path.join(extDir, rel);
  const exists = fs.existsSync(full) && fs.statSync(full).size > 0;
  assert(exists, `Referenced asset exists & non-empty: extension/${rel}`);
}

// Verify content scripts have NO top-level import/export (MV3 classic content script compatibility)
for (const cs of manifest.content_scripts || []) {
  for (const jsRel of cs.js || []) {
    const content = fs.readFileSync(path.join(extDir, jsRel), 'utf8');
    const hasEsmSyntax = /^\s*(import|export)\s/m.test(content);
    assert(!hasEsmSyntax, `Content script is classic MV3 compatible (no top-level import/export): ${jsRel}`);
  }
}

// Syntax check all JS files under extension/
function walkJs(dir, acc = []) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) walkJs(full, acc);
    else if (entry.name.endsWith('.js')) acc.push(full);
  }
  return acc;
}

for (const jsFile of walkJs(extDir)) {
  try {
    execFileSync(process.execPath, ['--check', jsFile], { stdio: 'pipe' });
    assert(true, `Syntax check OK: ${path.relative(rootDir, jsFile)}`);
  } catch (err) {
    assert(false, `Syntax error in ${path.relative(rootDir, jsFile)}: ${err.stderr?.toString()}`);
  }
}

// Validate EXAMPLE_APP_PLAN.json parses cleanly & is 100% Baseline M365 free-tier compliant
const exampleRaw = fs.readFileSync(
  path.join(rootDir, 'copilot-agent-instructions/EXAMPLE_APP_PLAN.json'),
  'utf8'
);
const parsed = parseCopilotOutput(exampleRaw);
assert(parsed.ok, 'EXAMPLE_APP_PLAN.json parses cleanly');
const lint = lintPowerPilotPlan(parsed.plan);
assert(lint.compliantM365FreeTier, 'EXAMPLE_APP_PLAN.json is 100% Baseline M365 free-tier compliant');
assert(lint.counts.error === 0 && lint.counts.warning === 0, `EXAMPLE_APP_PLAN.json has zero lint errors/warnings (score=${lint.score})`);

if (failures > 0) {
  console.error(`\nVerification failed with ${failures} issue(s).`);
  process.exit(1);
}
console.log('\nAll extension manifest, syntax, and example plan checks passed!');
