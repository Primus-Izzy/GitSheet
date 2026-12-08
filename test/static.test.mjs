// Static analysis of src/: syntax, sidebar <-> server wiring, menu and trigger handlers,
// Apps Script API usage (typechecked against @types/google-apps-script) and manifest scopes.
// The individual checks are documented at the top of tools/check-addon.mjs.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { analyzeAddon } from '../tools/check-addon.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const result = analyzeAddon(SRC);
const fmt = f => `${f.code} ${f.file ?? ''}${f.line ? `:${f.line}` : ''} ${f.message}`;

test('static checks report no errors', () => {
  assert.deepEqual(result.findings.filter(f => f.severity === 'error').map(fmt), []);
});

test('manifest does not ask for scopes the code does not use', () => {
  const overAsking = result.findings.filter(f => f.code === 'MANIFEST_SCOPE_EXTRA' || f.code === 'MANIFEST_SCOPE_BROAD');
  assert.deepEqual(overAsking.map(fmt), []);
});

test('remaining warnings are listed for review', t => {
  for (const w of result.findings.filter(f => f.severity === 'warning')) t.diagnostic(fmt(w));
});
