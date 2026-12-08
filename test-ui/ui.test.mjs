// Browser test: renders every sidebar/dialog the add-on opens from its menu in headless Chromium,
// with google.script.run wired to the real server code (running in tools/gas-mock). Fills in form
// fields and clicks every visible button, failing on uncaught page errors, server-side
// programming errors, and return values google.script.run cannot deliver to the page.
//
// Requires Playwright with Chromium: npx playwright install chromium
// Set SCREENSHOT_DIR to save a screenshot of each page.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright, exerciseAddon } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();

test('sidebars and dialogs work in a browser', { skip: !pw && 'playwright is not installed', timeout: 600000 }, async t => {
  const browser = await pw.chromium.launch();
  try {
    const results = await exerciseAddon(browser, () => createAddonRuntime(SRC), {
      clickBudget: 120,
      screenshotDir: process.env.SCREENSHOT_DIR || null,
    });
    assert.ok(results.length > 0, 'expected at least one sidebar or dialog');
    for (const r of results) {
      await t.test(r.entry, () => {
        for (const p of r.problems.filter(p => p.severity !== 'error')) t.diagnostic(`${p.severity} [${p.kind}] during ${p.during}: ${p.message}`);
        const errors = r.problems.filter(p => p.severity === 'error').map(p => `[${p.kind}] during ${p.during}: ${p.message}`);
        assert.deepEqual(errors, []);
      });
    }
  } finally {
    await browser.close();
  }
});
