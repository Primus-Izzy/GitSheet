// Runtime smoke tests: the add-on loads, builds its menu in every authorization mode, and every
// menu item runs against a sample spreadsheet without a programming error (TypeError,
// ReferenceError, missing HTML file, wrong Apps Script API usage).
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime, isProgrammingError } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const newRuntime = opts => createAddonRuntime(SRC, opts);
const show = e => `${e?.name}: ${e?.message}`;
const SETUP = /setup|set up|initiali[sz]e|install|create.*(sheet|template|register)|getting started/i;

test('server code loads', () => {
  const rt = newRuntime();
  assert.equal(rt.loadError, null, rt.loadError ? show(rt.loadError) : '');
});

test('onOpen works in AuthMode.NONE (installed, not yet used in this file)', () => {
  const rt = newRuntime();
  rt.open('NONE');
  assert.ok(rt.menuItems().length > 0, 'the add-on menu should have items in AuthMode.NONE');
});

test('onOpen builds an Extensions menu with createAddonMenu()', () => {
  const rt = newRuntime();
  const items = rt.open('FULL');
  assert.ok(items.length > 0, 'menu should have items');
  assert.ok(rt.state.menus.some(m => m.isAddon), 'menu should be created with createAddonMenu()');
});

test('onInstall adds the menu right after installation', () => {
  const rt = newRuntime();
  assert.ok(rt.hasFunction('onInstall'), 'onInstall(e) should exist');
  rt.call('onInstall', rt.installEvent());
  assert.ok(rt.menuItems().length > 0);
});

const menu = (() => {
  const rt = newRuntime();
  if (rt.loadError) return [];
  try {
    return rt.open('FULL');
  } catch {
    return [];
  }
})();

describe('every menu item runs on a sample spreadsheet', () => {
  for (const item of menu) {
    test(`${item.caption} -> ${item.functionName}()`, () => {
      const rt = newRuntime();
      rt.open('FULL');
      try {
        rt.call(item.functionName);
      } catch (e) {
        if (isProgrammingError(e)) assert.fail(show(e));
      }
      for (const ui of rt.state.ui) assert.ok(ui.html.trim().length > 0, `${ui.type} ${ui.file ?? ''} should have content`);
    });
  }
});

test('menu items also run one after another on the same spreadsheet (setup first)', () => {
  const rt = newRuntime();
  rt.open('FULL');
  const ordered = [...menu].sort((a, b) => Number(SETUP.test(b.caption + b.functionName)) - Number(SETUP.test(a.caption + a.functionName)));
  const failures = [];
  for (const item of ordered) {
    try {
      rt.call(item.functionName);
    } catch (e) {
      if (isProgrammingError(e)) failures.push(`${item.functionName}(): ${show(e)}`);
    }
  }
  assert.deepEqual(failures, []);
});
