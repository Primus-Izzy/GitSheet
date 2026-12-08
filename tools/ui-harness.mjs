/**
 * Browser-level test for add-on sidebars and dialogs.
 *
 * Renders the HTML the add-on shows (rt.state.ui entries) in headless Chromium, with
 * google.script.run wired to the server code running in the gas-mock runtime. It then fills
 * in visible form fields, clicks every visible button and records:
 *   error    uncaught page errors, server-side programming errors (TypeError, ReferenceError,
 *            wrong API usage), return values google.script.run cannot deliver (Dates)
 *   warning  console.error output, calls whose failure has no failure handler
 *   info     errors the server threw on purpose (validation messages)
 */
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { isProgrammingError } from './gas-mock/index.mjs';

const require = createRequire(import.meta.url);

export function loadPlaywright() {
  try {
    return require('playwright');
  } catch {
    return null;
  }
}

/** Libraries some sidebars load from CDNs, served from node_modules when installed. */
const CDN_MAP = [
  [/chart\.js@[^/]+\/dist\/chart\.umd(\.min)?\.js/, 'chart.js/dist/chart.umd.js'],
  [/d3js\.org\/d3\.v7(\.min)?\.js|\/npm\/d3@7/, 'd3/dist/d3.min.js'],
  [/d3-sankey@[^/]+\/dist\/d3-sankey(\.min)?\.js/, 'd3-sankey/dist/d3-sankey.min.js'],
  [/wordcloud@[^/]+\/src\/wordcloud2\.js/, 'wordcloud/src/wordcloud2.js'],
];

/**
 * Finds node_modules/<package>/<file> in fromDir or a parent directory. require.resolve() cannot be
 * used: chart.js and d3 declare package "exports" that do not list their UMD builds, so resolving
 * 'chart.js/dist/chart.umd.js' throws ERR_PACKAGE_PATH_NOT_EXPORTED.
 */
function packageFile(spec, fromDir) {
  const parts = spec.split('/');
  const nameLength = spec.startsWith('@') ? 2 : 1;
  const name = parts.slice(0, nameLength).join('/');
  const file = parts.slice(nameLength).join('/');
  for (let dir = path.resolve(fromDir); ; dir = path.dirname(dir)) {
    const candidate = path.join(dir, 'node_modules', name, file);
    if (fs.existsSync(candidate)) return candidate;
    if (path.dirname(dir) === dir) return null;
  }
}

export function localLibrary(url, fromDir) {
  for (const [re, mod] of CDN_MAP) {
    if (!re.test(url)) continue;
    const file = packageFile(mod, fromDir);
    return file ? fs.readFileSync(file, 'utf8') : null;
  }
  return null;
}

export function bridgeScript(serverFns) {
  return `(() => {
  const fns = ${JSON.stringify(serverFns)};
  const formToObject = form => {
    const out = {};
    for (const el of form.elements) {
      if (!el.name || el.disabled) continue;
      if ((el.type === 'checkbox' || el.type === 'radio') && !el.checked) continue;
      if (el.type === 'select-multiple') out[el.name] = [...el.selectedOptions].map(o => o.value);
      else out[el.name] = el.value;
    }
    return out;
  };
  const runner = (success, failure, userObject) => {
    const r = {
      withSuccessHandler: fn => runner(fn, failure, userObject),
      withFailureHandler: fn => runner(success, fn, userObject),
      withUserObject: obj => runner(success, failure, obj),
    };
    for (const name of fns) {
      r[name] = (...args) => {
        const serial = args.map(a => (a instanceof HTMLFormElement ? formToObject(a) : a));
        window.__gasCall(name, JSON.stringify(serial)).then(raw => {
          const res = JSON.parse(raw);
          setTimeout(() => {
            if (res.ok) { if (success) success(res.value, userObject); }
            else {
              const err = new Error(res.error);
              err.name = res.name || 'ScriptError';
              if (failure) failure(err, userObject);
              else console.error('google.script.run.' + name + '() failed and the page has no failure handler: ' + res.error);
            }
          }, 0);
        });
      };
    }
    return r;
  };
  window.google = window.google || {};
  window.google.script = {
    run: runner(null, null, undefined),
    host: {
      close: () => window.__gasHost('close', null),
      setHeight: h => window.__gasHost('setHeight', h),
      setWidth: w => window.__gasHost('setWidth', w),
      editor: { focus: () => {} },
      origin: 'https://docs.google.com',
    },
    url: { getLocation: cb => cb({ hash: '', parameter: {}, parameters: {} }) },
    history: { push() {}, replace() {}, setChangeHandler() {} },
  };
})();`;
}

const FILL_SCRIPT = () => {
  const visible = el => {
    const s = getComputedStyle(el);
    const r = el.getBoundingClientRect();
    return s.display !== 'none' && s.visibility !== 'hidden' && r.width > 0 && r.height > 0;
  };
  let filled = 0;
  for (const el of document.querySelectorAll('input, textarea, select')) {
    if (!visible(el) || el.disabled || el.readOnly) continue;
    const type = (el.getAttribute('type') || el.tagName).toLowerCase();
    if (el.tagName === 'SELECT') {
      if ((!el.value || el.selectedIndex <= 0) && el.options.length > 1) {
        el.selectedIndex = 1;
        el.dispatchEvent(new Event('change', { bubbles: true }));
        filled++;
      }
      continue;
    }
    if (el.value) continue;
    const name = `${el.name} ${el.id} ${el.placeholder}`.toLowerCase();
    let v = null;
    if (type === 'email' || /email/.test(name)) v = 'test@example.com';
    else if (type === 'number' || type === 'range') v = el.min && Number(el.min) > 5 ? el.min : '5';
    else if (type === 'date') v = '2024-06-15';
    else if (type === 'datetime-local') v = '2024-06-15T10:30';
    else if (type === 'time') v = '10:30';
    else if (type === 'month') v = '2024-06';
    else if (type === 'url' || /url|link|website/.test(name)) v = 'https://example.com';
    else if (type === 'tel' || /phone/.test(name)) v = '555-0100';
    else if (/range|a1|cell/.test(name)) v = 'A1:B5';
    else if (/sheet/.test(name)) v = 'Sheet1';
    else if (/column|col/.test(name)) v = 'A';
    else if (/regex|pattern/.test(name)) v = '\\\\d+';
    else if (type === 'text' || type === 'search' || type === 'textarea' || type === 'password') v = 'Test';
    if (v !== null) {
      el.value = v;
      el.dispatchEvent(new Event('input', { bubbles: true }));
      el.dispatchEvent(new Event('change', { bubbles: true }));
      filled++;
    }
  }
  return filled;
};

const CANDIDATES = 'button, input[type=button], input[type=submit], [onclick], a[href="#"], a[href^="javascript"], [role=button], [role=tab], .tab, .tab-button, .nav-item, [data-tab]';
const DESTRUCTIVE = /delete|remove|clear|reset|erase|purge|uninstall|disconnect|revoke/i;

/**
 * @param browser  Playwright Browser
 * @param rt       gas-mock runtime that produced the UI
 * @param ui       an entry of rt.state.ui ({ type, html, title, file })
 */
export async function exerciseUi(browser, rt, ui, { clickBudget = 120, screenshotPath = null, libDir = rt.srcDir } = {}) {
  const width = ui.type === 'sidebar' ? 300 : Math.min(Number(ui.width) || 800, 1200);
  const height = ui.type === 'sidebar' ? 900 : Math.min(Number(ui.height) || 600, 900);
  const page = await browser.newPage({ viewport: { width, height } });
  const problems = [];
  const host = [];
  const clicks = [];
  let during = 'page load';
  const inflight = { n: 0 };
  const add = (severity, kind, message) => problems.push({ severity, kind, message: String(message).slice(0, 400), during });

  page.on('pageerror', err => add('error', 'page error', `${err.name}: ${err.message}`));
  page.on('console', msg => {
    if (msg.type() !== 'error') return;
    const t = msg.text();
    if (/Failed to load resource|net::ERR_|ERR_FAILED|blocked by/i.test(t)) return;
    add('warning', 'console.error', t);
  });
  page.on('dialog', d => d.accept(d.type() === 'prompt' ? 'Test' : undefined).catch(() => {}));
  await page.route('**/*', route => {
    const url = route.request().url();
    if (url.startsWith('data:') || url.startsWith('blob:') || url === 'about:blank') return route.continue();
    const lib = localLibrary(url, libDir);
    if (lib) return route.fulfill({ status: 200, contentType: 'application/javascript', body: lib });
    return route.abort();
  });
  await page.exposeBinding('__gasCall', async (_src, name, argsJson) => {
    inflight.n++;
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) add('error', 'unsendable return value', `${p.fn}(): ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      if (isProgrammingError(e)) add('error', 'server bug', `${name}(): ${e.name}: ${e.message}`);
      else add('info', 'server error', `${name}(): ${e.message}`);
      return JSON.stringify({ ok: false, error: String(e.message), name: e.name });
    } finally {
      inflight.n--;
    }
  });
  await page.exposeBinding('__gasHost', async (_src, action, arg) => {
    host.push({ action, arg });
  });
  const serverFns = rt.functionNames().filter(n => !n.endsWith('_'));
  const bridge = `<script>${bridgeScript(serverFns)}</script>`;
  let html = ui.html;
  if (/<head[^>]*>/i.test(html)) html = html.replace(/<head[^>]*>/i, m => m + bridge);
  else if (/<html[^>]*>/i.test(html)) html = html.replace(/<html[^>]*>/i, m => m + bridge);
  else if (/^\s*<!doctype[^>]*>/i.test(html)) html = html.replace(/^\s*<!doctype[^>]*>/i, m => m + bridge);
  else html = bridge + html;

  const settle = async (maxMs = 4000) => {
    const start = Date.now();
    await page.waitForTimeout(120);
    while (inflight.n > 0 && Date.now() - start < maxMs) await page.waitForTimeout(50);
    await page.waitForTimeout(120);
  };

  try {
    await page.setContent(html, { waitUntil: 'load', timeout: 15000 });
  } catch (e) {
    add('error', 'page load', e.message);
  }
  await settle();

  // Click every visible button on the first view, then visit each tab and click everything
  // that tab shows. Form fields are filled before each click, like a user would.
  const TAB_SEL = '[role=tab], .tab, .tab-button, .tab-btn, .nav-item, .nav-link, [data-tab]';
  const clicked = new Set();
  const fill = async () => {
    try {
      await page.evaluate(FILL_SCRIPT);
    } catch {
      // page may have navigated
    }
  };
  const describe = async h => {
    try {
      return await h.evaluate(
        (el, tabSel) => ({
          text: (el.innerText || el.value || el.getAttribute('aria-label') || el.title || el.id || el.className || el.tagName).trim().slice(0, 60),
          tag: el.tagName,
          isTab: el.matches(tabSel),
        }),
        TAB_SEL
      );
    } catch {
      return null;
    }
  };
  const visibleCandidates = async ({ tabs }) => {
    const out = [];
    for (const h of await page.$$(CANDIDATES)) {
      const info = await describe(h);
      if (!info || info.isTab !== tabs) continue;
      if (!(await h.isVisible().catch(() => false)) || !(await h.isEnabled().catch(() => false))) continue;
      out.push({ h, ...info });
    }
    return out;
  };
  const clickOne = async (t, scope) => {
    if (clicks.length >= clickBudget) return false;
    await fill();
    during = `click "${t.text}"${scope === 'start' ? '' : ` (${scope})`}`;
    try {
      await t.h.click({ timeout: 1500 });
      clicks.push(t.text);
    } catch {
      return false; // detached or covered; not a bug by itself
    }
    await settle();
    return true;
  };
  const sweep = async scope => {
    for (let round = 0; round < 3 && clicks.length < clickBudget; round++) {
      const todo = (await visibleCandidates({ tabs: false })).filter(t => !clicked.has(`${scope}|${t.tag}:${t.text}`));
      if (!todo.length) break;
      todo.sort((a, b) => Number(DESTRUCTIVE.test(a.text)) - Number(DESTRUCTIVE.test(b.text)));
      for (const t of todo) {
        clicked.add(`${scope}|${t.tag}:${t.text}`);
        await clickOne(t, scope);
      }
    }
  };
  await sweep('start');
  const tabTexts = [...new Set((await visibleCandidates({ tabs: true })).map(t => t.text))];
  for (const tabText of tabTexts) {
    if (clicks.length >= clickBudget) break;
    const tab = (await visibleCandidates({ tabs: true })).find(t => t.text === tabText);
    if (!tab || !(await clickOne(tab, `tab ${tabText}`))) continue;
    await sweep(`tab ${tabText}`);
  }
  during = 'done';
  if (screenshotPath) {
    fs.mkdirSync(path.dirname(screenshotPath), { recursive: true });
    await page.screenshot({ path: screenshotPath, fullPage: false }).catch(() => {});
  }
  await page.close();
  return { problems, clicks, host };
}

/** Open every UI an add-on can show from its menu, and exercise each one. */
export async function exerciseAddon(browser, createRuntime, opts = {}) {
  const probe = createRuntime();
  if (probe.loadError) return [{ entry: 'load', problems: [{ severity: 'error', kind: 'load', message: probe.loadError.message, during: 'load' }], clicks: [] }];
  const items = probe.open('FULL');
  const results = [];
  const seenFiles = new Set();
  for (const item of items) {
    const rt = createRuntime();
    rt.open('FULL');
    try {
      rt.call(item.functionName);
    } catch {
      continue; // menu-level failures are covered by the smoke test
    }
    for (const ui of rt.state.ui) {
      const key = ui.file ?? item.functionName;
      if (seenFiles.has(key)) continue;
      seenFiles.add(key);
      const shot = opts.screenshotDir ? path.join(opts.screenshotDir, `${key}.png`) : null;
      const r = await exerciseUi(browser, rt, ui, { ...opts, screenshotPath: shot });
      results.push({ entry: `${item.caption} -> ${key}`, ...r });
    }
  }
  return results;
}
