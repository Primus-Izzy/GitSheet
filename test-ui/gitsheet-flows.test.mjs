// Browser tests of the GitSheet sidebar (at the real sidebar width, 300 px) and Settings dialog,
// wired to the server code in the gas-mock runtime and the in-memory GitHub API: snapshots,
// restore, push with its confirmation and conflict question, pull, branches, the connection test,
// and the settings form with its token handling. The generic ui.test.mjs only sees a spreadsheet
// without GitHub settings and clicks buttons at random.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { loadPlaywright } from '../tools/ui-harness.mjs';
import { createFakeGitHub, setUp, workbook, TOKEN } from '../test/fake-github.mjs';

const pw = loadPlaywright();

/** Opens a sidebar at 300 px, or a dialog at the size the server gave it. */
async function openUi(browser, rt, ui) {
  const page = await browser.newPage({ viewport: { width: ui.width || 300, height: ui.height || 1400 } });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => {
    errors.push(`unexpected browser dialog: ${d.message()}`);
    d.dismiss();
  });
  await page.route('**/*', route => (/^(data|blob|about):/.test(route.request().url()) ? route.continue() : route.abort()));
  let inflight = 0;
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    inflight++;
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      return JSON.stringify({ ok: false, error: e.message });
    } finally {
      inflight--;
    }
  });
  const names = JSON.stringify(rt.functionNames().filter(n => !n.endsWith('_')));
  const bridge = `<script>(function () {
    function runner(onOk, onFail) {
      var r = { withSuccessHandler: function (f) { return runner(f, onFail); }, withFailureHandler: function (f) { return runner(onOk, f); } };
      ${names}.forEach(function (n) {
        r[n] = function () {
          window.__gasCall(n, JSON.stringify([].slice.call(arguments))).then(function (raw) {
            var res = JSON.parse(raw);
            setTimeout(function () { if (res.ok) { if (onOk) onOk(res.value); } else if (onFail) { onFail(new Error(res.error)); } }, 0);
          });
        };
      });
      return r;
    }
    window.google = { script: { run: runner(null, null), host: { close: function () { window.__closed = true; } } } };
  })();</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  const settle = async () => {
    await page.waitForTimeout(150);
    for (let i = 0; i < 100 && inflight > 0; i++) await page.waitForTimeout(50);
    await page.waitForTimeout(200);
  };
  await settle();
  return { page, errors, settle };
}

const text = (page, selector) => page.textContent(selector);
const visible = (page, selector) => page.isVisible(selector);
const fitsWidth = page => page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth);

test('the sidebar takes snapshots, restores, pushes with confirmation, handles a conflict, pulls and manages branches', { skip: !pw && 'playwright is not installed', timeout: 120000 }, async () => {
  const gh = createFakeGitHub();
  const { rt } = setUp({ gh });
  rt.call('openSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    assert.match(await text(page, '#statusContent'), /GitHub: octo\/data/);
    assert.match(await text(page, '#syncTarget'), /Repository octo\/data · branch main · folder budget · all sheets/);
    assert.deepEqual(await page.$$eval('#branchSelect option', list => list.map(o => o.value)), ['main']);
    assert.match(await text(page, '#historyContainer'), /No snapshots yet/);

    // Snapshots: the quick one and one with a message that must be shown as text.
    await page.click('button:text-is("Quick Commit")');
    await settle();
    assert.match(await text(page, '#commitResult'), /Snapshot saved on main/);
    const message = '<img src=x onerror="window.hacked=1"> =SUM(1)';
    await page.fill('#commitMessage', message);
    await page.fill('#commitAuthor', 'Ann');
    await page.click('button:text-is("Save Snapshot")');
    await settle();
    assert.equal(await text(page, '#historyContainer .commit-message'), message);
    assert.equal(await page.$$eval('#historyContainer img', list => list.length), 0);
    assert.match(await text(page, '#historyContainer'), /Auto-commit: \d{4}-\d{2}-\d{2} \d{2}:\d{2}/);
    assert.match(await text(page, '#statusContent'), /Matches the latest snapshot/);

    // Restore asks in the sidebar first; Cancel does nothing.
    rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 5]]);
    await page.click('#historyContainer button[data-commit-index="0"]');
    assert.equal(await visible(page, '#historyConfirm'), true);
    assert.match(await text(page, '#historyConfirmText'), /Restore "<img[\s\S]*your own sheets are never overwritten/);
    await page.click('#historyConfirm button:text-is("Cancel")');
    assert.equal(await visible(page, '#historyConfirm'), false);
    assert.deepEqual(rt.sheetNames().filter(n => !n.startsWith('_')), ['Budget']);
    await page.click('#historyContainer button[data-commit-index="0"]');
    await page.click('#historyConfirmYes');
    await settle();
    assert.match(await text(page, '#historyResult'), /Restored 1 sheet\(s\)[\s\S]*"Budget" went into "Budget \(GitSheet\)"/);
    assert.deepEqual(rt.values('Budget')[1], ['Rent', 5], 'your sheet is untouched');

    // Push asks first, and nothing reaches GitHub before the second click.
    const requests = gh.calls.length;
    await page.fill('#pushMessage', 'From the sidebar');
    await page.click('button:text-is("Push")');
    assert.match(await text(page, '#syncTarget'), /· all sheets except the "\(GitSheet\)" copies$/);
    assert.match(await text(page, '#syncConfirmText'), /^Push all sheets except the "\(GitSheet\)" copies as CSV files to octo\/data, branch "main", folder budget\?/);
    assert.equal(gh.calls.length, requests);
    await page.click('#syncConfirmYes');
    await settle();
    assert.match(await text(page, '#syncResult'), /Pushed to octo\/data on branch main: 2 created, 0 updated, 0 already up to date\. Commit [0-9a-f]{7}\./);
    assert.equal(gh.message('main'), 'From the sidebar');
    assert.ok(!Object.keys(gh.files('main')).some(path => path.includes('GitSheet_')), 'the restored copy is not pushed');

    // Someone changes the file on GitHub: the sidebar asks again before replacing it.
    const theirs = gh.push('main', { 'budget/Budget.csv': 'Item,Amount\nRent,1' }, 'Edited on GitHub');
    rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 6]]);
    await page.click('button:text-is("Push")');
    await page.click('#syncConfirmYes');
    await settle();
    assert.match(await text(page, '#syncConfirmText'), /^Someone changed these files on GitHub \(octo\/data, branch "main", folder "budget"\)[\s\S]*Budget\.csv/);
    assert.equal(await text(page, '#syncConfirmYes'), 'Push anyway');
    assert.equal(gh.refs.get('main'), theirs, 'nothing was pushed yet');
    await page.click('#syncConfirmYes');
    await settle();
    assert.match(await text(page, '#syncResult'), /Pushed to octo\/data on branch main: 0 created, 1 updated/);
    assert.match(gh.files('main')['budget/Budget.csv'], /Rent,6/);

    // Messages stay until the next action (1.0 hid them after 3 seconds).
    await page.waitForTimeout(3500);
    assert.match(await text(page, '#syncResult'), /Pushed to octo\/data/);

    // Pull asks first too.
    gh.push('main', { 'budget/Budget.csv': 'Item,Amount\nRent,7' });
    await page.click('button:text-is("Pull")');
    assert.match(await text(page, '#syncConfirmText'), /^Pull the CSV files from octo\/data, branch "main", folder budget\? GitSheet only overwrites sheets it created/);
    await page.click('#syncConfirmYes');
    await settle();
    assert.match(await text(page, '#syncResult'), /Pulled 1 CSV file\(s\) from octo\/data@main into: Budget \(GitSheet\)\./);
    assert.deepEqual(rt.values('Budget (GitSheet)'), [['Item', 'Amount'], ['Rent', 7]]);
    assert.match(await text(page, '#statusContent'), /Last push: \d{4}-\d{2}-\d{2} \d{2}:\d{2}[\s\S]*Last pull: \d{4}-/);

    // Branches.
    await page.click('button:text-is("New")');
    await page.fill('#newBranchName', 'bad name');
    await page.click('button:text-is("Create")');
    await settle();
    assert.match(await text(page, '#branchResult'), /Branch names may contain/);
    await page.fill('#newBranchName', 'feature/q3');
    await page.click('button:text-is("Create")');
    await settle();
    assert.match(await text(page, '#branchResult'), /Branch "feature\/q3" added/);
    await page.selectOption('#branchSelect', 'feature/q3');
    await settle();
    assert.match(await text(page, '#branchResult'), /Switched to branch "feature\/q3"\. Your sheets were not changed\./);
    assert.match(await text(page, '#statusContent'), /Branch: feature\/q3/);

    await page.click('button:text-is("Test Connection")');
    await settle();
    assert.match(await text(page, '#syncResult'), /Connected to octo\/data with write access\. Default branch: main\./);

    assert.equal(await fitsWidth(page), true, 'nothing is wider than the 300 px sidebar');
    assert.equal(await page.evaluate(() => window.hacked), undefined);
    assert.ok(!(await page.content()).includes(TOKEN), 'the token never reaches the sidebar');
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('the Settings dialog tests the typed values, saves them, chooses sheets and removes the token after a second click', { skip: !pw && 'playwright is not installed', timeout: 120000 }, async () => {
  const { rt } = setUp({ connect: false, spreadsheet: workbook({ Notes: [['n'], [1]] }) });
  rt.call('showSettings');
  const browser = await pw.chromium.launch();
  try {
    let { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    assert.equal(await text(page, '#tokenStatus'), 'Not configured');
    await page.fill('#repoUrl', 'octo/data');
    await page.fill('#githubToken', TOKEN);
    await page.fill('#pathPrefix', 'budget');

    await page.click('#testButton');
    await settle();
    assert.match(await text(page, '#settingsResult'), /Connected to octo\/data with write access/);
    assert.equal(rt.state.properties.user.size + rt.state.properties.document.size, 0, 'testing saves nothing');

    await page.fill('#userName', 'Ann');
    await page.click('#saveButton');
    await settle();
    assert.match(await text(page, '#settingsResult'), /Set both the author name and email, or leave both empty/);
    assert.equal(rt.state.properties.document.size, 0);
    await page.fill('#userEmail', 'ann@example.com');
    await page.check('input[name="sheetMode"][value="some"]');
    assert.deepEqual(await page.$$eval('#sheetList input', list => list.map(box => [box.value, box.checked])), [['Budget', true], ['Notes', true]]);
    await page.uncheck('#sheetList input[value="Notes"]');
    await page.click('#saveButton');
    await settle();
    assert.match(await text(page, '#settingsResult'), /Settings saved\./);
    assert.equal(await text(page, '#tokenStatus'), 'Configured (ends with CDEF)');
    assert.equal(await page.inputValue('#githubToken'), '', 'the token field is emptied');
    const saved = rt.callFromClient('getSettings');
    assert.deepEqual([saved.repoUrl, saved.pathPrefix, saved.userName, saved.userEmail, saved.pushSheets], ['https://github.com/octo/data', 'budget', 'Ann', 'ann@example.com', ['Budget']]);
    assert.equal(rt.state.properties.user.get('GITSHEET_GITHUB_TOKEN'), TOKEN);
    assert.ok(!(await page.content()).includes(TOKEN));
    assert.deepEqual(errors, []);
    await page.close();

    // Reopened: the saved values come back, and the token is removed only after a second click.
    rt.call('showSettings');
    ({ page, errors, settle } = await openUi(browser, rt, rt.lastUi()));
    assert.equal(await page.inputValue('#repoUrl'), 'https://github.com/octo/data');
    assert.equal(await page.isChecked('input[name="sheetMode"][value="some"]'), true);
    assert.deepEqual(await page.$$eval('#sheetList input', list => list.map(box => [box.value, box.checked])), [['Budget', true], ['Notes', false]]);
    assert.ok(!(await page.content()).includes(TOKEN));
    await page.click('#removeTokenButton');
    await settle();
    assert.equal(await text(page, '#removeTokenButton'), 'Click again to remove your token');
    assert.equal(rt.state.properties.user.get('GITSHEET_GITHUB_TOKEN'), TOKEN, 'one click removes nothing');
    await page.click('#removeTokenButton');
    await settle();
    assert.match(await text(page, '#settingsResult'), /Your saved token was removed/);
    assert.equal(rt.state.properties.user.has('GITSHEET_GITHUB_TOKEN'), false);
    assert.equal(await text(page, '#tokenStatus'), 'Not configured');
    assert.equal(await fitsWidth(page), true, 'nothing is wider than the 520 px dialog');
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('without GitHub settings the sidebar offers Settings instead of Push and Pull', { skip: !pw && 'playwright is not installed', timeout: 60000 }, async () => {
  const { rt } = setUp({ connect: false });
  rt.call('openSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    assert.equal(await visible(page, '#syncUnconfigured'), true);
    assert.equal(await visible(page, '#syncControls'), false);
    assert.match(await text(page, '#statusContent'), /GitHub not configured/);
    await page.click('#syncUnconfigured button:text-is("Open Settings")');
    await settle();
    assert.equal(rt.lastUi().title, 'GitSheet Settings');
    await page.click('.footer button:text-is("Help")');
    await settle();
    assert.equal(rt.state.alerts.at(-1).title, 'GitSheet Help');
    assert.equal(rt.state.fetches.length, 0);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});
