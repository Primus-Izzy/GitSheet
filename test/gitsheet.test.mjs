// Unit tests of GitSheet's core features, run against the gas-mock Apps Script runtime and an
// in-memory GitHub REST API (test/fake-github.mjs): local snapshots in hidden sheets, restore,
// change detection, branches, CSV push in one commit, pull and the connection test.
// Safety rules (sheets GitSheet may overwrite, formula injection, conflicts, credentials) are
// tested in gitsheet-safety.test.mjs.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createFakeGitHub, setUp, workbook, replaceSheet, TOKEN } from './fake-github.mjs';

const plain = value => JSON.parse(JSON.stringify(value));
const history = rt => rt.callFromClient('getCommitHistory').commits;
/** An ISO time as "yyyy-MM-dd HH:mm" in Tokyo (UTC+9 all year). */
const tokyo = iso => new Date(Date.parse(iso) + 9 * 3600e3).toISOString().slice(0, 16).replace('T', ' ');

test('the menu only builds itself, the sidebar asks for no width and Settings opens as a dialog', () => {
  const { rt } = setUp({ connect: false });
  assert.deepEqual(rt.open('NONE').map(item => item.functionName),
    ['openSidebar', 'quickCommit', 'pushToRemoteFromMenu', 'pullFromRemoteFromMenu', 'showSettings', 'showHelp']);
  assert.equal(rt.state.properties.document.size, 0, 'onOpen reads and writes nothing');

  rt.call('openSidebar');
  assert.equal(rt.lastUi().type, 'sidebar');
  assert.equal(rt.lastUi().title, 'GitSheet');
  assert.equal(rt.lastUi().width, null, 'Sheets sidebars are 300 px; 1.0 asked for 400');
  rt.call('showSettings');
  assert.deepEqual([rt.lastUi().type, rt.lastUi().title, rt.lastUi().width, rt.lastUi().height], ['modal', 'GitSheet Settings', 520, 680]);
  rt.call('showHelp');
  assert.equal(rt.state.alerts.at(-1).title, 'GitSheet Help');
  assert.match(rt.state.alerts.at(-1).prompt, /never overwrites your own sheets/);
});

test('a snapshot keeps values and formulas in hidden sheets, and Restore brings them back next to your sheets', () => {
  const { rt } = setUp({
    connect: false,
    spreadsheet: workbook({
      Budget: [['Item', 'Amount'], ['Rent', 1200], ['Food', 350.5], ['Total', '=SUM(B2:B3)']],
      Notes: [['Note'], ["'00123"], ["'=not a formula"], ['plain']],
    }),
  });
  const saved = rt.callFromClient('commitChanges', 'First version', 'Ann');
  assert.equal(saved.success, true, saved.error);
  assert.match(saved.message, /^Snapshot saved on main \(2 sheets, [\d,]+ characters\)\. This is stored inside this spreadsheet only/);
  assert.equal(rt.sheet('_GitSheet_Commits').isSheetHidden(), true);
  assert.equal(rt.sheet('_GitSheet_Blobs').isSheetHidden(), true);
  assert.equal(rt.eval('SpreadsheetApp.getActiveSheet().getName()'), 'Budget', 'you stay on your sheet');
  const [entry] = history(rt);
  assert.deepEqual([entry.message, entry.author, entry.branch, entry.sheets], ['First version', 'Ann', 'main', 2]);

  replaceSheet(rt, 'Budget', [['Item', 'Amount'], ['Rent', 9999]]);
  replaceSheet(rt, 'Notes', [['changed']]);
  const restored = rt.callFromClient('restoreCommit', saved.commitId);
  assert.equal(restored.success, true, restored.error);
  assert.deepEqual(restored.sheets, ['Budget (GitSheet)', 'Notes (GitSheet)']);
  assert.match(restored.message, /^Restored 2 sheet\(s\) from "First version" into: Budget \(GitSheet\), Notes \(GitSheet\)\. Your own sheets were not changed: "Budget" went into "Budget \(GitSheet\)", "Notes" went into "Notes \(GitSheet\)"\. A snapshot of the previous state was saved first\./);

  assert.deepEqual(rt.values('Budget'), [['Item', 'Amount'], ['Rent', 9999]], 'your sheet is untouched');
  assert.deepEqual(rt.values('Budget (GitSheet)'), [['Item', 'Amount'], ['Rent', 1200], ['Food', 350.5], ['Total', 1550.5]]);
  assert.deepEqual(rt.formulas('Budget (GitSheet)'), [{ row: 4, col: 2, formula: '=SUM(B2:B3)' }]);
  assert.deepEqual(rt.values('Notes (GitSheet)'), [['Note'], ['00123'], ['=not a formula'], ['plain']], 'text stays text');
  assert.deepEqual(rt.formulas('Notes (GitSheet)'), []);
  assert.deepEqual(history(rt).map(c => c.message), ['Auto-snapshot before restoring "First version"', 'First version']);

  // Restoring again refreshes the same copies.
  rt.setValues('Budget (GitSheet)', [['scribble']]);
  assert.deepEqual(rt.callFromClient('restoreCommit', saved.commitId).sheets, ['Budget (GitSheet)', 'Notes (GitSheet)']);
  assert.deepEqual(rt.values('Budget (GitSheet)')[0], ['Item', 'Amount']);
  assert.equal(rt.sheetNames().filter(name => name.startsWith('Budget')).length, 2);
});

test('dates are shown in the spreadsheet time zone, also in the quick snapshot message and the last push', () => {
  const { rt } = setUp();
  rt.eval("SpreadsheetApp.getActiveSpreadsheet().setSpreadsheetTimeZone('Asia/Tokyo')");
  const quick = rt.callFromClient('quickSnapshot');
  assert.equal(quick.success, true, quick.error);
  const [entry] = history(rt);
  assert.equal(entry.dateLabel, tokyo(entry.timestamp));
  const stamp = entry.message.replace(/^Auto-commit: /, '');
  const minuteBefore = tokyo(new Date(Date.parse(entry.timestamp) - 60e3).toISOString());
  assert.ok([entry.dateLabel, minuteBefore].includes(stamp), `${entry.message} is in Tokyo time`);

  assert.equal(rt.callFromClient('pushToRemote', '').success, true);
  const status = rt.callFromClient('getRepoStatus');
  assert.equal(status.lastPushLabel, tokyo(status.lastPush));
  assert.equal(status.lastPullLabel, '');
});

test('only the newest 20 snapshots are kept, together with their stored data', () => {
  const { rt } = setUp({ connect: false });
  for (let i = 1; i <= 22; i++) {
    rt.setValues('Budget', [['Item', 'Amount'], ['Rent', i]]);
    assert.equal(rt.callFromClient('commitChanges', `Version ${i}`).success, true);
  }
  const commits = history(rt);
  assert.equal(commits.length, 20);
  assert.equal(commits[0].message, 'Version 22');
  assert.equal(commits.at(-1).message, 'Version 3');
  const blobIds = new Set(rt.values('_GitSheet_Blobs').slice(1).map(row => row[0]));
  assert.deepEqual([...blobIds].sort(), commits.map(c => c.id).sort(), 'pruned snapshots leave no data behind');

  const restored = rt.callFromClient('restoreCommit', commits.at(-1).id);
  assert.equal(restored.success, true, restored.error);
  assert.deepEqual(rt.values('Budget (GitSheet)'), [['Item', 'Amount'], ['Rent', 3], ['Food', 350.5]]);
});

test('a snapshot whose stored data was changed or is incomplete is not restored', () => {
  const { rt } = setUp({ connect: false });
  const first = rt.callFromClient('commitChanges', 'First').commitId;
  rt.callFromClient('commitChanges', 'Second');
  const blobs = rt.sheet('_GitSheet_Blobs');
  const stored = blobs.getRange(2, 3).getValue();
  blobs.getRange(2, 3).setValue(`'${stored.replace('Rent', 'Rant')}`);
  assert.match(rt.callFromClient('restoreCommit', first).error, /failed its integrity check and will not be restored/);

  blobs.deleteRow(2);
  assert.match(rt.callFromClient('restoreCommit', first).error, /incomplete \(0 of 1 chunks found\)/);
  assert.match(rt.callFromClient('restoreCommit', 'no-such-snapshot').error, /Snapshot not found/);
  assert.ok(!rt.sheetNames().some(name => name.includes('(GitSheet)')), 'nothing was written');
  assert.equal(history(rt).length, 2, 'no backup was taken for a refused restore');
});

test('a workbook over the snapshot limit is refused and nothing is stored', () => {
  const { rt } = setUp({ connect: false });
  rt.eval('CONFIG.MAX_SNAPSHOT_CHARS = 100');
  assert.match(rt.callFromClient('commitChanges', 'Too big').error, /too large to snapshot \([\d,]+ characters, limit 100\)/);
  assert.deepEqual(history(rt), []);
  assert.deepEqual(rt.values('_GitSheet_Blobs'), [['Commit ID', 'Chunk', 'Data']]);
});

test('the status compares the workbook with the latest snapshot without creating anything', () => {
  const { rt } = setUp({ connect: false });
  let status = rt.callFromClient('getRepoStatus');
  assert.deepEqual([status.hasUncommittedChanges, status.changeCheckNote, status.lastCommit], [true, 'No snapshots taken yet.', 'No commits yet']);
  assert.deepEqual(rt.sheetNames(), ['Budget'], 'reading the status creates no hidden sheets');
  assert.equal(status.remoteConfigured, false);

  rt.callFromClient('commitChanges', 'Baseline');
  status = rt.callFromClient('getRepoStatus');
  assert.deepEqual([status.hasUncommittedChanges, status.changeCheckNote, status.lastCommit], [false, 'Workbook matches the latest snapshot.', 'Baseline']);

  rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 1300]]);
  status = rt.callFromClient('getRepoStatus');
  assert.deepEqual([status.hasUncommittedChanges, status.changeCheckNote], [true, 'Workbook differs from the latest snapshot.']);

  rt.eval('CONFIG.DIGEST_CELL_LIMIT = 4');
  status = rt.callFromClient('getRepoStatus');
  assert.equal(status.hasUncommittedChanges, null);
  assert.match(status.changeCheckNote, /6 cells - too large to compare automatically/);
});

test('setting up the hidden sheets again keeps every snapshot', () => {
  const { rt } = setUp({ connect: false });
  rt.callFromClient('commitChanges', 'One');
  rt.callFromClient('commitChanges', 'Two');
  rt.call('ensureStores_');
  rt.call('ensureStores_');
  assert.deepEqual(history(rt).map(c => c.message), ['Two', 'One']);
  assert.equal(rt.sheetNames().filter(name => name.startsWith('_GitSheet_')).length, 2);

  rt.sheet('_GitSheet_Commits').showSheet();
  rt.callFromClient('commitChanges', 'Three');
  assert.equal(rt.sheet('_GitSheet_Commits').isSheetHidden(), true, 'the store is hidden again');
  assert.equal(history(rt).length, 3);
});

test('branches: add, switch, list the GitHub branches, and the first push creates the branch from the default branch', () => {
  const gh = createFakeGitHub();
  gh.refs.set('release', gh.refs.get('main'));
  const { rt } = setUp({ gh });
  assert.deepEqual(rt.callFromClient('getBranches'), { branches: ['main', 'release'], current: 'main', remote: true, note: '' });

  assert.equal(rt.callFromClient('createBranch', 'feature/q3').message, 'Branch "feature/q3" added. It is created on GitHub the first time you push to it.');
  assert.match(rt.callFromClient('createBranch', 'feature/q3').error, /Branch already exists/);
  assert.equal(rt.callFromClient('switchBranch', 'feature/q3').message, 'Switched to branch "feature/q3". Your sheets were not changed.');
  assert.match(rt.callFromClient('switchBranch', 'nope').error, /Branch does not exist/);
  assert.deepEqual(rt.callFromClient('getBranches').branches, ['main', 'feature/q3', 'release']);
  assert.equal(rt.callFromClient('getRepoStatus').currentBranch, 'feature/q3');

  const mainHead = gh.refs.get('main');
  const pushed = rt.callFromClient('pushToRemote', 'Q3 numbers');
  assert.equal(pushed.success, true, pushed.error);
  assert.match(pushed.message, /^Pushed to octo\/data on branch feature\/q3: 2 created, 0 updated, 0 already up to date\. Commit [0-9a-f]{7}\. Branch feature\/q3 was created from main\.$/);
  assert.equal(gh.refs.get('main'), mainHead, 'main is not changed');
  assert.deepEqual(gh.log('feature/q3').map(c => c.message), ['Q3 numbers', 'Initial commit']);
  assert.equal(rt.callFromClient('switchBranch', 'release').success, true, 'a branch that exists only on GitHub can be chosen');

  // Snapshots record the branch that was selected.
  rt.callFromClient('commitChanges', 'On release');
  assert.equal(history(rt)[0].branch, 'release');
});

test('Push sends one CSV file per sheet and the manifest in one commit, and skips files that did not change', () => {
  const { rt, gh } = setUp({
    spreadsheet: workbook({ Notes: [['Note', 'Owner'], ['Pay rent, then "food"', 'Ann\nBen']] }),
    settings: { userName: 'Ann Example', userEmail: 'ann@example.com' },
  });
  const first = rt.callFromClient('pushToRemote', 'Monthly numbers');
  assert.equal(first.success, true, first.error);
  const head = gh.refs.get('main');
  assert.equal(first.message, `Pushed to octo/data on branch main: 3 created, 0 updated, 0 already up to date. Commit ${head.slice(0, 7)}.`);
  assert.equal(first.commitUrl, `https://github.com/octo/data/commit/${head}`);
  assert.deepEqual(first.files, [
    { path: 'budget/Budget.csv', action: 'created' },
    { path: 'budget/Notes.csv', action: 'created' },
    { path: 'budget/gitsheet-manifest.json', action: 'created' },
  ]);
  const files = gh.files('main');
  assert.equal(files['budget/Budget.csv'], 'Item,Amount\nRent,1200\nFood,350.5');
  assert.equal(files['budget/Notes.csv'], 'Note,Owner\n"Pay rent, then ""food""","Ann\nBen"');
  assert.deepEqual(JSON.parse(files['budget/gitsheet-manifest.json']), {
    generatedBy: 'GitSheet',
    spreadsheetName: 'Budget 2026',
    sheets: [{ sheet: 'Budget', file: 'Budget.csv' }, { sheet: 'Notes', file: 'Notes.csv' }],
  });
  assert.equal(files['README.md'], '# data\n', 'other files in the repository are kept');
  const log = gh.log('main');
  assert.equal(log.length, 2, 'all files arrive in one commit');
  assert.deepEqual(log[0].author, { name: 'Ann Example', email: 'ann@example.com' });
  assert.deepEqual(log[0].committer, { name: 'Ann Example', email: 'ann@example.com' });

  const again = rt.callFromClient('pushToRemote', '');
  assert.equal(again.message, 'Pushed to octo/data on branch main: 0 created, 0 updated, 3 already up to date.');
  assert.equal(again.commitUrl, '');
  assert.equal(gh.log('main').length, 2, 'no empty commit');

  rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 1250]]);
  const third = rt.callFromClient('pushToRemote', '');
  assert.match(third.message, /: 0 created, 1 updated, 2 already up to date\. Commit /);
  assert.equal(gh.message('main'), 'GitSheet: update from "Budget 2026"');
  assert.equal(gh.files('main')['budget/Budget.csv'], 'Item,Amount\nRent,1250\nFood,350.5');
  assert.ok(rt.callFromClient('getRepoStatus').lastPush, 'the last push is recorded');
});

test('Push to an empty repository first creates a commit there', () => {
  const gh = createFakeGitHub({ empty: true });
  const { rt } = setUp({ gh });
  assert.match(rt.callFromClient('pullFromRemote').error, /Nothing to pull: the repository octo\/data is empty\./);
  const pushed = rt.callFromClient('pushToRemote', 'First data');
  assert.equal(pushed.success, true, pushed.error);
  assert.deepEqual(gh.log('main').map(c => c.message), ['First data', 'Create GitSheet folder']);
  assert.deepEqual(Object.keys(gh.files('main')).sort(), ['budget/Budget.csv', 'budget/README.md', 'budget/gitsheet-manifest.json']);
});

test('Push sends the sheets chosen in Settings and numbers file names that would collide', () => {
  const { rt, gh } = setUp({
    spreadsheet: workbook({ 'Costs (EUR)': [['eur'], [1]], 'Costs [EUR]': [['also eur'], [2]] }),
    settings: { pushSheets: ['Costs (EUR)', 'Costs [EUR]'] },
  });
  const pushed = rt.callFromClient('pushToRemote', '');
  assert.equal(pushed.success, true, pushed.error);
  const files = gh.files('main');
  assert.equal(files['budget/Costs _EUR_.csv'], 'eur\n1');
  assert.equal(files['budget/Costs _EUR_-2.csv'], 'also eur\n2');
  assert.equal(files['budget/Budget.csv'], undefined, 'a sheet that was not chosen is not pushed');
  assert.deepEqual(JSON.parse(files['budget/gitsheet-manifest.json']).sheets,
    [{ sheet: 'Costs (EUR)', file: 'Costs _EUR_.csv' }, { sheet: 'Costs [EUR]', file: 'Costs _EUR_-2.csv' }]);
  assert.deepEqual(rt.callFromClient('getRepoStatus').pushSheets, ['Costs (EUR)', 'Costs [EUR]']);

  assert.equal(rt.callFromClient('saveSettings', { pushSheets: ['Deleted sheet'] }).success, true);
  assert.match(rt.callFromClient('pushToRemote', '').error, /None of the sheets chosen in Settings exist any more \(Deleted sheet\)/);
  assert.equal(rt.callFromClient('saveSettings', { pushSheets: [] }).success, true);
  assert.equal(rt.callFromClient('pushToRemote', '').success, true);
  assert.equal(gh.files('main')['budget/Budget.csv'], 'Item,Amount\nRent,1200\nFood,350.5');
});

test('Pull loads the CSV files into sheets GitSheet manages, after saving a snapshot', () => {
  const { rt, gh } = setUp({ spreadsheet: workbook({ Codes: [['Code', 'Flag'], ["'00123", "'TRUE"], ["'=literal", 'plain']] }) });
  assert.equal(rt.callFromClient('pushToRemote', 'Codes').success, true);
  assert.equal(gh.files('main')['budget/Codes.csv'], "Code,Flag\n'00123,'TRUE\n'=literal,plain", 'text that Sheets would convert is marked');

  gh.push('main', { 'budget/Budget.csv': 'Item,Amount\nRent,1300\nFood,350.5\nTravel,99' }, 'Edited on GitHub');
  const pulled = rt.callFromClient('pullFromRemote');
  assert.equal(pulled.success, true, pulled.error);
  assert.deepEqual(pulled.sheets, ['Budget (GitSheet)', 'Codes (GitSheet)']);
  assert.match(pulled.message, /^Pulled 2 CSV file\(s\) from octo\/data@main into: Budget \(GitSheet\), Codes \(GitSheet\)\. Your own sheets were not changed: /);
  assert.match(pulled.message, /CSV carries text only, so formulas and formatting were not restored\. A snapshot of the previous state was saved first\.$/);
  assert.deepEqual(rt.values('Budget'), [['Item', 'Amount'], ['Rent', 1200], ['Food', 350.5]], 'your sheet is untouched');
  assert.deepEqual(rt.values('Budget (GitSheet)'), [['Item', 'Amount'], ['Rent', 1300], ['Food', 350.5], ['Travel', 99]]);
  assert.deepEqual(rt.values('Codes (GitSheet)'), [['Code', 'Flag'], ['00123', 'TRUE'], ['=literal', 'plain']], 'marked text comes back as the same text');
  assert.deepEqual(history(rt)[0].message, 'Auto-snapshot before pulling from octo/data@main');
  assert.ok(rt.callFromClient('getRepoStatus').lastPullLabel);

  gh.push('main', { 'budget/Budget.csv': 'Item,Amount\nRent,1400' });
  assert.deepEqual(rt.callFromClient('pullFromRemote').sheets, ['Budget (GitSheet)', 'Codes (GitSheet)'], 'a second pull refreshes the same sheets');
  assert.deepEqual(rt.values('Budget (GitSheet)'), [['Item', 'Amount'], ['Rent', 1400]]);

  // The "(GitSheet)" copies are not pushed back unless you choose them.
  rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 1500]]);
  const pushed = rt.callFromClient('pushToRemote', '');
  assert.equal(pushed.success, true, pushed.error);
  assert.deepEqual(Object.keys(gh.files('main')).filter(path => path.includes('GitSheet_')), []);
  assert.deepEqual(rt.callFromClient('getSettings').copySheets, ['Budget (GitSheet)', 'Codes (GitSheet)']);
  assert.deepEqual(rt.callFromClient('getRepoStatus').copySheets, ['Budget (GitSheet)', 'Codes (GitSheet)'], 'the sidebar can say which sheets an "all sheets" push leaves out');
});

test('Pull explains when there is nothing to load', () => {
  const { rt, gh } = setUp();
  assert.match(rt.callFromClient('pullFromRemote').error, /Nothing to pull: budget on branch main does not exist\./);
  gh.push('main', { 'budget/readme.txt': 'no CSV here' });
  assert.match(rt.callFromClient('pullFromRemote').error, /No \.csv files found in budget on branch main\./);
  rt.callFromClient('createBranch', 'draft');
  rt.callFromClient('switchBranch', 'draft');
  assert.match(rt.callFromClient('pullFromRemote').error, /Nothing to pull: branch draft does not exist on GitHub\./);
  assert.deepEqual(rt.sheetNames(), ['Budget'], 'nothing was written');
});

test('Test Connection checks the typed repository and token without saving them, and spots read-only tokens', () => {
  const { rt } = setUp({ connect: false });
  assert.deepEqual(rt.callFromClient('testGithubConnection', { repoUrl: 'https://github.com/octo/data', githubToken: TOKEN }),
    { success: true, message: 'Connected to octo/data with write access. Default branch: main.' });
  assert.equal(rt.state.properties.user.size + rt.state.properties.document.size, 0, 'nothing is saved');
  assert.match(rt.callFromClient('testGithubConnection', {}).error, /No GitHub repository configured/);
  assert.match(rt.callFromClient('testGithubConnection', { repoUrl: 'octo/data' }).error, /No GitHub token saved for your account/);
  assert.match(rt.callFromClient('testGithubConnection', { repoUrl: 'octo/data', githubToken: 'not a token' }).error, /does not look like a GitHub personal access token/);
  assert.match(rt.callFromClient('testGithubConnection', { repoUrl: 'octo/data', githubToken: 'ghp_TEST0000000000000000000000000000000000' }).error,
    /GitHub rejected the token \(401 Unauthorized\)\. It may have expired or been revoked/);

  const readOnly = setUp({ gh: createFakeGitHub({ canPush: false }) }).rt;
  assert.match(readOnly.callFromClient('testGithubConnection').error, /Connected to octo\/data but the token has read-only access\. Push needs "Contents: read and write"\./);
  assert.match(readOnly.callFromClient('pushToRemote', '').error, /GitHub refused the request \(403\)\. This is usually a missing "Contents: read and write" permission/);
  assert.deepEqual(plain(readOnly.callFromClient('getBranches').branches), ['main'], 'reading still works');
});
