// Safety tests for GitSheet: it only overwrites sheets it created, nothing it writes can become
// a formula, a push never silently replaces somebody else's changes on GitHub, the token stays
// with the person who entered it and requests only go to api.github.com, and every refusal path
// changes nothing. Runs against the gas-mock runtime and the fake GitHub API in fake-github.mjs.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { createFakeGitHub, setUp, workbook, replaceSheet, SRC, TOKEN } from './fake-github.mjs';

const plain = value => JSON.parse(JSON.stringify(value));
const history = rt => rt.callFromClient('getCommitHistory').commits;

test('Restore writes only into sheets GitSheet created; renamed copies and look-alike sheets stay yours', () => {
  const { rt } = setUp({ connect: false, spreadsheet: workbook({ Notes: [['Note'], ['First']] }) });
  const id = rt.callFromClient('commitChanges', 'Snapshot').commitId;
  replaceSheet(rt, 'Budget', [['Mine'], ['keep']]);
  rt.eval("SpreadsheetApp.getActiveSpreadsheet().deleteSheet(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Notes'))");

  let restored = rt.callFromClient('restoreCommit', id);
  assert.deepEqual(restored.sheets, ['Budget (GitSheet)', 'Notes'], 'a deleted sheet comes back under its own name');
  assert.deepEqual(rt.values('Budget'), [['Mine'], ['keep']]);
  assert.deepEqual(rt.values('Notes'), [['Note'], ['First']]);

  // Sheets GitSheet created are refreshed in place.
  rt.setValues('Notes', [['Note'], ['edited in the restored sheet']]);
  restored = rt.callFromClient('restoreCommit', id);
  assert.deepEqual(restored.sheets, ['Budget (GitSheet)', 'Notes']);
  assert.deepEqual(rt.values('Notes'), [['Note'], ['First']]);

  // Once you rename a sheet GitSheet created it is yours, and so is a sheet you give a copy's name.
  rt.eval("SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Notes').setName('My notes')");
  rt.eval("SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Budget (GitSheet)').setName('Budget copy')");
  rt.setValues('Budget (GitSheet)', [['made by you']]);
  restored = rt.callFromClient('restoreCommit', id);
  assert.deepEqual(restored.sheets, ['Budget (GitSheet 2)', 'Notes']);
  assert.deepEqual(rt.values('My notes'), [['Note'], ['First']]);
  assert.deepEqual(rt.values('Budget (GitSheet)'), [['made by you']]);
  assert.deepEqual(rt.values('Budget copy'), [['Item', 'Amount'], ['Rent', 1200], ['Food', 350.5]]);
  assert.deepEqual(rt.values('Budget'), [['Mine'], ['keep']]);
});

test('Pull writes only into sheets GitSheet created and cannot be pointed at its own storage', () => {
  const gh = createFakeGitHub();
  gh.push('main', {
    'budget/gitsheet-manifest.json': JSON.stringify({
      generatedBy: 'GitSheet',
      sheets: [{ sheet: 'Budget', file: 'Budget.csv' }, { sheet: '_GitSheet_Commits', file: 'a.csv' }, { sheet: '_gitsheet_blobs', file: 'b.csv' }],
    }),
    'budget/Budget.csv': 'Item,Amount\nRent,1300',
    'budget/a.csv': 'Commit ID,Timestamp\nforged,row',
    'budget/b.csv': 'Commit ID,Chunk,Data\nforged,0,{}',
  });
  const { rt } = setUp({ gh });
  const before = rt.callFromClient('commitChanges', 'Before the pull').commitId;
  const pulled = rt.callFromClient('pullFromRemote');
  assert.equal(pulled.success, true, pulled.error);
  assert.deepEqual(pulled.sheets, ['Budget (GitSheet)', '_GitSheet_Commits (GitSheet)', '_gitsheet_blobs (GitSheet)']);
  assert.deepEqual(rt.values('Budget'), [['Item', 'Amount'], ['Rent', 1200], ['Food', 350.5]]);
  assert.deepEqual(history(rt).map(c => c.message), ['Auto-snapshot before pulling from octo/data@main', 'Before the pull'], 'the stores are intact');
  assert.equal(rt.callFromClient('restoreCommit', before).success, true);
});

test('a sheet that only shares the name of a GitSheet store is never written to', () => {
  const { rt } = setUp({ connect: false, spreadsheet: workbook({ _GitSheet_Commits: [['My list'], ['do not touch']] }) });
  assert.match(rt.callFromClient('commitChanges', 'x').error, /A sheet named "_GitSheet_Commits" exists but was not created by GitSheet, so GitSheet will not write to it/);
  assert.match(rt.callFromClient('getCommitHistory').error, /was not created by GitSheet/);
  assert.match(rt.callFromClient('getRepoStatus').changeCheckNote, /Could not compare with the latest snapshot/);
  assert.deepEqual(rt.values('_GitSheet_Commits'), [['My list'], ['do not touch']]);
  assert.ok(!rt.sheetNames().includes('_GitSheet_Blobs'));
});

test('stored snapshot chunks stay text, so a chunk that starts with = cannot corrupt the snapshot', () => {
  const { rt } = setUp({ connect: false, spreadsheet: workbook({ Notes: [['Text'], ["'==1+1"], ["'-5 apples"], ["'+cmd"], ["'@risk"], ["'00123"], [-5]] }) });
  rt.eval('CONFIG.CHUNK_SIZE = 2');
  const id = rt.callFromClient('commitChanges', 'Tiny chunks').commitId;
  assert.ok(id);
  assert.deepEqual(rt.formulas('_GitSheet_Blobs'), [], 'no stored chunk became a formula');
  replaceSheet(rt, 'Notes', [['gone']]);
  const restored = rt.callFromClient('restoreCommit', id);
  assert.equal(restored.success, true, restored.error);
  assert.deepEqual(rt.values('Notes (GitSheet)'), [['Text'], ['==1+1'], ['-5 apples'], ['+cmd'], ['@risk'], ['00123'], [-5]]);
  assert.deepEqual(rt.formulas('Notes (GitSheet)'), []);
});

test('commit messages and author names are stored and shown exactly as typed', () => {
  const { rt } = setUp({ connect: false });
  const message = '=HYPERLINK("https://evil.example","Click")';
  assert.equal(rt.callFromClient('commitChanges', message, '@admin').success, true);
  const [entry] = history(rt);
  assert.equal(entry.message, message);
  assert.equal(entry.author, '@admin');
  assert.deepEqual(rt.formulas('_GitSheet_Commits'), []);
  assert.equal(rt.callFromClient('getRepoStatus').lastCommit, message);

  assert.match(rt.callFromClient('commitChanges', 'x'.repeat(1001)).error, /too long \(at most 1,000 characters\)/);
  assert.match(rt.callFromClient('commitChanges', '   ').error, /Commit message is required/);
  assert.match(rt.callFromClient('commitChanges', null).error, /Commit message is required/);
  assert.equal(history(rt).length, 1);
});

test('pulled CSV values that would run as formulas are written as text, signed numbers stay numbers', () => {
  const gh = createFakeGitHub();
  gh.push('main', {
    'budget/Data.csv': ['Value', '"=HYPERLINK(""https://evil.example"",""x"")"', '+SUM(A1:A2)', '@cmd', ' =1+1', '-5', "'00123", '=1+1', '-cmd|x'].join('\n'),
  });
  const { rt } = setUp({ gh });
  const pulled = rt.callFromClient('pullFromRemote');
  assert.equal(pulled.success, true, pulled.error);
  assert.deepEqual(pulled.sheets, ['Data']);
  assert.deepEqual(rt.formulas('Data'), []);
  assert.deepEqual(rt.values('Data').map(row => row[0]),
    ['Value', '=HYPERLINK("https://evil.example","x")', '+SUM(A1:A2)', '@cmd', ' =1+1', -5, '00123', '=1+1', '-cmd|x']);
});

test('Push asks before replacing files that changed on GitHub, and only replaces them when told to', () => {
  const { rt, gh } = setUp();
  assert.equal(rt.callFromClient('pushToRemote', 'Mine').success, true);
  const theirs = gh.push('main', { 'budget/Budget.csv': 'Item,Amount\nRent,1300', 'budget/extra.txt': 'hello' }, 'Edited on GitHub');

  rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 1250]]);
  const refused = rt.callFromClient('pushToRemote', 'Mine again');
  assert.equal(refused.success, false);
  assert.equal(refused.needsConfirmation, true);
  assert.deepEqual(refused.files, ['Budget.csv']);
  assert.match(refused.error, /^Someone changed these files on GitHub \(octo\/data, branch "main", folder "budget"\) since this spreadsheet last pushed or pulled: Budget\.csv\. Pushing replaces them with this spreadsheet's data; the old versions stay in the GitHub history\./);
  assert.equal(gh.refs.get('main'), theirs, 'nothing was pushed');

  const forced = rt.callFromClient('pushToRemote', 'Mine again', { overwrite: true });
  assert.equal(forced.success, true, forced.error);
  assert.equal(gh.files('main')['budget/Budget.csv'], 'Item,Amount\nRent,1250\nFood,350.5');
  assert.equal(gh.files('main')['budget/extra.txt'], 'hello', 'files GitSheet does not write are kept');

  // A change on GitHub to a file the push does not replace is no reason to ask.
  gh.push('main', { 'budget/notes.md': 'x' });
  rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 1260]]);
  assert.equal(rt.callFromClient('pushToRemote', '').success, true);

  // Another spreadsheet with no record of this folder is asked before replacing different content...
  const other = setUp({ gh }).rt;
  const unknown = other.callFromClient('pushToRemote', '');
  assert.equal(unknown.needsConfirmation, true);
  assert.match(unknown.error, /^These files already exist on GitHub \(octo\/data, branch "main", folder "budget"\) with different content, and GitSheet has no record of this spreadsheet pushing or pulling them: Budget\.csv\./);
  // ...and once it has pulled (into its own copies), it can push without the question.
  assert.equal(other.callFromClient('pullFromRemote').success, true);
  const afterPull = other.callFromClient('pushToRemote', '');
  assert.equal(afterPull.success, true, afterPull.error);
  assert.equal(gh.files('main')['budget/Budget.csv'], 'Item,Amount\nRent,1200\nFood,350.5');
});

test('a push that loses the race against another push changes nothing on GitHub', () => {
  const gh = createFakeGitHub();
  let race = false;
  const fetch = (url, params) => {
    if (race && params.method === 'post' && new URL(url).pathname.endsWith('/git/commits')) {
      race = false;
      gh.push('main', { 'other.txt': 'meanwhile' }, 'Pushed meanwhile');
    }
    return gh.handler(url, params);
  };
  const { rt } = setUp({ gh, fetch });
  assert.equal(rt.callFromClient('pushToRemote', 'First').success, true);
  rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 1250]]);
  race = true;
  assert.match(rt.callFromClient('pushToRemote', 'Second').error, /Someone pushed to "main" on GitHub while GitSheet was pushing, so nothing was changed\. Push again\./);
  assert.equal(gh.message('main'), 'Pushed meanwhile');
  const retry = rt.callFromClient('pushToRemote', 'Second');
  assert.equal(retry.success, true, retry.error);
  assert.deepEqual(gh.log('main').map(c => c.message).slice(0, 3), ['Second', 'Pushed meanwhile', 'First']);
});

test('settings are checked on the server before anything is saved; the folder cannot leave the repository', () => {
  const { rt } = setUp({ connect: false });
  for (const pathPrefix of ['..', '../x', 'a/../b', './a', 'a/./b', '.git', 'a/.GIT', 'a\u0000b', 'x'.repeat(201)]) {
    assert.match(rt.callFromClient('saveSettings', { pathPrefix }).error, /no "\." or "\.\." parts/, JSON.stringify(pathPrefix));
  }
  for (const repoUrl of ['octo/..', 'octo/.', '../octo', 'https://evil.example/octo/data', 'octo', 'https://github.com/octo']) {
    assert.match(rt.callFromClient('saveSettings', { repoUrl }).error, /Repository URL must look like/, repoUrl);
  }
  assert.match(rt.callFromClient('saveSettings', { repoUrl: 'octo/data', userName: 'Ann' }).error, /Set both the author name and email, or leave both empty/);
  assert.match(rt.callFromClient('saveSettings', { repoUrl: 'octo/data', userEmail: 'ann@example.com' }).error, /Set both the author name and email/);
  assert.match(rt.callFromClient('saveSettings', { userName: 'Ann', userEmail: 'not an email' }).error, /valid author email/);
  assert.match(rt.callFromClient('saveSettings', { pushSheets: 'Budget' }).error, /Choose the sheets to push/);
  assert.match(rt.callFromClient('saveSettings', { repoUrl: 'octo/data', githubToken: 'my token' }).error, /does not look like a GitHub personal access token/);
  assert.match(rt.callFromClient('saveSettings', null).error, /No settings were received/);
  assert.equal(rt.state.properties.document.size + rt.state.properties.user.size, 0, 'nothing was saved');

  for (const repoUrl of ['https://github.com/octo/data.git', 'git@github.com:octo/data.git', 'www.github.com/octo/data', 'https://github.com/octo/data/tree/main']) {
    assert.equal(rt.callFromClient('saveSettings', { repoUrl }).success, true, repoUrl);
    assert.equal(rt.callFromClient('getSettings').repoUrl, 'https://github.com/octo/data');
  }
  assert.equal(rt.callFromClient('saveSettings', { pathPrefix: '/data//sheets/', userName: 'Ann', userEmail: 'ann@example.com' }).success, true);
  assert.equal(rt.callFromClient('getSettings').pathPrefix, 'data/sheets');

  // A folder stored by other means is checked again before any request is made.
  assert.equal(rt.callFromClient('saveSettings', { githubToken: TOKEN }).success, true);
  rt.state.properties.document.set('GITSHEET_PATH_PREFIX', '../../../user');
  assert.match(rt.callFromClient('pushToRemote', '').error, /The folder in Settings \("\.\.\/\.\.\/\.\.\/user"\) is not a valid folder in the repository/);
  assert.match(rt.callFromClient('pullFromRemote').error, /is not a valid folder/);
  assert.equal(rt.state.fetches.length, 0, 'no request was sent');
});

test('the token is kept only for the person who entered it and never returned, logged or sent anywhere but GitHub', () => {
  const { rt, gh } = setUp({ connect: false });
  assert.equal(rt.callFromClient('saveSettings', { repoUrl: 'octo/data', githubToken: ` ${TOKEN} `, pathPrefix: 'budget' }).success, true);
  assert.equal(rt.state.properties.user.get('GITSHEET_GITHUB_TOKEN'), TOKEN);
  for (const store of ['document', 'script']) {
    assert.ok(![...rt.state.properties[store].values()].some(value => value.includes(TOKEN)), `${store} properties`);
  }
  const settings = rt.callFromClient('getSettings');
  assert.deepEqual([settings.hasGithubToken, settings.tokenHint], [true, 'ends with CDEF']);
  assert.equal(rt.callFromClient('saveSettings', { repoUrl: 'octo/data', githubToken: '' }).success, true);
  assert.equal(rt.state.properties.user.get('GITSHEET_GITHUB_TOKEN'), TOKEN, 'an empty token field keeps the saved token');

  const results = [
    rt.callFromClient('getRepoStatus'), rt.callFromClient('getBranches'), rt.callFromClient('getSettings'),
    rt.callFromClient('commitChanges', 'x'), rt.callFromClient('getCommitHistory'), rt.callFromClient('pushToRemote', ''),
    rt.callFromClient('pullFromRemote'), rt.callFromClient('testGithubConnection'),
  ];
  for (const result of results) assert.ok(result && !JSON.stringify(result).includes(TOKEN));
  assert.deepEqual(rt.state.clientProblems, [], 'every result can be sent to the sidebar');
  assert.ok(rt.state.fetches.length > 5);
  for (const request of rt.state.fetches) {
    assert.match(request.url, /^https:\/\/api\.github\.com\/repos\/octo\/data(\/|$)/);
    assert.ok(!request.url.includes(TOKEN));
    assert.equal(request.headers.Authorization, `Bearer ${TOKEN}`);
  }
  assert.ok(!JSON.stringify(rt.state.logs).includes(TOKEN));
  for (const name of rt.sheetNames()) assert.ok(!JSON.stringify(rt.values(name)).includes(TOKEN), `sheet ${name}`);

  // Another editor of the spreadsheet does not get your token.
  const other = createAddonRuntime(SRC, { spreadsheet: workbook(), fetch: gh.handler, timeZone: 'Etc/UTC' });
  for (const [key, value] of rt.state.properties.document) other.state.properties.document.set(key, value);
  assert.equal(other.callFromClient('getSettings').hasGithubToken, false);
  assert.match(other.callFromClient('pushToRemote', '').error, /No GitHub token saved for your account/);
  assert.equal(other.state.fetches.length, 0);

  assert.equal(rt.callFromClient('saveSettings', { clearToken: true }).success, true);
  assert.equal(rt.state.properties.user.has('GITSHEET_GITHUB_TOKEN'), false);
  assert.equal(rt.callFromClient('getSettings').hasGithubToken, false);
});

test('the token 1.0 kept in the document is deleted and never used, together with its simulated history', () => {
  const { rt } = setUp({ connect: false });
  const doc = rt.state.properties.document;
  const legacy = 'ghp_TEST_legacy_shared_token_0000000000';
  doc.set('GITSHEET_REPO_URL', 'https://github.com/octo/data');
  doc.set('GITSHEET_GITHUB_TOKEN', legacy);
  doc.set('GITSHEET_COMMITS', JSON.stringify([{ id: 'abc', message: 'January commit' }]));
  doc.set('GITSHEET_LAST_PUSH', '2026-01-05T10:00:00.000Z');
  doc.set('GITSHEET_LAST_PULL', '2026-01-06T10:00:00.000Z');
  doc.set('GITSHEET_LAST_COMMIT', 'January commit');

  const status = rt.callFromClient('getRepoStatus');
  assert.deepEqual([status.hasToken, status.remoteConfigured, status.lastPush, status.lastPull, status.lastCommit], [false, false, '', '', 'No commits yet']);
  for (const key of ['GITSHEET_GITHUB_TOKEN', 'GITSHEET_COMMITS', 'GITSHEET_LAST_PUSH', 'GITSHEET_LAST_PULL', 'GITSHEET_LAST_COMMIT']) {
    assert.equal(doc.has(key), false, key);
  }
  assert.equal(rt.state.properties.user.size, 0, 'the shared token is not copied to anyone');
  assert.equal(doc.get('GITSHEET_REPO_URL'), 'https://github.com/octo/data', 'the repository setting is kept');

  // Every way in cleans up, also the menu, and the old token is never sent.
  doc.set('GITSHEET_GITHUB_TOKEN', legacy);
  assert.equal(rt.call('pullFromRemoteFromMenu').cancelled, true);
  assert.match(rt.state.alerts.at(-1).prompt, /No GitHub token saved for your account/);
  assert.equal(doc.has('GITSHEET_GITHUB_TOKEN'), false);
  doc.set('GITSHEET_GITHUB_TOKEN', legacy);
  assert.match(rt.callFromClient('pushToRemote', '').error, /No GitHub token saved for your account/);
  assert.equal(doc.has('GITSHEET_GITHUB_TOKEN'), false);
  assert.equal(rt.state.fetches.length, 0);
});

test('branch names are checked, and a tampered branch setting cannot steer requests', () => {
  const { rt } = setUp({ connect: false });
  for (const name of ['../x', 'a..b', 'a//b', '-x', '.x', 'x.lock', 'x/', 'x.', 'a b', 'ref:x', 'a/.b', 'x~1', 'x^', 'x?', '[x]', '@{x}', 'é', 'x'.repeat(101)]) {
    assert.match(rt.callFromClient('createBranch', name).error, /Branch names may contain letters, numbers, dots, dashes, underscores and slashes only/, name);
  }
  assert.match(rt.callFromClient('createBranch', { name: 'x' }).error, /Branch names may contain/, 'an object does not crash it');
  assert.match(rt.callFromClient('createBranch', null).error, /Branch name is required/);
  assert.equal(rt.callFromClient('createBranch', 'feature/q3-2026_v1.0').success, true);

  rt.state.properties.document.set('GITSHEET_CURRENT_BRANCH', '../../../user');
  rt.state.properties.document.set('GITSHEET_BRANCHES', JSON.stringify(['main', '../../x', 'ok']));
  assert.equal(rt.callFromClient('getRepoStatus').currentBranch, 'main');
  assert.deepEqual(rt.callFromClient('getBranches').branches, ['main', 'ok']);
  assert.match(rt.callFromClient('switchBranch', '../../x').error, /Branch does not exist/);
});

test('Push and Pull from the menu say what they will do first, and change nothing on No', () => {
  const answers = [];
  const { rt, gh } = setUp({ uiResponses: { alert: () => answers.shift() ?? 'OK' } });
  answers.push('NO');
  assert.equal(rt.call('pushToRemoteFromMenu').cancelled, true);
  assert.match(rt.state.alerts.at(-1).prompt, /^Push all 1 sheet\(s\) as CSV files to octo\/data, branch "main", folder "budget"\?/);
  assert.equal(rt.state.fetches.length, 0, 'nothing is sent before the answer');

  answers.push('YES');
  assert.equal(rt.call('pushToRemoteFromMenu').success, true);
  assert.equal(rt.state.alerts.at(-1).title, 'Push Complete');

  // Someone changed the file on GitHub: a second question, and No leaves GitHub as it is.
  const theirs = gh.push('main', { 'budget/Budget.csv': 'Item,Amount\nRent,1' });
  rt.setValues('Budget', [['Item', 'Amount'], ['Rent', 2]]);
  answers.push('YES', 'NO');
  assert.equal(rt.call('pushToRemoteFromMenu').cancelled, true);
  assert.match(rt.state.alerts.at(-1).prompt, /^Someone changed these files on GitHub[\s\S]*\n\nPush anyway\?$/);
  assert.equal(gh.refs.get('main'), theirs);
  answers.push('YES', 'YES');
  assert.equal(rt.call('pushToRemoteFromMenu').success, true);
  assert.match(gh.files('main')['budget/Budget.csv'], /^Item,Amount\nRent,2/);

  const sheets = rt.sheetNames();
  const requests = rt.state.fetches.length;
  answers.push('NO');
  assert.equal(rt.call('pullFromRemoteFromMenu').cancelled, true);
  assert.match(rt.state.alerts.at(-1).prompt, /^This loads the CSV files from octo\/data, branch "main", folder "budget" into this spreadsheet\. GitSheet only overwrites sheets it created/);
  assert.equal(rt.state.fetches.length, requests);
  assert.deepEqual(rt.sheetNames(), sheets);
  answers.push('YES');
  assert.equal(rt.call('pullFromRemoteFromMenu').success, true);
  assert.equal(rt.state.alerts.at(-1).title, 'Pull Complete');
  answers.push('NO');
  assert.equal(rt.call('pushToRemoteFromMenu').cancelled, true);
  assert.match(rt.state.alerts.at(-1).prompt, /^Push all 1 sheet\(s\) \(not the "\(GitSheet\)" copies\) as CSV files to /, 'the copy the pull made is named as left out');

  const bare = setUp({ connect: false }).rt;
  assert.equal(bare.call('pushToRemoteFromMenu').cancelled, true);
  assert.deepEqual(plain(bare.state.alerts.at(-1)), { title: 'Push Failed', prompt: 'No GitHub repository configured. Open Settings and enter a repository URL.', buttons: 'OK' });
  assert.equal(bare.state.fetches.length, 0);
});

test('GitHub errors are explained: expired token, missing repository, used-up rate limit, outage', () => {
  const gh = createFakeGitHub();
  let mode = '';
  const fetch = (url, params) => {
    if (mode === 'expired') return { code: 401, body: { message: 'Bad credentials' } };
    if (mode === 'limit') {
      return { code: 403, body: { message: 'API rate limit exceeded' }, headers: { 'X-RateLimit-Remaining': '0', 'X-RateLimit-Reset': String(Date.parse('2026-12-08T15:45:00Z') / 1000) } };
    }
    if (mode === 'down') return { code: 502, body: 'Bad Gateway' };
    return gh.handler(url, params);
  };
  const { rt } = setUp({ gh, fetch });
  rt.eval("SpreadsheetApp.getActiveSpreadsheet().setSpreadsheetTimeZone('Europe/Paris')");
  mode = 'expired';
  assert.match(rt.callFromClient('pushToRemote', '').error, /GitHub rejected the token \(401 Unauthorized\)\. It may have expired or been revoked: enter a new one in Settings\./);
  mode = 'limit';
  assert.match(rt.callFromClient('pullFromRemote').error, /The GitHub API limit for your token is used up; try again after 4:45 PM\./);
  mode = 'down';
  assert.match(rt.callFromClient('pushToRemote', '').error, /GitHub is having problems \(502\)\. Try again in a few minutes\./);
  assert.match(rt.callFromClient('getBranches').note, /^Could not list the branches on GitHub: /);
  mode = '';
  assert.equal(rt.callFromClient('saveSettings', { repoUrl: 'octo/missing' }).success, true);
  assert.match(rt.callFromClient('pullFromRemote').error, /Not found \(404\)\. Check the repository URL, the branch, and that the token can see this repository\./);
  assert.deepEqual(rt.sheetNames(), ['Budget'], 'no failed action wrote anything');
});

test('changes run under the document lock, and nothing happens while another action holds it', () => {
  const { rt } = setUp();
  const id = rt.callFromClient('commitChanges', 'Before').commitId;
  rt.eval('LockService = { getDocumentLock: function () { return { tryLock: function () { return false; }, releaseLock: function () {} }; } };');
  const busy = /Another GitSheet action is running in this spreadsheet\. Try again in a moment\./;
  assert.match(rt.callFromClient('commitChanges', 'x').error, busy);
  assert.match(rt.callFromClient('quickSnapshot').error, busy);
  assert.match(rt.callFromClient('restoreCommit', id).error, busy);
  assert.match(rt.callFromClient('pushToRemote', '').error, busy);
  assert.match(rt.callFromClient('pullFromRemote').error, busy);
  assert.equal(rt.state.fetches.length, 0);
  assert.equal(history(rt).length, 1);
});

test('Pull loads only the files GitSheet listed in its manifest, one file per sheet', () => {
  const { rt, gh } = setUp({ spreadsheet: workbook({ Notes: [['n'], [1]] }) });
  assert.equal(rt.callFromClient('pushToRemote', '').success, true);
  gh.push('main', { 'budget/Old sheet.csv': 'x\n1', 'budget/notes.txt': 'not CSV' });
  const pulled = rt.callFromClient('pullFromRemote');
  assert.deepEqual(pulled.sheets, ['Budget (GitSheet)', 'Notes (GitSheet)']);
  assert.deepEqual(pulled.skipped, ['Old sheet.csv']);
  assert.match(pulled.message, /Not listed in gitsheet-manifest\.json, so not loaded: Old sheet\.csv\./);
  assert.ok(!rt.sheetNames().includes('Old sheet'));

  gh.push('main', { 'budget/gitsheet-manifest.json': JSON.stringify({ sheets: [{ sheet: 'Budget', file: 'Budget.csv' }, { sheet: 'budget', file: 'Notes.csv' }, { sheet: 'Ghost', file: 'missing.csv' }] }) });
  const duplicate = rt.callFromClient('pullFromRemote');
  assert.deepEqual(duplicate.sheets, ['Budget (GitSheet)']);
  assert.match(duplicate.message, /Not listed in gitsheet-manifest\.json, so not loaded: Old sheet\.csv\. Not loaded because an earlier file goes into the same sheet: Notes\.csv\./);

  gh.push('main', { 'budget/gitsheet-manifest.json': null });
  assert.deepEqual(rt.callFromClient('pullFromRemote').sheets, ['Budget (GitSheet)', 'Notes (GitSheet)', 'Old sheet'], 'without a manifest every CSV file is loaded');
});
