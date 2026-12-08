/**
 * GitSheet - Snapshot version control for Google Sheets with real GitHub sync
 * Author: Isreal Oyarinde
 *
 * Two independent capabilities:
 *  1. Local snapshots  - every commit stores the full contents of the workbook
 *                        (values + formulas) in hidden sheets, and can be
 *                        restored exactly.
 *  2. GitHub sync      - push/pull the workbook as CSV files through the GitHub
 *                        REST contents API using UrlFetchApp and a Personal
 *                        Access Token stored in the user's own User Properties.
 */

const CONFIG = {
  PROPERTIES: {
    REPO_URL: 'GITSHEET_REPO_URL',
    GITHUB_TOKEN: 'GITSHEET_GITHUB_TOKEN', // User Properties only
    CURRENT_BRANCH: 'GITSHEET_CURRENT_BRANCH',
    USER_NAME: 'GITSHEET_USER_NAME',
    USER_EMAIL: 'GITSHEET_USER_EMAIL',
    PATH_PREFIX: 'GITSHEET_PATH_PREFIX',
    LAST_COMMIT: 'GITSHEET_LAST_COMMIT',
    LAST_COMMIT_TIME: 'GITSHEET_LAST_COMMIT_TIME',
    LAST_PUSH: 'GITSHEET_LAST_PUSH',
    LAST_PULL: 'GITSHEET_LAST_PULL',
    BRANCHES: 'GITSHEET_BRANCHES'
  },
  DEFAULT_BRANCH: 'main',
  COMMIT_SHEET: '_GitSheet_Commits',
  BLOB_SHEET: '_GitSheet_Blobs',
  COMMIT_HEADERS: ['Commit ID', 'Timestamp', 'Message', 'Author', 'Branch', 'Sheets', 'Chars', 'Digest', 'Chunks'],
  BLOB_HEADERS: ['Commit ID', 'Chunk', 'Data'],
  CHUNK_SIZE: 40000,
  MAX_SNAPSHOT_CHARS: 2000000,
  MAX_SNAPSHOTS: 20,
  DIGEST_CELL_LIMIT: 250000,
  MANIFEST_FILE: 'gitsheet-manifest.json',
  API_ROOT: 'https://api.github.com',
  VERSION: '2.0.0'
};

/**
 * Creates menu when add-on is installed
 */
function onInstall(e) {
  onOpen(e);
}

/**
 * Creates custom menu in the spreadsheet
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Open GitSheet', 'openSidebar')
    .addSeparator()
    .addItem('Quick Commit', 'quickCommit')
    .addItem('Push Changes to GitHub', 'pushToRemoteFromMenu')
    .addItem('Pull Changes from GitHub', 'pullFromRemoteFromMenu')
    .addSeparator()
    .addItem('Settings', 'showSettings')
    .addItem('Help', 'showHelp')
    .addToUi();
}

/**
 * Opens the GitSheet sidebar
 */
function openSidebar() {
  const html = HtmlService.createTemplateFromFile('sidebar')
    .evaluate()
    .setTitle('GitSheet')
    .setWidth(400);

  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows settings dialog
 */
function showSettings() {
  const html = HtmlService.createTemplateFromFile('settings')
    .evaluate()
    .setWidth(520)
    .setHeight(560);

  SpreadsheetApp.getUi().showModalDialog(html, 'GitSheet Settings');
}

/**
 * Shows help dialog
 */
function showHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('GitSheet Help',
    'GitSheet does two things:\n\n' +
    'LOCAL SNAPSHOTS (no setup needed)\n' +
    '• Commit: stores the full contents of every sheet (values and formulas)\n' +
    '  inside hidden sheets in this spreadsheet.\n' +
    '• Restore: writes a stored snapshot back over the sheets it contains.\n' +
    '  Restoring overwrites current cell contents.\n' +
    '• The last ' + CONFIG.MAX_SNAPSHOTS + ' snapshots are kept; older ones are pruned.\n\n' +
    'GITHUB SYNC (needs a repository URL and a Personal Access Token)\n' +
    '• Push: writes one CSV file per sheet to the repository through the\n' +
    '  GitHub contents API. CSV holds displayed values only - formulas,\n' +
    '  formatting and cell types are NOT preserved in GitHub.\n' +
    '• Pull: replaces sheet contents with the CSV files from the repository.\n' +
    '  A snapshot is taken automatically before a pull.\n' +
    '• Your token is stored in your own User Properties, not in the document,\n' +
    '  so other editors of this spreadsheet cannot read it.\n\n' +
    'Branches are GitHub branch names. Push creates the branch on GitHub if it\n' +
    'does not exist yet. Local snapshot history is a single linear list that\n' +
    'records which branch was selected at commit time.',
    ui.ButtonSet.OK);
}

/* ------------------------------------------------------------------ *
 * Snapshot storage (hidden sheets)
 * ------------------------------------------------------------------ */

function isInternalSheet_(name) {
  return name === CONFIG.COMMIT_SHEET || name === CONFIG.BLOB_SHEET;
}

/**
 * Creates the hidden storage sheets on demand and clears the legacy
 * Document-Properties store (which could not hold sheet data and exposed the
 * GitHub token to every editor of the document).
 */
function ensureStores_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const previouslyActive = ss.getActiveSheet();
  const stores = {};
  let created = false;

  [[CONFIG.COMMIT_SHEET, CONFIG.COMMIT_HEADERS], [CONFIG.BLOB_SHEET, CONFIG.BLOB_HEADERS]].forEach(pair => {
    const name = pair[0];
    const headers = pair[1];
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
      created = true;
    }
    if (!sheet.isSheetHidden()) {
      sheet.hideSheet();
    }
    stores[name] = sheet;
  });

  // insertSheet() activates the new sheet; put the user back where they were.
  if (created && previouslyActive) {
    ss.setActiveSheet(previouslyActive);
  }

  const docProps = PropertiesService.getDocumentProperties();
  if (docProps.getProperty('GITSHEET_COMMITS') || docProps.getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN)) {
    docProps.deleteProperty('GITSHEET_COMMITS');
    docProps.deleteProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);
  }

  return { commits: stores[CONFIG.COMMIT_SHEET], blobs: stores[CONFIG.BLOB_SHEET] };
}

function digestOf_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

/**
 * Reads every user sheet into a serialisable snapshot: computed values plus a
 * sparse map of formulas so a restore reproduces both.
 */
function buildSnapshot_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const snapshot = { version: 1, spreadsheetName: ss.getName(), sheets: [] };

  ss.getSheets().forEach(sheet => {
    const name = sheet.getName();
    if (isInternalSheet_(name)) return;

    const rows = sheet.getLastRow();
    const cols = sheet.getLastColumn();
    const entry = { name: name, rows: rows, cols: cols, values: [], formulas: {} };

    if (rows > 0 && cols > 0) {
      const range = sheet.getRange(1, 1, rows, cols);
      entry.values = range.getValues();
      const formulas = range.getFormulas();
      for (let r = 0; r < formulas.length; r++) {
        for (let c = 0; c < formulas[r].length; c++) {
          if (formulas[r][c]) {
            entry.formulas[r + ',' + c] = formulas[r][c];
          }
        }
      }
    }

    snapshot.sheets.push(entry);
  });

  return snapshot;
}

const ISO_DATE_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?Z$/;

function reviveCell_(value) {
  if (typeof value === 'string' && ISO_DATE_RE.test(value)) {
    const parsed = new Date(value);
    if (!isNaN(parsed.getTime())) return parsed;
  }
  return value;
}

/**
 * Writes a snapshot into hidden sheets, chunking the payload so it fits inside
 * the 50,000-character-per-cell limit.
 */
function storeSnapshot_(commit, snapshot) {
  const stores = ensureStores_();
  const payload = JSON.stringify(snapshot);

  if (payload.length > CONFIG.MAX_SNAPSHOT_CHARS) {
    throw new Error('This workbook is too large to snapshot (' + payload.length.toLocaleString() +
      ' characters, limit ' + CONFIG.MAX_SNAPSHOT_CHARS.toLocaleString() +
      '). Reduce the amount of data or use GitHub push instead.');
  }

  const chunks = [];
  for (let i = 0; i < payload.length; i += CONFIG.CHUNK_SIZE) {
    chunks.push(payload.substr(i, CONFIG.CHUNK_SIZE));
  }
  if (chunks.length === 0) chunks.push('');

  const blobRows = chunks.map((chunk, index) => [commit.id, index, chunk]);
  const startRow = stores.blobs.getLastRow() + 1;
  const requiredRows = startRow + blobRows.length - 1;
  if (requiredRows > stores.blobs.getMaxRows()) {
    stores.blobs.insertRowsAfter(stores.blobs.getMaxRows(), requiredRows - stores.blobs.getMaxRows());
  }
  stores.blobs.getRange(startRow, 1, blobRows.length, 3).setValues(blobRows);

  stores.commits.appendRow([
    commit.id,
    commit.timestamp,
    commit.message,
    commit.author,
    commit.branch,
    snapshot.sheets.length,
    payload.length,
    digestOf_(payload),
    chunks.length
  ]);

  pruneSnapshots_(stores);

  return { chars: payload.length, chunks: chunks.length, sheets: snapshot.sheets.length };
}

function readCommitRows_(stores) {
  const lastRow = stores.commits.getLastRow();
  if (lastRow < 2) return [];
  const values = stores.commits.getRange(2, 1, lastRow - 1, CONFIG.COMMIT_HEADERS.length).getValues();
  return values.map((row, index) => ({
    row: index + 2,
    id: String(row[0]),
    timestamp: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
    message: String(row[2]),
    author: String(row[3]),
    branch: String(row[4]),
    sheets: Number(row[5]) || 0,
    chars: Number(row[6]) || 0,
    digest: String(row[7]),
    chunks: Number(row[8]) || 0
  })).filter(c => c.id);
}

/**
 * Deletes the given 1-based row numbers, batching contiguous runs.
 */
function deleteRowsBatched_(sheet, rowNumbers) {
  const sorted = rowNumbers.slice().sort((a, b) => b - a);
  let i = 0;
  while (i < sorted.length) {
    let count = 1;
    while (i + count < sorted.length && sorted[i + count] === sorted[i] - count) count++;
    sheet.deleteRows(sorted[i] - count + 1, count);
    i += count;
  }
}

function pruneSnapshots_(stores) {
  const commits = readCommitRows_(stores);
  if (commits.length <= CONFIG.MAX_SNAPSHOTS) return;

  const doomed = commits.slice(0, commits.length - CONFIG.MAX_SNAPSHOTS);
  const doomedIds = {};
  doomed.forEach(c => { doomedIds[c.id] = true; });

  const blobLastRow = stores.blobs.getLastRow();
  if (blobLastRow >= 2) {
    const ids = stores.blobs.getRange(2, 1, blobLastRow - 1, 1).getValues();
    const blobRows = [];
    ids.forEach((row, index) => {
      if (doomedIds[String(row[0])]) blobRows.push(index + 2);
    });
    if (blobRows.length) deleteRowsBatched_(stores.blobs, blobRows);
  }

  deleteRowsBatched_(stores.commits, doomed.map(c => c.row));
}

function loadSnapshot_(stores, commit) {
  const lastRow = stores.blobs.getLastRow();
  if (lastRow < 2) throw new Error('Snapshot data for this commit is missing.');

  const rows = stores.blobs.getRange(2, 1, lastRow - 1, 3).getValues();
  const parts = [];
  rows.forEach(row => {
    if (String(row[0]) === commit.id) {
      parts[Number(row[1])] = String(row[2]);
    }
  });

  if (parts.length !== commit.chunks) {
    throw new Error('Snapshot data for this commit is incomplete (' + parts.length + ' of ' + commit.chunks + ' chunks found).');
  }

  const payload = parts.join('');
  if (commit.digest && digestOf_(payload) !== commit.digest) {
    throw new Error('Snapshot data for this commit failed its integrity check and will not be restored.');
  }

  return JSON.parse(payload);
}

/* ------------------------------------------------------------------ *
 * Status
 * ------------------------------------------------------------------ */

/**
 * Gets current repository status
 */
function getRepoStatus() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const repoUrl = properties.getProperty(CONFIG.PROPERTIES.REPO_URL) || '';
    const currentBranch = properties.getProperty(CONFIG.PROPERTIES.CURRENT_BRANCH) || CONFIG.DEFAULT_BRANCH;
    const lastCommit = properties.getProperty(CONFIG.PROPERTIES.LAST_COMMIT);
    const userName = properties.getProperty(CONFIG.PROPERTIES.USER_NAME);
    const hasToken = !!PropertiesService.getUserProperties().getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);
    const changes = hasUncommittedChanges();

    return {
      remoteConfigured: !!repoUrl && hasToken,
      repoUrl: repoUrl,
      hasToken: hasToken,
      currentBranch: currentBranch,
      lastCommit: lastCommit || 'No commits yet',
      lastPush: properties.getProperty(CONFIG.PROPERTIES.LAST_PUSH) || '',
      lastPull: properties.getProperty(CONFIG.PROPERTIES.LAST_PULL) || '',
      userName: userName || 'Not configured',
      hasUncommittedChanges: changes.changed,
      changeCheckNote: changes.note
    };

  } catch (error) {
    return {
      remoteConfigured: false,
      hasToken: false,
      error: error.toString()
    };
  }
}

/**
 * Compares a digest of the current workbook against the digest recorded with
 * the most recent snapshot. Returns changed:null when the workbook is too
 * large to hash inside the sidebar's response time.
 */
function hasUncommittedChanges() {
  try {
    const stores = ensureStores_();
    const commits = readCommitRows_(stores);

    if (commits.length === 0) {
      return { changed: true, note: 'No snapshots taken yet.' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let cells = 0;
    ss.getSheets().forEach(sheet => {
      if (isInternalSheet_(sheet.getName())) return;
      cells += sheet.getLastRow() * sheet.getLastColumn();
    });

    if (cells > CONFIG.DIGEST_CELL_LIMIT) {
      return { changed: null, note: 'Workbook has ' + cells.toLocaleString() + ' cells - too large to compare automatically.' };
    }

    const current = digestOf_(JSON.stringify(buildSnapshot_()));
    const latest = commits[commits.length - 1];

    return {
      changed: current !== latest.digest,
      note: current !== latest.digest ? 'Workbook differs from the latest snapshot.' : 'Workbook matches the latest snapshot.'
    };

  } catch (error) {
    return { changed: null, note: 'Could not compare with the latest snapshot: ' + error.message };
  }
}

/* ------------------------------------------------------------------ *
 * Commit / history / restore
 * ------------------------------------------------------------------ */

/**
 * Commits the current spreadsheet state as a local snapshot
 */
function commitChanges(commitMessage, author) {
  try {
    if (!commitMessage || !String(commitMessage).trim()) {
      throw new Error('Commit message is required.');
    }

    const properties = PropertiesService.getDocumentProperties();
    const currentBranch = properties.getProperty(CONFIG.PROPERTIES.CURRENT_BRANCH) || CONFIG.DEFAULT_BRANCH;
    const timestamp = new Date().toISOString();

    const commit = {
      id: Utilities.getUuid(),
      message: String(commitMessage).trim(),
      timestamp: timestamp,
      author: author || properties.getProperty(CONFIG.PROPERTIES.USER_NAME) || 'Unknown',
      branch: currentBranch
    };

    const stored = storeSnapshot_(commit, buildSnapshot_());

    properties.setProperties({
      [CONFIG.PROPERTIES.LAST_COMMIT]: commit.message,
      [CONFIG.PROPERTIES.LAST_COMMIT_TIME]: timestamp
    });

    return {
      success: true,
      commitId: commit.id,
      message: 'Snapshot saved on ' + currentBranch + ' (' + stored.sheets + ' sheets, ' +
        stored.chars.toLocaleString() + ' characters). This is stored inside this spreadsheet only - use Push to send it to GitHub.',
      timestamp: timestamp
    };

  } catch (error) {
    return {
      success: false,
      error: error.message || error.toString()
    };
  }
}

/**
 * Quick commit with auto-generated message
 */
function quickCommit() {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = commitChanges('Auto-commit: ' + new Date().toLocaleString());
    if (result.success) {
      ui.alert('Quick Commit', result.message, ui.ButtonSet.OK);
    } else {
      ui.alert('Commit Failed', result.error, ui.ButtonSet.OK);
    }
  } catch (error) {
    ui.alert('Error', error.toString(), ui.ButtonSet.OK);
  }
}

/**
 * Gets commit history, most recent first
 */
function getCommitHistory() {
  try {
    const stores = ensureStores_();
    const commits = readCommitRows_(stores).map(c => ({
      id: c.id,
      timestamp: c.timestamp,
      message: c.message,
      author: c.author,
      branch: c.branch,
      sheets: c.sheets,
      chars: c.chars
    }));

    return { success: true, commits: commits.reverse() };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Restores the workbook to a stored snapshot. Sheets held in the snapshot are
 * overwritten; sheets added since the snapshot are left untouched and reported.
 */
function restoreCommit(commitId) {
  try {
    const stores = ensureStores_();
    const commits = readCommitRows_(stores);
    const commit = commits.filter(c => c.id === commitId)[0];

    if (!commit) throw new Error('Snapshot not found. It may have been pruned.');

    const snapshot = loadSnapshot_(stores, commit);

    // Safety net: capture the current state before overwriting it.
    const backup = {
      id: Utilities.getUuid(),
      message: 'Auto-snapshot before restoring "' + commit.message + '"',
      timestamp: new Date().toISOString(),
      author: PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.USER_NAME) || 'GitSheet',
      branch: commit.branch
    };
    storeSnapshot_(backup, buildSnapshot_());

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const restoredNames = {};
    let restored = 0;

    snapshot.sheets.forEach(entry => {
      let sheet = ss.getSheetByName(entry.name);
      if (!sheet) sheet = ss.insertSheet(entry.name);

      const rows = entry.rows || 0;
      const cols = entry.cols || 0;

      if (rows > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
      if (cols > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols - sheet.getMaxColumns());

      sheet.clearContents();

      if (rows > 0 && cols > 0) {
        const matrix = entry.values.map((row, r) => row.map((value, c) => {
          const formula = entry.formulas ? entry.formulas[r + ',' + c] : null;
          return formula ? formula : reviveCell_(value);
        }));
        sheet.getRange(1, 1, rows, cols).setValues(matrix);
      }

      restoredNames[entry.name] = true;
      restored++;
    });

    const untouched = ss.getSheets()
      .map(s => s.getName())
      .filter(name => !isInternalSheet_(name) && !restoredNames[name]);

    let message = 'Restored ' + restored + ' sheet(s) from "' + commit.message + '". ' +
      'A snapshot of the previous state was saved first.';
    if (untouched.length) {
      message += ' Sheets not present in that snapshot were left unchanged: ' + untouched.join(', ') + '.';
    }
    message += ' Cell formatting is not part of a snapshot and was not changed.';

    return { success: true, message: message };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/* ------------------------------------------------------------------ *
 * Branches
 * ------------------------------------------------------------------ */

function createBranch(branchName) {
  try {
    const name = (branchName || '').trim();
    if (!name) throw new Error('Branch name is required');
    if (!/^[A-Za-z0-9._\/-]+$/.test(name)) {
      throw new Error('Branch names may contain letters, numbers, dots, dashes, underscores and slashes only.');
    }

    const properties = PropertiesService.getDocumentProperties();
    const branches = getBranches();

    if (branches.indexOf(name) >= 0) throw new Error('Branch already exists');

    branches.push(name);
    properties.setProperty(CONFIG.PROPERTIES.BRANCHES, JSON.stringify(branches));

    return {
      success: true,
      message: 'Branch "' + name + '" added. It is created on GitHub the first time you push to it.'
    };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

function switchBranch(branchName) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const branches = getBranches();

    if (branches.indexOf(branchName) < 0) throw new Error('Branch does not exist');

    properties.setProperty(CONFIG.PROPERTIES.CURRENT_BRANCH, branchName);

    return { success: true, message: 'Switched to branch "' + branchName + '"' };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

function getBranches() {
  try {
    const branchesJson = PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.BRANCHES);
    const branches = branchesJson ? JSON.parse(branchesJson) : [CONFIG.DEFAULT_BRANCH];

    if (branches.indexOf(CONFIG.DEFAULT_BRANCH) < 0) branches.unshift(CONFIG.DEFAULT_BRANCH);

    return branches;

  } catch (error) {
    return [CONFIG.DEFAULT_BRANCH];
  }
}

/* ------------------------------------------------------------------ *
 * GitHub REST API
 * ------------------------------------------------------------------ */

function parseRepoUrl_(repoUrl) {
  const match = /^https?:\/\/(?:www\.)?github\.com\/([A-Za-z0-9._-]+)\/([A-Za-z0-9._-]+?)(?:\.git)?\/?$/.exec((repoUrl || '').trim());
  if (!match) {
    throw new Error('Repository URL must look like https://github.com/owner/repository');
  }
  return { owner: match[1], repo: match[2] };
}

function encodePath_(path) {
  return String(path).split('/').map(encodeURIComponent).join('/');
}

function getRemoteConfig_() {
  const docProps = PropertiesService.getDocumentProperties();
  const repoUrl = docProps.getProperty(CONFIG.PROPERTIES.REPO_URL);
  const token = PropertiesService.getUserProperties().getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);

  if (!repoUrl) {
    throw new Error('No GitHub repository configured. Open Settings and enter a repository URL.');
  }
  if (!token) {
    throw new Error('No GitHub token saved for your account. Open Settings and enter a Personal Access Token with "Contents: read and write" on this repository.');
  }

  const parsed = parseRepoUrl_(repoUrl);
  let prefix = (docProps.getProperty(CONFIG.PROPERTIES.PATH_PREFIX) || '').trim();
  prefix = prefix.replace(/^\/+|\/+$/g, '');

  return {
    owner: parsed.owner,
    repo: parsed.repo,
    token: token,
    prefix: prefix,
    branch: docProps.getProperty(CONFIG.PROPERTIES.CURRENT_BRANCH) || CONFIG.DEFAULT_BRANCH,
    userName: docProps.getProperty(CONFIG.PROPERTIES.USER_NAME) || '',
    userEmail: docProps.getProperty(CONFIG.PROPERTIES.USER_EMAIL) || ''
  };
}

function githubRequest_(method, path, payload, token) {
  const options = {
    method: method,
    muteHttpExceptions: true,
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + token,
      Accept: 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28'
    }
  };
  if (payload) options.payload = JSON.stringify(payload);

  const response = UrlFetchApp.fetch(CONFIG.API_ROOT + path, options);
  const text = response.getContentText();
  let body = null;
  try { body = text ? JSON.parse(text) : null; } catch (e) { body = null; }

  return { code: response.getResponseCode(), body: body, text: text };
}

function githubError_(res, context) {
  let detail = (res.body && res.body.message) ? res.body.message : (res.text || '').slice(0, 200);

  if (res.code === 401) detail = 'GitHub rejected the token (401 Unauthorized). ' + detail;
  else if (res.code === 403) detail = 'GitHub refused the request (403). This is usually a missing "Contents: read and write" permission or a rate limit. ' + detail;
  else if (res.code === 404) detail = 'Not found (404). Check the repository URL, the branch, and that the token can see this repository. ' + detail;
  else if (res.code === 409) detail = 'Conflict (409). The repository may be empty, or the file changed on GitHub since it was read. ' + detail;
  else if (res.code === 422) detail = 'GitHub rejected the content (422). ' + detail;

  return new Error('GitHub error while ' + context + ': ' + detail);
}

function decodeBase64Content_(content) {
  return Utilities.newBlob(Utilities.base64Decode(String(content).replace(/\s/g, ''))).getDataAsString('UTF-8');
}

function ensureRemoteBranch_(cfg) {
  const base = '/repos/' + cfg.owner + '/' + cfg.repo;
  const ref = githubRequest_('get', base + '/git/ref/heads/' + encodePath_(cfg.branch), null, cfg.token);

  if (ref.code === 200) return { created: false };
  if (ref.code !== 404) throw githubError_(ref, 'checking branch "' + cfg.branch + '"');

  const info = githubRequest_('get', base, null, cfg.token);
  if (info.code !== 200) throw githubError_(info, 'reading repository');

  const defaultBranch = info.body && info.body.default_branch;
  if (!defaultBranch) {
    throw new Error('Branch "' + cfg.branch + '" does not exist and the repository has no default branch to create it from. Create the branch on GitHub first.');
  }

  const baseRef = githubRequest_('get', base + '/git/ref/heads/' + encodePath_(defaultBranch), null, cfg.token);
  if (baseRef.code !== 200) {
    throw new Error('Branch "' + cfg.branch + '" does not exist and the default branch "' + defaultBranch +
      '" has no commits yet. Add at least one commit to the repository on GitHub first.');
  }

  const created = githubRequest_('post', base + '/git/refs', {
    ref: 'refs/heads/' + cfg.branch,
    sha: baseRef.body.object.sha
  }, cfg.token);

  if (created.code !== 201) throw githubError_(created, 'creating branch "' + cfg.branch + '"');

  return { created: true, from: defaultBranch };
}

function safeFileName_(sheetName) {
  const cleaned = String(sheetName).replace(/[^A-Za-z0-9._ -]+/g, '_').replace(/^\.+/, '_').trim();
  return (cleaned || 'sheet') + '.csv';
}

function repoPath_(cfg, fileName) {
  return cfg.prefix ? cfg.prefix + '/' + fileName : fileName;
}

/**
 * Reads a repository file. Returns {sha, content} or null when absent.
 */
function readRemoteFile_(cfg, path) {
  const res = githubRequest_('get', '/repos/' + cfg.owner + '/' + cfg.repo + '/contents/' + encodePath_(path) +
    '?ref=' + encodeURIComponent(cfg.branch), null, cfg.token);

  if (res.code === 404) return null;
  if (res.code !== 200) throw githubError_(res, 'reading ' + path);
  if (!res.body || Array.isArray(res.body)) throw new Error(path + ' is a directory on GitHub, not a file.');

  let content = null;
  if (res.body.content) {
    content = decodeBase64Content_(res.body.content);
  } else if (res.body.sha) {
    // Files over ~1 MB come back with an empty content field; use the blobs API.
    const blob = githubRequest_('get', '/repos/' + cfg.owner + '/' + cfg.repo + '/git/blobs/' + res.body.sha, null, cfg.token);
    if (blob.code !== 200) throw githubError_(blob, 'reading blob for ' + path);
    content = blob.body && blob.body.content ? decodeBase64Content_(blob.body.content) : '';
  }

  return { sha: res.body.sha, content: content };
}

function writeRemoteFile_(cfg, path, text, message) {
  const existing = readRemoteFile_(cfg, path);

  if (existing && existing.content === text) {
    return { path: path, action: 'unchanged' };
  }

  const payload = {
    message: message,
    content: Utilities.base64Encode(text, Utilities.Charset.UTF_8),
    branch: cfg.branch
  };
  if (existing) payload.sha = existing.sha;
  if (cfg.userName && cfg.userEmail) {
    payload.committer = { name: cfg.userName, email: cfg.userEmail };
  }

  const res = githubRequest_('put', '/repos/' + cfg.owner + '/' + cfg.repo + '/contents/' + encodePath_(path), payload, cfg.token);
  if (res.code !== 200 && res.code !== 201) throw githubError_(res, 'writing ' + path);

  return { path: path, action: existing ? 'updated' : 'created' };
}

/* ------------------------------------------------------------------ *
 * CSV helpers
 * ------------------------------------------------------------------ */

function toCsvCell_(value) {
  const text = value === null || value === undefined ? '' : String(value);
  if (/[",\n\r]/.test(text)) return '"' + text.replace(/"/g, '""') + '"';
  return text;
}

/**
 * Gets the current spreadsheet as CSV text keyed by sheet name. Displayed
 * values are used, so this is what the user sees rather than raw serial dates.
 */
function getSpreadsheetAsCSV() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const csvData = {};

  ss.getSheets().forEach(sheet => {
    const name = sheet.getName();
    if (isInternalSheet_(name)) return;

    const rows = sheet.getLastRow();
    const cols = sheet.getLastColumn();
    if (rows === 0 || cols === 0) {
      csvData[name] = '';
      return;
    }

    const data = sheet.getRange(1, 1, rows, cols).getDisplayValues();
    csvData[name] = data.map(row => row.map(toCsvCell_).join(',')).join('\n');
  });

  return csvData;
}

/* ------------------------------------------------------------------ *
 * Push / pull
 * ------------------------------------------------------------------ */

/**
 * Pushes every sheet to the configured GitHub repository as CSV.
 */
function pushToRemote(commitMessage) {
  try {
    const cfg = getRemoteConfig_();
    const branchInfo = ensureRemoteBranch_(cfg);
    const csvData = getSpreadsheetAsCSV();
    const sheetNames = Object.keys(csvData);

    if (sheetNames.length === 0) throw new Error('There are no sheets to push.');

    const message = (commitMessage && String(commitMessage).trim()) ||
      ('GitSheet: update from "' + SpreadsheetApp.getActiveSpreadsheet().getName() + '"');

    const files = [];
    // No timestamp in the manifest: it must be byte-stable so an unchanged push
    // does not create a commit purely because the manifest was rewritten.
    const manifest = {
      generatedBy: 'GitSheet',
      spreadsheetName: SpreadsheetApp.getActiveSpreadsheet().getName(),
      sheets: []
    };

    sheetNames.forEach(name => {
      const fileName = safeFileName_(name);
      manifest.sheets.push({ sheet: name, file: fileName });
      files.push(writeRemoteFile_(cfg, repoPath_(cfg, fileName), csvData[name], message));
    });

    files.push(writeRemoteFile_(cfg, repoPath_(cfg, CONFIG.MANIFEST_FILE), JSON.stringify(manifest, null, 2), message));

    const now = new Date().toISOString();
    PropertiesService.getDocumentProperties().setProperty(CONFIG.PROPERTIES.LAST_PUSH, now);

    const created = files.filter(f => f.action === 'created').length;
    const updated = files.filter(f => f.action === 'updated').length;
    const unchanged = files.filter(f => f.action === 'unchanged').length;

    let summary = 'Pushed to ' + cfg.owner + '/' + cfg.repo + ' on branch ' + cfg.branch + ': ' +
      created + ' created, ' + updated + ' updated, ' + unchanged + ' already up to date.';
    if (branchInfo.created) summary += ' Branch ' + cfg.branch + ' was created from ' + branchInfo.from + '.';

    return { success: true, message: summary, files: files, timestamp: now };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Replaces sheet contents with the CSV files stored in the repository.
 * Destructive: a local snapshot is taken first.
 */
function pullFromRemote() {
  try {
    const cfg = getRemoteConfig_();
    const dirPath = cfg.prefix ? '/contents/' + encodePath_(cfg.prefix) : '/contents';
    const listing = githubRequest_('get', '/repos/' + cfg.owner + '/' + cfg.repo + dirPath +
      '?ref=' + encodeURIComponent(cfg.branch), null, cfg.token);

    if (listing.code === 404) {
      throw new Error('Nothing to pull: ' + (cfg.prefix || 'the repository root') + ' does not exist on branch ' + cfg.branch + '.');
    }
    if (listing.code !== 200) throw githubError_(listing, 'listing repository contents');
    if (!Array.isArray(listing.body)) throw new Error('Expected a folder listing from GitHub but received a single file.');

    const csvEntries = listing.body.filter(entry => entry.type === 'file' && /\.csv$/i.test(entry.name));
    if (csvEntries.length === 0) {
      throw new Error('No .csv files found in ' + (cfg.prefix || 'the repository root') + ' on branch ' + cfg.branch + '.');
    }

    // Map file names back to sheet names when GitSheet wrote the manifest.
    const fileToSheet = {};
    const manifestFile = readRemoteFile_(cfg, repoPath_(cfg, CONFIG.MANIFEST_FILE));
    if (manifestFile && manifestFile.content) {
      try {
        const manifest = JSON.parse(manifestFile.content);
        (manifest.sheets || []).forEach(entry => {
          if (entry && entry.file && entry.sheet) fileToSheet[entry.file] = entry.sheet;
        });
      } catch (e) {
        // Unreadable manifest - fall back to file names.
      }
    }

    const downloads = csvEntries.map(entry => {
      const file = readRemoteFile_(cfg, repoPath_(cfg, entry.name));
      return {
        sheetName: fileToSheet[entry.name] || entry.name.replace(/\.csv$/i, ''),
        text: file ? (file.content || '') : ''
      };
    });

    // Safety net before overwriting anything.
    const backup = {
      id: Utilities.getUuid(),
      message: 'Auto-snapshot before pulling from ' + cfg.owner + '/' + cfg.repo + '@' + cfg.branch,
      timestamp: new Date().toISOString(),
      author: cfg.userName || 'GitSheet',
      branch: cfg.branch
    };
    storeSnapshot_(backup, buildSnapshot_());

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const applied = [];

    downloads.forEach(download => {
      const rows = download.text ? Utilities.parseCsv(download.text) : [];
      let sheet = ss.getSheetByName(download.sheetName);
      if (!sheet) sheet = ss.insertSheet(download.sheetName);

      sheet.clearContents();

      if (rows.length > 0) {
        const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
        if (width > 0) {
          const padded = rows.map(row => {
            const copy = row.slice();
            while (copy.length < width) copy.push('');
            return copy;
          });
          if (rows.length > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), rows.length - sheet.getMaxRows());
          if (width > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
          sheet.getRange(1, 1, padded.length, width).setValues(padded);
        }
      }

      applied.push(download.sheetName);
    });

    const now = new Date().toISOString();
    PropertiesService.getDocumentProperties().setProperty(CONFIG.PROPERTIES.LAST_PULL, now);

    return {
      success: true,
      message: 'Pulled ' + applied.length + ' CSV file(s) from ' + cfg.owner + '/' + cfg.repo + '@' + cfg.branch +
        ' into: ' + applied.join(', ') + '. CSV carries text only, so formulas and formatting were not restored. ' +
        'A snapshot of the previous state was saved first.',
      sheets: applied,
      timestamp: now
    };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Menu wrappers - these show a dialog rather than returning to a sidebar.
 */
function pushToRemoteFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const result = pushToRemote();
  ui.alert(result.success ? 'Push Complete' : 'Push Failed', result.success ? result.message : result.error, ui.ButtonSet.OK);
}

function pullFromRemoteFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const confirmed = ui.alert('Pull from GitHub',
    'This replaces the contents of the matching sheets with the CSV files in the repository. ' +
    'Formulas and formatting in those sheets will be lost. A snapshot is saved first.\n\nContinue?',
    ui.ButtonSet.YES_NO);

  if (confirmed !== ui.Button.YES) return;

  const result = pullFromRemote();
  ui.alert(result.success ? 'Pull Complete' : 'Pull Failed', result.success ? result.message : result.error, ui.ButtonSet.OK);
}

/**
 * Verifies the saved repository URL and token against GitHub.
 */
function testGithubConnection() {
  try {
    const cfg = getRemoteConfig_();
    const res = githubRequest_('get', '/repos/' + cfg.owner + '/' + cfg.repo, null, cfg.token);
    if (res.code !== 200) throw githubError_(res, 'reading repository');

    const permissions = res.body.permissions;
    if (permissions && !permissions.push) {
      return {
        success: false,
        error: 'Connected to ' + res.body.full_name + ' but the token has read-only access. Push needs "Contents: read and write".'
      };
    }

    return {
      success: true,
      message: 'Connected to ' + res.body.full_name +
        (permissions ? ' with write access.' : '. GitHub did not report permission flags, so write access is only proven by an actual push.') +
        ' Default branch: ' + res.body.default_branch + '.'
    };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/* ------------------------------------------------------------------ *
 * Settings
 * ------------------------------------------------------------------ */

/**
 * Saves configuration. The token goes to User Properties so other editors of
 * this spreadsheet cannot read it.
 */
function saveSettings(settings) {
  try {
    const docProps = PropertiesService.getDocumentProperties();
    const shared = {};

    if (settings.repoUrl !== undefined) {
      const repoUrl = String(settings.repoUrl).trim();
      if (repoUrl) {
        parseRepoUrl_(repoUrl); // throws on a malformed URL
        shared[CONFIG.PROPERTIES.REPO_URL] = repoUrl;
      } else {
        docProps.deleteProperty(CONFIG.PROPERTIES.REPO_URL);
      }
    }
    if (settings.userName !== undefined) shared[CONFIG.PROPERTIES.USER_NAME] = String(settings.userName).trim();
    if (settings.userEmail !== undefined) shared[CONFIG.PROPERTIES.USER_EMAIL] = String(settings.userEmail).trim();
    if (settings.pathPrefix !== undefined) shared[CONFIG.PROPERTIES.PATH_PREFIX] = String(settings.pathPrefix).trim().replace(/^\/+|\/+$/g, '');

    if (Object.keys(shared).length) docProps.setProperties(shared);

    const userProps = PropertiesService.getUserProperties();
    if (settings.githubToken) {
      userProps.setProperty(CONFIG.PROPERTIES.GITHUB_TOKEN, String(settings.githubToken).trim());
    } else if (settings.clearToken) {
      userProps.deleteProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);
    }

    return { success: true, message: 'Settings saved.' };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

function getSettings() {
  try {
    const docProps = PropertiesService.getDocumentProperties();

    return {
      repoUrl: docProps.getProperty(CONFIG.PROPERTIES.REPO_URL) || '',
      userName: docProps.getProperty(CONFIG.PROPERTIES.USER_NAME) || '',
      userEmail: docProps.getProperty(CONFIG.PROPERTIES.USER_EMAIL) || '',
      pathPrefix: docProps.getProperty(CONFIG.PROPERTIES.PATH_PREFIX) || '',
      hasGithubToken: !!PropertiesService.getUserProperties().getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN)
    };

  } catch (error) {
    return { repoUrl: '', userName: '', userEmail: '', pathPrefix: '', hasGithubToken: false };
  }
}

/**
 * Helper function to include HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
