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

/*
 * Notes for 1.1.0:
 *  - Restore and Pull only ever overwrite sheets GitSheet created itself (remembered by sheet ID
 *    and name). Where one of your own sheets has the stored sheet's name, the data goes into a
 *    separate "<name> (GitSheet)" sheet.
 *  - Push sends all changed CSV files in one commit (Git database API: blobs, tree, commit, then a
 *    fast-forward-only branch update), and asks before replacing files that changed on GitHub since
 *    this spreadsheet last pushed or pulled.
 *  - Text that Sheets would turn into a formula (or a number) is written as literal text: stored
 *    snapshots, commit messages, restored text cells and pulled CSV values starting with =, +, - or @.
 *  - Push and Pull ask first, in the sidebar and from the menu.
 */

const CONFIG = {
  PROPERTIES: {
    REPO_URL: 'GITSHEET_REPO_URL',
    GITHUB_TOKEN: 'GITSHEET_GITHUB_TOKEN', // User Properties only
    CURRENT_BRANCH: 'GITSHEET_CURRENT_BRANCH',
    USER_NAME: 'GITSHEET_USER_NAME',
    USER_EMAIL: 'GITSHEET_USER_EMAIL',
    PATH_PREFIX: 'GITSHEET_PATH_PREFIX',
    PUSH_SHEETS: 'GITSHEET_PUSH_SHEETS',
    LAST_COMMIT: 'GITSHEET_LAST_COMMIT',
    LAST_COMMIT_TIME: 'GITSHEET_LAST_COMMIT_TIME',
    LAST_PUSH: 'GITSHEET_LAST_PUSH',
    LAST_PULL: 'GITSHEET_LAST_PULL',
    BRANCHES: 'GITSHEET_BRANCHES',
    SYNC_STATE: 'GITSHEET_SYNC_STATE',
    OWNED_SHEETS: 'GITSHEET_OWNED_SHEETS'
  },
  LEGACY_COMMITS: 'GITSHEET_COMMITS',
  DEFAULT_BRANCH: 'main',
  COMMIT_SHEET: '_GitSheet_Commits',
  BLOB_SHEET: '_GitSheet_Blobs',
  COMMIT_HEADERS: ['Commit ID', 'Timestamp', 'Message', 'Author', 'Branch', 'Sheets', 'Chars', 'Digest', 'Chunks'],
  BLOB_HEADERS: ['Commit ID', 'Chunk', 'Data'],
  CHUNK_SIZE: 40000,
  MAX_SNAPSHOT_CHARS: 2000000,
  MAX_SNAPSHOTS: 20,
  DIGEST_CELL_LIMIT: 250000,
  MAX_MESSAGE_LENGTH: 1000,
  COPY_SUFFIX: ' (GitSheet)',
  PARALLEL_REQUESTS: 10,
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
 * Opens the GitSheet sidebar (Sheets sidebars are always 300 px wide).
 */
function openSidebar() {
  const html = HtmlService.createTemplateFromFile('sidebar')
    .evaluate()
    .setTitle('GitSheet');

  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows settings dialog
 */
function showSettings() {
  const html = HtmlService.createTemplateFromFile('settings')
    .evaluate()
    .setWidth(520)
    .setHeight(680);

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
    '• Restore: writes a stored snapshot back into the spreadsheet. GitSheet\n' +
    '  never overwrites your own sheets: where one has the same name, the\n' +
    '  snapshot goes into a separate "<name> (GitSheet)" sheet, and a sheet\n' +
    '  that no longer exists is created again. A snapshot of the current\n' +
    '  state is saved first.\n' +
    '• The last ' + CONFIG.MAX_SNAPSHOTS + ' snapshots are kept; older ones are pruned.\n\n' +
    'GITHUB SYNC (needs a repository and a Personal Access Token)\n' +
    '• Push: writes one CSV file per sheet (all sheets except the "(GitSheet)"\n' +
    '  copies, or the ones chosen in Settings) to the repository in a single\n' +
    '  commit. CSV holds displayed values only - formulas, formatting and\n' +
    '  cell types are NOT preserved in GitHub. If those files changed on\n' +
    '  GitHub since your last push or pull, GitSheet asks before replacing\n' +
    '  them.\n' +
    '• Pull: loads the CSV files into the spreadsheet the same way Restore\n' +
    '  does. A snapshot is taken automatically before a pull.\n' +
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
 * Removes what version 1.0 left in the document properties: its "commits" (whole-workbook CSV
 * that could not hold real data and never reached GitHub), the times of its simulated pushes and
 * pulls, and its GitHub token, which every editor of the document could read. The token is deleted,
 * never used: each person enters their own token, which is kept in their User Properties.
 */
function cleanUpLegacyProperties_() {
  const docProps = PropertiesService.getDocumentProperties();
  if (docProps.getProperty(CONFIG.LEGACY_COMMITS) !== null) {
    [CONFIG.LEGACY_COMMITS, CONFIG.PROPERTIES.LAST_PUSH, CONFIG.PROPERTIES.LAST_PULL,
      CONFIG.PROPERTIES.LAST_COMMIT, CONFIG.PROPERTIES.LAST_COMMIT_TIME].forEach(key => docProps.deleteProperty(key));
  }
  if (docProps.getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN) !== null) {
    docProps.deleteProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);
  }
}

/**
 * True when the sheet's first row holds exactly the headers GitSheet wrote when it created the
 * store: GitSheet never writes to, or deletes rows from, a sheet that only shares the name.
 */
function isStoreSheet_(sheet, headers) {
  if (sheet.getLastColumn() < headers.length) return false;
  const row = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  return headers.every((header, index) => String(row[index]) === header);
}

/**
 * Finds the hidden storage sheets, creating them when create is true. Returns null when a store
 * does not exist yet and create is false.
 */
function getStores_(create) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  cleanUpLegacyProperties_();
  const previouslyActive = ss.getActiveSheet();
  const stores = {};
  let created = false;
  let missing = false;

  [[CONFIG.COMMIT_SHEET, CONFIG.COMMIT_HEADERS], [CONFIG.BLOB_SHEET, CONFIG.BLOB_HEADERS]].forEach(pair => {
    const name = pair[0];
    const headers = pair[1];
    let sheet = ss.getSheetByName(name);
    if (sheet && !isStoreSheet_(sheet, headers)) {
      throw new Error('A sheet named "' + name + '" exists but was not created by GitSheet, so GitSheet will not ' +
        'write to it. Rename that sheet to use snapshots.');
    }
    if (!sheet && create) {
      sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
      created = true;
    }
    if (!sheet) {
      missing = true;
      return;
    }
    if (create && !sheet.isSheetHidden()) {
      sheet.hideSheet();
    }
    stores[name] = sheet;
  });

  // insertSheet() activates the new sheet; put the user back where they were.
  if (created && previouslyActive) {
    ss.setActiveSheet(previouslyActive);
  }

  if (missing) return null;
  return { commits: stores[CONFIG.COMMIT_SHEET], blobs: stores[CONFIG.BLOB_SHEET] };
}

/**
 * Creates the hidden storage sheets on demand (running it again keeps every snapshot).
 */
function ensureStores_() {
  return getStores_(true);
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
 * A value written as literal text: the leading apostrophe makes Sheets store the text as typed
 * (it is not part of the value). Without it, text starting with =, +, - or @ becomes a formula and
 * text such as 00123 or TRUE a number or a boolean.
 */
function asText_(value) {
  const text = value === null || value === undefined ? '' : String(value);
  return text ? "'" + text : '';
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

  // Chunks are cut at arbitrary positions, so one can start with "=" or "-": stored as literal text.
  const blobRows = chunks.map((chunk, index) => [asText_(commit.id), index, asText_(chunk)]);
  const startRow = stores.blobs.getLastRow() + 1;
  const requiredRows = startRow + blobRows.length - 1;
  if (requiredRows > stores.blobs.getMaxRows()) {
    stores.blobs.insertRowsAfter(stores.blobs.getMaxRows(), requiredRows - stores.blobs.getMaxRows());
  }
  stores.blobs.getRange(startRow, 1, blobRows.length, 3).setValues(blobRows);

  stores.commits.appendRow([
    asText_(commit.id),
    asText_(commit.timestamp),
    asText_(commit.message),
    asText_(commit.author),
    asText_(commit.branch),
    snapshot.sheets.length,
    payload.length,
    asText_(digestOf_(payload)),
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
 * Sheets GitSheet created (the only sheets Restore and Pull overwrite)
 * ------------------------------------------------------------------ */

/** { sheetId: { name: name GitSheet gave it, source: stored sheet name it holds } } */
function readOwnedSheets_() {
  let registry = null;
  try {
    registry = JSON.parse(PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.OWNED_SHEETS) || '{}');
  } catch (error) {
    registry = null;
  }
  return registry && typeof registry === 'object' && !Array.isArray(registry) ? registry : {};
}

function saveOwnedSheets_(registry) {
  const ids = {};
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(sheet => { ids[String(sheet.getSheetId())] = true; });
  Object.keys(registry).forEach(id => {
    if (!ids[id]) delete registry[id];
  });
  const json = JSON.stringify(registry);
  if (json.length > 8500) {
    throw new Error('GitSheet already manages too many sheets in this spreadsheet. Delete the "(GitSheet)" sheets you no longer need and try again.');
  }
  PropertiesService.getDocumentProperties().setProperty(CONFIG.PROPERTIES.OWNED_SHEETS, json);
}

/** True for a sheet GitSheet created that still has the name GitSheet gave it. */
function isOwnedSheet_(sheet, registry) {
  const entry = registry[String(sheet.getSheetId())];
  return !!entry && entry.name === sheet.getName();
}

/** True for a "<name> (GitSheet)" copy that Restore or Pull made next to one of your sheets. */
function isGitSheetCopy_(sheet, registry) {
  const entry = registry[String(sheet.getSheetId())];
  return isOwnedSheet_(sheet, registry) && entry.name !== entry.source;
}

/** Names of the "<name> (GitSheet)" copies: an "all sheets" push leaves them out. */
function gitSheetCopyNames_(ss) {
  const registry = readOwnedSheets_();
  return ss.getSheets()
    .filter(sheet => !isInternalSheet_(sheet.getName()) && isGitSheetCopy_(sheet, registry))
    .map(sheet => sheet.getName());
}

/** Sheet names are unique regardless of case in Google Sheets. */
function sheetNamed_(ss, name) {
  const wanted = String(name).toLowerCase();
  return ss.getSheets().filter(sheet => sheet.getName().toLowerCase() === wanted)[0] || null;
}

/** A usable sheet name from a stored (or downloaded) name. */
function cleanSheetName_(value) {
  return String(value === null || value === undefined ? '' : value)
    .replace(/[\u0000-\u001f\u007f]+/g, ' ')
    .trim()
    .slice(0, 100)
    .trim();
}

function uniqueSheetName_(ss, base) {
  const taken = {};
  ss.getSheets().forEach(sheet => { taken[sheet.getName().toLowerCase()] = true; });
  const stem = base.slice(0, 100 - CONFIG.COPY_SUFFIX.length - 3).trim();
  let candidate = stem + CONFIG.COPY_SUFFIX;
  for (let n = 2; taken[candidate.toLowerCase()]; n++) {
    candidate = stem + ' (GitSheet ' + n + ')';
  }
  return candidate;
}

/**
 * The sheet that receives a stored sheet called sourceName. GitSheet only overwrites a sheet it
 * created itself and that still has the name it gave it: the sheet with that name, or the copy it
 * made earlier for that name. Otherwise it creates a sheet: with the stored name when no sheet has
 * it, or "<name> (GitSheet)" when one of your sheets (or GitSheet's hidden store) has it.
 */
function targetSheet_(ss, sourceName, registry) {
  const name = cleanSheetName_(sourceName) || 'Sheet';
  const sameName = sheetNamed_(ss, name);
  if (sameName && isOwnedSheet_(sameName, registry)) return { sheet: sameName, created: false };

  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const entry = registry[String(sheets[i].getSheetId())];
    if (entry && entry.source === name && isOwnedSheet_(sheets[i], registry)) return { sheet: sheets[i], created: false };
  }

  const newName = sameName || isInternalSheet_(name) ? uniqueSheetName_(ss, name) : name;
  const sheet = ss.insertSheet(newName, ss.getSheets().length);
  registry[String(sheet.getSheetId())] = { name: newName, source: name };
  return { sheet: sheet, created: true };
}

/** Writes a grid from cell A1, clearing the old contents of a sheet GitSheet reused. */
function writeGrid_(sheet, grid, isNewSheet) {
  if (!isNewSheet) sheet.clearContents();
  const width = grid.reduce((max, row) => Math.max(max, row.length), 0);
  if (!grid.length || !width) return;
  const padded = grid.map(row => (row.length < width ? row.concat(new Array(width - row.length).fill('')) : row));
  if (padded.length > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), padded.length - sheet.getMaxRows());
  if (width > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  sheet.getRange(1, 1, padded.length, width).setValues(padded);
}

/**
 * Writes stored sheets into the spreadsheet: [{ name, grid }]. Returns where each one went.
 */
function placeSheets_(items) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const previouslyActive = ss.getActiveSheet();
  const registry = readOwnedSheets_();
  const placed = items.map(item => {
    const target = targetSheet_(ss, item.name, registry);
    writeGrid_(target.sheet, item.grid, target.created);
    return { source: cleanSheetName_(item.name) || 'Sheet', sheet: target.sheet.getName(), created: target.created };
  });
  saveOwnedSheets_(registry);
  if (previouslyActive) ss.setActiveSheet(previouslyActive);
  return placed;
}

/** "Budget" and "Notes (GitSheet)" -> the sentence explaining the copies, or ''. */
function copiesNote_(placed) {
  const copies = placed.filter(p => p.sheet !== p.source);
  if (!copies.length) return '';
  return ' Your own sheets were not changed: ' + copies.map(p => '"' + p.source + '" went into "' + p.sheet + '"').join(', ') + '.';
}

/* ------------------------------------------------------------------ *
 * Status
 * ------------------------------------------------------------------ */

/**
 * Gets current repository status
 */
function getRepoStatus() {
  try {
    cleanUpLegacyProperties_();
    const properties = PropertiesService.getDocumentProperties();
    const repoUrl = properties.getProperty(CONFIG.PROPERTIES.REPO_URL) || '';
    const repo = repoUrl ? tryParseRepoUrl_(repoUrl) : null;
    const currentBranch = currentBranch_();
    const lastCommit = properties.getProperty(CONFIG.PROPERTIES.LAST_COMMIT);
    const userName = properties.getProperty(CONFIG.PROPERTIES.USER_NAME);
    const hasToken = !!getToken_();
    const changes = checkUncommittedChanges_();
    const timeZone = spreadsheetTimeZone_();
    const lastPush = properties.getProperty(CONFIG.PROPERTIES.LAST_PUSH) || '';
    const lastPull = properties.getProperty(CONFIG.PROPERTIES.LAST_PULL) || '';

    return {
      remoteConfigured: !!repo && hasToken,
      repoUrl: repo ? repo.url : repoUrl,
      repo: repo ? repo.fullName : '',
      hasToken: hasToken,
      currentBranch: currentBranch,
      folder: properties.getProperty(CONFIG.PROPERTIES.PATH_PREFIX) || '',
      pushSheets: readPushSheets_(),
      copySheets: gitSheetCopyNames_(SpreadsheetApp.getActiveSpreadsheet()),
      lastCommit: lastCommit || 'No commits yet',
      lastPush: lastPush,
      lastPushLabel: formatTimestamp_(lastPush, timeZone),
      lastPull: lastPull,
      lastPullLabel: formatTimestamp_(lastPull, timeZone),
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
function checkUncommittedChanges_() {
  try {
    const stores = getStores_(false);
    const commits = stores ? readCommitRows_(stores) : [];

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
  return withDocumentLock_(() => {
    const text = cleanText_(commitMessage);
    if (!text) {
      throw new Error('Commit message is required.');
    }
    if (text.length > CONFIG.MAX_MESSAGE_LENGTH) {
      throw new Error('The commit message is too long (at most ' + CONFIG.MAX_MESSAGE_LENGTH.toLocaleString() + ' characters).');
    }

    const properties = PropertiesService.getDocumentProperties();
    const currentBranch = currentBranch_();
    const timestamp = new Date().toISOString();

    const commit = {
      id: Utilities.getUuid(),
      message: text,
      timestamp: timestamp,
      author: cleanText_(author).slice(0, 100) || properties.getProperty(CONFIG.PROPERTIES.USER_NAME) || 'Unknown',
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
  });
}

/**
 * Quick commit with auto-generated message
 */
function quickCommit() {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = quickSnapshot();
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
 * Quick commit from the sidebar: the message uses the spreadsheet's time zone.
 */
function quickSnapshot() {
  return commitChanges('Auto-commit: ' + Utilities.formatDate(new Date(), spreadsheetTimeZone_(), 'yyyy-MM-dd HH:mm'));
}

/**
 * Gets commit history, most recent first
 */
function getCommitHistory() {
  try {
    const stores = getStores_(false);
    if (!stores) return { success: true, commits: [] };
    const timeZone = spreadsheetTimeZone_();
    const commits = readCommitRows_(stores).map(c => ({
      id: c.id,
      timestamp: c.timestamp,
      dateLabel: formatTimestamp_(c.timestamp, timeZone) || c.timestamp,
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

/** The values to write for one snapshot sheet: formulas as formulas, text as literal text. */
function snapshotGrid_(entry) {
  if (!entry.rows || !entry.cols || !Array.isArray(entry.values)) return [];
  return entry.values.map((row, r) => row.map((value, c) => {
    const formula = entry.formulas ? entry.formulas[r + ',' + c] : null;
    if (formula) return formula;
    const revived = reviveCell_(value);
    return typeof revived === 'string' ? asText_(revived) : revived;
  }));
}

/**
 * Restores a stored snapshot. Each sheet in the snapshot is written into a sheet GitSheet created
 * (see targetSheet_), so your own sheets are never overwritten; a snapshot of the current state is
 * saved first.
 */
function restoreCommit(commitId) {
  return withDocumentLock_(() => {
    const id = cleanText_(commitId);
    const stores = ensureStores_();
    const commits = readCommitRows_(stores);
    const commit = commits.filter(c => c.id === id)[0];

    if (!commit) throw new Error('Snapshot not found. It may have been pruned.');

    const snapshot = loadSnapshot_(stores, commit);

    // Safety net: capture the current state before changing anything.
    const backup = {
      id: Utilities.getUuid(),
      message: 'Auto-snapshot before restoring "' + commit.message + '"',
      timestamp: new Date().toISOString(),
      author: PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.USER_NAME) || 'GitSheet',
      branch: commit.branch
    };
    storeSnapshot_(backup, buildSnapshot_());

    const placed = placeSheets_((snapshot.sheets || []).map(entry => ({ name: entry.name, grid: snapshotGrid_(entry) })));

    let message = 'Restored ' + placed.length + ' sheet(s) from "' + commit.message + '" into: ' +
      placed.map(p => p.sheet).join(', ') + '.' + copiesNote_(placed) +
      ' A snapshot of the previous state was saved first. Cell formatting is not part of a snapshot and was not changed.';

    return { success: true, message: message, sheets: placed.map(p => p.sheet) };
  });
}

/* ------------------------------------------------------------------ *
 * Branches
 * ------------------------------------------------------------------ */

function createBranch(branchName) {
  try {
    const name = cleanText_(branchName);
    if (!name) throw new Error('Branch name is required');
    if (!isValidBranchName_(name)) {
      throw new Error('Branch names may contain letters, numbers, dots, dashes, underscores and slashes only. ' +
        'They cannot start with "/", "." or "-", end with "/", "." or ".lock", or contain "..", "//" or "/.".');
    }

    const properties = PropertiesService.getDocumentProperties();
    const branches = localBranches_();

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
    const name = cleanText_(branchName);
    const branches = getBranches().branches;

    if (!isValidBranchName_(name) || branches.indexOf(name) < 0) throw new Error('Branch does not exist');

    PropertiesService.getDocumentProperties().setProperty(CONFIG.PROPERTIES.CURRENT_BRANCH, name);

    return { success: true, message: 'Switched to branch "' + name + '". Your sheets were not changed.' };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * The branches you can choose: the ones added in GitSheet plus, when GitHub is configured, the
 * repository's branches.
 */
function getBranches() {
  const current = currentBranch_();
  const result = { branches: localBranches_(), current: current, remote: false, note: '' };
  try {
    const remote = remoteBranchNames_();
    if (remote) {
      result.remote = true;
      remote.forEach(name => {
        if (result.branches.indexOf(name) < 0) result.branches.push(name);
      });
    }
  } catch (error) {
    result.note = 'Could not list the branches on GitHub: ' + (error.message || error.toString());
  }
  if (result.branches.indexOf(current) < 0) result.branches.push(current);
  return result;
}

function localBranches_() {
  try {
    const branchesJson = PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.BRANCHES);
    const stored = branchesJson ? JSON.parse(branchesJson) : [CONFIG.DEFAULT_BRANCH];
    const branches = (Array.isArray(stored) ? stored : []).filter(isValidBranchName_);

    if (branches.indexOf(CONFIG.DEFAULT_BRANCH) < 0) branches.unshift(CONFIG.DEFAULT_BRANCH);

    return branches;

  } catch (error) {
    return [CONFIG.DEFAULT_BRANCH];
  }
}

function currentBranch_() {
  const branch = PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.CURRENT_BRANCH);
  return branch && isValidBranchName_(branch) ? branch : CONFIG.DEFAULT_BRANCH;
}

/** Branch names GitSheet accepts: a safe subset of Git's rules (they are used in API paths). */
function isValidBranchName_(name) {
  return typeof name === 'string' && name.length > 0 && name.length <= 100 &&
    /^[A-Za-z0-9._\/-]+$/.test(name) && !/(^[\/.-]|[\/.]$|\.\.|\/\/|\/\.|\.lock$|\.lock\/)/.test(name);
}

/** The repository's branch names, or null when GitHub is not configured for you. */
function remoteBranchNames_() {
  let cfg;
  try {
    cfg = getRemoteConfig_();
  } catch (error) {
    return null;
  }
  const res = githubRequest_('get', '/repos/' + cfg.owner + '/' + cfg.repo + '/branches?per_page=100', null, cfg.token);
  if (res.code !== 200) throw githubError_(res, 'listing branches');
  return (Array.isArray(res.body) ? res.body : [])
    .map(branch => (branch && typeof branch.name === 'string' ? branch.name : ''))
    .filter(isValidBranchName_);
}

/* ------------------------------------------------------------------ *
 * GitHub REST API
 * ------------------------------------------------------------------ */

/**
 * Accepts https://github.com/owner/repository (with .git or a path after it),
 * git@github.com:owner/repository.git or owner/repository.
 */
function parseRepoUrl_(repoUrl) {
  const text = String(repoUrl || '').trim()
    .replace(/^git@github\.com:/i, '')
    .replace(/^(?:https?:\/\/)?(?:www\.)?github\.com\//i, '')
    .replace(/[?#].*$/, '');
  const match = /^([A-Za-z0-9][A-Za-z0-9-]{0,38})\/([A-Za-z0-9._-]{1,100}?)(?:\.git)?(?:\/.*)?$/.exec(text);
  if (!match || match[2] === '.' || match[2] === '..') {
    throw new Error('Repository URL must look like https://github.com/owner/repository (or owner/repository)');
  }
  return {
    owner: match[1],
    repo: match[2],
    fullName: match[1] + '/' + match[2],
    url: 'https://github.com/' + match[1] + '/' + match[2]
  };
}

function tryParseRepoUrl_(repoUrl) {
  try {
    return parseRepoUrl_(repoUrl);
  } catch (error) {
    return null;
  }
}

function encodePath_(path) {
  return String(path).split('/').map(encodeURIComponent).join('/');
}

/**
 * A folder inside the repository: '' for the root, the cleaned path, or null when it is not
 * allowed (empty, "." or ".." parts would let the request leave the repository's folder).
 */
function normalizePrefix_(value) {
  const text = String(value === null || value === undefined ? '' : value).trim()
    .replace(/\\/g, '/').replace(/^\/+|\/+$/g, '').replace(/\/{2,}/g, '/');
  if (!text) return '';
  if (text.length > 200) return null;
  const valid = text.split('/').every(segment => segment.length <= 100 && segment.trim() === segment &&
    segment !== '.' && segment !== '..' && segment.toLowerCase() !== '.git' && !/[\u0000-\u001f\u007f]/.test(segment));
  return valid ? text : null;
}

function getToken_() {
  return PropertiesService.getUserProperties().getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN) || '';
}

/** GitHub tokens (github_pat_..., ghp_..., or 40 hex characters) use only these characters. */
function isPlausibleToken_(token) {
  return /^[A-Za-z0-9_.-]{20,255}$/.test(token);
}

function getRemoteConfig_() {
  cleanUpLegacyProperties_();
  const docProps = PropertiesService.getDocumentProperties();
  const repoUrl = docProps.getProperty(CONFIG.PROPERTIES.REPO_URL);
  const token = getToken_();

  if (!repoUrl) {
    throw new Error('No GitHub repository configured. Open Settings and enter a repository URL.');
  }
  if (!token) {
    throw new Error('No GitHub token saved for your account. Open Settings and enter a Personal Access Token with "Contents: read and write" on this repository.');
  }

  const parsed = parseRepoUrl_(repoUrl);
  const savedPrefix = docProps.getProperty(CONFIG.PROPERTIES.PATH_PREFIX) || '';
  const prefix = normalizePrefix_(savedPrefix);
  if (prefix === null) {
    throw new Error('The folder in Settings ("' + savedPrefix + '") is not a valid folder in the repository. Open Settings and correct it.');
  }

  return {
    owner: parsed.owner,
    repo: parsed.repo,
    fullName: parsed.fullName,
    url: parsed.url,
    token: token,
    prefix: prefix,
    branch: currentBranch_(),
    userName: docProps.getProperty(CONFIG.PROPERTIES.USER_NAME) || '',
    userEmail: docProps.getProperty(CONFIG.PROPERTIES.USER_EMAIL) || ''
  };
}

/** owner/repository, branch "x", folder "y" - used in confirmations and results. */
function describeTarget_(cfg) {
  return cfg.fullName + ', branch "' + cfg.branch + '", ' + (cfg.prefix ? 'folder "' + cfg.prefix + '"' : 'repository root');
}

function githubParams_(method, payload, token) {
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
  return options;
}

function githubResponse_(response) {
  const text = response.getContentText();
  let body = null;
  try { body = text ? JSON.parse(text) : null; } catch (e) { body = null; }
  const headers = {};
  const raw = response.getHeaders() || {};
  Object.keys(raw).forEach(key => { headers[key.toLowerCase()] = String(raw[key]); });
  return { code: response.getResponseCode(), body: body, text: text, headers: headers };
}

function githubRequest_(method, path, payload, token) {
  const response = UrlFetchApp.fetch(CONFIG.API_ROOT + path, githubParams_(method, payload, token));
  return githubResponse_(response);
}

/** Several requests in parallel batches: [{ method, path, payload }] -> responses in order. */
function githubRequestAll_(requests, token) {
  const results = [];
  for (let i = 0; i < requests.length; i += CONFIG.PARALLEL_REQUESTS) {
    const batch = requests.slice(i, i + CONFIG.PARALLEL_REQUESTS).map(request => {
      const params = githubParams_(request.method, request.payload, token);
      params.url = CONFIG.API_ROOT + request.path;
      return params;
    });
    UrlFetchApp.fetchAll(batch).forEach(response => results.push(githubResponse_(response)));
  }
  return results;
}

function githubError_(res, context) {
  let detail = (res.body && res.body.message) ? res.body.message : (res.text || '').slice(0, 200);
  const headers = res.headers || {};

  if (res.code === 401) detail = 'GitHub rejected the token (401 Unauthorized). It may have expired or been revoked: enter a new one in Settings. ' + detail;
  else if ((res.code === 403 || res.code === 429) && headers['x-ratelimit-remaining'] === '0') {
    const reset = Number(headers['x-ratelimit-reset']);
    detail = 'The GitHub API limit for your token is used up' +
      (reset ? '; try again after ' + Utilities.formatDate(new Date(reset * 1000), spreadsheetTimeZone_(), 'h:mm a') : '; try again later') + '. ' + detail;
  }
  else if (res.code === 403) detail = 'GitHub refused the request (403). This is usually a missing "Contents: read and write" permission or a rate limit. ' + detail;
  else if (res.code === 404) detail = 'Not found (404). Check the repository URL, the branch, and that the token can see this repository. ' + detail;
  else if (res.code === 409) detail = 'Conflict (409). The repository may be empty, or the file changed on GitHub since it was read. ' + detail;
  else if (res.code === 422) detail = 'GitHub rejected the content (422). ' + detail;
  else if (res.code >= 500) detail = 'GitHub is having problems (' + res.code + '). Try again in a few minutes. ' + detail;

  return new Error('GitHub error while ' + context + ': ' + detail);
}

function decodeBase64Content_(content) {
  return Utilities.newBlob(Utilities.base64Decode(String(content).replace(/\s/g, ''))).getDataAsString('UTF-8');
}

function isSha_(value) {
  return typeof value === 'string' && /^[0-9a-f]{40}$/.test(value);
}

function repoBase_(cfg) {
  return '/repos/' + cfg.owner + '/' + cfg.repo;
}

/**
 * The branch's latest commit and its root tree: { sha, tree }, { missing: true } when the branch
 * does not exist, or { empty: true } when the repository has no commits at all.
 */
function remoteHead_(cfg) {
  const ref = githubRequest_('get', repoBase_(cfg) + '/git/ref/heads/' + encodePath_(cfg.branch), null, cfg.token);
  if (ref.code === 409) return { empty: true };
  if (ref.code === 404) {
    const info = githubRequest_('get', repoBase_(cfg), null, cfg.token);
    if (info.code !== 200) throw githubError_(info, 'reading repository');
    return { missing: true, defaultBranch: info.body && info.body.default_branch };
  }
  if (ref.code !== 200) throw githubError_(ref, 'checking branch "' + cfg.branch + '"');
  const sha = ref.body && ref.body.object && ref.body.object.sha;
  if (!isSha_(sha)) throw new Error('GitHub sent an unexpected response for branch "' + cfg.branch + '". Please try again.');
  return { sha: sha, tree: commitTree_(cfg, sha) };
}

function commitTree_(cfg, commitSha) {
  const commit = githubRequest_('get', repoBase_(cfg) + '/git/commits/' + commitSha, null, cfg.token);
  if (commit.code !== 200) throw githubError_(commit, 'reading commit ' + commitSha.slice(0, 7));
  const tree = commit.body && commit.body.tree && commit.body.tree.sha;
  if (!isSha_(tree)) throw new Error('GitHub sent an unexpected response for a commit. Please try again.');
  return tree;
}

/**
 * The entries directly inside the configured folder of a tree: { name: { sha, type } }, or null
 * when the folder does not exist.
 */
function folderEntries_(cfg, rootTree) {
  const segments = cfg.prefix ? cfg.prefix.split('/') : [];
  let treeSha = rootTree;
  for (let i = 0; i <= segments.length; i++) {
    const res = githubRequest_('get', repoBase_(cfg) + '/git/trees/' + treeSha, null, cfg.token);
    if (res.code !== 200) throw githubError_(res, 'reading the repository folder');
    const entries = res.body && Array.isArray(res.body.tree) ? res.body.tree : [];
    if (i === segments.length) {
      const out = {};
      entries.forEach(entry => {
        if (entry && typeof entry.path === 'string' && isSha_(entry.sha)) out[entry.path] = { sha: entry.sha, type: entry.type };
      });
      return out;
    }
    const next = entries.filter(entry => entry && entry.type === 'tree' && entry.path === segments[i])[0];
    if (!next || !isSha_(next.sha)) return null;
    treeSha = next.sha;
  }
  return null;
}

/** GitHub's Git database API does not work on an empty repository: create a first commit. */
function initializeRepository_(cfg) {
  const readme = '# GitSheet data\n\nThis folder holds CSV copies of a Google Sheets spreadsheet, written by the GitSheet add-on ' +
    '(one file per sheet, plus ' + CONFIG.MANIFEST_FILE + ').\n';
  const res = githubRequest_('put', repoBase_(cfg) + '/contents/' + encodePath_(repoPath_(cfg, 'README.md')), {
    message: 'Create GitSheet folder',
    content: Utilities.base64Encode(readme, Utilities.Charset.UTF_8)
  }, cfg.token);
  if (res.code !== 200 && res.code !== 201) throw githubError_(res, 'creating the first commit in the empty repository');
}

/**
 * Where a push starts: the branch's latest commit or, when the branch does not exist yet, the
 * latest commit of the repository's default branch (the push then creates the branch, so nothing
 * changes on GitHub before the push is confirmed). An empty repository first gets a commit with a
 * README, because GitHub's Git database API needs one.
 */
function pushBase_(cfg) {
  let head = remoteHead_(cfg);
  if (head.empty) {
    initializeRepository_(cfg);
    head = remoteHead_(cfg);
    if (head.empty) throw new Error('The repository is empty and GitSheet could not create a first commit. Add a file on GitHub and try again.');
  }
  if (head.sha) return { head: head, createFrom: '' };

  const defaultBranch = head.defaultBranch;
  if (!defaultBranch) {
    throw new Error('Branch "' + cfg.branch + '" does not exist and the repository has no default branch to create it from. Create the branch on GitHub first.');
  }

  const baseRef = githubRequest_('get', repoBase_(cfg) + '/git/ref/heads/' + encodePath_(defaultBranch), null, cfg.token);
  const sha = baseRef.body && baseRef.body.object && baseRef.body.object.sha;
  if (baseRef.code !== 200 || !isSha_(sha)) {
    throw new Error('Branch "' + cfg.branch + '" does not exist and the default branch "' + defaultBranch +
      '" has no commits yet. Add at least one commit to the repository on GitHub first.');
  }

  return { head: { sha: sha, tree: commitTree_(cfg, sha) }, createFrom: defaultBranch };
}

function safeFileName_(sheetName) {
  const cleaned = String(sheetName).replace(/[^A-Za-z0-9._ -]+/g, '_').replace(/^\.+/, '_').trim();
  return (cleaned || 'sheet') + '.csv';
}

/** safeFileName_ plus a number for a second sheet whose name maps to the same file. */
function uniqueCsvFileName_(sheetName, used) {
  const base = safeFileName_(sheetName).replace(/\.csv$/, '');
  let name = base + '.csv';
  for (let n = 2; used[name.toLowerCase()]; n++) name = base + '-' + n + '.csv';
  used[name.toLowerCase()] = true;
  return name;
}

function repoPath_(cfg, fileName) {
  return cfg.prefix ? cfg.prefix + '/' + fileName : fileName;
}

/** Git's blob ID for a text, to skip files whose content GitHub already has. */
function gitBlobSha_(text) {
  const body = Utilities.newBlob(text || '').getBytes();
  const header = Utilities.newBlob('blob ' + body.length + '\u0000').getBytes();
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_1, header.concat(body));
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

/** Downloads blobs by SHA (any size, unlike the contents API's 1 MB). */
function readBlobs_(cfg, shas) {
  return githubRequestAll_(shas.map(sha => ({ method: 'get', path: repoBase_(cfg) + '/git/blobs/' + sha })), cfg.token)
    .map(res => {
      if (res.code !== 200) throw githubError_(res, 'downloading a file');
      const body = res.body || {};
      if (body.encoding === 'base64') return body.content ? decodeBase64Content_(body.content) : '';
      return String(body.content || '');
    });
}

/* ------------------------------------------------------------------ *
 * What this spreadsheet last pushed or pulled
 * ------------------------------------------------------------------ */

function syncKey_(cfg) {
  return (cfg.owner + '/' + cfg.repo).toLowerCase() + '|' + cfg.prefix;
}

function readSyncState_() {
  let state = null;
  try {
    state = JSON.parse(PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.SYNC_STATE) || '{}');
  } catch (error) {
    state = null;
  }
  return state && typeof state === 'object' && !Array.isArray(state) ? state : {};
}

/** Remembers the commit this spreadsheet last pushed or pulled for the repository folder. */
function recordSync_(cfg, sha) {
  const state = readSyncState_();
  state[syncKey_(cfg)] = { sha: sha, at: new Date().toISOString() };
  const keys = Object.keys(state).sort((a, b) => String(state[b].at).localeCompare(String(state[a].at)));
  keys.slice(20).forEach(key => { delete state[key]; });
  PropertiesService.getDocumentProperties().setProperty(CONFIG.PROPERTIES.SYNC_STATE, JSON.stringify(state));
}

function lastSyncSha_(cfg) {
  const entry = readSyncState_()[syncKey_(cfg)];
  return entry && isSha_(entry.sha) ? entry.sha : '';
}

/**
 * Files a push would replace although somebody changed them on GitHub after this spreadsheet last
 * pushed or pulled them. { files, known: false } when there is no usable record of that.
 */
function remoteConflicts_(cfg, head, folder, changes) {
  const existing = changes.filter(file => folder[file.path]);
  if (!existing.length) return { files: [], known: true };
  const last = lastSyncSha_(cfg);
  if (last && last === head.sha) return { files: [], known: true };

  let before = null;
  if (last) {
    const commit = githubRequest_('get', repoBase_(cfg) + '/git/commits/' + last, null, cfg.token);
    const tree = commit.body && commit.body.tree && commit.body.tree.sha;
    if (commit.code === 200 && isSha_(tree)) before = folderEntries_(cfg, tree) || {};
    else if (commit.code !== 404 && commit.code !== 422) throw githubError_(commit, 'reading the commit you last pushed or pulled');
  }
  if (!before) return { files: existing.map(file => file.path), known: false };

  return {
    files: existing.filter(file => !before[file.path] || before[file.path].sha !== folder[file.path].sha).map(file => file.path),
    known: true
  };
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
 * True for text that Sheets would turn into something else when it is typed (or pulled) into a
 * cell: a formula, number, percentage, date, time or boolean. Such text gets a leading apostrophe
 * in the CSV, exactly as you would type it in Sheets, so it comes back as the same text.
 */
function needsTextMarker_(text) {
  const trimmed = text.trim();
  if (!trimmed) return false;
  if (/^\s*[=+\-@']/.test(text)) return true;
  if (/^(true|false)$/i.test(trimmed)) return true;
  if (/^[-+]?[$€£¥₦]?\s*[-+]?(\d[\d,]*(\.\d*)?|\.\d+)(e[-+]?\d+)?\s*%?$/i.test(trimmed)) return true;
  if (/^\d{1,4}[\/.-]\d{1,2}([\/.-]\d{1,4})?(\s+\d{1,2}:\d{2}(:\d{2})?(\s*[ap]m)?)?$/i.test(trimmed)) return true;
  if (/^\d{1,2}:\d{2}(:\d{2})?(\s*[ap]m)?$/i.test(trimmed)) return true;
  const month = '(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\\.?';
  return new RegExp('^(\\d{1,2}\\s+' + month + '(,?\\s+\\d{2,4})?|' + month + '\\s+\\d{1,4}(,?\\s+\\d{2,4})?)$', 'i').test(trimmed);
}

/**
 * One sheet as CSV text: displayed values, so this is what the user sees rather than raw serial
 * dates. Text that Sheets would read as something else is marked with a leading apostrophe.
 */
function sheetToCsv_(sheet) {
  const rows = sheet.getLastRow();
  const cols = sheet.getLastColumn();
  if (rows === 0 || cols === 0) return '';

  const range = sheet.getRange(1, 1, rows, cols);
  const display = range.getDisplayValues();
  const values = range.getValues();
  return display.map((row, r) => row.map((text, c) =>
    toCsvCell_(typeof values[r][c] === 'string' && needsTextMarker_(text) ? "'" + text : text)
  ).join(',')).join('\n');
}

/**
 * The sheets Push sends: [] in Settings means every sheet except the "(GitSheet)" copies that
 * Restore and Pull made (they are pushed only when chosen in Settings).
 */
function readPushSheets_() {
  try {
    const names = JSON.parse(PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.PUSH_SHEETS) || '[]');
    return Array.isArray(names) ? names.map(String) : [];
  } catch (error) {
    return [];
  }
}

function sheetsToPush_(ss) {
  const chosen = readPushSheets_();
  const sheets = ss.getSheets().filter(sheet => !isInternalSheet_(sheet.getName()));
  if (!chosen.length) {
    const registry = readOwnedSheets_();
    return sheets.filter(sheet => !isGitSheetCopy_(sheet, registry));
  }
  const picked = sheets.filter(sheet => chosen.indexOf(sheet.getName()) >= 0);
  if (!picked.length) {
    throw new Error('None of the sheets chosen in Settings exist any more (' + chosen.join(', ') + '). Open Settings and choose the sheets to push.');
  }
  return picked;
}

/**
 * The CSV files for the sheets to push: [{ sheet, file, content }].
 */
function buildCsvFiles_(ss) {
  const used = {};
  return sheetsToPush_(ss).map(sheet => ({
    sheet: sheet.getName(),
    file: uniqueCsvFileName_(sheet.getName(), used),
    content: sheetToCsv_(sheet)
  }));
}

/**
 * RFC 4180 CSV parser (quoted fields may contain commas, quotes and line breaks).
 */
function parseCsv_(text) {
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  const input = String(text || '');
  for (let i = 0; i < input.length; i++) {
    const ch = input[i];
    if (quoted) {
      if (ch === '"') {
        if (input[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          quoted = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"' && field === '') {
      quoted = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && input[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

const SAFE_SIGNED_NUMBER_RE = /^\s*[-+]\s*[$€£¥₦]?\s*(?:\d[\d,.\s]*|\.\d+)(?:[eE][-+]?\d+)?\s*%?\s*$/;

/**
 * A downloaded CSV value, made safe to write: text starting with =, +, - or @ (after any
 * spaces) would run as a formula, so it is written as literal text. Signed numbers such as -5 or
 * -$1,200.00 stay numbers, and values that already start with an apostrophe are literal text.
 */
function guardCsvValue_(value) {
  const text = String(value);
  if (text.charAt(0) === "'") return text;
  if (/^\s*[=@]/.test(text)) return "'" + text;
  if (/^\s*[-+]/.test(text) && !SAFE_SIGNED_NUMBER_RE.test(text)) return "'" + text;
  return text;
}

/* ------------------------------------------------------------------ *
 * Push / pull
 * ------------------------------------------------------------------ */

/**
 * Pushes the sheets (all, or the ones chosen in Settings) to the configured GitHub repository as
 * CSV files, in one commit. When files changed on GitHub since this spreadsheet last pushed or
 * pulled, nothing is pushed and needsConfirmation is returned unless options.overwrite is true.
 */
function pushToRemote(commitMessage, options) {
  const overwrite = !!(options && options.overwrite === true);
  return withDocumentLock_(() => {
    const cfg = getRemoteConfig_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const csvFiles = buildCsvFiles_(ss);

    if (csvFiles.length === 0) {
      throw new Error('There are no sheets to push. The "(GitSheet)" copies made by Restore and Pull are only pushed when you choose them in Settings.');
    }

    const message = cleanText_(commitMessage).slice(0, CONFIG.MAX_MESSAGE_LENGTH) ||
      ('GitSheet: update from "' + ss.getName() + '"');

    // No timestamp in the manifest: it must be byte-stable so an unchanged push
    // does not create a commit purely because the manifest was rewritten.
    const manifest = {
      generatedBy: 'GitSheet',
      spreadsheetName: ss.getName(),
      sheets: csvFiles.map(file => ({ sheet: file.sheet, file: file.file }))
    };
    const desired = csvFiles.map(file => ({ path: file.file, content: file.content }))
      .concat([{ path: CONFIG.MANIFEST_FILE, content: JSON.stringify(manifest, null, 2) }]);
    desired.forEach(file => { file.sha = gitBlobSha_(file.content); });

    const base = pushBase_(cfg);
    const head = base.head;
    const folder = folderEntries_(cfg, head.tree) || {};
    desired.forEach(file => {
      if (folder[file.path] && folder[file.path].type !== 'blob') {
        throw new Error(repoPath_(cfg, file.path) + ' is a folder on GitHub, not a file. Rename it on GitHub or choose another folder in Settings.');
      }
    });
    const changes = desired.filter(file => !folder[file.path] || folder[file.path].sha !== file.sha);
    const files = desired.map(file => ({
      path: repoPath_(cfg, file.path),
      action: !folder[file.path] ? 'created' : (folder[file.path].sha === file.sha ? 'unchanged' : 'updated')
    }));

    if (changes.length && !overwrite) {
      const conflicts = remoteConflicts_(cfg, head, folder, changes);
      if (conflicts.files.length) {
        return {
          success: false,
          needsConfirmation: true,
          error: (conflicts.known
            ? 'Someone changed these files on GitHub (' + describeTarget_(cfg) + ') since this spreadsheet last pushed or pulled: '
            : 'These files already exist on GitHub (' + describeTarget_(cfg) + ') with different content, and GitSheet has no record of this spreadsheet pushing or pulling them: ') +
            conflicts.files.join(', ') + '. Pushing replaces them with this spreadsheet\'s data; the old versions stay in the GitHub history. ' +
            'To look at them first, Pull: it writes into separate sheets and does not overwrite yours.',
          files: conflicts.files
        };
      }
    }

    let commitSha = head.sha;
    if (changes.length) {
      const uploads = githubRequestAll_(changes.map(file => ({
        method: 'post',
        path: repoBase_(cfg) + '/git/blobs',
        payload: { content: Utilities.base64Encode(file.content, Utilities.Charset.UTF_8), encoding: 'base64' }
      })), cfg.token);
      uploads.forEach((res, index) => {
        if (res.code !== 201 || !isSha_(res.body && res.body.sha)) throw githubError_(res, 'uploading ' + changes[index].path);
        changes[index].uploaded = res.body.sha;
      });

      const tree = githubRequest_('post', repoBase_(cfg) + '/git/trees', {
        base_tree: head.tree,
        tree: changes.map(file => ({ path: repoPath_(cfg, file.path), mode: '100644', type: 'blob', sha: file.uploaded }))
      }, cfg.token);
      if (tree.code !== 201 || !isSha_(tree.body && tree.body.sha)) throw githubError_(tree, 'saving the files');

      const commitBody = { message: message, tree: tree.body.sha, parents: [head.sha] };
      if (cfg.userName && cfg.userEmail) {
        commitBody.author = { name: cfg.userName, email: cfg.userEmail };
        commitBody.committer = { name: cfg.userName, email: cfg.userEmail };
      }
      const commit = githubRequest_('post', repoBase_(cfg) + '/git/commits', commitBody, cfg.token);
      if (commit.code !== 201 || !isSha_(commit.body && commit.body.sha)) throw githubError_(commit, 'creating the commit');
      commitSha = commit.body.sha;
    }

    if (base.createFrom) {
      const created = githubRequest_('post', repoBase_(cfg) + '/git/refs',
        { ref: 'refs/heads/' + cfg.branch, sha: commitSha }, cfg.token);
      if (created.code === 422) {
        throw new Error('Branch "' + cfg.branch + '" was created on GitHub while GitSheet was pushing, so nothing was changed. Push again.');
      }
      if (created.code !== 201) throw githubError_(created, 'creating branch "' + cfg.branch + '"');
    } else if (changes.length) {
      // force:false - GitHub refuses the update if someone pushed in the meantime.
      const update = githubRequest_('patch', repoBase_(cfg) + '/git/refs/heads/' + encodePath_(cfg.branch),
        { sha: commitSha, force: false }, cfg.token);
      if (update.code === 422) {
        throw new Error('Someone pushed to "' + cfg.branch + '" on GitHub while GitSheet was pushing, so nothing was changed. Push again.');
      }
      if (update.code !== 200) throw githubError_(update, 'moving branch "' + cfg.branch + '"');
    }

    recordSync_(cfg, commitSha);
    const now = new Date().toISOString();
    PropertiesService.getDocumentProperties().setProperty(CONFIG.PROPERTIES.LAST_PUSH, now);

    const created = files.filter(f => f.action === 'created').length;
    const updated = files.filter(f => f.action === 'updated').length;
    const unchanged = files.filter(f => f.action === 'unchanged').length;

    let summary = 'Pushed to ' + cfg.fullName + ' on branch ' + cfg.branch + ': ' +
      created + ' created, ' + updated + ' updated, ' + unchanged + ' already up to date.';
    if (changes.length) summary += ' Commit ' + commitSha.slice(0, 7) + '.';
    if (base.createFrom) summary += ' Branch ' + cfg.branch + ' was created from ' + base.createFrom + '.';

    return {
      success: true,
      message: summary,
      files: files,
      timestamp: now,
      commitUrl: changes.length ? cfg.url + '/commit/' + commitSha : ''
    };
  });
}

/**
 * Loads the CSV files stored in the repository into the spreadsheet. Only the files listed in
 * GitSheet's manifest are loaded when there is one. Each file is written into a sheet GitSheet
 * created (see targetSheet_), so your own sheets are never overwritten; a local snapshot is taken
 * first.
 */
function pullFromRemote() {
  return withDocumentLock_(() => {
    const cfg = getRemoteConfig_();
    const where = (cfg.prefix || 'the repository root') + ' on branch ' + cfg.branch;
    const head = remoteHead_(cfg);

    if (head.empty) throw new Error('Nothing to pull: the repository ' + cfg.fullName + ' is empty.');
    if (head.missing) throw new Error('Nothing to pull: branch ' + cfg.branch + ' does not exist on GitHub.');

    const folder = folderEntries_(cfg, head.tree);
    if (!folder) throw new Error('Nothing to pull: ' + where + ' does not exist.');

    const csvNames = Object.keys(folder).filter(name => folder[name].type === 'blob' && /\.csv$/i.test(name)).sort();
    if (csvNames.length === 0) {
      throw new Error('No .csv files found in ' + where + '.');
    }

    // Map file names back to sheet names when GitSheet wrote the manifest: then only its files are
    // loaded (others in the folder, for example of sheets that were renamed, are skipped).
    let plan = null;
    if (folder[CONFIG.MANIFEST_FILE] && folder[CONFIG.MANIFEST_FILE].type === 'blob') {
      const manifestText = readBlobs_(cfg, [folder[CONFIG.MANIFEST_FILE].sha])[0];
      try {
        const manifest = JSON.parse(manifestText);
        const listed = manifest && Array.isArray(manifest.sheets) ? manifest.sheets : [];
        const seenFiles = {};
        plan = [];
        listed.forEach(entry => {
          const file = entry && typeof entry.file === 'string' ? entry.file : '';
          if (!file || csvNames.indexOf(file) < 0 || seenFiles[file]) return;
          seenFiles[file] = true;
          plan.push({ file: file, sheet: cleanSheetName_(entry.sheet) || file.replace(/\.csv$/i, '') });
        });
        if (!plan.length) plan = null;
      } catch (e) {
        plan = null; // Unreadable manifest - fall back to file names.
      }
    }
    if (!plan) plan = csvNames.map(name => ({ file: name, sheet: name.replace(/\.csv$/i, '') }));

    // Two entries for the same sheet name would overwrite each other: keep the first.
    const seenSheets = {};
    const duplicates = [];
    plan = plan.filter(item => {
      const key = cleanSheetName_(item.sheet).toLowerCase() || 'sheet';
      if (seenSheets[key]) {
        duplicates.push(item.file);
        return false;
      }
      seenSheets[key] = true;
      return true;
    });
    const skipped = csvNames.filter(name => !plan.some(item => item.file === name) && duplicates.indexOf(name) < 0);

    const texts = readBlobs_(cfg, plan.map(item => folder[item.file].sha));

    // Safety net before changing anything.
    const backup = {
      id: Utilities.getUuid(),
      message: 'Auto-snapshot before pulling from ' + cfg.fullName + '@' + cfg.branch,
      timestamp: new Date().toISOString(),
      author: cfg.userName || 'GitSheet',
      branch: cfg.branch
    };
    storeSnapshot_(backup, buildSnapshot_());

    const placed = placeSheets_(plan.map((item, index) => ({
      name: item.sheet,
      grid: parseCsv_(texts[index]).map(row => row.map(guardCsvValue_))
    })));

    recordSync_(cfg, head.sha);
    const now = new Date().toISOString();
    PropertiesService.getDocumentProperties().setProperty(CONFIG.PROPERTIES.LAST_PULL, now);

    let message = 'Pulled ' + placed.length + ' CSV file(s) from ' + cfg.fullName + '@' + cfg.branch +
      ' into: ' + placed.map(p => p.sheet).join(', ') + '.' + copiesNote_(placed);
    if (skipped.length) message += ' Not listed in ' + CONFIG.MANIFEST_FILE + ', so not loaded: ' + skipped.join(', ') + '.';
    if (duplicates.length) message += ' Not loaded because an earlier file goes into the same sheet: ' + duplicates.join(', ') + '.';
    message += ' CSV carries text only, so formulas and formatting were not restored. ' +
      'A snapshot of the previous state was saved first.';

    return {
      success: true,
      message: message,
      sheets: placed.map(p => p.sheet),
      skipped: skipped.concat(duplicates),
      timestamp: now
    };
  });
}

/** "all 3 sheets" or "the sheets Budget, Notes" - the sheets a push would send. */
function describePushSheets_(ss) {
  const sheets = sheetsToPush_(ss).map(sheet => sheet.getName());
  if (readPushSheets_().length) return 'the sheets ' + sheets.join(', ');
  return 'all ' + sheets.length + ' sheet(s)' + (gitSheetCopyNames_(ss).length ? ' (not the "(GitSheet)" copies)' : '');
}

/**
 * Menu wrappers - these show a dialog rather than returning to a sidebar.
 */
function pushToRemoteFromMenu() {
  const ui = SpreadsheetApp.getUi();
  let target;
  let sheets;
  try {
    const cfg = getRemoteConfig_();
    target = describeTarget_(cfg);
    sheets = describePushSheets_(SpreadsheetApp.getActiveSpreadsheet());
  } catch (error) {
    ui.alert('Push Failed', error.message || error.toString(), ui.ButtonSet.OK);
    return { cancelled: true };
  }

  const confirmed = ui.alert('Push to GitHub',
    'Push ' + sheets + ' as CSV files to ' + target + '?\n\n' +
    'The CSV files there are replaced with this spreadsheet\'s displayed values, in one commit.',
    ui.ButtonSet.YES_NO);
  if (confirmed !== ui.Button.YES) return { cancelled: true };

  let result = pushToRemote();
  if (result.needsConfirmation) {
    const again = ui.alert('Push to GitHub', result.error + '\n\nPush anyway?', ui.ButtonSet.YES_NO);
    if (again !== ui.Button.YES) return { cancelled: true };
    result = pushToRemote(null, { overwrite: true });
  }
  ui.alert(result.success ? 'Push Complete' : 'Push Failed', result.success ? result.message : result.error, ui.ButtonSet.OK);
  return result;
}

function pullFromRemoteFromMenu() {
  const ui = SpreadsheetApp.getUi();
  let target;
  try {
    target = describeTarget_(getRemoteConfig_());
  } catch (error) {
    ui.alert('Pull Failed', error.message || error.toString(), ui.ButtonSet.OK);
    return { cancelled: true };
  }

  const confirmed = ui.alert('Pull from GitHub',
    'This loads the CSV files from ' + target + ' into this spreadsheet. ' +
    'GitSheet only overwrites sheets it created: where one of your own sheets has the same name, the data ' +
    'goes into a separate "<name> (GitSheet)" sheet. Formulas and formatting are not part of the CSV files. ' +
    'A snapshot is saved first.\n\nContinue?',
    ui.ButtonSet.YES_NO);

  if (confirmed !== ui.Button.YES) return { cancelled: true };

  const result = pullFromRemote();
  ui.alert(result.success ? 'Pull Complete' : 'Pull Failed', result.success ? result.message : result.error, ui.ButtonSet.OK);
  return result;
}

/**
 * Verifies a repository URL and token against GitHub: the ones typed in Settings when given
 * (nothing is saved), otherwise the saved ones.
 */
function testGithubConnection(settings) {
  try {
    cleanUpLegacyProperties_();
    const form = settings && typeof settings === 'object' ? settings : {};
    const typedRepo = cleanText_(form.repoUrl);
    const savedRepo = PropertiesService.getDocumentProperties().getProperty(CONFIG.PROPERTIES.REPO_URL);
    if (!typedRepo && !savedRepo) {
      throw new Error('No GitHub repository configured. Open Settings and enter a repository URL.');
    }
    const repo = parseRepoUrl_(typedRepo || savedRepo);

    const typedToken = cleanText_(form.githubToken);
    if (typedToken && !isPlausibleToken_(typedToken)) throw new Error(tokenFormatMessage_());
    const token = typedToken || getToken_();
    if (!token) {
      throw new Error('No GitHub token saved for your account. Enter a Personal Access Token with "Contents: read and write" on this repository.');
    }

    const res = githubRequest_('get', '/repos/' + repo.owner + '/' + repo.repo, null, token);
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

function tokenFormatMessage_() {
  return 'That does not look like a GitHub personal access token (it starts with github_pat_ or ghp_ and has no spaces). Paste the whole token again.';
}

/**
 * Saves configuration. The token goes to User Properties so other editors of
 * this spreadsheet cannot read it. Everything is checked before anything is saved.
 */
function saveSettings(settings) {
  try {
    if (!settings || typeof settings !== 'object') throw new Error('No settings were received.');
    cleanUpLegacyProperties_();
    const docProps = PropertiesService.getDocumentProperties();
    const shared = {};
    let removeRepo = false;

    if (settings.repoUrl !== undefined) {
      const repoUrl = cleanText_(settings.repoUrl);
      if (repoUrl) {
        shared[CONFIG.PROPERTIES.REPO_URL] = parseRepoUrl_(repoUrl).url; // throws on a malformed URL
      } else {
        removeRepo = true;
      }
    }
    if (settings.userName !== undefined || settings.userEmail !== undefined) {
      const userName = settings.userName !== undefined ? cleanText_(settings.userName) : (docProps.getProperty(CONFIG.PROPERTIES.USER_NAME) || '');
      const userEmail = settings.userEmail !== undefined ? cleanText_(settings.userEmail) : (docProps.getProperty(CONFIG.PROPERTIES.USER_EMAIL) || '');
      if (!userName !== !userEmail) throw new Error('Set both the author name and email, or leave both empty');
      if (userName.length > 100) throw new Error('The author name is too long (at most 100 characters).');
      if (userEmail && !/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(userEmail)) throw new Error('Enter a valid author email address, or leave both author fields empty.');
      shared[CONFIG.PROPERTIES.USER_NAME] = userName;
      shared[CONFIG.PROPERTIES.USER_EMAIL] = userEmail;
    }
    if (settings.pathPrefix !== undefined) {
      const prefix = normalizePrefix_(settings.pathPrefix);
      if (prefix === null) {
        throw new Error('The folder can contain sub-folders separated by "/" (for example data/sheets), but no "." or ".." parts. Leave it empty to use the repository root.');
      }
      shared[CONFIG.PROPERTIES.PATH_PREFIX] = prefix;
    }
    if (settings.pushSheets !== undefined) {
      if (!Array.isArray(settings.pushSheets)) throw new Error('Choose the sheets to push.');
      const names = [];
      settings.pushSheets.forEach(name => {
        const text = String(name);
        if (text && names.indexOf(text) < 0) names.push(text);
      });
      const json = JSON.stringify(names);
      if (json.length > 8000) throw new Error('Too many sheets chosen; choose "All sheets" instead.');
      shared[CONFIG.PROPERTIES.PUSH_SHEETS] = json;
    }

    const token = cleanText_(settings.githubToken);
    if (token && !isPlausibleToken_(token)) throw new Error(tokenFormatMessage_());

    if (Object.keys(shared).length) docProps.setProperties(shared);
    if (removeRepo) docProps.deleteProperty(CONFIG.PROPERTIES.REPO_URL);

    const userProps = PropertiesService.getUserProperties();
    if (token) {
      userProps.setProperty(CONFIG.PROPERTIES.GITHUB_TOKEN, token);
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
    cleanUpLegacyProperties_();
    const docProps = PropertiesService.getDocumentProperties();
    const token = getToken_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets().filter(sheet => !isInternalSheet_(sheet.getName()));

    return {
      repoUrl: docProps.getProperty(CONFIG.PROPERTIES.REPO_URL) || '',
      userName: docProps.getProperty(CONFIG.PROPERTIES.USER_NAME) || '',
      userEmail: docProps.getProperty(CONFIG.PROPERTIES.USER_EMAIL) || '',
      pathPrefix: docProps.getProperty(CONFIG.PROPERTIES.PATH_PREFIX) || '',
      pushSheets: readPushSheets_(),
      allSheets: sheets.map(sheet => sheet.getName()),
      copySheets: gitSheetCopyNames_(ss),
      hasGithubToken: !!token,
      // Only the last four characters ever leave the server.
      tokenHint: token ? 'ends with ' + token.slice(-4) : ''
    };

  } catch (error) {
    return { repoUrl: '', userName: '', userEmail: '', pathPrefix: '', pushSheets: [], allSheets: [], copySheets: [], hasGithubToken: false, tokenHint: '', error: error.message || error.toString() };
  }
}

/* ------------------------------------------------------------------ *
 * Shared helpers
 * ------------------------------------------------------------------ */

function cleanText_(value) {
  return value === null || value === undefined ? '' : String(value).trim();
}

/**
 * Runs a change under the document lock, so two people cannot write snapshots or push from the
 * same spreadsheet at the same time, and returns { success: false, error } on failure.
 */
function withDocumentLock_(callback) {
  const lock = LockService.getDocumentLock();
  let locked = false;
  try {
    if (lock) {
      locked = lock.tryLock(30000);
      if (!locked) throw new Error('Another GitSheet action is running in this spreadsheet. Try again in a moment.');
    }
    return callback();
  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  } finally {
    if (locked) lock.releaseLock();
  }
}

/**
 * The time zone the user sees in this spreadsheet. The script zone is only a fallback where there
 * is no active spreadsheet.
 */
function spreadsheetTimeZone_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getSpreadsheetTimeZone();
  } catch (error) {
    // no active spreadsheet; fall back below
  }
  return Session.getScriptTimeZone();
}

/** An ISO timestamp as "yyyy-MM-dd HH:mm" in the spreadsheet's time zone. */
function formatTimestamp_(iso, timeZone) {
  if (!iso) return '';
  const date = new Date(iso);
  if (isNaN(date.getTime())) return '';
  return Utilities.formatDate(date, timeZone, 'yyyy-MM-dd HH:mm');
}
