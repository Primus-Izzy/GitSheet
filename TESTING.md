# GitSheet test report

Version 1.1.0, tested 2026-12-08.

This version starts from the owner's latest code (August 2026, internally "2.0.0": local snapshots in hidden
sheets plus CSV push and pull through the GitHub REST API) and adds what was still missing from our January
review. Line numbers marked **owner** refer to the owner's files (`Code.gs`, `sidebar.html`, `settings.html`);
our January bug numbers refer to the previous version of this report.

## How it was tested

| Suite | Command | Result |
|---|---|---|
| Static checks (syntax, sidebar/server wiring, menu handlers, Apps Script API typecheck, manifest scopes, XSS heuristics) | `npm run check` | 0 errors, 0 warnings |
| Static + runtime smoke + unit tests | `npm test` | 45 tests, 45 pass, 0 fail |
| Browser tests (headless Chromium) | `npm run test:ui` | 6 tests, 6 pass, 0 fail |
| The owner's checkers (`wiring`, `callgraph`, `apisig`, `honesty`, `scopes`, `addon`, `tz`, `stub`, `dead`, `xss`, `run`, `idtest`, `crud`, `formula`, `silent`, `blast`, `undo`, `preview`, `locale`, `finance`, `logic`, `injection`, `smoke`, `ux`) | `node <checker>.js <root> GitSheet` | 0 findings (details below) |

- `test/fake-github.mjs` is an in-memory GitHub REST API with the endpoints GitSheet calls: repository info
  (with permission flags, and a read-only mode), branches, refs with fast-forward checks, the Git database API
  (blobs with real Git blob IDs, trees, commits with author and committer) and the contents API that creates the
  first commit of an empty repository. Requests without the right token get 401. It is passed to the gas-mock
  runtime with its `fetch` option; `setUp()` saves the settings the way the Settings dialog does.
- `test/smoke.test.mjs` and `test/static.test.mjs` (shared) load the code, build the menu in `AuthMode.NONE`
  and `FULL`, and run every menu item; `test-ui/ui.test.mjs` (shared) clicks through the sidebar and Settings.

## Decisions

These change or go beyond the owner's version; each one can be revisited.

1. **Restore and Pull write only into sheets GitSheet created.** The owner's version overwrote the sheet with the
   stored name. Where one of your sheets has that name, the data now goes into a `<name> (GitSheet)` sheet next
   to it, and restoring or pulling again refreshes the same sheet (new bug 4).
2. **An "all sheets" push leaves out the `(GitSheet)` copies**, so a pull followed by a push does not add
   a CSV file for `Budget (GitSheet)` to the repository. Choose them in Settings to push them; the sidebar and menu
   confirmations say when copies are left out.
3. **The 1.0 shared token is deleted, not migrated** (the owner's decision, kept): every editor could read it, so
   each person enters their own token, which is kept in their user properties.
4. **Push is one commit through the Git data API** (blobs, tree, commit, then a branch update that is refused if
   someone pushed in the meantime) instead of one Contents API commit per file, and it asks again when the files
   were changed on GitHub since this spreadsheet last pushed or pulled them. After a pull, the pulled version
   counts as seen: the next push replaces it without asking (new bugs 9-10).
5. **Merge is not ported** (the owner removed it from the claims).
6. **`hasUncommittedChanges` and `getSpreadsheetAsCSV` are private** (any page could call the second one and
   receive every sheet).
7. **Scopes**: none is restricted (`spreadsheets.currentonly`, `script.container.ui`, `script.external_request`).

## Our January bugs: already fixed in the owner's version

| # | January bug | Owner's fix | Decision |
|---|---|---|---|
| 1, 2 | Push and Pull were simulated | Real GitHub calls with UrlFetchApp | Kept the real sync; Push now uses the Git database API (see new bug 10) |
| 3 | Revert restored nothing | Snapshots of values and formulas in hidden sheets, restored exactly | Kept; Restore now writes into sheets GitSheet manages (new bug 4) |
| 4 | Commits in one 9 KB document property | Hidden-sheet store, chunked, MD5 digest, 20 kept, 2,000,000-character limit | Kept, with chunks stored as text (new bug 1) |
| 5 | Token in document properties | Token in user properties; the old property is deleted, not migrated | Kept the owner's decision (each person enters their own token); the clean-up now also runs on every entry point (new bug 23) |
| 6 | Change detection called a method that does not exist | Digest comparison with a cell limit | Kept; the status no longer creates the hidden sheets (new bug 24) |
| 8 | Branches were only names | Branch names are GitHub branches; Push creates a missing branch from the default branch | Kept; the GitHub branches are now listed too, and the branch is created at the end of a push |
| 9 | Help promised Merge | Merge removed from the claims ("No merge") | Kept the owner's decision; our merge was not ported |
| 10 | `createAddonMenu('GitSheet')` | `createAddonMenu()` | Kept |
| 13 | Unescaped repository, branch and messages in the sidebar | `escapeHtml` everywhere | Kept; results are now inserted as text |
| 14 | Settings messages unescaped, load failure only logged | Messages escaped | Load failure still only logged (owner `settings.html:256-258`): now shown in the dialog |
| 16 | Settings validated only in the browser | Repository URL checked on the server | Author name/email pairing, email, folder and token still unchecked: fixed (new bugs 8, 15, 16) |

## Our January bugs still present in the owner's version (fixed here)

| # | Where (owner) | Symptom | Fix |
|---|---|---|---|
| 7 | `Code.gs:829-830`, `:948` | CSV holds displayed text, so text such as `00123`, `TRUE` or `1/2` came back from a pull as a number, boolean or date. | Push marks such text with a leading apostrophe (as you would type it in Sheets); Pull keeps the apostrophe, so the same text comes back. Displayed values and "CSV is lossy" stay as the owner designed. |
| 11 | `Code.gs:469`; `sidebar.html:449-452, 541, 600` | Quick Commit's message used the server's `toLocaleString()` (menu) or the browser's (sidebar); history dates used the browser's time zone. | Messages and dates are formatted on the server in the spreadsheet's time zone (`yyyy-MM-dd HH:mm`). |
| 12 | `Code.gs:790-792` | Only a committer was sent to GitHub. | Kept the owner's free-text snapshot author; with a name and email in Settings, GitHub gets them as author and committer. |
| 15 | `sidebar.html:632, 680, 750`; `settings.html:317` | Browser `confirm()` and `alert()` dialogs. | Confirmations and messages appear inside the sidebar and dialog; removing the token takes a second click. |

## New bugs found in the owner's version (fixed)

| # | Where (owner) | Symptom | Fix |
|---|---|---|---|
| 1 | `Code.gs:236-242` | Snapshot chunks were written as plain values. A chunk is cut at an arbitrary point, so one starting with `=` became a formula and one such as `00` a number; the digest then failed and the snapshot could never be restored. | Chunks and IDs are written as literal text. |
| 2 | `Code.gs:244-254` | The commit message and author were written as plain values: `=HYPERLINK(...)` became a live formula in the store. | Written as literal text; messages up to 1,000 characters, authors up to 100. |
| 3 | `Code.gs:544-548` | Restore wrote text back as typed: `=abc` text became a formula, `00123` a number. | Text cells are restored as literal text; formulas from the snapshot stay formulas. |
| 4 | `Code.gs:531-541`, `:947-966` | Restore and Pull cleared and overwrote any sheet with a stored name, including your own. | GitSheet only overwrites sheets it created (remembered by sheet ID and the name it gave them). Where one of your sheets has the name, the data goes into `<name> (GitSheet)`; a sheet that no longer exists is created again; a renamed GitSheet sheet becomes yours. |
| 5 | `Code.gs:913-950` | A sheet name in the repository's manifest was trusted: `_GitSheet_Blobs` made Pull clear the snapshot store, including the backup it had just taken. | Store names (in any case) always go into a copy. |
| 6 | `Code.gs:907` | Pull loaded every CSV in the folder, so the file of a renamed or removed sheet came back as a sheet. | With a manifest, only its files are loaded and the others are named in the message; two files for one sheet are reported, not written over each other. |
| 7 | `Code.gs:948-964` | Pulled CSV values starting with `=`, `+`, `-` or `@` became live formulas (an edited CSV could add `=IMPORTXML(...)`). | Written as literal text; signed numbers such as `-5` stay numbers. |
| 8 | `Code.gs:662-663`, `:1063`, `:638` | The folder was only trimmed of slashes, so `../../user` sent the token to other GitHub API paths; repository names `.` and `..` were accepted. | Folders with empty, `.`, `..` or `.git` parts are refused when saving and checked again before every request; `.` and `..` repositories are refused. |
| 9 | `Code.gs:777-798` | Push read each file's current SHA right before writing, so changes made on GitHub were overwritten silently (the README promised a 409). | GitSheet remembers the commit it last pushed or pulled for each repository folder; files changed on GitHub since then (or different files it has no record of) are named and Push asks first. The branch update is fast-forward only. |
| 10 | `Code.gs:864-870` | One commit per file: a failure half way left GitHub with some sheets updated, and every push made N+1 commits. | All files in one commit (blobs, tree, commit, then the branch). |
| 11 | `Code.gs:744-747`, `:865` | Sheets whose names map to the same file name (`Costs (EUR)`, `Costs [EUR]`) overwrote each other. | The second file gets `-2`. |
| 12 | `Code.gs:991-995`; `sidebar.html:656-675` | Push (menu and sidebar) sent everything without asking. | Both ask first, naming the sheets, repository, branch and folder. |
| 13 | `Code.gs:73` | `setWidth(400)` on the sidebar (Sheets sidebars are 300 px). | Removed. |
| 14 | `Code.gs:579-582` | `createBranch` crashed on anything but a string and accepted names Git refuses (`a..b`, `x.lock`, `-x`). | Text conversion and Git's naming rules (a safe subset). |
| 15 | `Code.gs:1068-1069` | Any text was saved as the token (spaces, a pasted label). | The token's format is checked first. |
| 16 | `Code.gs:1061-1062` | A name without an email was saved, and GitHub then rejected every push. | Both or neither, and a valid email, checked on the server; nothing is saved when any field is invalid. |
| 17 | `Code.gs:220-258`, `:422`, `:507`, `:843`, `:894` | No lock: two people committing at once could interleave the chunk rows, and pushes and pulls could overlap. | Commit, restore, push and pull run under the document lock. |
| 18 | `sidebar.html:733-735` | Opening Settings had no failure handler. | Errors appear in the sidebar. |
| 19 | `sidebar.html:744` | Success messages disappeared after 3 seconds. | Messages stay until the next action. |
| 20 | `settings.html:299-314` | Test Connection tested the saved repository and token, not the ones typed in the form. | It tests the typed values (or the saved ones when the fields are empty) and saves nothing. |
| 21 | `Code.gs:139-150`, `:293-311` | A sheet you named `_GitSheet_Commits` or `_GitSheet_Blobs` was used as the store: hidden, appended to, and pruned. | GitSheet only uses a store whose header row it wrote, and otherwise explains how to fix it. |
| 22 | `Code.gs:157-161`, `:361-362` | The 1.0 clean-up deleted the fake commits but kept 1.0's simulated "last push" and "last pull" times, which the status showed as real. | Removed with the fake commits. |
| 23 | `Code.gs:157-161` | The shared 1.0 token was only deleted when the hidden sheets were created, so it stayed readable when someone only used the menu. | Every entry point removes it (it is never used). |
| 24 | `Code.gs:353`, `:384` | Opening the sidebar created the hidden sheets (the status check wrote to the spreadsheet). | The status only reads. |

`hasUncommittedChanges` and `getSpreadsheetAsCSV` were public server functions (any page could call
`getSpreadsheetAsCSV` and receive every sheet); they are now private (`checkUncommittedChanges_`, `buildCsvFiles_`).

## Features ported from our version

- **One commit per push** through the Git database API, with a fast-forward-only branch update.
- **Conflict check** before Push, with a second confirmation ("Push anyway") in the sidebar and the menu.
- **CSV text markers** for text that Sheets would convert, and our RFC 4180 parser for Pull (quotes, commas
  and line breaks inside cells, the same rules Push writes with).
- **Repository formats**: `https://github.com/owner/repo`, `.git`, `git@github.com:owner/repo.git`,
  `owner/repo`, or a URL with a path; stored in one normal form.
- **Token handling**: format check, last four characters shown ("ends with 4f2a"), removal from Settings.
- **The repository's branches** in the branch list, next to the ones added in GitSheet.
- **Sheets to push** in Settings (all, or chosen ones); the "(GitSheet)" copies are left out of "all", and the
  sidebar and menu confirmations say so.
- **Clear GitHub errors**: expired or revoked token (401), rate limit with the reset time in the spreadsheet's
  time zone, outages (5xx), missing repository (404).
- **Unique file names** for sheets whose names map to the same CSV file.
- **In-page confirmations and messages** instead of browser dialogs; persistent results.
- **Tests**: the fake GitHub API, unit tests, and browser flow tests.

Not ported, by the owner's decisions: merge, a commit-then-push model with history from GitHub, formulas and
time-zone dates inside the CSV (the owner exports displayed values: "CSV is lossy"), and our separate Help and
style files (the owner's Help is a dialog message, kept and updated).

## The owner's features

All kept: snapshots with integrity check, pruning and size limit, change detection, Quick Commit, auto-snapshot
before Restore and Pull, CSV push of displayed values with `gitsheet-manifest.json`, unchanged files skipped,
branch creation from the default branch, Test Connection with read-only detection, user-property token,
the 1.0 clean-up. Changed: Restore and Pull no longer overwrite your own sheets (rule above), and an "all sheets" push leaves out
the "(GitSheet)" copies they make; Push and Test Connection ask or test as described. Nothing was removed.

## The owner's checkers

Run on the final `src/` (copied into a layout folder with the checkers' expected structure):

| Checker | Result |
|---|---|
| wiring, callgraph, apisig, honesty, scopes, addon, tz, stub, dead, xss, ux | 0 issues |
| run | 10 functions executed, 0 with errors |
| crud | 0 problems; `createBranch` rejected the harness's input (validation working) |
| formula | 5 transforms kept formulas, 0 destroyed them |
| silent | 3 menu items give feedback or do work, 0 do not |
| blast | 5 transforms stayed inside the selection |
| injection | 4 payloads stored as text, 0 live formulas |
| smoke | 0 problems in GitSheet's files |
| idtest, undo, preview, locale, finance, logic | nothing to exercise in GitSheet |

No disagreements with our checker. On the owner's version the checkers also reported 0 issues, apart from
`crud` noting that `createBranch` crashed on its input (new bug 14). They could not see bugs 1-7: `injection`
only calls one-argument `add*`/`create*` functions (for GitSheet, `createBranch`), and no checker writes a commit
message, restores a snapshot, pulls a CSV or names a sheet like a store. The unit tests above cover those paths.

## Test coverage

`test/gitsheet.test.mjs` (15 tests, core features):

- the menu builds itself in `AuthMode.NONE` without touching properties; the sidebar sets no width; Settings is a 520x680 dialog; Help answers;
- a snapshot keeps values and formulas (including a `SUM`) in hidden sheets that stay hidden; Restore brings them back into `(GitSheet)` copies next to your changed sheets, keeps `00123` and `=not a formula` as text, saves a backup snapshot first, and a second restore refreshes the same copies;
- dates in the spreadsheet time zone (Asia/Tokyo with an `Etc/UTC` script): history labels, the quick snapshot message, the last push;
- the 20 newest snapshots are kept, pruned ones leave no chunks behind, and the oldest kept one restores;
- a changed chunk fails the integrity check, a missing chunk is reported, an unknown ID is refused, and nothing is written;
- a workbook over the size limit is refused and nothing is stored;
- the status: no snapshot yet, matches, differs, too large to compare; reading it creates no sheets;
- setting up the stores again keeps every snapshot, and a store you unhid is hidden again;
- branches: GitHub branches listed, add, duplicate refused, switch (sheets unchanged), unknown refused; the first push creates the branch from `main` without touching `main`; snapshots record the branch;
- Push: one CSV per sheet with quotes, commas and line breaks, the manifest, other repository files kept, one commit with the configured author and committer; an unchanged push makes no commit; one changed sheet updates one file with the default message;
- Push to an empty repository creates a first commit; Pull from it explains that it is empty;
- the sheets chosen in Settings, numbered file names for colliding sheet names, an explanation when the chosen sheets are gone;
- Pull into managed sheets after a backup snapshot, numbers as numbers, marked text back as the same text, a second pull refreshes the same sheets, and the copies are not pushed back;
- Pull explains a missing folder, a folder without CSV files and a branch that is not on GitHub, and writes nothing;
- Test Connection with typed values saves nothing, explains missing settings, a malformed token and a rejected token (401), and detects a read-only token (Push then explains the 403).

`test/gitsheet-safety.test.mjs` (16 tests, safety rules and refusal paths):

- Restore never overwrites your sheets: a deleted sheet comes back under its name, GitSheet sheets are refreshed in place, a renamed GitSheet sheet and a sheet you gave a copy's name are left alone;
- Pull never overwrites your sheets, and manifest names of GitSheet's stores (in any case) go into copies; the store and its snapshots stay intact;
- a sheet that only shares a store's name is never written to, read as a store or hidden;
- snapshot chunks cut at 2 characters (so some start with `=`) contain no formula and restore `==1+1`, `-5 apples`, `+cmd`, `@risk`, `00123` and `-5` exactly;
- commit messages and authors such as `=HYPERLINK(...)` and `@admin` are stored and shown as typed; empty and over-long messages are refused;
- pulled CSV values `=HYPERLINK(...)`, `+SUM(...)`, `@cmd`, ` =1+1`, `=1+1`, `-cmd|x` stay text, `-5` stays a number, `'00123` stays text;
- conflicts: a file changed on GitHub since the last push is named and nothing is pushed until `overwrite`; files GitSheet does not write are kept; a change to another file is no conflict; a spreadsheet with no record is asked, and after pulling it can push;
- a push that loses the race with another push changes nothing and the retry succeeds;
- server-side validation: unsafe folders, repository look-alikes, name without email, invalid email, wrong sheet list, malformed token, missing settings; nothing saved; accepted repository forms normalized; a stored unsafe folder is refused before any request;
- the token: trimmed, only in user properties, hint only, kept when the field is empty; never in any result sent to the sidebar, in a URL, a log or a sheet; every request goes to `https://api.github.com/repos/octo/data` with the token only in the `Authorization` header; another editor does not get it; removal works;
- the 1.0 shared token, fake commits and simulated push/pull times are deleted (also from the menu) and never sent or copied to anyone;
- branch names: Git's unsafe forms, non-text input and over-long names refused; a tampered stored branch falls back to `main`;
- the menu: Push and Pull name their target and change nothing on No; after a pull, the push question says the "(GitSheet)" copies are left out; the conflict question appears as a second prompt; missing settings are explained without a request;
- GitHub errors: expired token, rate limit with the reset time in the spreadsheet's time zone (4:45 PM in Paris), outage, missing repository; nothing written;
- everything that changes data waits for the document lock and does nothing when it is held;
- Pull loads only the files in the manifest, reports skipped and duplicate files, and loads every CSV when there is no manifest.

`test-ui/gitsheet-flows.test.mjs` (3 browser tests at 300 px; dialogs at their own size):

- the connected sidebar: Quick Commit, a snapshot whose message is HTML and a formula (shown as text, no element injected), Restore with an in-page confirmation (Cancel does nothing), Push with a confirmation that names "all sheets except the "(GitSheet)" copies" and nothing sent before it, a conflict that asks "Push anyway", a result that is still shown after 3.5 seconds, Pull with a confirmation, branches (an invalid name, create, switch), Test Connection, no horizontal overflow, no browser dialogs, no token in the page;
- the Settings dialog: Test Connection with the typed values saves nothing, the name/email check, choosing the sheets to push, Save (token badge "Configured (ends with CDEF)", token field emptied), reopening shows the saved choices, removing the token needs a second click;
- without GitHub settings the sidebar offers Open Settings and Help, and sends no request.

Mutation check: each of these fixes was reverted one at a time in a scratch copy (raw chunks, raw messages, raw
restored text, overwriting same-name sheets, no CSV guard, `..` folders, no conflict check, forced branch update,
pushing copies, no 1.0 clean-up, no lock, script time zone, no manifest filter, crashing `createBranch`, menu push
without confirmation, unchecked token, unpaired author, no clearing of refreshed sheets, `setWidth(400)`), and each
reversal made at least one unit test fail.

## Known limitations

- Snapshots hold values and formulas only: not formatting, conditional formatting, data validation, notes,
  charts, filters or protected ranges. Restore does not delete sheets added after the snapshot.
- Cells filled by a formula such as `ARRAYFORMULA`, `FILTER` or `QUERY` are stored as values next to the formula;
  after a restore, clear them so the formula can fill them again.
- Snapshots live in hidden sheets: anyone who can edit the spreadsheet can unhide and read them.
- CSV on GitHub holds displayed values only (no formulas, formats or cell types). Pull writes text, which Sheets
  reads as numbers, dates and booleans where it can (marked text excepted).
- No merge. After a pull, GitSheet treats the pulled version as seen: the next push replaces it without asking.
- The snapshot history is one list for all branches; each snapshot records the branch that was selected.
- Very large workbooks can hit the six-minute Apps Script limit or the 2,000,000-character snapshot limit.
- Only github.com (not GitHub Enterprise Server, GitLab or Bitbucket).

## Manual checklist (real Google Sheets)

`WAVES.md` lists GitSheet's GitHub calls among the integrations that have never run live: do these first.

1. Create an empty private repository and a fine-grained token with **Contents: Read and write** on it only.
2. Install (copy-and-paste or test deployment). **Extensions > GitSheet** shows Open GitSheet, Quick Commit, Push Changes to GitHub, Pull Changes from GitHub, Settings and Help before authorizing; every item opens something or answers with a message (LIVE_TEST_FINDINGS: no menu item may finish silently).
3. Put `=SUM(B2:B3)`, `00123` (typed as text), `=1+1` typed as text (`'=1+1`) and a date in a sheet. **Save Snapshot**, change the sheet, **Restore**: the data appears in `Sheet1 (GitSheet)` with the `SUM` still a formula (LIVE_TEST_FINDINGS: formula preservation), `00123` and `=1+1` as text, and your own sheet unchanged. Restore again: the same copy is refreshed.
4. Delete a sheet, Restore: it comes back under its name. Rename it, Restore again: a new one is made and the renamed sheet is untouched.
5. **Settings**: enter `you/repo` and the token, **Test Connection** (nothing is saved: reopen Settings), then Save. The badge shows only the last four characters. Open Settings as a second editor: "Not configured".
6. **Push** from the sidebar: the confirmation names the repository, branch and folder; GitHub shows one commit with one CSV per sheet plus `gitsheet-manifest.json`; `00123` appears as `'00123`. Push again without changes: "already up to date" and no new commit. The result names the files (LIVE_TEST_FINDINGS: say what was touched).
7. Edit a CSV on GitHub, change the sheet, Push: GitSheet names the file and asks; **Cancel** leaves GitHub unchanged; **Push anyway** replaces it.
8. Edit a CSV on GitHub so a cell reads `=1+1` and another `-5`, then **Pull**: `=1+1` arrives as text (no formula), `-5` as a number (LIVE_TEST_FINDINGS: the leading-apostrophe guard confirmed live), into `Sheet1 (GitSheet)`; your sheet is unchanged. Then **Push**: the confirmation says the "(GitSheet)" copies are left out, and no CSV for `Sheet1 (GitSheet)` appears on GitHub.
9. Add a branch `test-branch`, switch to it, Push: GitHub shows the new branch created from `main`.
10. Menu **Push Changes to GitHub** and **Pull Changes from GitHub**: each asks first; **No** changes nothing.
11. Revoke the token on GitHub and Push: "GitHub rejected the token (401 Unauthorized)".
12. Change the spreadsheet's time zone (File > Settings): the history dates and the Quick Commit message follow it.

## Mock and checker gaps (worked around)

- `LockService.tryLock` always succeeds in the mock; the lock test replaces `LockService` with one that is held.
- The mock treats only `=` text as a formula, while Sheets also parses text starting with `+`, `-` or `@` as one;
  the tests therefore check that such values come back as the same text and that no formula exists, which holds
  in both.
- The owner's smoke checker does not evaluate `include()` and its callgraph and dead-code checkers parse code with
  regular expressions; neither matters for GitSheet, which uses no includes (the unused `include()` function was
  removed in the final review).
