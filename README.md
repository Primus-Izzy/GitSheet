# GitSheet

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

GitSheet gives a Google Sheet two things: **local snapshots** that can be restored exactly,
and **CSV sync with a GitHub repository** over the GitHub REST API.

It is not a Git client. There is no diffing, no merging, no conflict resolution and no
pull requests. Read section 3 for exactly what each operation does and does not do.

## 2. What it actually does

### Local snapshots (no configuration required)

* **Save Snapshot** reads every user sheet and stores its values *and* formulas in two
  hidden sheets in the same spreadsheet (`_GitSheet_Commits`, `_GitSheet_Blobs`). The
  payload is JSON, chunked at 40,000 characters per cell to stay under the 50,000
  character cell limit.
* **Restore** writes a stored snapshot back over the sheets it contains. Before doing so
  it automatically saves a snapshot of the current state, so a restore can be undone.
* Snapshot integrity is verified with an MD5 digest before anything is written back. A
  snapshot that fails the check is refused rather than partially applied.
* The most recent **20** snapshots are kept; older ones are pruned automatically.
* A workbook that serialises to more than **2,000,000 characters** is refused with a clear
  error instead of silently failing.
* The status panel compares an MD5 digest of the current workbook with the digest of the
  latest snapshot to decide whether there are unsaved changes. Workbooks over 250,000
  cells are reported as "comparison unavailable" rather than guessed at.

**What a snapshot does not cover:** cell formatting, conditional formatting, data
validation, notes, charts, filters, protected ranges, or sheets added after the snapshot
was taken (those are left untouched and are named in the result message).

### GitHub sync (needs a repository URL and a Personal Access Token)

* **Push** writes one CSV file per sheet to the repository through
  `PUT /repos/{owner}/{repo}/contents/{path}` with base64 content and the existing blob
  SHA, plus a `gitsheet-manifest.json` that maps file names back to sheet names. Files
  whose content is unchanged are skipped, so an unchanged push creates no commit.
* **Pull** lists the target folder through the contents API, downloads each `.csv`
  (falling back to the git blobs API for files over ~1 MB), parses it with
  `Utilities.parseCsv`, and writes it into the matching sheet. **Pull is destructive:** it
  replaces the contents of those sheets. A local snapshot is taken automatically first and
  the UI asks for confirmation.
* **Branches** are GitHub branch names. Push creates the branch on GitHub from the
  repository's default branch if it does not exist yet. Local snapshot history is a single
  linear list that records which branch was selected when each snapshot was taken — it is
  not a per-branch history.
* **Test Connection** calls `GET /repos/{owner}/{repo}` and reports the real result,
  including refusing to claim success when the token only has read access.
* Errors from GitHub are surfaced verbatim with the HTTP status and GitHub's own message.
  Nothing reports success unless GitHub returned 200/201.

**CSV is lossy.** Push exports displayed values. Formulas, number formats, cell types,
formatting and multiple-sheet structure beyond the file split are **not** stored in
GitHub. Use local snapshots when you need a faithful restore, and GitHub for a readable
off-site copy of the data.

## 3. Security and storage notes

* The GitHub Personal Access Token is stored in **User Properties**, so it is visible only
  to the account that entered it. Earlier versions stored it in Document Properties where
  every editor of the spreadsheet could read it; on first run GitSheet deletes that old
  property, so the token has to be re-entered once.
* Earlier versions also stored whole-workbook CSV inside Document Properties, which caps
  at 9 KB per property and 500 KB in total. That store is deleted on first run and
  replaced by the hidden-sheet store described above.
* Snapshots live in hidden sheets inside the spreadsheet. Anyone who can unhide a sheet
  can read them. Do not use GitSheet as a confidentiality boundary.
* Recommended token: a fine-grained PAT limited to the one repository with
  **Contents: read and write**.

## 4. Technical stack

* **Backend:** Google Apps Script (V8). `UrlFetchApp` against `https://api.github.com`,
  `SpreadsheetApp` for reads/writes, `PropertiesService` for configuration only.
* **Frontend:** HTML Service sidebar plus a settings dialog. All server data is escaped
  with the file-local `escapeHtml` helper before being inserted into the DOM.
* **Scopes:** `spreadsheets.currentonly`, `script.container.ui`, `script.external_request`.
  `urlFetchWhitelist` is pinned to `https://api.github.com/`.

## 5. Known limitations

* No merge and no conflict detection. If the repository changed since your last pull, a
  push overwrites the remote file (GitHub will reject it with a 409 if the blob SHA is
  stale, and that error is shown to you).
* Very large workbooks will hit the Apps Script six-minute execution limit during push or
  snapshot. There is no resumable/batched mode.
* Dates inside snapshots round-trip through ISO-8601 strings and are converted back to
  `Date` on restore; other cell types are restored as their JSON representation.
* GitHub API rate limits apply (5,000 requests/hour for an authenticated user). Push makes
  two requests per sheet plus two for the manifest.
