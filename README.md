# GitSheet

**Snapshots of your spreadsheet that restore exactly, plus CSV sync with a GitHub repository.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)
Repository: <https://github.com/Primus-Izzy/GitSheet> · Website: <https://primus-izzy.github.io/GitSheet/>

GitSheet does two separate things. It is not a Git client: there is no diffing and no merging.

## Features

### Local snapshots (no setup needed)

- **Save Snapshot** stores the values *and* formulas of every sheet in two hidden sheets in the same spreadsheet
  (`_GitSheet_Commits`, `_GitSheet_Blobs`), with a message and an optional author. **Quick Commit** (menu and
  sidebar) uses a time-stamped message in the spreadsheet's time zone.
- **Restore** writes a snapshot back into sheets GitSheet manages. **Your own sheets are never overwritten**:
  where one of your sheets has the name of a stored sheet, the data goes into a separate `<name> (GitSheet)`
  sheet, and a sheet that no longer exists is created again under its name. Restoring again refreshes the same
  sheets. A snapshot of the current state is saved first, so a restore can be undone.
- Text is restored as text: `00123` keeps its zeros and `=abc` typed as text does not become a formula.
- Every snapshot is checked with an MD5 digest before it is restored; an incomplete or altered one is refused.
- The newest **20** snapshots are kept. A workbook larger than **2,000,000** characters is refused with a message.
- The status shows whether the workbook still matches the latest snapshot (for workbooks up to 250,000 cells).

### GitHub sync (needs a repository and a personal access token)

- **Push** writes one CSV file per sheet, plus `gitsheet-manifest.json` that maps files to sheet names, to a
  folder of your repository on the selected branch, **in one commit**. Files whose content did not change are
  skipped, and a push with no changes makes no commit. You choose all sheets or only some in Settings (the
  `(GitSheet)` copies made by Restore and Pull are pushed only if you choose them). Push asks before it starts.
- **No silent overwrites**: if those files were changed on GitHub since this spreadsheet last pushed or pulled
  them, GitSheet lists them and asks again before replacing them (the old versions stay in the GitHub history).
  If someone pushes while you are pushing, nothing is changed and GitSheet asks you to push again.
- **Pull** loads the CSV files listed in the manifest into sheets GitSheet manages, by the same rule as Restore,
  after saving a snapshot. Values that would run as formulas (starting with `=`, `+`, `-` or `@`) arrive as text;
  numbers such as `-5` stay numbers.
- **CSV is lossy**: GitHub gets the displayed values only, not formulas, number formats or cell types. Text that
  Sheets would turn into something else (`00123`, `TRUE`, `1/2`, `=x`) gets a leading apostrophe in the CSV, so a
  pull gives the same text back. Use snapshots for an exact copy and GitHub for a readable off-site copy.
- **Branches**: the list shows the repository's branches and the ones you add. Switching changes the branch Push
  and Pull use; your sheets are not changed. A branch you add is created on GitHub by your first push to it,
  from the repository's default branch.
- **Test Connection** checks the repository and token typed in Settings without saving them and says when the
  token can only read.
- Clear messages for an expired or revoked token, a missing repository, a used-up rate limit (with the time it
  resets) and GitHub outages.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. For every file in [`src/`](src/), create a file with the same name in the editor and paste its contents:
   `Code.gs` (script file), `appsscript.json` (replace the existing one), and the HTML files `sidebar` and
   `settings` (**+ > HTML**, enter the name without `.html`).
5. Save, then reload the spreadsheet. The menu appears under **Extensions** (as **GitSheet** once installed as an
   add-on; a script added this way may show it under the project's name).
6. The first time you use a menu item, Google asks you to authorize the script.

**(b) With [clasp](https://github.com/google/clasp)** (Node.js 20 or later)

1. Turn on the Apps Script API at <https://script.google.com/home/usersettings>.
2. In this folder run:
   ```bash
   npm install
   npm run deploy -- login
   npm run deploy -- setup
   npm run deploy -- push
   ```
3. Open the project (`npm run deploy -- open`, or <https://script.google.com>) and choose **Deploy > Test
   deployments > Install**, then open a spreadsheet and use **Extensions > GitSheet**.

## Usage

1. **Take a snapshot.** Open **Extensions > GitSheet > Open GitSheet**. Under **Take a Snapshot** type a message
   (and optionally an author) and click **Save Snapshot**, or click **Quick Commit**.
2. **Restore.** Under **Snapshot History** click **Restore** on a snapshot and confirm in the sidebar. The result
   names the sheets that were written.
3. **Connect GitHub.** Create a repository (it may be empty; private is fine) and a fine-grained personal access
   token (GitHub **Settings > Developer settings > Personal access tokens**) with access to that repository only
   and **Contents: Read and write**. Open **Extensions > GitSheet > Settings**, enter the repository
   (`https://github.com/you/repo` or `you/repo`) and the token, and optionally a folder, the sheets to push and a
   commit author name and email. Click **Test Connection**, then **Save Settings**.
4. **Push.** Click **Push** in the sidebar (or **Extensions > GitSheet > Push Changes to GitHub**) and confirm.
   If GitSheet reports files that changed on GitHub, click **Pull** first to look at them, or **Push anyway**.
5. **Pull.** Click **Pull** (or **Pull Changes from GitHub**) and confirm. The data arrives in GitSheet's sheets
   next to yours.
6. **Branches.** Click **New**, enter a name and click **Create**; choose a branch in the list to switch to it.
7. **Help** in the menu summarises all of this inside Google Sheets.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Read the sheets for snapshots and pushes, write restored and pulled data, and keep snapshots in hidden sheets. Only the spreadsheet where you use GitSheet. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the GitSheet menu, sidebar, Settings dialog, confirmations and Help inside Google Sheets. |
| `https://www.googleapis.com/auth/script.external_request` | Call the GitHub REST API to push, pull, list branches and test the connection. The manifest's `urlFetchWhitelist` allows only `https://api.github.com/`. |

## Privacy

- GitSheet contacts only **api.github.com**, with your token, when you push, pull or test the connection, and to
  list the branches when the sidebar opens. Only Push sends spreadsheet data: the CSV files of the sheets you push
  go to the repository you configured.
- Your GitHub token is stored in your own Apps Script **user properties**: other editors of the spreadsheet
  cannot read or use it, it is never written to the spreadsheet, never logged, and Settings shows only its last
  four characters. **Remove my saved token** deletes it. Version 1.0 kept a token in the spreadsheet's document
  properties; GitSheet deletes that copy without using it, so enter your token once in Settings.
- The repository address, folder, branches, author name and email, the sheets to push, the times of the last
  snapshot, push and pull, the commit this spreadsheet last pushed or pulled, and the list of sheets GitSheet
  created are stored in the spreadsheet's document properties (visible to its editors).
- Snapshots are stored in hidden sheets of the spreadsheet: anyone who can edit it can unhide and read them.
  Whoever can read the GitHub repository can read the data you push; use a private repository for private data.

## Known limitations

- Snapshots hold values and formulas, not formatting, conditional formatting, data validation, notes, charts,
  filters or protected ranges. Restore does not delete sheets that were added after the snapshot.
- Cells filled by formulas such as `ARRAYFORMULA`, `FILTER` or `QUERY` are stored as values; after a restore,
  clear them so the formula can fill them again.
- No merge. After a pull, the pulled version counts as seen: the next push replaces it without asking.
- Snapshot history is one list for all branches; each snapshot records the branch that was selected.
- Very large workbooks can hit the six-minute Apps Script limit. Only github.com is supported.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar and Settings in headless Chromium and drives them
npm run check     # readable static-check report
```

`npm run test:ui` needs Chromium for Playwright: `npx playwright install chromium`.

Layout:

- `src/` - the add-on: `Code.gs` (server code and GitHub client), `sidebar.html`, `settings.html` and
  `appsscript.json`.
- `test/` - static and smoke tests, `gitsheet.test.mjs` (features), `gitsheet-safety.test.mjs` (safety rules)
  and `fake-github.mjs`, an in-memory implementation of the GitHub API endpoints GitSheet uses.
- `test-ui/` - browser tests, including the full snapshot, restore, push, conflict, pull, branch and Settings
  flows against the fake GitHub.
- `tools/` - the Apps Script mock (`gas-mock`), the static checker, the browser harness and the clasp deploy helper.
- `specs/` - the original design documents. They describe a larger long-term vision; this README describes what
  the add-on does today.

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: <https://github.com/Primus-Izzy/GitSheet/issues>. Please run
`npm test` and `npm run test:ui` before opening a pull request.

## License

MIT - see [LICENSE](LICENSE).
