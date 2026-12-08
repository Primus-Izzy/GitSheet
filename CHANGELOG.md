# Changelog

## 1.1.0 - 2026-12-08

### Security

- **The GitHub token is private.** 1.0 saved it in the spreadsheet's document properties, where every editor could read it. It is now stored in the user properties of the person who entered it, checked for the right format, never logged, never written to the spreadsheet and never sent back to the browser (Settings shows only its last four characters). The token 1.0 left in the spreadsheet is deleted on first use and never used.
- **Your own sheets are never overwritten.** Restore and Pull write only into sheets GitSheet created. Where one of your sheets has the same name, the data goes into a separate `<name> (GitSheet)` sheet; a sheet you rename becomes yours. A sheet that only shares the name of GitSheet's hidden stores is never used as one.
- **Nothing GitSheet writes can become a formula.** Commit messages, stored snapshot data, restored text and pulled CSV values starting with `=`, `+`, `-` or `@` are written as text; numbers such as `-5` stay numbers.
- Requests go only to `https://api.github.com/` (`urlFetchWhitelist`). The repository folder cannot contain `.` or `..` parts, so the token cannot be sent to other GitHub API paths; branch names follow Git's rules.
- Commit messages, author names and branch names were inserted into the sidebar as HTML. All text from the spreadsheet and from GitHub is now inserted as text.

### Fixed

- **Push and Pull were simulated**: they reported success without contacting GitHub. They now use the GitHub REST API.
- **Revert restored nothing.** Snapshots now store the values and formulas of every sheet and Restore writes them back, after saving a snapshot of the current state.
- **Commits were full CSV copies in one 9 KB document property** and failed after a few commits. Snapshots are now kept in two hidden sheets, chunked, checked with an MD5 digest before a restore, limited to 2,000,000 characters, with the newest 20 kept.
- Taking a snapshot required a GitHub repository and token, although nothing was sent to GitHub. Snapshots now need no setup.
- "Uncommitted changes" was never detected (it called a method spreadsheets do not have). The status now compares the workbook with the latest snapshot, without creating anything.
- Cells were turned into text with `toString()`, so dates became long JavaScript date strings and formulas were lost. Snapshots keep values and formulas; CSV files hold the values as the sheet displays them, and text such as `00123` or `TRUE` comes back from a pull as text.
- Branches only existed as names in the spreadsheet; a branch is now created on GitHub by the first push to it.
- `createAddonMenu()` was called with an argument it does not accept. The sidebar asked for a 400 px width (Sheets sidebars are 300 px).
- Quick Commit messages used the server's locale and time zone; dates now use the spreadsheet's time zone.
- Errors appeared as browser alerts ("Error: Error: ..."); results now stay in the sidebar until the next action.
- Settings were checked only in the browser, and a field you emptied was never saved. The server now checks every field before saving any, and an empty field clears the setting.

### Added

- Push writes one CSV file per sheet and `gitsheet-manifest.json` to a folder of the repository in **one commit** and skips unchanged files. If those files were changed on GitHub since this spreadsheet last pushed or pulled them, Push names them and asks again; if someone pushes at the same moment, nothing is changed.
- Push and Pull ask first, in the sidebar and from the menu, naming the repository, branch, folder and the sheets to push. The `(GitSheet)` copies made by Restore and Pull are pushed only when you choose them in Settings.
- Pull loads the CSV files listed in the manifest into GitSheet's sheets, after saving a snapshot.
- Settings: repository (URL or `owner/repo`), token, folder, the sheets to push, commit author name and email, **Test Connection** (tests what you typed, saves nothing, detects read-only tokens) and **Remove my saved token**.
- The branch list shows the repository's branches next to the ones you add.
- Clear messages for expired tokens, missing repositories, rate limits (with the reset time) and GitHub outages.
- Document lock around snapshots, restores, pushes and pulls.
- `appsscript.json` with the narrowest scopes and `"timeZone": "Etc/UTC"`, unit tests with an in-memory GitHub API, and browser tests.

### Changed

- GitSheet now does two separate things: local snapshots that restore exactly, and CSV sync with GitHub. CSV holds displayed values only; formulas, formats and cell types are not stored on GitHub.
- Help describes what each action really does.

### Removed

- Merge, which 1.0's Help described but which never existed. GitSheet does not compare or merge versions.
- The server functions `hasUncommittedChanges`, `getSpreadsheetAsCSV`, `getStoredCommits` and `revertToCommit` can no longer be called from the browser; they are replaced by internal helpers and `restoreCommit`.
- The unused `include()` function, which the browser could call to read the add-on's own page files.

### Upgrade notes

- Enter your GitHub token again in Settings: the copy 1.0 kept in the spreadsheet is deleted.
- 1.0's "commits" and its simulated push and pull times are deleted; they never reached GitHub.

## 1.0.0

- Original release.
