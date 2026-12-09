# Publishing GitSheet on the Google Workspace Marketplace

This guide takes GitSheet from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for GitSheet and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/GitSheet/ |
| Privacy policy | https://primus-izzy.github.io/GitSheet/privacy.html |
| Terms of service | https://primus-izzy.github.io/GitSheet/terms.html |
| Support | https://github.com/Primus-Izzy/GitSheet/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "GitSheet" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > GitSheet**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `gitsheet`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `GitSheet` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads the sheets to save snapshots and push CSV files, writes restored and pulled data into sheets GitSheet created, and keeps the snapshots in hidden sheets. Only the spreadsheet in which you use GitSheet. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the GitSheet menu, the sidebar, the Settings dialog, the Push and Pull confirmations and Help inside Google Sheets. |
| `https://www.googleapis.com/auth/script.external_request` | Connect to an external service | Calls the GitHub REST API at api.github.com to push and pull CSV files, list branches and test the connection, for the repository you configured. The manifest allows no other host. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing GitSheet, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "GitSheet 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/GitSheet/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | GitSheet |
| Short description (200 characters max) | Save snapshots of every sheet's values and formulas and restore them exactly, and push your sheets to a GitHub repository as CSV files in one commit, or pull them back. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Office applications |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/GitSheet/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/GitSheet/privacy.html |
| Support URL | https://github.com/Primus-Izzy/GitSheet/issues |

Detailed description to paste:

```text
GitSheet does two separate things for a Google Sheets spreadsheet. Snapshots store the values and formulas of every sheet inside the same spreadsheet and restore them exactly. GitHub sync pushes your sheets as CSV files to a repository you choose and pulls them back. GitSheet is not a Git client: it does not compare or merge versions.

Snapshots need no setup. Save one from the sidebar with a message and an optional author, or with Quick Commit. The newest 20 are kept, and each one is checked before it is restored. Restore never overwrites your own sheets: GitSheet writes into sheets it created, and where one of your sheets has the same name the data goes into a separate "(GitSheet)" sheet next to it. A snapshot of the current state is saved first, so a restore can be undone.

Push writes one CSV file per sheet, plus a manifest of the sheet names, to a folder of your repository in a single commit, and skips files that did not change. It asks before it starts, and if those files were changed on GitHub since this spreadsheet last pushed or pulled them, it names them and asks again. Pull loads the CSV files into GitSheet's sheets after saving a snapshot. Values that would run as formulas arrive as text, and text such as 00123 comes back unchanged. CSV holds displayed values only, so use snapshots for an exact copy and GitHub for a readable off-site copy.

The branch list shows your repository's branches; a branch you add is created on GitHub by your first push to it. Test Connection checks the repository and token you typed before you save them, and tells you when the token can only read. Expired tokens, missing repositories, rate limits and GitHub outages are explained in plain words.

Your GitHub personal access token is stored only in your own Google account: other editors of the spreadsheet cannot read or use it, it is never written to the spreadsheet, and Settings shows only its last four characters. GitSheet connects only to api.github.com, and spreadsheet data leaves Google only when you push.

Features:
- Snapshots of the values and formulas of every sheet, stored in hidden sheets of the same spreadsheet
- Quick Commit from the menu or the sidebar, with the date in your spreadsheet's time zone
- Restore any of the newest 20 snapshots exactly, after an automatic backup snapshot
- Never overwrites your own sheets: restored and pulled data goes into sheets GitSheet created
- Every snapshot checked with a digest before it is restored
- Shows whether the workbook still matches the latest snapshot
- Push your sheets to a GitHub repository as CSV files, in one commit, skipping unchanged files
- Asks before every push and pull, and again before replacing files changed on GitHub
- Pull CSV files back into the spreadsheet; formula-like values arrive as text
- Choose the repository folder, the sheets to push and the commit author
- Branches: list the repository's branches, add new ones, switch between them
- Test Connection before saving, with a warning for read-only tokens
- Personal access token stored privately for each user, shown only as its last four characters

How to use:
1. Open a spreadsheet and choose Extensions > GitSheet > Open GitSheet.
2. Under Take a Snapshot, type a message and click Save Snapshot, or click Quick Commit.
3. To go back, click Restore on a snapshot in Snapshot History and confirm. Your own sheets are not changed; the snapshot goes into sheets GitSheet manages.
4. To use GitHub, create a repository and a fine-grained personal access token with Contents: Read and write access to that repository only.
5. Choose Extensions > GitSheet > Settings, enter the repository and the token, optionally a folder and the sheets to push, click Test Connection and then Save Settings.
6. Click Push in the sidebar and confirm to write your sheets to GitHub as CSV files, or Pull to load them back.
7. Use New in Branch Management to add a branch, and the branch list to switch the branch that Push and Pull use.

GitSheet is free and open source: https://github.com/Primus-Izzy/GitSheet
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
