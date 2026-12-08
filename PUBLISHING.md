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

1. Install [Node.js](https://nodejs.org) 20 or later and [Git](https://git-scm.com).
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
`https://primus-izzy.github.io/`, choose *HTML file* verification, commit the downloaded file to the root of the
`Primus-Izzy.github.io` repository, and press Verify. One verification covers all add-ons.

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
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the GitSheet menu, the sidebar and the Settings and Help dialogs inside Google Sheets. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads the tracked sheets to create commits and writes them when the user pulls or restores a version. Only the spreadsheet in which the add-on is used. |
| `https://www.googleapis.com/auth/script.external_request` | Connect to an external service | Calls the GitHub REST API (api.github.com) to create commits, update branches, list history and download versions from the repository the user configured. |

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
| Short description (200 characters max) | Version your spreadsheet data in a GitHub repository: commit sheets as CSV files, push and pull, browse history, restore old versions, and work with branches and merges. |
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
GitSheet brings Git-style version control to Google Sheets, using a GitHub repository you choose. Each commit saves the sheets you track as CSV files in a folder of the repository, so every version of your data is kept with a message, an author and a date, and you can see exactly what changed on GitHub.

Commit and push work like Git: a commit is created in your repository and Push moves the branch. GitSheet never overwrites someone else's work: if the branch on GitHub changed in the meantime, it stops and lets you pull the newer version or keep your commits on a new branch.

Pull loads the latest version of a branch into your sheets, and the history in the sidebar lets you restore any earlier version, which GitSheet records as a new commit. Create branches to try changes safely, switch between them, and merge one branch into another; GitHub merges the files and GitSheet loads the result.

Formulas are stored as formulas, dates use your spreadsheet's time zone, and text such as account numbers with leading zeros stays text when it comes back.

You connect GitSheet with a GitHub personal access token that only needs access to one repository. The token is stored privately for you and never shown again. Spreadsheet data is only sent to the GitHub repository you configure, when you commit.

Features:
- Commit tracked sheets to a GitHub repository as CSV files
- Separate commit and push steps that never overwrite other people's work
- Pull the latest version of a branch into your sheets
- History of versions with links to GitHub
- Restore any earlier version as a new commit
- Create, switch and merge branches
- Detects uncommitted changes in the tracked sheets
- Keeps formulas, time-zone-correct dates and text that looks like numbers
- Choose which sheets to track and where they are stored in the repository
- Personal access token stored privately per user

How to use:
1. Create a GitHub repository and a fine-grained personal access token with Contents: Read and write access to it.
2. Open Extensions > GitSheet > Settings, enter the repository and the token, and click Test connection.
3. Open Extensions > GitSheet > Open GitSheet, write a commit message and click Commit.
4. Click Push to upload your commits to the branch on GitHub.
5. Use Pull to load changes from GitHub, and Restore in the history to go back to an earlier version.
6. Create branches and merge them from the Branches section of the sidebar.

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
