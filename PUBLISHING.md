# Publishing SheetScribe on the Google Workspace Marketplace

This guide takes SheetScribe from this repository to a public listing on the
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
written for SheetScribe and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/SheetScribe/ |
| Privacy policy | https://primus-izzy.github.io/SheetScribe/privacy.html |
| Terms of service | https://primus-izzy.github.io/SheetScribe/terms.html |
| Support | https://github.com/Primus-Izzy/SheetScribe/issues |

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

`setup` creates a standalone Apps Script project called "SheetScribe" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > SheetScribe**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `sheetscribe`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `SheetScribe` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/drive.file` | See, edit, create, and delete only the specific Google Drive files the add-on uses | Saves a comparison as a PDF or CSV file in the user's Google Drive when the user clicks Save; SheetScribe can only access files it created. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the SheetScribe sidebar, the Settings dialog and menu alerts inside Google Sheets. |
| `https://www.googleapis.com/auth/script.scriptapp` | Allow the add-on to run when you are not present (triggers) | Creates the single time-driven trigger that takes scheduled snapshots, and removes it when the schedule is turned off. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads the sheets the user snapshots, stores snapshots, their list and comparison sheets in the current spreadsheet only, and writes a snapshot back into its original range when the user clicks Restore and confirms. |
| `https://www.googleapis.com/auth/userinfo.email` | See your primary Google Account email address | Records which user took each snapshot and whose account runs the automatic schedule. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing SheetScribe, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "SheetScribe 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/SheetScribe/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | SheetScribe |
| Short description (200 characters max) | Save named snapshots of a sheet or range, compare them with each other or the current data, restore an earlier version, and prune old ones automatically. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Utilities |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/SheetScribe/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/SheetScribe/privacy.html |
| Support URL | https://github.com/Primus-Izzy/SheetScribe/issues |

Detailed description to paste:

```text
SheetScribe saves named snapshots of a sheet or a range in your spreadsheet, so you can see later exactly what changed. Snapshots keep values exactly as they were, including text that looks like numbers, dates and checkboxes, and can include formatting.

Compare a snapshot with the current data, or two snapshots with each other. SheetScribe aligns rows by their content, so an inserted row shows up as one added row instead of shifting everything below it, or by a key column such as an ID, so sorting is not mistaken for a change. Columns are matched by their header names, and inserted or deleted columns are reported separately.

The result is a comparison sheet with a summary, a change column and colours: green for added rows, red for removed rows and yellow for changed cells, each showing the old and the new value. The sidebar lists the first changes, and you can save the comparison as a PDF or CSV file in your Google Drive.

You can also restore a snapshot into the sheet and range it came from (the sidebar asks first and a safety snapshot of the current contents is saved), and list only the cells that differ.

Snapshots can also be taken automatically every hour, day, week or month at a time in the spreadsheet's time zone, keeping only the latest ones. Clean-up actions and an optional retention policy (keep the latest N, delete anything older than N days) remove old snapshots and comparison sheets.

SheetScribe runs entirely inside your Google account. Snapshots are stored in hidden sheets of the same spreadsheet, and files are only saved to your Drive when you ask for an export.

Features:
- Named snapshots of a whole sheet or a range, with description and tags
- Values stored exactly, optionally with formatting, in hidden protected sheets
- Compare a snapshot with the current data or with another snapshot
- Rows aligned by content like a text diff, or matched by a key column
- Columns matched by header name; added and removed columns reported
- Colour-coded comparison sheet with old → new values and a change column
- Options: header row, case sensitivity, extra spaces, only changed rows
- Save comparisons as PDF or CSV in Google Drive
- Automatic snapshots every hour, day, week or month, keeping the latest N
- Quick Snapshot and snapshot list from the menu
- Clean up old snapshots, automatic snapshots and comparison sheets
- Size checks for large snapshots and the spreadsheet cell limit
- Settings for formatting, comparison defaults and the cleanup age
- Restore a snapshot into its original range, with a confirmation and a safety snapshot
- List only the cells that differ, with their addresses, before and after
- Retention policy: keep at most N snapshots and/or delete those older than N days, with preview
- Only sheets SheetScribe created are ever deleted or overwritten

How to use:
1. Open your spreadsheet and choose Extensions > SheetScribe > Open SheetScribe.
2. On the Snapshots tab, enter a name, choose the sheet (and optionally a range) and click Take snapshot.
3. After the data changes, click Compare with current on the snapshot, or pick two snapshots on the Compare tab, choose a key column if rows get sorted, and click Compare.
4. Read the summary and the first changes in the sidebar, open the colour-coded comparison sheet, or save it as a PDF or CSV file.
5. To go back to an earlier version, click Restore on a snapshot, read the range it will overwrite and confirm; a safety snapshot of the current contents is saved first. Tick List only changed cells on the Compare tab for a cell-by-cell list.
6. On the Schedule tab, turn on automatic snapshots, choose how often and how many to keep, and save. Optionally switch on the retention policy to prune by count or age.
7. Use the Clean up buttons or Extensions > SheetScribe > Clean Old Snapshots to remove snapshots you no longer need.

SheetScribe is free and open source: https://github.com/Primus-Izzy/SheetScribe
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
