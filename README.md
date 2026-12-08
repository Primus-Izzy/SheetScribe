# SheetScribe

**Snapshots and colour-coded comparisons of your Google Sheets data: see exactly which rows were added, removed or changed.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy) ·
Repository: <https://github.com/Primus-Izzy/SheetScribe> ·
Website: <https://primus-izzy.github.io/SheetScribe/>

SheetScribe is a Google Sheets editor add-on that saves named snapshots of a sheet or range and
compares them, with each other or with the current data. The comparison is written to a new sheet
where added rows are green, removed rows red and changed cells yellow with the old and new value,
and you can save it as a PDF or CSV file. Snapshots can also be taken automatically on a schedule.

## Features

- **Snapshots** of a whole sheet (all filled cells) or a range such as `A1:F200` or `B:D`, with a
  name, description and tags. Values are stored exactly: text such as `007`, `=SUM(A1)` or `TRUE`
  stays text, numbers, dates and checkboxes keep their type, and formulas are stored as their
  results. Formatting can be included.
- Each snapshot is kept in its own hidden, protected sheet of the spreadsheet, sized to the data, so
  large snapshots are no problem and nothing leaves the spreadsheet.
- **Compare** a snapshot with the current data of its range, or two snapshots with each other (the
  older one is always the base).
  - Rows are matched by content, like a text diff: an inserted row shows as one added row instead of
    shifting every row below it, and a deleted row as one removed row. Edited rows show the changed
    cells.
  - Or match rows by a **key column** (such as an ID), so sorting or reordering is not a change.
  - Columns are matched by their **header name**, so an inserted or deleted column is reported once
    and not counted as a change in every row.
  - Options: first row is a header, case sensitive, ignore extra spaces, list only changed rows.
  - A change from `0` or `FALSE` to an empty cell is detected.
- **Comparison sheet** with a summary, a Change / Old row / New row column, colours, and the old →
  new value in every changed cell. The sidebar also lists the first 25 changes.
  - **List only changed cells** gives a compact sheet with one row per differing cell (cell address,
    row, column, before, after).
- **Save as PDF or CSV** to your Google Drive.
- **Restore to a point in time:** put a snapshot back into the sheet and range it came from. The
  sidebar names the range and size before you confirm, a safety snapshot of the current contents is
  saved first (so the restore can be undone), and the values are restored exactly (text stays text;
  formulas in the range become values, because snapshots store values).
- **Retention policy:** keep at most N snapshots and/or delete snapshots older than N days (optionally
  including those you took by hand); preview what would go, apply it after a confirmation, and let it
  run after each scheduled snapshot.
- **Automatic snapshots** every hour, day, week (on a chosen day) or month (on a chosen day or the
  last day), at a time in the spreadsheet's time zone, keeping the latest N automatic snapshots.
  Problems (for example a renamed sheet) are shown in the sidebar.
- **Quick Snapshot** from the menu (the selection, or the whole sheet when one cell is selected) and a
  list of snapshots from the menu.
- **Clean up:** delete snapshots older than a number of days, all automatic snapshots, or all
  comparison sheets.
- **Settings:** include formatting by default, comparison defaults and the cleanup age.
- Size checks: a snapshot holds up to 1,000,000 cells, and SheetScribe warns before a snapshot would
  take the spreadsheet over Google Sheets' limit of 10 million cells.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script** and rename the project to `SheetScribe` (the add-on menu is named
   after the project).
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. Copy every file from [`src/`](src/) into the project with the same name: `Code.gs`,
   `Sidebar.html` and `Settings.html` (use **+ > HTML** for the HTML files), and replace the contents
   of `appsscript.json`.
5. Save, go back to the spreadsheet and reload it. The menu appears under **Extensions >
   SheetScribe**.
6. The first time you use it, Google asks you to authorize the permissions listed below.

**(b) With [clasp](https://github.com/google/clasp)**

1. Turn on the Apps Script API at <https://script.google.com/home/usersettings>.
2. In this folder run:

   ```bash
   npm install
   npm run deploy -- login    # sign in to Google (once per computer)
   npm run deploy -- setup    # create the Apps Script project and .clasp.json (once)
   npm run deploy -- push     # upload src/
   ```

3. Open the project (`npm run deploy -- open` or <https://script.google.com>), choose
   **Deploy > Test deployments**, select **Editor add-on**, pick a test spreadsheet and click
   **Install**. Open that spreadsheet and use **Extensions > SheetScribe**.

## Usage

1. **Extensions > SheetScribe > Open SheetScribe** opens the sidebar. (**Initialize SheetScribe** is
   optional: it creates the hidden `SheetScribe Metadata` sheet and repairs data from version 1.0;
   snapshots work without it.)
2. On the **Snapshots** tab, enter a name, choose the sheet, optionally a range (**Use selection**
   fills in the selected cells) and, under **More options**, a description, tags and whether to
   include formatting, then click **Take snapshot**.
3. Later, click **Compare with current** on a snapshot, or open the **Compare** tab, choose a snapshot
   and what to compare it with (the current data of its range, or another snapshot). Choose a key
   column under **Match rows by** if rows get sorted, set the options and click **Compare**.
4. The sidebar shows how many rows were added, removed and changed and lists the first changes.
   **Open comparison sheet** shows the full colour-coded comparison; **Save as PDF** and **Save as
   CSV** save it to your Drive and show a link.
5. **View** on a snapshot shows its sheet (it is protected with a warning so it is not changed by
   accident; hide it again from its sheet tab). **Restore** puts it back into its sheet after an
   inline confirmation (a safety snapshot is taken first). **Delete** removes a snapshot after a
   confirmation. To see only the cells that differ, tick **List only changed cells** on the Compare
   tab.
6. On the **Schedule** tab, tick **Take snapshots automatically**, choose how often, the day and time,
   the sheet and range and how many automatic snapshots to keep, and click **Save schedule**. The
   status box shows the schedule, the last run and any problem.
7. The **Clean up** buttons delete old snapshots, all automatic snapshots or all comparison sheets
   (each asks first). The **Retention policy** panel prunes automatically: tick **Use a retention
   policy**, set the count and/or age, **Save policy**, then **Preview** or **Apply now**. While the
   policy is on it decides what is kept instead of "keep the latest N" on the schedule.
8. In the menu, **Take Quick Snapshot** snapshots the selection (or the whole sheet when a single
   cell is selected), **View Snapshots** lists them, **Clean Old Snapshots** deletes snapshots older
   than the age in **Settings**, and **Settings** sets the defaults.

SheetScribe only ever deletes, shows or exports sheets it created itself (hidden `snap_...` sheets that
have a row in `SheetScribe Metadata`, and comparison sheets whose first cell holds the SheetScribe
title). A sheet of yours with a similar name is left alone. Restore writes into the range the snapshot
came from (and nowhere else) and only after you confirm.

Automatic snapshots run with the account of the person who saved the schedule (Google allows an
add-on one time-driven trigger per user and spreadsheet, at most once an hour). If a collaborator
also saves the schedule, each time slot still gets only one snapshot.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Read the sheets you snapshot, store snapshots and their list in hidden sheets, and write comparison sheets. Only the spreadsheet where you use SheetScribe. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the sidebar, the Settings dialog and menu alerts. |
| `https://www.googleapis.com/auth/script.scriptapp` | Create the one time-driven trigger that takes scheduled snapshots, and remove it when the schedule is turned off. |
| `https://www.googleapis.com/auth/drive.file` | Save a comparison as a PDF or CSV file in your Google Drive when you ask for it. SheetScribe can only access files it created. |
| `https://www.googleapis.com/auth/userinfo.email` | Record who took each snapshot and whose account runs the schedule. |

## Privacy

- Your data stays in your Google account. Snapshots are stored in hidden sheets of the same
  spreadsheet (named `snap_<date>-<time>`), their list in the hidden `SheetScribe Metadata` sheet
  (name, description, tags, source range, time and the email address of the person who took them),
  and comparisons in sheets named `SheetScribe diff <date>`.
- Settings, the schedule and the retention policy are stored in the spreadsheet's add-on properties.
- PDF and CSV exports are saved to your own Google Drive only when you click Save.
- SheetScribe does not call any external service and loads no external scripts, fonts or
  stylesheets. Nothing is sent outside Google.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # sidebar and Settings dialog in headless Chromium (npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/` – the add-on: `Code.gs` (server), `Sidebar.html`, `Settings.html`, `appsscript.json`
- `test/` – unit tests (`sheetscribe.test.mjs`, and `sheetscribe-owner.test.mjs` for restore, the
  changed-cells list, the retention policy and the safety guards) and the shared static and smoke tests
- `test-ui/` – browser tests: the generic click-through test and `sheetscribe-flows.test.mjs`, which
  drives snapshots, comparisons, exports, restore, the retention policy, the schedule, cleanup and
  Settings step by step
- `tools/` – the Apps Script mock runtime, static checker, browser harness and deploy helper
  (synced from the shared tooling; do not edit here)
- `specs/` – design notes, when present

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on
[GitHub](https://github.com/Primus-Izzy/SheetScribe). Please run `npm test` and `npm run test:ui`
before opening a pull request.

## License

MIT. See [LICENSE](LICENSE).
