# SheetScribe test report

Version 1.1.0, tested 2026-12-08. Built on the owner's August 2026 version (`/home/user/gsheet/SheetScribe`), with the review of the January copy merged in.

## How it was tested

| Suite | Command | What it covers | Result |
|---|---|---|---|
| Static checks | `npm run check` (also part of `npm test`) | Syntax, sidebar/dialog to server wiring (`google.script.run` targets, inline handlers), menu handlers, HTML file references, Apps Script API usage typechecked against `@types/google-apps-script`, add-on structure (`onOpen`/`onInstall`/`createAddonMenu`, AuthMode.NONE safety), manifest scopes, unescaped `innerHTML`, secrets | 0 errors, 0 warnings |
| Runtime smoke tests | `npm test` (`test/smoke.test.mjs`) | The code loads in the Apps Script mock, the menu builds in AuthMode.NONE and FULL, `onInstall` adds the menu, every menu item runs on a sample spreadsheet, alone and one after another | pass |
| Unit tests | `npm test` (`test/sheetscribe.test.mjs`, `test/sheetscribe-owner.test.mjs`) | 16 tests of the core behaviour and 9 tests of the owner's features and the "never touch a sheet SheetScribe did not create" guards, listed below | 25/25 pass |
| Browser test | `npm run test:ui` (`test-ui/ui.test.mjs`) | Renders the sidebar and the Settings dialog in headless Chromium with `google.script.run` wired to the real server code, fills in fields and clicks every button and tab; fails on page errors, server programming errors and return values the page cannot receive | 2/2 pass |
| Browser flow test | `npm run test:ui` (`test-ui/sheetscribe-flows.test.mjs`) | Drives the main flows step by step with a realistic order list (dates, sorting, appended and edited rows), listed below | 10/10 pass |

`npm test`: 39 tests, 39 pass, 0 fail. `npm run test:ui`: 15 tests, 15 pass, 0 fail. `npm run check`: 0 errors, 0 warnings.

Screenshots of the three sidebar tabs (snapshot list, comparison result, schedule form) at the
300-pixel width were checked by eye; one of them showed that the first version of the row pairing
treated a deleted row and a different new row as an edit, which was fixed and added to the tests.

### Unit tests (`test/sheetscribe.test.mjs`)

1. The menu opens the sidebar and a modal Settings dialog; Initialize creates the hidden metadata
   sheet with 14 columns, removes the empty settings sheet of version 1.0, keeps the user on their
   sheet and keeps existing snapshots when run again.
2. A snapshot stores values exactly (`007`, `TRUE` and `=SUM(A1)` stay text, numbers, dates and
   checkboxes keep their type, formulas are stored as results, nothing becomes a formula) in a hidden,
   warning-protected sheet of exactly 3 × 5 cells; the metadata row records the name, source, cell,
   row and column counts, de-duplicated tags and "whole sheet"; the result reaches the sidebar.
3. Snapshots refuse empty sheets and ranges, unknown sheets, invalid ranges, too-long names,
   SheetScribe's own sheets, ranges over 1,000,000 cells and snapshots that would pass the
   10-million-cell limit; whole columns are limited to the filled rows; `Notes!A1:A2` is taken from
   that sheet.
4. The snapshot list reaches the sidebar as plain data, newest first, with times in the
   spreadsheet's time zone (Europe/Berlin in the test); a snapshot whose sheet was deleted is flagged;
   listing creates no sheet; the sidebar start-up data lists only the user's sheets.
5. Comparing finds one added, one removed and two changed rows after inserting, deleting and editing
   rows (rows below an inserted row are not marked as changed), including `0` → empty; the comparison
   sheet has the expected rows, columns and colours; a deleted row plus a different new row is not
   mistaken for an edit; `0` and `FALSE` becoming empty are both detected.
6. An inserted column (Region) and a deleted column (Due) are matched by header name and reported,
   not counted as row changes; without a header row columns are compared by position.
7. A key column (ID, case-insensitive name) matches sorted rows so only the real edit remains; "ignore
   case" and "ignore extra spaces" remove it; "list only changed rows" leaves out unchanged rows;
   an unknown key column gives a clear message; duplicate keys are matched in order.
8. Two snapshots are compared older → newer whichever is chosen first; comparing with current data
   follows a whole-sheet snapshot to newly appended rows and a fixed range to the same cells; the same
   snapshot twice and a deleted source sheet give clear messages.
9. A 3,000-row table with two inserted rows and one edit is compared exactly within seconds; a
   reshuffle of 2,100 rows is aligned approximately, says so, and accounts for every row.
10. Comparison sheets are saved to Drive as PDF (from HTML) and CSV (quoted, formula-safe); changed
    text starting with `=` stays text in the comparison sheet; a sheet that is not a comparison is
    refused.
11. Snapshots are deleted one by one (sheet and metadata), by age via the menu (No keeps them, Yes
    deletes the one older than 30 days), automatic ones, and all comparison sheets.
12. The schedule is validated (sheet, hour, day of month, number to keep, range), creates one trigger
    per user (`everyDays(1).atHour(18).inTimezone('Asia/Tokyo')`, or `everyHours(1)`), replaces it
    when saved again, describes itself ("On the last day of every month at 07:00 (Asia/Tokyo)"),
    removes the trigger when turned off and keeps the settings for next time.
13. With the clock frozen: a weekly Tuesday schedule does nothing on a Monday; a monthly "last day"
    schedule runs on November 30 once per slot (a second run in the same slot does nothing); hourly runs
    keep only the latest two automatic snapshots and never delete manual ones; a renamed source sheet is
    reported as the last error; a trigger whose schedule was turned off removes itself.
14. Version 1.0 data: a header-less metadata sheet is repaired when listing, a snapshot sheet with the
    old header row is compared correctly, an old schedule with `maxSnapshots` and `-1` is read as
    "keep 7, last day", the "File Size (KB)" estimate becomes the real cell count, and a metadata
    sheet holding other data is never changed.
15. Settings are validated and saved, the unused 1.0 setting is removed, and the comparison defaults
    (ignore case and spaces, only changed rows) are used.
16. Quick Snapshot takes the whole sheet when one cell is selected and the selection otherwise, View
    Snapshots lists them (real line breaks), View opens a snapshot sheet, and the key column list is
    read from a snapshot's header row.

### Unit tests of the owner's features and the guards (`test/sheetscribe-owner.test.mjs`)

1. **Restore:** a snapshot is restored into the sheet and range it came from; text such as `007`
   stays text; cells outside the range are untouched; a safety snapshot (tag `pre-restore`) is saved
   first and restoring it brings the previous state back.
2. Restore asks Yes/No when it is not confirmed inline; No changes nothing; the safety snapshot can be
   switched off.
3. Restore refuses unknown snapshots, a deleted target sheet and a hand-edited metadata row that points
   at a SheetScribe sheet (the metadata sheet is not changed).
4. Restore grows the sheet when rows or columns were deleted since the snapshot.
5. **Changed-cells list:** one row per differing cell with its real address, header name, before,
   after and kind of change; added columns, appended rows and emptied cells are covered; text such as
   `=1+1` stays text; colours per kind; the default comparison is unchanged.
6. The changed-cells list for removed rows and for identical data ("No cells differ").
7. **Retention policy:** validation messages, saving, preview (stored and unsaved form values), the
   confirmation (`confirm` asks Yes/No, `confirmed` skips it, nothing without either), automatic
   snapshots only unless "also delete snapshots taken by hand", age and count rules.
8. The scheduled snapshot applies the retention policy instead of the schedule's own limit while the
   policy is on, and the schedule limit applies again when it is off.
9. **Guards:** sheets of the user's that only look like SheetScribe sheets (`SheetScribe diff budget`,
   `diff_20240101`, `snapshot_123`, `snap_…` without a metadata row) are never deleted, exported or
   opened as comparisons; metadata rows edited by hand to name `Orders`, `Notes` or a look-alike sheet
   never make `deleteSnapshot`, the age clean-up, "delete automatic snapshots" or the retention policy
   delete or show (unhide) that sheet.

### Browser flow test (`test-ui/sheetscribe-flows.test.mjs`)

1. The sidebar starts with the selection, the user's sheets and an empty list.
2. A snapshot named `Before <b>review</b>` is taken and listed with source, size and tags, shown as
   text; **Use selection** fills in the range.
3. After sorting, appending and editing the data, **Compare with current** opens the Compare tab;
   the key column list is filled from the snapshot; comparing by ID shows 1 added and 1 changed row
   with the changed cell; **Save as PDF** and **Save as CSV** show Drive links.
4. A second snapshot is compared with the first: the older one is the base.
5. A weekly schedule (Friday 18:00, keep 5) is saved and described, creates the trigger in the
   spreadsheet's time zone, and turning it off removes the trigger; the form shows only the fields
   that apply.
6. Comparison sheets and a snapshot are deleted after inline confirmations.
7. The Settings dialog shows a clear message for an invalid cleanup age and saves valid settings.
8. Restore asks inline (naming the range and the safety snapshot), Cancel changes nothing, and
   **Restore now** puts the old values back and lists the safety snapshot.
9. **List only changed cells** shows the cell counts in the sidebar and lists the cell in the
   comparison sheet.
10. The retention policy form validates, previews (2 snapshots would be deleted), saves, asks inline
    and deletes only the automatic snapshots.

## The owner's version (August 2026) compared with our review

The owner's `Code.gs`, `Sidebar.html`, `Settings.html` and `appsscript.json` were the starting point
of `src/`. The January original and the owner's version differ in these places (`diff` against the
ancestor):

**Fixed by the owner (5 of our 40 bugs):** #1 (a `Settings.html` sidebar was written), #16
(`setBackgrounds` / `setFontColors` in one call each, `Code.gs:635-656`), #23 (the schedule panel
reads the saved schedule through `getAutoSnapshotSchedule`, `Code.gs:1382-1415`, and warns when the
trigger was removed), #28 (all five settings are used: `Code.gs:117-120`, `607-613`, `944-948`,
`1183-1186`), #35 (names, tags and sources are escaped in `Sidebar.html`).

**Still present in the owner's version and fixed here (35 of our 40 bugs):** every other row of the
table below; the "Owner's version" column gives the owner's `Code.gs` / `Sidebar.html` lines. Bug #31
(**View**) was attempted by the owner but still fails, see new bug N1.

**Features the owner added and kept (all of them):**

| Owner's feature | Kept as |
|---|---|
| Restore to a point in time (`restoreSnapshot`, Restore button) | `previewRestore` + `restoreSnapshot`; inline confirmation in the sidebar, Yes/No dialog when called without `{confirmed: true}`, safety snapshot first, text stored exactly, only the snapshot's own range is written, never a SheetScribe sheet |
| "List only changed cells" comparison (`compareSnapshotChangedCells`) | `changedCellsOnly` option of `compareSnapshots`; built on the row alignment instead of comparing by position, so an inserted row no longer marks everything below it |
| Retention policy (`get/save/preview/applyRetentionPolicy`, sidebar panel) | same function names; validation messages, inline confirmation, runs after each scheduled snapshot |
| Settings used by the code (formatting default, cleanup age, comparison defaults) | kept; the unused "maximum automatic snapshots" setting stays removed (the schedule has its own "keep the latest N"; with a retention policy on, the policy decides) |
| Schedule panel that shows the saved schedule and a missing trigger | `getSchedule` (already ours): shows the schedule, owner, last run, last error and "No trigger is running" |
| Escaping helpers and `jsArg` | replaced by index-based buttons; everything inserted as HTML is escaped |

**Removed from the owner's version:** nothing that worked. `getAutoSnapshotSchedule`,
`openSnapshotSheet`, `readSnapshotValues_`, `findSnapshotMetadata_`, `compareSnapshotChangedCells`,
`generateChangedCells_`, `snapshotCellNotation_`, `cleanOldAutoSnapshots`, `getOrCreateSheet` and
`include` are replaced by their reviewed equivalents (`getSchedule`, `viewSnapshot`, `snapshotValues_`,
`findSnapshot_`, the `changedCellsOnly` path, `columnLetters_`, `pruneAutoSnapshots_`,
`ensureMetadataSheet_`).

**Owner's manifest:** `spreadsheets` (full), `drive` (full) and `"timeZone": "Africa/Lagos"` were
replaced by `spreadsheets.currentonly`, `drive.file` and `Etc/UTC` (the owner's own notes say the
scope `drive` was only needed for PDF export of the whole spreadsheet, which was wrong, see #18).

### New bugs found in the owner's version

| # | Owner's version | Symptom | Fix |
|---|---|---|---|
| N1 | `Code.gs:1424-1446` | **View** (`openSnapshotSheet`) looked for the sheet in `metadata.sheetname`, `snapshotsheetname` or `storagesheet`, columns that do not exist (the sheet is named by `snapshotid`), so every click answered "The sheet holding that snapshot could not be found". | `viewSnapshot` uses the snapshot ID and checks it is a snapshot sheet. |
| N2 | `Code.gs:309-386` | Restore wrote the raw read values with `setValues`: `007` became 7, `TRUE` a boolean and `=1+1` a live formula (formula injection), and the confirmation dialog did not say that formulas in the range become values. | Text that Sheets would parse is stored as text; the confirmation says formulas become their saved values. |
| N3 | `Code.gs:309-386` | Restore failed with Google's "coordinates outside the dimensions of the sheet" error when the sheet had lost rows or columns since the snapshot. | The sheet is grown first; an empty target needs no safety snapshot (and none is attempted). |
| N4 | `Code.gs:499-571`, `401-455` | The changed-cells list compared cell by cell by position (one inserted row listed every cell below it), wrote `before` / `after` with `setValues` (text such as `=HYPERLINK(...)` became a formula) and used `toLocaleString()` (server time zone). | Built on the row alignment; text written as text; spreadsheet time zone. |
| N5 | `Code.gs:1150-1180`, `230-250` | Snapshot deletion (single, age, automatic, retention) deleted whatever sheet was named in column A of the metadata sheet, so a metadata row edited by hand (or a mix-up) could delete the user's `Orders` sheet. Comparison deletion by name prefix would delete a user's sheet that only starts with the same words. | Only sheets named like snapshots are deleted, and a comparison sheet must also carry the SheetScribe title in its first cell (`isOwnDiffSheet_`). |
| N6 | `Code.gs:1095-1140`, `916-955` | Applying the retention policy from the trigger ran without the document lock; the policy silently overrode the schedule's "keep N" without saying so in the UI; invalid numbers were coerced to 0 without a message. | Locked; the panel explains that the policy decides while it is on; validation messages. |
| N7 | `Code.gs:1299-1313` | `saveSettings` accepted negative or non-numeric cleanup days (anything falsy became 30, a negative number was stored) and the unused `SS_MAX_AUTO_SNAPSHOTS` setting stayed in the properties. | Validated (1 to 3650); the obsolete key is removed. |
| N8 | `Sidebar.html:1243-1262` | Clean-up buttons passed fixed 30 days to the user (`confirm('... older than 30 days')`) while the server used the Settings value. | Inline confirmation naming the Settings value. |

## Bugs found in the original code

Line numbers in the "Where" column refer to the original import (commit `cec3bd1`); the last column says what the owner's version did and gives its lines. Problems marked "reproduced" were
confirmed by running the original code in the mock.

| # | Where | Symptom | Fix | Owner's version |
|---|---|---|---|---|
| 1 | `Code.gs:37-42` | Menu item **Settings** loaded `Settings.html`, which did not exist (error), and would have shown it as a sidebar. | Implemented a Settings dialog for the settings that now exist. | Fixed (`Settings.html` written, opened as a sidebar) |
| 2 | `Code.gs:150`, `162-167` | `takeSnapshot` returned metadata with a `Date`; `google.script.run` delivered `null` and the sidebar reported a failure after every snapshot (reproduced). | Plain results. | Present: `Code.gs:168-171` |
| 3 | `Code.gs:198-225` | `getSnapshots` returned Dates: once a snapshot existed, the sidebar crashed on load and the Compare tab stayed empty (reproduced). | Dates are formatted as text in the spreadsheet time zone. | Present: `Code.gs:201-224` |
| 4 | `Code.gs:200`, `238`, `684`, `797-806` | `getOrCreateSheet` created the metadata sheet without headers, visible, and switched the user to it when the sidebar loaded; the first snapshot's metadata then became the header row and was never listed (reproduced). | Sheets are created with headers when first written, the user stays on their sheet, listing never creates sheets, and header-less 1.0 sheets are repaired. | Present: `Code.gs:49`, `203`, `1244-1266`, `1359-1366` |
| 5 | `Code.gs:67` | Initialize created an unused, empty `SheetScribe Settings` sheet and left the user on it (reproduced). | Removed (and an empty 1.0 one is deleted). | Present: `Code.gs:67` |
| 6 | `Code.gs:108` | `insertSheet` made each new snapshot sheet active, so the user ended up away from their data (reproduced). | The user's sheet is re-activated. | Present: `Code.gs:108` |
| 7 | `Code.gs:115` | `setValues(getValues())` re-parsed text: `007` became 7, `TRUE` a boolean and `=1+1` a live formula in the snapshot (reproduced). | Text that Sheets would parse is stored as text. | Present: `Code.gs:115` |
| 8 | `Code.gs:127-138`, `268-269` | A 4-cell header row inside every snapshot sheet widened narrower snapshots, and comparisons read those empty columns as data (reproduced: a 2-column snapshot came back with 4 columns). | Snapshot sheets hold only the data; the counts come from the metadata. | Present: `Code.gs:130-139`, `595-596` |
| 9 | `Code.gs:99`, `268` | An empty sheet produced a "successful" empty snapshot (reproduced) that could not be compared (`getRange` with 0 rows). | Clear "nothing to snapshot" message; empty sides compare as all removed/added. | Present: `Code.gs:99`, `595` |
| 10 | `Code.gs:108` | Every snapshot sheet kept the default 1,000 × 26 grid (26,000 cells towards the 10-million-cell limit), with no size checks. | Sheets are sized to the data; limits of 1,000,000 cells per snapshot and 10 million per spreadsheet are checked first. | Present: `Code.gs:108` |
| 11 | `Code.gs:353-396` | Rows were compared by position: one inserted row marked every row below it as changed and the last one as added (reproduced). | Rows are aligned by content (common prefix/suffix, longest common subsequence, similarity pairing) or by a key column. | Present: `Code.gs:680-800` |
| 12 | `Code.gs:372-373`, `405-406` | `value \|\| ''` made `0` and `FALSE` equal to an empty cell, so those changes were missed (reproduced). | Exact canonical values. | Present: `Code.gs:716-717`, `749-750` |
| 13 | `Code.gs:341-345` | Columns were compared by position: an inserted column made every row "changed". | Columns are matched by header name; added and removed columns are reported. | Present: `Code.gs:688-692` |
| 14 | `Sidebar.html:1012`; `Code.gs:256-281` | Old and new followed the click order, so added and removed rows could be swapped. | The older snapshot is always the base. | Present: `Sidebar.html` (click order passed to `compareSnapshots`) |
| 15 | `Code.gs:303` | Cell text starting with `=` became a formula in the comparison sheet. | Text is written as text. | Present: `Code.gs:635` |
| 16 | `Code.gs:306-312` | Two API calls per cell to colour the comparison (2,000 formatting entries for a 200 × 10 table, reproduced), enough to hit the 6-minute limit on real data. | One `setValues` and one `setBackgrounds` call. | Fixed (`Code.gs:635-656`) |
| 17 | `Code.gs:436` | Changed dates were shown as JavaScript date strings. | Dates are formatted in the spreadsheet time zone. | Present: `Code.gs:777` |
| 18 | `Code.gs:481` | "Export as PDF" exported the whole spreadsheet, not the comparison, using full Drive access (a restricted scope). | The comparison is rendered as HTML, converted to PDF and saved with `drive.file`. | Present: `Code.gs:825` |
| 19 | `Code.gs:496-501` | "Export as Sheet" needed full spreadsheet access and could never work: `Range.copyTo` cannot copy to another spreadsheet. | Removed; CSV export added (and the comparison sheet can be copied with **Copy to**). | Present: `Code.gs:840-846` |
| 20 | `Code.gs:522-527` | `getProjectTriggers()` returns the user's triggers in every spreadsheet, so scheduling in one spreadsheet deleted the schedules in all others. | `getUserTriggers(spreadsheet)`. | Present: `Code.gs:866-870` |
| 21 | `Code.gs:536`, `543`, `549` | `atHour()` used the script's time zone (UTC), not the spreadsheet's. | `inTimezone(spreadsheet time zone)`; weekly and monthly days are decided in the spreadsheet's time zone. | Present: `Code.gs:880`, `887`, `893` |
| 22 | `Code.gs:548`; `Sidebar.html:664` | "Last day" passed `-1` to `onMonthDay`, which Apps Script rejects (1-31). | A daily trigger checks whether today is the last day. | Present: `Code.gs:892` |
| 23 | `Sidebar.html:1085-1097` | The Schedule tab never loaded the saved schedule ("For now, just set defaults"), so it always looked off and saving overwrote the real schedule. | The tab shows the saved schedule, its owner, last run and last error. | Fixed (`Code.gs:1382-1415`, `Sidebar.html:1162-1183`) |
| 24 | `Code.gs:584` | An automatic snapshot of "the current sheet" used whatever sheet a trigger sees first. | The schedule names its sheet and range. | Present: `Code.gs:928` |
| 25 | `Code.gs:599-601` | Automatic snapshot errors were only logged. | The last error is stored and shown in the sidebar. | Present: `Code.gs:952-954` |
| 26 | `Code.gs:572-602` | Two collaborators' triggers could each take a snapshot, and a schedule turned off by someone else left the other trigger running. | One snapshot per time slot (locked); a trigger whose schedule is off removes itself. | Present: `Code.gs:916-955` |
| 27 | `Code.gs:183`; `175-196` | Quick Snapshot with one selected cell saved just that cell. | A single cell means the whole sheet. | Present: `Code.gs:181-187` |
| 28 | `Code.gs:636`, `709-755` | All five settings were stored but never used; Clean Old Snapshots was fixed at 30 days. | Settings are used; the cleanup age comes from Settings. | Fixed (`Code.gs:117-120`, `607-613`, `944-948`, `1183-1186`) |
| 29 | `Sidebar.html:1154-1166` | The sidebar asked with `confirm()`, the server asked again with an alert, and the sidebar reported success even after No. | One inline confirmation; the server function only deletes. | Present: `Sidebar.html:938`, `1183` (server alert) |
| 30 | `Sidebar.html:1168-1187` | "Delete All Auto" sent one request per snapshot at once without error handling, so concurrent metadata row deletions could remove the wrong rows. | One server call under a lock (`deleteAutoSnapshots`). | Present: `Sidebar.html:1257` |
| 31 | `Sidebar.html:909-915` | **View** was simulated ("This would show the snapshot sheet - for now just show info"). | Opens the snapshot sheet (`viewSnapshot`). | Attempted, still broken (N1): `Code.gs:1424-1446` |
| 32 | `Code.gs:702` | `appendRow` parsed snapshot names and tags (`=…` became formulas) and failures were swallowed, leaving invisible snapshot sheets. | Text is stored as text; failures remove the half-made snapshot and are reported. | Present: `Code.gs:1264-1270` |
| 33 | `Code.gs:152`, `694` | "File Size (KB)" was an estimate (20 bytes per cell) presented as a size. | Replaced by the real cell count (1.0 data is converted). | Present: `Code.gs:155`, `1256` |
| 34 | `Code.gs:131`, `146`, `180`, `286`, `582`, `666`; `Sidebar.html:863`, `935` | Times were formatted with `toLocaleString()` in the server's (UTC) or the browser's time zone. | Spreadsheet time zone everywhere. | Present: `Code.gs:134`, `149`, `183`, `525`, `618`, `926`, `1228` |
| 35 | `Sidebar.html:748-753`, `868-877`, `940-948`, `1023` | Snapshot names, tags and sources were inserted as HTML (any collaborator could inject markup). | Everything is escaped. | Fixed (escaping in `Sidebar.html`) |
| 36 | `Sidebar.html:806`, `1055`, `1132` | Buttons used the global `event` (undefined in Firefox). | Buttons are passed or looked up by ID. | Present: `Sidebar.html:851`, `1135`, `1220` |
| 37 | `Sidebar.html:892`, `1155`, `1169` | Browser `confirm()` dialogs, which browsers may block in add-on iframes. | Inline confirmations. | Present: `Sidebar.html:938`, `1243`, `1257` |
| 38 | `Sidebar.html:1200` | Messages were inserted above the header, often out of view. | A message area under the tabs. | Present |
| 39 | `Code.gs:33`; `Sidebar.html:469-487` | Layout made for a 450-pixel sidebar (sidebars are 300 pixels). | Layout made for 300 pixels. | Present: `Code.gs:33`, `40` |
| 40 | `Code.gs:808` | Unused `include()` helper. | Removed. | Present: `Code.gs:1370` |

## Owner's checkers (`/home/user/gsheet/tools`)

Run on the final `src/` (`wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`,
`run`, `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`,
`silent`, `stub`, `dead`, `blast`): no findings, except:

- `ux` reported a 10 px badge font and an unlabelled `select#schedule-monthday` (both fixed).
- `callgraph` reports `Float64Array`, `Uint8Array` and `Int32Array` as unresolved calls. These are
  standard JavaScript typed arrays that exist in Apps Script's V8 runtime, used by the row alignment;
  the report is a false positive of its built-in list.
- `scopes`: agrees with the manifest (`drive.file` is needed by `DriveApp.createFile`; the owner's
  `spreadsheets` and `drive` scopes were broader than needed, see the manifest note above).
- `undo`, `idtest`, `crud`, `injection`, `finance`, `logic`, `locale`: they found nothing to
  exercise in SheetScribe (no generic add/undo functions by their naming rules), so they say nothing
  about restore; restore is covered by our own tests above.
- `formula`: 4 transforms kept formulas; `replaceScheduleTrigger_` is not callable by its harness.

## Known limitations

- Snapshots store values, not formulas: a comparison shows what cells contained, not how they were
  calculated. Formatting is copied for viewing but not compared.
- Without a key column, rows are matched by content. Rows that are sorted or moved show as removed
  and added; choose a key column for such data. Very large reshuffles (more than 4 million row pairs
  to align) are aligned approximately, and the result says so.
- Columns are matched by header name only when both header rows have unique, non-empty names;
  otherwise by position.
- The PDF export includes at most 2,000 rows (the CSV export includes all of them) and uses simple
  styling.
- Automatic snapshots run with the account of whoever saved the schedule; if that person loses access
  to the spreadsheet, the schedule stops until someone saves it again. Apps Script runs daily triggers
  at a random minute within the chosen hour.
- Snapshot sheets live in the spreadsheet, so they count towards its size; use the Clean up actions.
- Viewing a snapshot unhides its sheet; hide it again from the sheet tab menu.
- **Restore writes values, not formulas** (snapshots store what the cells showed; this is the same
  trap as `LIVE_TEST_FINDINGS.md` bug 1, so the confirmation says so). It only writes the range the
  snapshot came from, never formatting, and it needs the source sheet to exist. The safety snapshot
  it takes first is the way back.
- The retention policy deletes snapshots for good and, while it is on, replaces the schedule's own
  "keep the latest N" limit.
- A sheet is recognised as SheetScribe's own by its name pattern plus, for comparison sheets, the
  title in cell A1 (and, for snapshots, a row in the metadata sheet). If a user renames a comparison
  sheet's title cell, SheetScribe stops managing that sheet (it is then kept, never deleted).

## Mock differences worked around

- The mock's `Range.copyTo(destination, SpreadsheetApp.CopyPasteType.PASTE_FORMAT)` copies values and
  formulas as well as formats (real Sheets copies only formats). This hid bug 7 while formatting was
  included; the original behaviour was confirmed with formatting turned off. The new code uses the
  documented `copyTo(destination, { formatOnly: true })`, which the mock handles correctly.
- The mock does not validate `onMonthDay()` (real Apps Script rejects `-1`), so bug 22 was confirmed
  from the API documentation; the new code never calls `onMonthDay`.
- The mock's `getProjectTriggers()` only knows one spreadsheet, so bug 20 (triggers of other
  spreadsheets deleted) follows from the documented behaviour, not from a test.
- Time-dependent tests replace the script realm's `Date` with a fixed clock (`freezeClock` in the
  unit tests); no mock file was changed.

## Manual checklist for real Google Sheets

1. Install from source, reload, and check **Extensions > SheetScribe** lists Open SheetScribe,
   Initialize SheetScribe, Take Quick Snapshot, View Snapshots, Clean Old Snapshots and Settings.
2. Open the sidebar on a sheet with a header row, take a snapshot named "Before"; you stay on your
   sheet and no new sheet tab is visible.
3. Insert a row near the top, change a number to empty, delete another row and add a column. Click
   **Compare with current**: one added, one removed and one changed row, and the new column listed;
   rows below the inserted row are unchanged. Open the comparison sheet and check the colours.
4. Sort the data and compare again with **Match rows by** set to the ID column: only real edits
   remain.
5. Click **Save as PDF** and **Save as CSV**; open the links and check the files in Drive.
6. On the Schedule tab, choose every hour for the sheet, keep 2, save; after a few hours check that
   only two automatic snapshots remain. Turn the schedule off and check that no trigger is left
   (Apps Script editor > Triggers, while signed in as the same user).
7. Rename the scheduled sheet and wait for the next run: the Schedule tab shows the error.
8. Use **View** on a snapshot, try to edit it (a warning appears), and hide it again.
9. In Settings set the cleanup age to 1 day; the next day, **Clean Old Snapshots** offers to delete the
   older snapshots.
10. Restore: take a snapshot of a range that contains text such as `007`, edit and delete some cells
    and rows, click **Restore**, read the inline question (sheet, range, rows and columns), confirm,
    and check the values and that `007` is still text. Check the new `Before restore of ...`
    snapshot and restore it to go back. Put a formula inside the range first: after the restore it is
    a value (as the question said). Check a cell outside the range was not touched, and that you
    stay on your sheet.
11. Compare with **List only changed cells** ticked: the sidebar shows cell counts and the comparison
    sheet lists one row per cell with the right address (insert a row first; only the real changes
    appear).
12. Retention policy (Schedule tab): switch it on with "keep at most 2", **Preview**, **Apply now**
    and confirm; only automatic snapshots go, manual ones stay (tick "also delete snapshots taken by
    hand" to include them). Take two scheduled snapshots and check the policy, not the schedule
    limit, decides what is kept.
13. Create your own sheet called `SheetScribe diff budget` with some data, then use **Delete
    comparison sheets**: your sheet must stay.
14. (`LIVE_TEST_FINDINGS.md`) Run each action on a sheet with live formulas next to the snapshot range
    and check no formula outside the restored range changed; check dates in the comparison sheet and
    the list use your spreadsheet's time zone (File > Settings), not the add-on's.
