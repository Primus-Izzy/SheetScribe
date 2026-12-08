# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- **Settings** opened a `Settings.html` file that did not exist; the Settings dialog is now
  implemented.
- Taking a snapshot from the sidebar always showed an error: the result contained a `Date`, which
  `google.script.run` turns into `null`. The snapshot list had the same problem, so the sidebar
  crashed on load as soon as one snapshot existed. All results are now plain text and numbers.
- Opening the sidebar before **Initialize** created a visible metadata sheet without headers and
  switched the user to it; the first snapshot then became the header row and was never listed.
  Sheets are now created with headers only when needed, the user stays on their sheet, and a
  header-less sheet left by version 1.0 is repaired.
- Snapshots changed the data they saved: text such as `007`, `TRUE` or `=1+1` became a number, a
  checkbox value or a live formula. Values are now stored exactly.
- The metadata header row inside each snapshot sheet (4 cells wide) added empty columns to narrow
  snapshots, which then showed up in comparisons.
- Comparisons matched rows by position only: one inserted row marked every row below it as
  changed and the last row as added. Rows are now aligned by content (or a key column), inserted and
  deleted columns are matched by header name, and a change from `0` or `FALSE` to an empty cell is
  no longer missed.
- Comparisons used the order in which the two snapshots were clicked, so added and removed rows could
  be swapped; the older snapshot is now always the base.
- Comparison sheets were coloured with two API calls per cell (thousands for an ordinary table,
  enough to hit the 6-minute limit), and cell text starting with `=` became a formula.
- **Export as PDF** exported the whole spreadsheet instead of the comparison and needed full access
  to Google Drive; **Export as Sheet** could never work (`copyTo` cannot copy to another
  spreadsheet). The comparison is now saved as a PDF or CSV file with access to its own files only.
- Scheduling removed the user's SheetScribe triggers in *every* spreadsheet (`getProjectTriggers`),
  used the script's time zone (UTC) instead of the spreadsheet's, and "last day of the month" passed
  `-1` to `onMonthDay`, which Apps Script rejects.
- The Schedule tab never showed the saved schedule (it reset the form to defaults), so saving again
  overwrote the real schedule.
- Automatic snapshots of "the current sheet" used whatever sheet a trigger sees first, failures were
  only logged, two collaborators' triggers could take duplicate snapshots, and a schedule turned off by
  a collaborator left the trigger running.
- An empty sheet produced an empty snapshot that could not be compared; a single selected cell made
  Quick Snapshot save just that cell.
- Each snapshot sheet kept the default 1,000 × 26 grid (26,000 cells towards the 10-million-cell
  limit) and there were no size checks.
- Every setting (default formatting, cleanup age, maximum automatic snapshots, case and whitespace
  options) was stored but never used; Clean Old Snapshots was fixed at 30 days and the sidebar asked
  twice and reported success even when the user said No.
- **Delete All Auto** sent one request per snapshot at once without error handling, so metadata rows
  could be deleted in the wrong order.
- **View** only showed a message ("for now just show info"); it now opens the snapshot sheet.
- Snapshot names, tags and sources were inserted into the sidebar as HTML; buttons relied on the
  global `event` (fails in Firefox) and confirmations used the browser's `confirm()` dialog.
- Dates were shown in the server's or the browser's time zone, and the "File Size (KB)" column was an
  estimate (20 bytes per cell) presented as a size.
- Initialize created an unused, empty `SheetScribe Settings` sheet and left the user on it.

### Added

- **Restore to a point in time** (from the owner's August 2026 version): puts a snapshot back into
  the sheet and range it came from after an inline confirmation that names the range, with a safety
  snapshot of the current contents first; text is restored exactly.
- **List only changed cells** (from the owner's version): a compact comparison sheet with one row per
  differing cell (address, row, column, before, after), built on the row alignment.
- **Retention policy** (from the owner's version): keep at most N snapshots and/or delete those older
  than N days, optionally including snapshots taken by hand; preview, apply with a confirmation, and
  run automatically after each scheduled snapshot.
- Safety guards: SheetScribe only deletes, shows or exports sheets it created (name pattern plus the
  SheetScribe title in A1 for comparison sheets, a metadata row for snapshots); it never restores into
  its own sheets.
- Compare a snapshot with the current data of its range ("what changed since…"), from the snapshot
  list or the Compare tab.
- Key column matching, header-name column matching (added and removed columns are listed), "list only
  changed rows", and a Change / Old row / New row column in comparison sheets.
- A summary and the first 25 changes in the sidebar, with links to saved PDF and CSV files.
- Hourly schedules, weekly schedules on a chosen day, monthly schedules on a day or the last day,
  times in the spreadsheet's time zone, a "keep the latest N" limit, and the last run and last error
  in the sidebar.
- Settings dialog: include formatting by default, comparison defaults (header row, case, extra
  spaces, only changed rows) and the cleanup age.
- Clean-up actions for old snapshots, automatic snapshots and comparison sheets, with inline
  confirmations.
- Snapshot sheets are protected (warning only) and hidden; size checks for 1,000,000 cells per
  snapshot and the spreadsheet's 10-million-cell limit.
- Locking around snapshot, comparison and cleanup changes.
- Upgrade of version 1.0 data: header-less metadata, the old size estimate (replaced by the cell
  count), snapshots with a header row, and schedules with `maxSnapshots` or `-1` for the last day.
- Unit tests (`test/sheetscribe.test.mjs`, `test/sheetscribe-owner.test.mjs`), a browser flow test
  (`test-ui/sheetscribe-flows.test.mjs`), README, TESTING.md and Marketplace listing data.

### Changed

- OAuth scopes: `drive` (full Drive access, a restricted scope) became `drive.file`, and
  `spreadsheets` became `spreadsheets.currentonly`. The manifest time zone is `Etc/UTC`; every date is
  shown in the spreadsheet's own time zone.
- The Settings screen is a modal dialog (the owner's version opened it as a sidebar).
- Snapshot sheets are named `snap_<yyyyMMdd-HHmmss>` and hold only the data; comparison sheets are
  named `SheetScribe diff <date time>`.
- The sidebar is laid out for the 300-pixel Sheets sidebar, with inline messages, confirmations and
  busy states.
- The automatic snapshot limit moved from the unused "maximum automatic snapshots" setting to the
  schedule.

### Removed

- **Export as Sheet** (it could not work; save as CSV, or copy the comparison sheet with the sheet
  tab's **Copy to** command), the unused `SheetScribe Settings` sheet, the unused
  `SS_MAX_AUTO_SNAPSHOTS` setting, the "File Size (KB)" estimate and the unused `include()` helper.

## 1.0.0

- Original release: named snapshots of a sheet or range, a list of snapshots, colour-coded
  comparisons of two snapshots, PDF/sheet export, scheduled automatic snapshots and cleanup.
