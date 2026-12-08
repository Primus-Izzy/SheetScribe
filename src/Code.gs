/**
 * SheetScribe - Snapshot and Version Comparison System for Google Sheets
 * A comprehensive tool for capturing data snapshots and generating visual diffs
 * Author: Isreal Oyarinde
 */

const METADATA_SHEET_NAME = 'SheetScribe Metadata';
const LEGACY_SETTINGS_SHEET_NAME = 'SheetScribe Settings'; // created (empty) by version 1.0
const DIFF_SHEET_PREFIX = 'SheetScribe diff';
const SNAPSHOT_SHEET_PATTERN = /^snap_\d{8}-\d{6}(-\d+)?$/;
const LEGACY_SNAPSHOT_PATTERN = /^snapshot_\d+$/; // version 1.0: the first row of the sheet is a header
const LEGACY_DIFF_PATTERN = /^diff(_cells)?_\d+$/;
const COMPARISON_TITLE = 'SheetScribe comparison'; // first cell of every comparison sheet this add-on writes
const CURRENT_DATA = 'current';

const METADATA_HEADERS = [
  'Snapshot ID', 'Name', 'Description', 'Source Sheet', 'Source Range', 'Created Date', 'Created By',
  'Cell Count', 'Row Count', 'Column Count', 'Tags', 'Auto Generated', 'Trigger Type', 'Whole Sheet'
];
// Zero-based positions of the metadata columns.
const META = {
  id: 0, name: 1, description: 2, sourceSheet: 3, sourceRange: 4, created: 5, createdBy: 6, cells: 7,
  rows: 8, columns: 9, tags: 10, auto: 11, trigger: 12, wholeSheet: 13
};

const MAX_SNAPSHOT_CELLS = 1000000;
const SPREADSHEET_CELL_LIMIT = 10000000;
const LCS_CELL_LIMIT = 4000000;
const GAP_ALIGN_LIMIT = 250000;
const PREVIEW_CHANGES = 25;
const PDF_ROW_LIMIT = 2000;
const COLORS = {
  added: '#d9ead3', removed: '#f4cccc', changed: '#fff2cc', header: '#e8eaed', title: '#4285f4',
  addedColumn: '#b6d7a8', removedColumn: '#ea9999'
};

const SCHEDULE_KEY = 'SS_AUTO_SNAPSHOT_CONFIG';
const SCHEDULE_STATE_KEY = 'SS_AUTO_SNAPSHOT_STATE';
const TRIGGER_HANDLER = 'autoSnapshotTrigger';
const FREQUENCIES = ['hourly', 'daily', 'weekly', 'monthly'];
const WEEKDAYS = ['MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY', 'SUNDAY'];

const SETTINGS = {
  includeFormatting: { key: 'SS_DEFAULT_INCLUDE_FORMATTING', fallback: true },
  cleanupDays: { key: 'SS_AUTO_CLEANUP_DAYS', fallback: 30, min: 1, max: 3650 },
  headerRow: { key: 'SS_COMPARISON_HEADER_ROW', fallback: true },
  caseSensitive: { key: 'SS_COMPARISON_CASE_SENSITIVE', fallback: true },
  ignoreWhitespace: { key: 'SS_COMPARISON_IGNORE_WHITESPACE', fallback: false },
  showOnlyChanges: { key: 'SS_COMPARISON_ONLY_CHANGES', fallback: false }
};
// Version 1.0 stored this setting although nothing used it; the schedule now has its own limit.
const OBSOLETE_SETTING_KEYS = ['SS_MAX_AUTO_SNAPSHOTS'];

// ---------------------------------------------------------------------------
// Menu and dialogs
// ---------------------------------------------------------------------------

function onInstall(e) {
  onOpen(e);
}

/** Only builds the menu, so it also works in AuthMode.NONE. */
function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Open SheetScribe', 'openSidebar')
    .addSeparator()
    .addItem('Initialize SheetScribe', 'initializeSheetScribe')
    .addItem('Take Quick Snapshot', 'takeQuickSnapshot')
    .addItem('View Snapshots', 'viewSnapshotsList')
    .addSeparator()
    .addItem('Clean Old Snapshots', 'cleanOldSnapshots')
    .addItem('Settings', 'openSettings')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('SheetScribe');
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings').setWidth(440).setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, 'SheetScribe Settings');
}

/** Creates (or repairs) the hidden metadata sheet. Existing snapshots are kept. */
function initializeSheetScribe() {
  const ui = SpreadsheetApp.getUi();
  try {
    const count = withDocumentLock_(() => {
      const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ensureMetadataSheet_();
      if (!sheet.isSheetHidden() && spreadsheet.getActiveSheet().getSheetId() !== sheet.getSheetId()) sheet.hideSheet();
      // Version 1.0 created an empty settings sheet that nothing used.
      const legacy = spreadsheet.getSheetByName(LEGACY_SETTINGS_SHEET_NAME);
      if (legacy && legacy.getLastRow() === 0 && spreadsheet.getSheets().length > 1) spreadsheet.deleteSheet(legacy);
      return readSnapshots_(sheet).length;
    });
    ui.alert('SheetScribe', 'SheetScribe is ready' + (count ? ' (' + plural_(count, 'snapshot') + ' kept)' : '') +
      '. Open the sidebar with Extensions > SheetScribe > Open SheetScribe to take and compare snapshots.', ui.ButtonSet.OK);
  } catch (error) {
    console.error('Error initializing SheetScribe:', error);
    ui.alert('SheetScribe', 'Setup failed: ' + error.message, ui.ButtonSet.OK);
  }
}

/** Menu: snapshot of the selected cells, or of the whole sheet when a single cell is selected. */
function takeQuickSnapshot() {
  const ui = SpreadsheetApp.getUi();
  try {
    const range = SpreadsheetApp.getActiveSpreadsheet().getActiveRange();
    const sheet = range.getSheet();
    const singleCell = range.getNumRows() === 1 && range.getNumColumns() === 1;
    const snapshot = withDocumentLock_(() => createSnapshot_({
      name: 'Quick snapshot of ' + sheet.getName() + ' ' + Utilities.formatDate(new Date(), spreadsheetTimeZone_(), 'yyyy-MM-dd HH:mm'),
      description: 'Taken from the menu',
      sourceSheet: sheet.getName(),
      range: singleCell ? '' : range.getA1Notation(),
      includeFormatting: getSettings().includeFormatting
    }, 'Quick', false));
    ui.alert('SheetScribe', snapshotMessage_(snapshot), ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('SheetScribe', 'No snapshot was taken: ' + error.message, ui.ButtonSet.OK);
  }
}

function viewSnapshotsList() {
  const ui = SpreadsheetApp.getUi();
  const result = getSnapshots();
  if (!result.success) {
    ui.alert('SheetScribe', result.message, ui.ButtonSet.OK);
    return;
  }
  if (!result.snapshots.length) {
    ui.alert('SheetScribe', 'There are no snapshots yet. Use Extensions > SheetScribe > Take Quick Snapshot, or the sidebar.', ui.ButtonSet.OK);
    return;
  }
  const lines = result.snapshots.slice(0, 10).map((snapshot, index) =>
    (index + 1) + '. ' + snapshot.name + (snapshot.auto ? ' (automatic)' : '') + '\n    ' + snapshot.source + ' · ' + snapshot.created + ' · ' +
    plural_(snapshot.rows, 'row') + ' × ' + plural_(snapshot.columns, 'column'));
  if (result.snapshots.length > 10) lines.push('…and ' + (result.snapshots.length - 10) + ' more. Open the sidebar to see them all.');
  ui.alert('Snapshots (newest first)', lines.join('\n\n'), ui.ButtonSet.OK);
}

/** Menu: deletes snapshots older than the cleanup age from Settings after a confirmation. */
function cleanOldSnapshots() {
  const ui = SpreadsheetApp.getUi();
  const days = getSettings().cleanupDays;
  const old = oldSnapshotIds_(days);
  if (!old.length) {
    ui.alert('Clean Old Snapshots', 'No snapshot is older than ' + plural_(days, 'day') + '.', ui.ButtonSet.OK);
    return;
  }
  const answer = ui.alert('Clean Old Snapshots', 'Delete ' + plural_(old.length, 'snapshot') + ' older than ' + plural_(days, 'day') +
    '? This cannot be undone. (Change the age in Extensions > SheetScribe > Settings.)', ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;
  const result = deleteOldSnapshots();
  ui.alert('Clean Old Snapshots', result.message, ui.ButtonSet.OK);
}

// ---------------------------------------------------------------------------
// Sidebar data
// ---------------------------------------------------------------------------

function getSidebarData() {
  return {
    selection: getCurrentSelection(),
    sheets: getAvailableSheets(),
    snapshots: getSnapshots(),
    settings: getSettings(),
    schedule: getSchedule(),
    retention: getRetentionPolicy()
  };
}

function getCurrentSelection() {
  try {
    const range = SpreadsheetApp.getActiveSpreadsheet().getActiveRange();
    if (!range) return { success: false, message: 'Select some cells first.' };
    const sheetName = range.getSheet().getName();
    return {
      success: true,
      sheetName: sheetName,
      range: range.getA1Notation(),
      numRows: range.getNumRows(),
      numCols: range.getNumColumns(),
      isSheetScribeSheet: isSheetScribeSheet_(sheetName)
    };
  } catch (error) {
    console.error('Error getting current selection:', error);
    return { success: false, message: 'Could not read the selection: ' + error.message };
  }
}

/** The user's own visible sheets (not snapshot, comparison or metadata sheets). */
function getAvailableSheets() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = spreadsheet.getSheets()
      .filter(sheet => !sheet.isSheetHidden() && !isSheetScribeSheet_(sheet.getName()))
      .map(sheet => sheet.getName());
    const active = spreadsheet.getActiveSheet().getName();
    return { success: true, sheets: sheets, active: sheets.indexOf(active) === -1 ? '' : active };
  } catch (error) {
    console.error('Error getting available sheets:', error);
    return { success: false, message: 'Could not list the sheets: ' + error.message };
  }
}

// ---------------------------------------------------------------------------
// Snapshots
// ---------------------------------------------------------------------------

function takeSnapshot(snapshotData) {
  try {
    const snapshot = withDocumentLock_(() => createSnapshot_(snapshotData || {}, 'Manual', false));
    return { success: true, message: snapshotMessage_(snapshot), snapshot: snapshot };
  } catch (error) {
    console.error('Error taking snapshot:', error);
    return { success: false, message: error.message };
  }
}

/** Lists the snapshots, newest first, as plain data for the sidebar. */
function getSnapshots() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = spreadsheet.getSheetByName(METADATA_SHEET_NAME);
    if (!sheet) return { success: true, snapshots: [] };
    if (LEGACY_SNAPSHOT_PATTERN.test(cellText_(sheet.getRange(1, 1).getValue()))) sheet = withDocumentLock_(() => ensureMetadataSheet_());
    const timeZone = spreadsheetTimeZone_();
    const snapshots = readSnapshots_(sheet).map(meta => ({
      id: meta.id,
      name: meta.name,
      description: meta.description,
      sourceSheet: meta.sourceSheet,
      sourceRange: meta.sourceRange,
      source: rangeLabel_(meta.sourceSheet, meta.sourceRange) + (meta.wholeSheet ? ' (whole sheet)' : ''),
      created: formatDateTime_(meta.created, timeZone),
      createdMs: isDate_(meta.created) ? meta.created.getTime() : 0,
      createdBy: meta.createdBy,
      rows: meta.rows,
      columns: meta.columns,
      tags: meta.tags,
      auto: meta.auto,
      trigger: meta.trigger,
      available: isSnapshotSheetName_(meta.id) && !!spreadsheet.getSheetByName(meta.id)
    }));
    snapshots.sort((a, b) => b.createdMs - a.createdMs);
    return { success: true, snapshots: snapshots };
  } catch (error) {
    console.error('Error getting snapshots:', error);
    return { success: false, message: 'Could not read the snapshots: ' + error.message };
  }
}

function deleteSnapshot(snapshotId) {
  try {
    return withDocumentLock_(() => {
      const meta = findSnapshot_(snapshotId);
      deleteSnapshots_([meta.id]);
      return { success: true, message: 'Deleted the snapshot "' + meta.name + '".' };
    });
  } catch (error) {
    console.error('Error deleting snapshot:', error);
    return { success: false, message: error.message };
  }
}

/** Shows a snapshot's (hidden, protected) sheet so its data can be looked at. */
function viewSnapshot(snapshotId) {
  try {
    const meta = findSnapshot_(snapshotId);
    const sheet = isSnapshotSheetName_(meta.id) ? SpreadsheetApp.getActiveSpreadsheet().getSheetByName(meta.id) : null;
    if (!sheet) throw new Error('The sheet of the snapshot "' + meta.name + '" was deleted.');
    sheet.showSheet();
    SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet);
    return { success: true, message: 'Showing the snapshot "' + meta.name + '" in the sheet ' + meta.id + '. Hide it again from its sheet tab menu when you are done.' };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

/** Header names of a snapshot's first row, for choosing a key column. */
function getSnapshotColumns(snapshotId) {
  try {
    const meta = findSnapshot_(snapshotId);
    const values = snapshotValues_(meta, 1);
    const header = values.length ? values[0] : [];
    return { success: true, columns: header.map(value => displayValue_(value, spreadsheetTimeZone_()).trim()).filter(name => name !== '') };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

/** Deletes the snapshots older than the cleanup age set in Settings. */
function deleteOldSnapshots() {
  try {
    const days = getSettings().cleanupDays;
    return withDocumentLock_(() => {
      const ids = oldSnapshotIds_(days);
      deleteSnapshots_(ids);
      return { success: true, deleted: ids.length, message: ids.length ? 'Deleted ' + plural_(ids.length, 'snapshot') + ' older than ' + plural_(days, 'day') + '.' : 'No snapshot is older than ' + plural_(days, 'day') + '.' };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function deleteAutoSnapshots() {
  try {
    return withDocumentLock_(() => {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(METADATA_SHEET_NAME);
      const ids = sheet ? readSnapshots_(sheet).filter(meta => meta.auto).map(meta => meta.id) : [];
      deleteSnapshots_(ids);
      return { success: true, deleted: ids.length, message: ids.length ? 'Deleted ' + plural_(ids.length, 'automatic snapshot') + '.' : 'There are no automatic snapshots.' };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function deleteComparisonSheets() {
  try {
    return withDocumentLock_(() => {
      const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      const sheets = spreadsheet.getSheets().filter(isOwnDiffSheet_);
      let deleted = 0;
      sheets.forEach(sheet => {
        if (spreadsheet.getSheets().length > 1) {
          spreadsheet.deleteSheet(sheet);
          deleted++;
        }
      });
      return { success: true, deleted: deleted, message: deleted ? 'Deleted ' + plural_(deleted, 'comparison sheet') + '.' : 'There are no comparison sheets.' };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function createSnapshot_(data, triggerType, auto) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const timeZone = spreadsheetTimeZone_();
  const now = new Date();
  const name = String(data.name === undefined || data.name === null ? '' : data.name).trim() ||
    'Snapshot ' + Utilities.formatDate(now, timeZone, 'yyyy-MM-dd HH:mm');
  if (name.length > 100) throw new Error('The snapshot name is too long (100 characters at most).');
  const description = String(data.description || '').trim();
  if (description.length > 500) throw new Error('The description is too long (500 characters at most).');
  const tags = String(data.tags || '').split(',').map(tag => tag.trim()).filter((tag, index, all) => tag && all.indexOf(tag) === index).join(', ');
  if (tags.length > 200) throw new Error('The tags are too long (200 characters at most).');

  const source = resolveSource_(data.sourceSheet, data.range);
  const values = source.range.getValues();
  const cells = source.rows * source.columns;
  const id = uniqueSheetName_(spreadsheet, 'snap_' + Utilities.formatDate(now, timeZone, 'yyyyMMdd-HHmmss'), '-');
  const activeSheet = spreadsheet.getActiveSheet();
  const sheet = spreadsheet.insertSheet(id, spreadsheet.getNumSheets());
  spreadsheet.setActiveSheet(activeSheet); // insertSheet makes the new sheet active
  try {
    sizeSheet_(sheet, source.rows, source.columns); // each extra row and column counts towards the 10 million cell limit
    sheet.getRange(1, 1, source.rows, source.columns).setValues(values.map(row => row.map(storedValue_)));
    if (data.includeFormatting !== false) source.range.copyTo(sheet.getRange(1, 1, source.rows, source.columns), { formatOnly: true });
    sheet.hideSheet();
    sheet.protect().setDescription('SheetScribe snapshot "' + name + '"').setWarningOnly(true);
    appendMetadataRow_([
      id, asText_(name), asText_(description), asText_(source.sheet.getName()), source.a1, now, activeUserEmail_(),
      cells, source.rows, source.columns, asText_(tags), auto === true, triggerType, source.wholeSheet
    ]);
  } catch (error) {
    if (spreadsheet.getSheetByName(id)) spreadsheet.deleteSheet(sheet);
    throw error;
  }
  return {
    id: id,
    name: name,
    source: rangeLabel_(source.sheet.getName(), source.a1),
    rows: source.rows,
    columns: source.columns,
    created: formatDateTime_(now, timeZone)
  };
}

/** The filled part of a sheet or range, checked against the snapshot and spreadsheet size limits. */
function resolveSource_(sheetName, rangeText) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const name = String(sheetName === undefined || sheetName === null ? '' : sheetName).trim();
  let sheet = name ? spreadsheet.getSheetByName(name) : spreadsheet.getActiveSheet();
  if (!sheet) throw new Error('The sheet "' + name + '" does not exist.');
  const a1 = String(rangeText === undefined || rangeText === null ? '' : rangeText).trim();
  let range;
  if (a1) {
    try {
      range = a1.indexOf('!') === -1 ? sheet.getRange(a1) : spreadsheet.getRange(a1);
    } catch (error) {
      throw new Error('"' + a1 + '" is not a valid range. Use A1 notation such as A1:F200 or B:D.');
    }
    sheet = range.getSheet();
  } else {
    range = sheet.getDataRange();
  }
  if (isSheetScribeSheet_(sheet.getName())) {
    throw new Error('"' + sheet.getName() + '" belongs to SheetScribe. Choose one of your own sheets.');
  }
  const lastRow = Math.min(range.getLastRow(), sheet.getLastRow());
  const lastColumn = Math.min(range.getLastColumn(), sheet.getLastColumn());
  if (lastRow < range.getRow() || lastColumn < range.getColumn()) {
    throw new Error('There is nothing to snapshot: ' + rangeLabel_(sheet.getName(), a1 || 'the sheet') + ' is empty.');
  }
  const rows = lastRow - range.getRow() + 1;
  const columns = lastColumn - range.getColumn() + 1;
  const cells = rows * columns;
  if (cells > MAX_SNAPSHOT_CELLS) {
    throw new Error('The range has ' + cells.toLocaleString('en-US') + ' cells; a snapshot can hold at most 1,000,000. Choose a smaller range.');
  }
  const used = spreadsheet.getSheets().reduce((total, other) => total + other.getMaxRows() * other.getMaxColumns(), 0);
  if (used + cells > SPREADSHEET_CELL_LIMIT) {
    throw new Error('This snapshot (' + cells.toLocaleString('en-US') + ' cells) would take the spreadsheet over Google Sheets\' limit of 10 million cells. Delete old snapshots or comparison sheets, or snapshot a smaller range.');
  }
  const dataRange = sheet.getRange(range.getRow(), range.getColumn(), rows, columns);
  return { sheet: sheet, range: dataRange, a1: dataRange.getA1Notation(), rows: rows, columns: columns, wholeSheet: !a1 };
}

function snapshotMessage_(snapshot) {
  return 'Saved the snapshot "' + snapshot.name + '": ' + plural_(snapshot.rows, 'row') + ' × ' + plural_(snapshot.columns, 'column') + ' of ' + snapshot.source + '.';
}

/** The stored values of a snapshot (at most maxRows rows). */
function snapshotValues_(meta, maxRows) {
  const sheet = isSnapshotSheetName_(meta.id) ? SpreadsheetApp.getActiveSpreadsheet().getSheetByName(meta.id) : null;
  if (!sheet) throw new Error('The sheet of the snapshot "' + meta.name + '" was deleted, so it cannot be read. Delete the snapshot from the list.');
  const legacy = LEGACY_SNAPSHOT_PATTERN.test(meta.id);
  const firstRow = legacy ? 2 : 1;
  let rows = Math.max(sheet.getLastRow() - firstRow + 1, 0);
  if (meta.rows > 0) rows = Math.min(rows, meta.rows);
  const columns = meta.columns > 0 ? Math.min(meta.columns, sheet.getMaxColumns()) : sheet.getLastColumn();
  if (maxRows) rows = Math.min(rows, maxRows);
  if (rows < 1 || columns < 1) return [];
  return sheet.getRange(firstRow, 1, rows, columns).getValues();
}

function findSnapshot_(snapshotId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(METADATA_SHEET_NAME);
  const id = String(snapshotId === undefined || snapshotId === null ? '' : snapshotId);
  const meta = sheet ? readSnapshots_(sheet).find(snapshot => snapshot.id === id) : null;
  if (!meta) throw new Error('This snapshot no longer exists. Refresh the list.');
  return meta;
}

function oldSnapshotIds_(days) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(METADATA_SHEET_NAME);
  if (!sheet) return [];
  const cutoff = Date.now() - days * 24 * 60 * 60 * 1000;
  return readSnapshots_(sheet).filter(meta => isDate_(meta.created) && meta.created.getTime() < cutoff).map(meta => meta.id);
}

/** Deletes snapshot sheets and their metadata rows. */
function deleteSnapshots_(ids) {
  if (!ids.length) return;
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const metadata = spreadsheet.getSheetByName(METADATA_SHEET_NAME);
  ids.forEach(id => {
    // Only sheets named like SheetScribe snapshots are ever deleted, even if a metadata row was edited by hand.
    const sheet = isSnapshotSheetName_(id) ? spreadsheet.getSheetByName(id) : null;
    if (sheet && spreadsheet.getSheets().length > 1) spreadsheet.deleteSheet(sheet);
  });
  if (!metadata) return;
  const rows = readSnapshots_(metadata).filter(meta => ids.indexOf(meta.id) !== -1).map(meta => meta.row).sort((a, b) => b - a);
  rows.forEach(row => {
    if (metadata.getMaxRows() - metadata.getFrozenRows() <= 1) metadata.getRange(row, 1, 1, METADATA_HEADERS.length).clearContent();
    else metadata.deleteRow(row);
  });
}

function pruneAutoSnapshots_(keep) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(METADATA_SHEET_NAME);
  if (!sheet) return 0;
  const auto = readSnapshots_(sheet).filter(meta => meta.auto)
    .sort((a, b) => (isDate_(b.created) ? b.created.getTime() : 0) - (isDate_(a.created) ? a.created.getTime() : 0));
  const extra = auto.slice(keep).map(meta => meta.id);
  deleteSnapshots_(extra);
  return extra.length;
}

// ---------------------------------------------------------------------------
// Metadata sheet
// ---------------------------------------------------------------------------

/**
 * Returns the hidden metadata sheet, creating it when missing. Sheets written by version 1.0 are
 * upgraded: a missing header row is inserted, the "File Size (KB)" estimate becomes the real cell
 * count and the "Whole Sheet" column is added.
 */
function ensureMetadataSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(METADATA_SHEET_NAME);
  if (!sheet) {
    const activeSheet = spreadsheet.getActiveSheet();
    sheet = spreadsheet.insertSheet(METADATA_SHEET_NAME, spreadsheet.getNumSheets());
    spreadsheet.setActiveSheet(activeSheet);
    writeMetadataHeader_(sheet);
    sheet.hideSheet();
    return sheet;
  }
  if (sheet.getMaxColumns() < METADATA_HEADERS.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), METADATA_HEADERS.length - sheet.getMaxColumns());
  const firstRow = sheet.getRange(1, 1, 1, METADATA_HEADERS.length).getValues()[0];
  if (firstRow.every(value => value === '')) {
    writeMetadataHeader_(sheet);
  } else if (LEGACY_SNAPSHOT_PATTERN.test(cellText_(firstRow[0]))) {
    sheet.insertRowBefore(1); // version 1.0 appended the first snapshot without a header row
    writeMetadataHeader_(sheet);
  } else if (firstRow[0] !== METADATA_HEADERS[0]) {
    throw new Error('The sheet "' + METADATA_SHEET_NAME + '" holds other data. Rename it so SheetScribe can create its own.');
  } else {
    if (firstRow[META.cells] === 'File Size (KB)') {
      sheet.getRange(1, META.cells + 1).setValue(METADATA_HEADERS[META.cells]);
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        const counts = sheet.getRange(2, META.rows + 1, lastRow - 1, 2).getValues().map(row => [(Number(row[0]) || 0) * (Number(row[1]) || 0)]);
        sheet.getRange(2, META.cells + 1, lastRow - 1, 1).setValues(counts);
      }
    }
    METADATA_HEADERS.forEach((header, index) => {
      if (firstRow[index] === '') sheet.getRange(1, index + 1).setValue(header);
    });
  }
  return sheet;
}

function writeMetadataHeader_(sheet) {
  sheet.getRange(1, 1, 1, METADATA_HEADERS.length).setValues([METADATA_HEADERS])
    .setFontWeight('bold').setBackground(COLORS.title).setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}

function appendMetadataRow_(row) {
  const sheet = ensureMetadataSheet_();
  const target = Math.max(sheet.getLastRow(), 1) + 1;
  if (target > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), target - sheet.getMaxRows());
  sheet.getRange(target, 1, 1, METADATA_HEADERS.length).setValues([row]);
}

function readSnapshots_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const firstRow = sheet.getRange(1, 1, 1, 1).getValue();
  if (firstRow !== METADATA_HEADERS[0]) return []; // not set up (or a header-less 1.0 sheet before Initialize)
  const width = Math.min(METADATA_HEADERS.length, sheet.getMaxColumns());
  return sheet.getRange(2, 1, lastRow - 1, width).getValues().map((values, index) => ({
    row: index + 2,
    id: cellText_(values[META.id]),
    name: cellText_(values[META.name]) || cellText_(values[META.id]),
    description: cellText_(values[META.description]),
    sourceSheet: cellText_(values[META.sourceSheet]),
    sourceRange: cellText_(values[META.sourceRange]),
    created: values[META.created],
    createdBy: cellText_(values[META.createdBy]),
    rows: Number(values[META.rows]) || 0,
    columns: Number(values[META.columns]) || 0,
    tags: cellText_(values[META.tags]),
    auto: isTrue_(values[META.auto]),
    trigger: cellText_(values[META.trigger]),
    wholeSheet: isTrue_(values[META.wholeSheet])
  })).filter(meta => meta.id !== '');
}

// ---------------------------------------------------------------------------
// Restore to a point in time
// ---------------------------------------------------------------------------

/**
 * Works out what restoring a snapshot would overwrite, without changing anything: the sheet and
 * range it came from and the size of the block. Used by the sidebar for its confirmation.
 */
function previewRestore(snapshotId) {
  try {
    const plan = restorePlan_(findSnapshot_(snapshotId));
    return { success: true, message: restoreQuestion_(plan, false), target: plan.sheet.getName(), range: plan.a1, rows: plan.rows, columns: plan.columns };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function restorePlan_(meta) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(meta.sourceSheet);
  if (!sheet) throw new Error('The sheet this snapshot came from ("' + meta.sourceSheet + '") no longer exists, so there is nothing to restore into.');
  if (isSheetScribeSheet_(sheet.getName())) throw new Error('"' + sheet.getName() + '" belongs to SheetScribe and cannot be restored into.');
  const values = snapshotValues_(meta);
  if (!values.length) throw new Error('This snapshot holds no data, so there is nothing to restore.');
  const start = rangeStart_(meta.sourceRange);
  const rows = values.length;
  const columns = values[0].length;
  const a1 = sheet.getRange(start.row, start.column, rows, columns).getA1Notation();
  return { meta: meta, sheet: sheet, values: values, start: start, rows: rows, columns: columns, a1: a1 };
}

function restoreQuestion_(plan, safety) {
  return 'Restore "' + plan.meta.name + '" (taken ' + formatDateTime_(plan.meta.created, spreadsheetTimeZone_()) + ') into the sheet "' + plan.sheet.getName() + '"?\n\n' +
    'This overwrites ' + plan.a1 + ' (' + plural_(plan.rows, 'row') + ' × ' + plural_(plan.columns, 'column') + ') with the values the snapshot holds. ' +
    'Formulas in that range become their saved values.\n\n' +
    (safety === false ? 'A safety snapshot of the current contents is taken first, so the restore can be undone from the list.' : 'No safety snapshot will be taken first.');
}

/**
 * Restores the sheet and range a snapshot came from to the values it holds. The user must confirm
 * (the sidebar confirms inline and passes {confirmed: true}; otherwise a Yes/No dialog is shown),
 * and a safety snapshot of the current contents is taken first unless {skipSafetySnapshot: true}.
 * Only the range the snapshot came from is written, and never a SheetScribe sheet.
 */
function restoreSnapshot(snapshotId, options) {
  try {
    options = options || {};
    const skipSafety = options.skipSafetySnapshot === true;
    const plan = restorePlan_(findSnapshot_(snapshotId));
    if (options.confirmed !== true) {
      const ui = SpreadsheetApp.getUi();
      const answer = ui.alert('SheetScribe: restore to a point in time', restoreQuestion_(plan, skipSafety), ui.ButtonSet.YES_NO);
      if (answer !== ui.Button.YES) return { success: false, cancelled: true, message: 'Cancelled. Nothing was restored.' };
    }
    return withDocumentLock_(() => {
      const sheet = plan.sheet;
      const target = () => sheet.getRange(plan.start.row, plan.start.column, plan.rows, plan.columns);
      // The block may be bigger than the sheet is now (rows or columns were deleted since).
      const lastRow = plan.start.row + plan.rows - 1;
      const lastColumn = plan.start.column + plan.columns - 1;
      let safetyId = null;
      if (!skipSafety) {
        const hasData = sheet.getLastRow() >= plan.start.row && sheet.getLastColumn() >= plan.start.column;
        if (hasData) {
          const current = sheet.getRange(plan.start.row, plan.start.column, Math.min(plan.rows, sheet.getMaxRows() - plan.start.row + 1), Math.min(plan.columns, sheet.getMaxColumns() - plan.start.column + 1));
          if (current.getValues().some(row => row.some(value => value !== ''))) {
            try {
              safetyId = createSnapshot_({
                name: 'Before restore of ' + plan.meta.name,
                description: 'Safety snapshot taken before restoring the snapshot "' + plan.meta.name + '"',
                sourceSheet: sheet.getName(),
                range: current.getA1Notation(),
                tags: 'pre-restore',
                includeFormatting: true
              }, 'Pre-restore', false).id;
            } catch (error) {
              throw new Error('The safety snapshot failed, so nothing was restored: ' + error.message);
            }
          }
        }
      }
      if (lastRow > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), lastRow - sheet.getMaxRows());
      if (lastColumn > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), lastColumn - sheet.getMaxColumns());
      target().setValues(plan.values.map(row => row.map(storedValue_)));
      return {
        success: true,
        message: 'Restored ' + plural_(plan.rows, 'row') + ' × ' + plural_(plan.columns, 'column') + ' into ' + rangeLabel_(sheet.getName(), plan.a1) + '.' +
          (safetyId ? ' A safety snapshot of the previous contents was saved first.' : ''),
        target: sheet.getName(),
        range: plan.a1,
        safetySnapshotId: safetyId
      };
    });
  } catch (error) {
    console.error('Error restoring snapshot:', error);
    return { success: false, message: error.message };
  }
}

// ---------------------------------------------------------------------------
// Retention policy
// ---------------------------------------------------------------------------

const RETENTION_KEY = 'SS_RETENTION_POLICY';
const DAY_MS = 24 * 60 * 60 * 1000;

/** The stored retention policy: keep at most N snapshots and/or drop those older than N days. */
function getRetentionPolicy() {
  const defaults = { enabled: false, maxSnapshots: 20, maxAgeDays: 90, includeManual: false };
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(RETENTION_KEY);
    if (!raw) return defaults;
    const stored = JSON.parse(raw);
    return {
      enabled: stored.enabled === true,
      maxSnapshots: Math.max(parseInt(stored.maxSnapshots, 10) || 0, 0),
      maxAgeDays: Math.max(parseInt(stored.maxAgeDays, 10) || 0, 0),
      includeManual: stored.includeManual === true
    };
  } catch (error) {
    return defaults;
  }
}

function validateRetentionPolicy_(policy) {
  policy = policy || {};
  const whole = (value, label, max) => {
    const text = String(value === undefined || value === null ? '' : value).trim();
    if (text === '') return 0;
    const number = Number(text);
    if (!Number.isInteger(number) || number < 0 || number > max) throw new Error(label + ' must be a whole number from 0 to ' + max + ' (0 switches the rule off).');
    return number;
  };
  const next = {
    enabled: policy.enabled === true,
    maxSnapshots: whole(policy.maxSnapshots, '"Keep at most"', 500),
    maxAgeDays: whole(policy.maxAgeDays, '"Delete older than"', 3650),
    includeManual: policy.includeManual === true
  };
  if (next.enabled && !next.maxSnapshots && !next.maxAgeDays) {
    throw new Error('A retention policy needs a maximum number of snapshots or a maximum age (or both).');
  }
  return next;
}

function saveRetentionPolicy(policy) {
  try {
    const next = validateRetentionPolicy_(policy);
    PropertiesService.getDocumentProperties().setProperty(RETENTION_KEY, JSON.stringify(next));
    return { success: true, message: next.enabled ? 'Retention policy saved and switched on.' : 'Retention policy saved (switched off).', policy: next };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

/** The snapshots a policy would delete, newest first; nothing is changed. */
function retentionPlan_(policy) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(METADATA_SHEET_NAME);
  const all = sheet ? readSnapshots_(sheet) : [];
  const time = meta => (isDate_(meta.created) ? meta.created.getTime() : 0);
  const candidates = all.filter(meta => policy.includeManual || meta.auto).sort((a, b) => time(b) - time(a));
  const cutoff = Date.now() - policy.maxAgeDays * DAY_MS;
  const doomed = candidates.filter((meta, index) =>
    (policy.maxAgeDays > 0 && time(meta) < cutoff) || (policy.maxSnapshots > 0 && index >= policy.maxSnapshots));
  return { considered: candidates.length, doomed: doomed, kept: candidates.length - doomed.length };
}

/** Shows what a policy (the unsaved one from the form, or the stored one) would delete. */
function previewRetentionPolicy(policy) {
  try {
    const active = policy ? validateRetentionPolicy_(Object.assign({}, policy, { enabled: true })) : getRetentionPolicy();
    const plan = retentionPlan_(active);
    const timeZone = spreadsheetTimeZone_();
    return {
      success: true,
      considered: plan.considered,
      kept: plan.kept,
      doomed: plan.doomed.map(meta => ({ snapshotId: meta.id, name: meta.name, createdDate: formatDateTime_(meta.created, timeZone) }))
    };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

/** Deletes what the stored, enabled policy covers. Runs without asking only for the schedule. */
function applyRetentionPolicy_(policy) {
  const plan = retentionPlan_(policy);
  deleteSnapshots_(plan.doomed.map(meta => meta.id));
  return plan;
}

/**
 * Applies the stored retention policy now. {confirmed: true} (the sidebar asked inline) or
 * {confirm: true} (ask with a Yes/No dialog here) are required before anything is deleted by hand.
 */
function applyRetentionPolicy(options) {
  try {
    options = options || {};
    const policy = getRetentionPolicy();
    if (!policy.enabled) return { success: false, message: 'Switch the retention policy on and save it first.' };
    const plan = retentionPlan_(policy);
    if (!plan.doomed.length) return { success: true, deletedCount: 0, message: 'Nothing to delete: all ' + plural_(plan.considered, 'snapshot') + ' are within the policy.' };
    if (options.confirmed !== true) {
      if (options.confirm !== true) return { success: false, message: 'Confirm first: applying the policy deletes ' + plural_(plan.doomed.length, 'snapshot') + '.' };
      const ui = SpreadsheetApp.getUi();
      const names = plan.doomed.slice(0, 12).map(meta => meta.name).join('\n  ');
      const more = plan.doomed.length > 12 ? '\n  …and ' + (plan.doomed.length - 12) + ' more' : '';
      const answer = ui.alert('SheetScribe: apply retention policy', 'Delete ' + plural_(plan.doomed.length, 'snapshot') + ' and keep ' + plan.kept + '? This cannot be undone.\n\n  ' + names + more, ui.ButtonSet.YES_NO);
      if (answer !== ui.Button.YES) return { success: false, cancelled: true, message: 'Cancelled. No snapshots were deleted.' };
    }
    return withDocumentLock_(() => {
      const done = applyRetentionPolicy_(policy);
      return { success: true, deletedCount: done.doomed.length, keptCount: done.kept, message: 'Deleted ' + plural_(done.doomed.length, 'snapshot') + '; ' + done.kept + ' kept.' };
    });
  } catch (error) {
    console.error('Error applying the retention policy:', error);
    return { success: false, message: error.message };
  }
}

// ---------------------------------------------------------------------------
// Comparison
// ---------------------------------------------------------------------------

/**
 * Compares two snapshots (the older one is the base), or a snapshot with the current data of its
 * range when compareId is "current". Writes a colour-coded comparison sheet and returns a summary.
 */
function compareSnapshots(baseId, compareId, comparisonOptions) {
  try {
    return withDocumentLock_(() => {
      const options = comparisonOptions_(comparisonOptions);
      const timeZone = spreadsheetTimeZone_();
      const base = findSnapshot_(baseId);
      let older;
      let newer;
      if (compareId === CURRENT_DATA) {
        older = snapshotSide_(base, timeZone);
        newer = currentSide_(base);
      } else {
        const other = findSnapshot_(compareId);
        if (other.id === base.id) throw new Error('Choose two different snapshots.');
        const sides = [snapshotSide_(base, timeZone), snapshotSide_(other, timeZone)].sort((a, b) => a.createdMs - b.createdMs);
        older = sides[0];
        newer = sides[1];
      }
      const diff = diffTables_(older.values, newer.values, options, timeZone);
      const sheetName = writeDiffSheet_(diff, older, newer, options, timeZone);
      const summary = diff.summary;
      if (summary.cellMode) {
        return {
          success: true,
          message: summary.cellsListed ? plural_(summary.cellsListed, 'cell') + (summary.cellsListed === 1 ? ' differs (' : ' differ (') + summary.cellsModified + ' modified, ' + summary.cellsAdded + ' added, ' + summary.cellsRemoved + ' removed). They are listed in the sheet "' + sheetName + '".' : 'No cells differ. The comparison is in the sheet "' + sheetName + '".',
          diffSheetName: sheetName,
          olderLabel: older.label,
          newerLabel: newer.label,
          summary: summary,
          changes: previewChanges_(diff, older, newer, timeZone)
        };
      }
      return {
        success: true,
        message: summary.changedRows ? 'Found ' + plural_(summary.changedRows, 'changed row') + ' (' + summaryText_(summary) + '). The details are in the sheet "' + sheetName + '".' : 'No differences: ' + plural_(summary.unchangedRows, 'row') + ' match. The comparison is in the sheet "' + sheetName + '".',
        diffSheetName: sheetName,
        olderLabel: older.label,
        newerLabel: newer.label,
        summary: summary,
        changes: previewChanges_(diff, older, newer, timeZone)
      };
    });
  } catch (error) {
    console.error('Error comparing snapshots:', error);
    return { success: false, message: error.message };
  }
}

function comparisonOptions_(options) {
  const settings = getSettings();
  options = options || {};
  const flag = (name, fallback) => (typeof options[name] === 'boolean' ? options[name] : fallback);
  return {
    headerRow: flag('headerRow', settings.headerRow),
    caseSensitive: flag('caseSensitive', settings.caseSensitive),
    ignoreWhitespace: flag('ignoreWhitespace', settings.ignoreWhitespace),
    showOnlyChanges: flag('showOnlyChanges', settings.showOnlyChanges),
    changedCellsOnly: flag('changedCellsOnly', false),
    keyColumn: String(options.keyColumn || '').trim()
  };
}

function snapshotSide_(meta, timeZone) {
  const start = rangeStart_(meta.sourceRange);
  return {
    values: snapshotValues_(meta),
    label: '"' + meta.name + '" (' + rangeLabel_(meta.sourceSheet, meta.sourceRange) + ', ' + formatDateTime_(meta.created, timeZone) + ')',
    name: meta.name,
    createdMs: isDate_(meta.created) ? meta.created.getTime() : 0,
    firstRow: start.row,
    firstColumn: start.column
  };
}

/** The current data of the range a snapshot was taken from. */
function currentSide_(meta) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(meta.sourceSheet);
  if (!sheet) throw new Error('The sheet "' + meta.sourceSheet + '" no longer exists, so there is no current data to compare with.');
  let values = [];
  let range = null;
  if (meta.wholeSheet) {
    if (sheet.getLastRow() > 0 && sheet.getLastColumn() > 0) range = sheet.getDataRange();
  } else {
    const start = rangeStart_(meta.sourceRange);
    const rows = Math.min(Math.max(meta.rows, 1), sheet.getMaxRows() - start.row + 1);
    const columns = Math.min(Math.max(meta.columns, 1), sheet.getMaxColumns() - start.column + 1);
    if (rows > 0 && columns > 0) range = sheet.getRange(start.row, start.column, rows, columns);
  }
  if (range) values = range.getValues();
  const a1 = range ? range.getA1Notation() : meta.sourceRange;
  const start = range ? { row: range.getRow(), column: range.getColumn() } : rangeStart_(meta.sourceRange);
  return { values: values, label: 'current data of ' + rangeLabel_(meta.sourceSheet, a1), name: 'Current data', createdMs: Date.now(), firstRow: start.row, firstColumn: start.column };
}

/**
 * Compares two tables. Columns are matched by header name when both header rows have unique names
 * (added and removed columns are reported separately), otherwise by position. Rows are matched by a
 * key column, or else by content: identical rows stay matched (longest common subsequence) and the
 * rows between them are paired up as changed rows; the rest are added or removed.
 */
function diffTables_(oldTable, newTable, options, timeZone) {
  const useHeader = options.headerRow && (oldTable.length > 0 || newTable.length > 0);
  const oldHeader = useHeader && oldTable.length ? oldTable[0] : [];
  const newHeader = useHeader && newTable.length ? newTable[0] : [];
  const oldRows = useHeader ? oldTable.slice(1) : oldTable;
  const newRows = useHeader ? newTable.slice(1) : newTable;
  const oldWidth = oldTable.length ? oldTable[0].length : 0;
  const newWidth = newTable.length ? newTable[0].length : 0;
  const alignment = alignColumns_(oldHeader, newHeader, oldWidth, newWidth, useHeader, timeZone);
  const columns = alignment.columns;
  const shared = columns.filter(column => column.status === 'same');
  const key = value => canonicalValue_(value, options);

  let pairs;
  let matchedBy;
  let approximate = false;
  if (options.keyColumn) {
    const wanted = options.keyColumn.toLowerCase();
    const keyColumn = columns.find(column => column.status === 'same' && column.name.toLowerCase() === wanted);
    if (!keyColumn) throw new Error('The key column "' + options.keyColumn + '" is not in both snapshots. Choose another column or match rows automatically.');
    pairs = matchRowsByKey_(oldRows.map(row => key(row[keyColumn.oldIndex])), newRows.map(row => key(row[keyColumn.newIndex])));
    matchedBy = 'the "' + keyColumn.name + '" column';
  } else {
    const oldCells = oldRows.map(row => shared.map(column => key(row[column.oldIndex])));
    const newCells = newRows.map(row => shared.map(column => key(row[column.newIndex])));
    // Two rows are the same record, edited, when half of their cells are equal or their first
    // column (usually an ID or a name) is.
    const similarity = (i, j) => {
      const equal = oldCells[i].reduce((count, value, c) => count + (value === newCells[j][c] ? 1 : 0), 0);
      const sameFirst = oldCells[i].length > 0 && oldCells[i][0] !== '' && oldCells[i][0] === newCells[j][0];
      return equal * 2 >= oldCells[i].length || sameFirst ? equal : 0;
    };
    const matched = matchRowsByContent_(oldCells.map(cells => JSON.stringify(cells)), newCells.map(cells => JSON.stringify(cells)), similarity);
    pairs = matched.pairs;
    approximate = matched.approximate;
    matchedBy = 'position and content';
  }

  const rows = [];
  const summary = {
    addedRows: 0, removedRows: 0, modifiedRows: 0, unchangedRows: 0, changedRows: 0, changedCells: 0,
    addedColumns: columns.filter(column => column.status === 'added').map(column => column.name),
    removedColumns: columns.filter(column => column.status === 'removed').map(column => column.name),
    matchedBy: matchedBy,
    approximate: approximate,
    columnsByName: alignment.byName
  };
  pairs.forEach(pair => {
    if (pair.oldIndex === -1) {
      rows.push({ status: 'added', oldIndex: -1, newIndex: pair.newIndex, changed: [] });
      summary.addedRows++;
    } else if (pair.newIndex === -1) {
      rows.push({ status: 'removed', oldIndex: pair.oldIndex, newIndex: -1, changed: [] });
      summary.removedRows++;
    } else {
      const oldRow = oldRows[pair.oldIndex];
      const newRow = newRows[pair.newIndex];
      const changed = [];
      columns.forEach((column, index) => {
        if (column.status === 'same' && key(oldRow[column.oldIndex]) !== key(newRow[column.newIndex])) changed.push(index);
      });
      rows.push({ status: changed.length ? 'modified' : 'unchanged', oldIndex: pair.oldIndex, newIndex: pair.newIndex, changed: changed });
      if (changed.length) {
        summary.modifiedRows++;
        summary.changedCells += changed.length;
      } else {
        summary.unchangedRows++;
      }
    }
  });
  summary.changedRows = summary.addedRows + summary.removedRows + summary.modifiedRows;
  return { columns: columns, rows: rows, oldRows: oldRows, newRows: newRows, oldHeader: oldHeader, newHeader: newHeader, useHeader: useHeader, summary: summary };
}

function alignColumns_(oldHeader, newHeader, oldWidth, newWidth, useHeader, timeZone) {
  const label = value => displayValue_(value, timeZone).trim();
  const normalize = value => label(value).toLowerCase();
  const unique = names => names.length > 0 && names.every(name => name !== '') && names.every((name, index) => names.indexOf(name) === index);
  let columns = [];
  if (useHeader) {
    const oldNames = oldHeader.map(normalize);
    const newNames = newHeader.map(normalize);
    if (unique(oldNames) && unique(newNames)) {
      newNames.forEach((name, index) => columns.push({ name: label(newHeader[index]), oldIndex: oldNames.indexOf(name), newIndex: index }));
      oldNames.forEach((name, index) => {
        if (newNames.indexOf(name) !== -1) return;
        // A removed column goes after the column that was its left neighbour.
        let position = 0;
        for (let left = index - 1; left >= 0; left--) {
          const at = columns.findIndex(column => column.oldIndex === left);
          if (at !== -1) {
            position = at + 1;
            break;
          }
        }
        columns.splice(position, 0, { name: label(oldHeader[index]), oldIndex: index, newIndex: -1 });
      });
      columns.forEach(column => {
        column.status = column.oldIndex === -1 ? 'added' : column.newIndex === -1 ? 'removed' : 'same';
      });
      return { columns: columns, byName: true };
    }
  }
  const width = Math.max(oldWidth, newWidth);
  columns = [];
  for (let index = 0; index < width; index++) {
    const name = useHeader ? label(index < newWidth ? newHeader[index] : oldHeader[index]) : '';
    columns.push({
      name: name || 'Column ' + (index + 1),
      oldIndex: index < oldWidth ? index : -1,
      newIndex: index < newWidth ? index : -1,
      status: index >= oldWidth ? 'added' : index >= newWidth ? 'removed' : 'same'
    });
  }
  return { columns: columns, byName: false };
}

/** Rows with the same key are paired in order; removed rows are listed after their old neighbour. */
function matchRowsByKey_(oldKeys, newKeys) {
  const queues = {};
  oldKeys.forEach((key, index) => {
    (queues[key] = queues[key] || []).push(index);
  });
  const partnerOfOld = oldKeys.map(() => -1);
  const pairs = newKeys.map((key, index) => {
    const queue = queues[key];
    const oldIndex = queue && queue.length ? queue.shift() : -1;
    if (oldIndex !== -1) partnerOfOld[oldIndex] = index;
    return { oldIndex: oldIndex, newIndex: index };
  });
  // Insert each removed old row after the pair that holds its nearest matched predecessor.
  const result = pairs.slice();
  for (let oldIndex = oldKeys.length - 1; oldIndex >= 0; oldIndex--) {
    if (partnerOfOld[oldIndex] !== -1) continue;
    let position = 0;
    for (let before = oldIndex - 1; before >= 0; before--) {
      if (partnerOfOld[before] !== -1) {
        position = result.findIndex(pair => pair.oldIndex === before) + 1;
        break;
      }
    }
    result.splice(position, 0, { oldIndex: oldIndex, newIndex: -1 });
  }
  return result;
}

/**
 * Aligns rows like a text diff. Between two identical rows, the remaining rows are paired up as
 * changed rows, in order and most similar first; similarity(i, j) is 0 for rows that are not the
 * same record. The rows left over are removed or added.
 */
function matchRowsByContent_(oldKeys, newKeys, similarity) {
  const ids = {};
  let nextId = 0;
  const idOf = key => (ids[key] === undefined ? (ids[key] = nextId++) : ids[key]);
  const a = oldKeys.map(idOf);
  const b = newKeys.map(idOf);
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let endA = a.length;
  let endB = b.length;
  while (endA > start && endB > start && a[endA - 1] === b[endB - 1]) {
    endA--;
    endB--;
  }
  const anchors = [];
  for (let k = 0; k < start; k++) anchors.push([k, k]);
  let approximate = false;
  const middleA = a.slice(start, endA);
  const middleB = b.slice(start, endB);
  if (middleA.length && middleB.length) {
    const found = middleA.length * middleB.length <= LCS_CELL_LIMIT ? longestCommonSubsequence_(middleA, middleB) : uniqueAnchors_(middleA, middleB);
    approximate = middleA.length * middleB.length > LCS_CELL_LIMIT;
    found.forEach(pair => anchors.push([pair[0] + start, pair[1] + start]));
  }
  for (let k = 0; k < a.length - endA; k++) anchors.push([endA + k, endB + k]);

  const pairs = [];
  let lastA = -1;
  let lastB = -1;
  const flushGap = (toA, toB) => {
    const gapA = [];
    const gapB = [];
    for (let i = lastA + 1; i < toA; i++) gapA.push(i);
    for (let j = lastB + 1; j < toB; j++) gapB.push(j);
    if (gapA.length && gapB.length && gapA.length * gapB.length <= GAP_ALIGN_LIMIT) {
      alignGap_(gapA, gapB, similarity).forEach(pair => pairs.push(pair));
      return;
    }
    // Very large gaps: pair by position (fine when rows kept their order).
    const paired = Math.min(gapA.length, gapB.length);
    for (let k = 0; k < paired; k++) {
      if (!similarity(gapA[k], gapB[k])) approximate = true;
      pairs.push({ oldIndex: gapA[k], newIndex: gapB[k] });
    }
    gapA.slice(paired).forEach(oldIndex => pairs.push({ oldIndex: oldIndex, newIndex: -1 }));
    gapB.slice(paired).forEach(newIndex => pairs.push({ oldIndex: -1, newIndex: newIndex }));
  };
  anchors.forEach(anchor => {
    flushGap(anchor[0], anchor[1]);
    pairs.push({ oldIndex: anchor[0], newIndex: anchor[1] });
    lastA = anchor[0];
    lastB = anchor[1];
  });
  flushGap(a.length, b.length);
  return { pairs: pairs, approximate: approximate };
}

/** Order-preserving pairing of two lists of rows that maximizes the number of equal cells. */
function alignGap_(gapA, gapB, score) {
  const n = gapA.length;
  const m = gapB.length;
  const width = m + 1;
  const best = new Float64Array((n + 1) * width);
  const choice = new Uint8Array((n + 1) * width); // 0: old row removed, 1: new row added, 2: paired
  for (let i = 0; i <= n; i++) {
    for (let j = 0; j <= m; j++) {
      if (!i && !j) continue;
      let value = -1;
      let pick = 0;
      if (i > 0) {
        value = best[(i - 1) * width + j];
        pick = 0;
      }
      if (j > 0 && best[i * width + j - 1] > value) {
        value = best[i * width + j - 1];
        pick = 1;
      }
      if (i > 0 && j > 0) {
        const points = score(gapA[i - 1], gapB[j - 1]);
        if (points > 0 && best[(i - 1) * width + j - 1] + points > value) {
          value = best[(i - 1) * width + j - 1] + points;
          pick = 2;
        }
      }
      best[i * width + j] = value;
      choice[i * width + j] = pick;
    }
  }
  const pairs = [];
  let i = n;
  let j = m;
  while (i > 0 || j > 0) {
    const pick = choice[i * width + j];
    if (pick === 2) {
      pairs.push({ oldIndex: gapA[--i], newIndex: gapB[--j] });
    } else if (pick === 1) {
      pairs.push({ oldIndex: -1, newIndex: gapB[--j] });
    } else {
      pairs.push({ oldIndex: gapA[--i], newIndex: -1 });
    }
  }
  return pairs.reverse();
}

function longestCommonSubsequence_(a, b) {
  const n = a.length;
  const m = b.length;
  const width = m + 1;
  const table = new Int32Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      table[i * width + j] = a[i] === b[j] ? table[(i + 1) * width + j + 1] + 1 : Math.max(table[(i + 1) * width + j], table[i * width + j + 1]);
    }
  }
  const pairs = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (a[i] === b[j]) {
      pairs.push([i, j]);
      i++;
      j++;
    } else if (table[(i + 1) * width + j] >= table[i * width + j + 1]) {
      i++;
    } else {
      j++;
    }
  }
  return pairs;
}

/** For very large changes: rows that occur once on each side, kept in order (patience diff). */
function uniqueAnchors_(a, b) {
  const positionsB = {};
  b.forEach((id, j) => {
    positionsB[id] = positionsB[id] === undefined ? j : -1;
  });
  const seenA = {};
  a.forEach(id => {
    seenA[id] = (seenA[id] || 0) + 1;
  });
  const candidates = [];
  a.forEach((id, i) => {
    if (seenA[id] === 1 && positionsB[id] !== undefined && positionsB[id] !== -1) candidates.push([i, positionsB[id]]);
  });
  // Longest increasing subsequence of the positions in b.
  const tails = [];
  const previous = new Array(candidates.length).fill(-1);
  candidates.forEach((candidate, index) => {
    let low = 0;
    let high = tails.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (candidates[tails[middle]][1] < candidate[1]) low = middle + 1;
      else high = middle;
    }
    if (low > 0) previous[index] = tails[low - 1];
    tails[low] = index;
  });
  const result = [];
  for (let index = tails.length ? tails[tails.length - 1] : -1; index !== -1; index = previous[index]) result.unshift(candidates[index]);
  return result;
}

/** The value used to decide whether two cells are equal: 7 and "7" are equal, 0 and blank are not. */
function canonicalValue_(value, options) {
  if (value === '' || value === null || value === undefined) return '';
  let text;
  if (isDate_(value)) text = '\u0001' + value.getTime();
  else if (typeof value === 'boolean') text = value ? 'TRUE' : 'FALSE';
  else text = String(value);
  if (options.ignoreWhitespace) text = text.replace(/\s+/g, ' ').trim();
  if (!options.caseSensitive) text = text.toLowerCase();
  return text;
}

function writeDiffSheet_(diff, older, newer, options, timeZone) {
  if (options.changedCellsOnly) return writeChangedCellsSheet_(diff, older, newer, timeZone);
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const summary = diff.summary;
  const name = uniqueSheetName_(spreadsheet, DIFF_SHEET_PREFIX + ' ' + Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm'), ' #');
  const sheet = spreadsheet.insertSheet(name, spreadsheet.getNumSheets());
  const columnsText = (summary.addedColumns.length ? 'added ' + summary.addedColumns.join(', ') : 'none added') + '; ' +
    (summary.removedColumns.length ? 'removed ' + summary.removedColumns.join(', ') : 'none removed') +
    (summary.columnsByName ? ' (matched by header name)' : ' (matched by position)');
  const optionText = [options.caseSensitive ? '' : 'ignoring case', options.ignoreWhitespace ? 'ignoring extra spaces' : '', options.showOnlyChanges ? 'only changed rows listed' : '']
    .filter(Boolean).join(', ');
  const title = [
    [COMPARISON_TITLE],
    ['Older: ' + older.label],
    ['Newer: ' + newer.label],
    ['Rows: ' + summaryText_(summary) + ', ' + summary.unchangedRows + ' unchanged'],
    ['Columns: ' + columnsText],
    ['Rows matched by ' + summary.matchedBy + (summary.approximate ? ' (approximate: too many changes to align exactly)' : '') + (optionText ? '; ' + optionText : '')],
    ['Colours: green = added row, red = removed row, yellow = changed cell (shown as old → new)']
  ];
  const header = ['Change', 'Old row', 'New row'].concat(diff.columns.map(column =>
    column.name + (column.status === 'added' ? ' (new column)' : column.status === 'removed' ? ' (removed column)' : '')));
  const width = header.length;
  const headerBackgrounds = [COLORS.header, COLORS.header, COLORS.header].concat(diff.columns.map(column =>
    column.status === 'added' ? COLORS.addedColumn : column.status === 'removed' ? COLORS.removedColumn : COLORS.header));
  const offset = diff.useHeader ? 2 : 1; // sheet row of the first data row, relative to the range start
  const statusLabel = { added: 'Added', removed: 'Removed', modified: 'Changed', unchanged: 'Unchanged' };
  const tableValues = [header.map(storedValue_)];
  const tableBackgrounds = [headerBackgrounds];
  diff.rows.forEach(row => {
    if (options.showOnlyChanges && row.status === 'unchanged') return;
    const oldRow = row.oldIndex === -1 ? null : diff.oldRows[row.oldIndex];
    const newRow = row.newIndex === -1 ? null : diff.newRows[row.newIndex];
    const rowColor = row.status === 'added' ? COLORS.added : row.status === 'removed' ? COLORS.removed : null;
    const values = [
      statusLabel[row.status],
      oldRow ? older.firstRow + row.oldIndex + offset - 1 : '',
      newRow ? newer.firstRow + row.newIndex + offset - 1 : ''
    ];
    const backgrounds = [row.status === 'modified' ? COLORS.changed : rowColor, rowColor, rowColor];
    diff.columns.forEach((column, index) => {
      const before = oldRow && column.oldIndex !== -1 ? oldRow[column.oldIndex] : '';
      const after = newRow && column.newIndex !== -1 ? newRow[column.newIndex] : '';
      if (row.changed.indexOf(index) !== -1) {
        values.push(asText_((displayValue_(before, timeZone) || '(empty)') + ' → ' + (displayValue_(after, timeZone) || '(empty)')));
        backgrounds.push(COLORS.changed);
      } else {
        values.push(storedValue_(newRow && column.newIndex !== -1 ? after : before));
        backgrounds.push(rowColor);
      }
    });
    tableValues.push(values);
    tableBackgrounds.push(backgrounds);
  });

  const headerRow = title.length + 2;
  sizeSheet_(sheet, headerRow + tableValues.length - 1, Math.max(width, 1));
  sheet.getRange(1, 1, title.length, 1).setValues(title.map(line => [asText_(line[0])]));
  sheet.getRange(1, 1).setFontWeight('bold').setFontSize(13);
  const table = sheet.getRange(headerRow, 1, tableValues.length, width);
  table.setValues(tableValues);
  table.setBackgrounds(tableBackgrounds);
  sheet.getRange(headerRow, 1, 1, width).setFontWeight('bold');
  sheet.setFrozenRows(headerRow);
  sheet.autoResizeColumns(1, Math.min(width, 40));
  spreadsheet.setActiveSheet(sheet);
  return name;
}

/** A1 column letters for a 1-based column number. */
function columnLetters_(column) {
  let letters = '';
  let remaining = column;
  while (remaining > 0) {
    const modulo = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + modulo) + letters;
    remaining = Math.floor((remaining - modulo) / 26);
  }
  return letters;
}

/**
 * The cells that differ, one entry per cell, taken from the row alignment of diffTables_: cells of
 * added rows and of added columns are "Added", cells of removed rows and removed columns are
 * "Removed", and a cell that holds another value in a matched row is "Modified". Addresses are real
 * sheet addresses (the newer snapshot's for added and modified cells, the older one's for removed).
 */
function changedCellList_(diff, older, newer, timeZone) {
  const offset = diff.useHeader ? 2 : 1;
  const cells = [];
  const show = value => displayValue_(value, timeZone);
  const empty = value => value === '' || value === null || value === undefined;
  const address = (side, rowIndex, columnIndex) =>
    columnLetters_(side.firstColumn + columnIndex) + (side.firstRow + rowIndex + offset - 1);
  const rowNumber = (side, rowIndex) => side.firstRow + rowIndex + offset - 1;
  diff.rows.forEach(row => {
    if (row.status === 'unchanged') return;
    const oldRow = row.oldIndex === -1 ? null : diff.oldRows[row.oldIndex];
    const newRow = row.newIndex === -1 ? null : diff.newRows[row.newIndex];
    diff.columns.forEach((column, index) => {
      const before = oldRow && column.oldIndex !== -1 ? oldRow[column.oldIndex] : '';
      const after = newRow && column.newIndex !== -1 ? newRow[column.newIndex] : '';
      if (row.status === 'modified' && row.changed.indexOf(index) !== -1) {
        cells.push({ status: 'Modified', cell: address(newer, row.newIndex, column.newIndex), row: rowNumber(newer, row.newIndex), column: column.name, before: show(before), after: show(after) });
      } else if (newRow && !empty(after) && (!oldRow || column.oldIndex === -1)) {
        cells.push({ status: 'Added', cell: address(newer, row.newIndex, column.newIndex), row: rowNumber(newer, row.newIndex), column: column.name, before: '', after: show(after) });
      } else if (oldRow && !empty(before) && (!newRow || column.newIndex === -1)) {
        cells.push({ status: 'Removed', cell: address(older, row.oldIndex, column.oldIndex), row: rowNumber(older, row.oldIndex), column: column.name, before: show(before), after: '' });
      }
    });
  });
  // Added or removed columns in rows that are otherwise unchanged.
  diff.rows.forEach(row => {
    if (row.status !== 'unchanged') return;
    const oldRow = diff.oldRows[row.oldIndex];
    const newRow = diff.newRows[row.newIndex];
    diff.columns.forEach(column => {
      if (column.status === 'added' && !empty(newRow[column.newIndex])) {
        cells.push({ status: 'Added', cell: address(newer, row.newIndex, column.newIndex), row: rowNumber(newer, row.newIndex), column: column.name, before: '', after: show(newRow[column.newIndex]) });
      } else if (column.status === 'removed' && !empty(oldRow[column.oldIndex])) {
        cells.push({ status: 'Removed', cell: address(older, row.oldIndex, column.oldIndex), row: rowNumber(older, row.oldIndex), column: column.name, before: show(oldRow[column.oldIndex]), after: '' });
      }
    });
  });
  return cells;
}

/**
 * "List only changed cells": a compact comparison sheet with one row per differing cell (cell,
 * row, column, before, after), coloured by the kind of change. Values and colours are written in
 * one batched call each.
 */
function writeChangedCellsSheet_(diff, older, newer, timeZone) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const summary = diff.summary;
  const cells = changedCellList_(diff, older, newer, timeZone);
  const count = status => cells.filter(cell => cell.status === status).length;
  summary.cellsAdded = count('Added');
  summary.cellsRemoved = count('Removed');
  summary.cellsModified = count('Modified');
  summary.cellsListed = cells.length;
  summary.cellMode = true;
  const name = uniqueSheetName_(spreadsheet, DIFF_SHEET_PREFIX + ' ' + Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm'), ' #');
  const sheet = spreadsheet.insertSheet(name, spreadsheet.getNumSheets());
  const title = [
    [COMPARISON_TITLE + ' (changed cells only)'],
    ['Older: ' + older.label],
    ['Newer: ' + newer.label],
    ['Cells: ' + summary.cellsModified + ' modified, ' + summary.cellsAdded + ' added, ' + summary.cellsRemoved + ' removed'],
    ['Rows matched by ' + summary.matchedBy + (summary.approximate ? ' (approximate: too many changes to align exactly)' : '')],
    ['Colours: green = added, red = removed, yellow = modified. Cell addresses are in the newer snapshot, or in the older one for removed cells.']
  ];
  const header = ['Cell', 'Row', 'Column', 'Before', 'After', 'Change'];
  const colour = status => (status === 'Added' ? COLORS.added : status === 'Removed' ? COLORS.removed : COLORS.changed);
  const values = [header].concat(cells.length
    ? cells.map(cell => [asText_(cell.cell), cell.row, asText_(cell.column), asText_(cell.before), asText_(cell.after), cell.status])
    : [['No cells differ between these two versions.', '', '', '', '', '']]);
  const backgrounds = [header.map(() => COLORS.header)].concat(cells.length
    ? cells.map(cell => [null, null, null, colour(cell.status), colour(cell.status), colour(cell.status)])
    : [header.map(() => null)]);
  const headerRow = title.length + 2;
  sizeSheet_(sheet, headerRow + values.length - 1, header.length);
  sheet.getRange(1, 1, title.length, 1).setValues(title.map(line => [asText_(line[0])]));
  sheet.getRange(1, 1).setFontWeight('bold').setFontSize(13);
  const table = sheet.getRange(headerRow, 1, values.length, header.length);
  table.setValues(values);
  table.setBackgrounds(backgrounds);
  sheet.getRange(headerRow, 1, 1, header.length).setFontWeight('bold');
  sheet.setFrozenRows(headerRow);
  sheet.autoResizeColumns(1, header.length);
  spreadsheet.setActiveSheet(sheet);
  return name;
}

function summaryText_(summary) {
  return summary.addedRows + ' added, ' + summary.removedRows + ' removed, ' + summary.modifiedRows + ' changed (' + plural_(summary.changedCells, 'cell') + ')';
}

function previewChanges_(diff, older, newer, timeZone) {
  const offset = diff.useHeader ? 2 : 1;
  return diff.rows.filter(row => row.status !== 'unchanged').slice(0, PREVIEW_CHANGES).map(row => {
    const oldRow = row.oldIndex === -1 ? null : diff.oldRows[row.oldIndex];
    const newRow = row.newIndex === -1 ? null : diff.newRows[row.newIndex];
    const sample = (newRow || oldRow).map(value => displayValue_(value, timeZone)).filter(text => text !== '').slice(0, 3).join(' · ');
    return {
      status: row.status,
      oldRow: oldRow ? older.firstRow + row.oldIndex + offset - 1 : null,
      newRow: newRow ? newer.firstRow + row.newIndex + offset - 1 : null,
      sample: clip_(sample),
      cells: row.changed.slice(0, 6).map(index => {
        const column = diff.columns[index];
        return {
          column: column.name,
          before: clip_(displayValue_(oldRow[column.oldIndex], timeZone)),
          after: clip_(displayValue_(newRow[column.newIndex], timeZone))
        };
      }),
      moreCells: Math.max(row.changed.length - 6, 0)
    };
  });
}

/** Activates a comparison sheet. */
function openComparisonSheet(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(String(sheetName || ''));
  if (!sheet || !isOwnDiffSheet_(sheet)) return { success: false, message: 'That comparison sheet no longer exists.' };
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet);
  return { success: true, message: 'Opened "' + sheet.getName() + '".' };
}

/** Saves a comparison sheet to Google Drive as a PDF or CSV file and returns its link. */
function exportDiff(diffSheetName, exportOptions) {
  try {
    const format = exportOptions && exportOptions.format === 'csv' ? 'csv' : 'pdf';
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(String(diffSheetName || ''));
    if (!sheet || !isOwnDiffSheet_(sheet)) throw new Error('That comparison sheet no longer exists. Run the comparison again.');
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    if (lastRow < 1 || lastColumn < 1) throw new Error('The comparison sheet is empty.');
    const range = sheet.getRange(1, 1, lastRow, lastColumn);
    const values = range.getDisplayValues();
    const fileName = SpreadsheetApp.getActiveSpreadsheet().getName() + ' - ' + sheet.getName();
    let file;
    if (format === 'csv') {
      const csv = values.map(row => row.map(csvCell_).join(',')).join('\r\n');
      file = DriveApp.createFile(fileName + '.csv', csv, MimeType.CSV);
    } else {
      const html = diffHtml_(values, range.getBackgrounds(), fileName);
      const pdf = Utilities.newBlob(html, MimeType.HTML, fileName + '.html').getAs(MimeType.PDF).setName(fileName + '.pdf');
      file = DriveApp.createFile(pdf);
    }
    return { success: true, message: 'Saved "' + file.getName() + '" to your Google Drive.', fileName: file.getName(), fileUrl: file.getUrl() };
  } catch (error) {
    console.error('Error exporting diff:', error);
    return { success: false, message: 'Export failed: ' + error.message };
  }
}

function diffHtml_(values, backgrounds, title) {
  const rows = values.slice(0, PDF_ROW_LIMIT).map((row, i) => '<tr>' + row.map((text, j) => {
    const color = String(backgrounds[i][j]).toLowerCase();
    const style = color && color !== '#ffffff' && color !== 'white' ? ' style="background:' + escapeHtml_(color) + '"' : '';
    return '<td' + style + '>' + escapeHtml_(text) + '</td>';
  }).join('') + '</tr>').join('');
  const note = values.length > PDF_ROW_LIMIT ? '<p>Only the first ' + PDF_ROW_LIMIT + ' rows are included. Export as CSV for all rows.</p>' : '';
  return '<html><head><meta charset="utf-8"><title>' + escapeHtml_(title) + '</title><style>' +
    'body{font-family:Arial,sans-serif;font-size:9px}table{border-collapse:collapse}td{border:1px solid #ccc;padding:2px 4px;vertical-align:top}' +
    '</style></head><body><h3>' + escapeHtml_(title) + '</h3>' + note + '<table>' + rows + '</table></body></html>';
}

function csvCell_(text) {
  let value = String(text);
  // Keep spreadsheet apps from running cell text as a formula when the file is opened.
  if (/^[=+\-@]/.test(value) && !/^[+-]?(\d+\.?\d*|\.\d+)$/.test(value)) value = "'" + value;
  return /[",\r\n]/.test(value) ? '"' + value.replace(/"/g, '""') + '"' : value;
}

// ---------------------------------------------------------------------------
// Automatic snapshots
// ---------------------------------------------------------------------------

function getSchedule() {
  try {
    const config = readSchedule_();
    const state = readScheduleState_();
    const timeZone = spreadsheetTimeZone_();
    const me = activeUserEmail_();
    const mine = ScriptApp.getUserTriggers(SpreadsheetApp.getActiveSpreadsheet()).some(trigger => trigger.getHandlerFunction() === TRIGGER_HANDLER);
    return {
      success: true,
      schedule: Object.assign({}, config, {
        description: describeSchedule_(config, timeZone),
        timeZone: timeZone,
        ownedByMe: !!config.enabled && mine,
        owner: config.owner || '',
        ownerIsMe: !config.owner || config.owner === me,
        lastRun: state.lastRunAt ? formatDateTime_(new Date(state.lastRunAt), timeZone) : '',
        lastSnapshot: state.lastSnapshotName || '',
        lastError: state.lastError || ''
      })
    };
  } catch (error) {
    console.error('Error reading the schedule:', error);
    return { success: false, message: 'Could not read the schedule: ' + error.message };
  }
}

/** Saves the automatic snapshot schedule and replaces the current user's trigger for this spreadsheet. */
function scheduleAutoSnapshot(scheduleData) {
  try {
    const config = validateSchedule_(Object.assign(readSchedule_(), scheduleData || {}));
    withDocumentLock_(() => {
      replaceScheduleTrigger_(config);
      config.owner = config.enabled ? activeUserEmail_() : '';
      PropertiesService.getDocumentProperties().setProperty(SCHEDULE_KEY, JSON.stringify(config));
    });
    const result = getSchedule();
    result.message = config.enabled ? 'Automatic snapshots are on: ' + result.schedule.description + '.' : 'Automatic snapshots are off.';
    return result;
  } catch (error) {
    console.error('Error scheduling auto-snapshot:', error);
    return { success: false, message: error.message };
  }
}

/** Time-driven trigger: takes the scheduled snapshot when it is due. */
function autoSnapshotTrigger(e) {
  const config = readSchedule_();
  if (!config.enabled) {
    removeTrigger_(e && e.triggerUid); // the schedule was turned off, possibly by a collaborator
    return;
  }
  const timeZone = spreadsheetTimeZone_();
  const now = new Date();
  if (!scheduleIsDue_(config, now, timeZone)) return;
  const slot = Utilities.formatDate(now, timeZone, config.frequency === 'hourly' ? 'yyyy-MM-dd HH' : 'yyyy-MM-dd');
  try {
    withDocumentLock_(() => {
      if (readScheduleState_().lastSlot === slot) return; // another collaborator's trigger took it already
      const snapshot = createSnapshot_({
        name: 'Auto snapshot ' + Utilities.formatDate(now, timeZone, 'yyyy-MM-dd HH:mm'),
        description: 'Taken automatically (' + describeSchedule_(config, timeZone) + ')',
        sourceSheet: config.sourceSheet,
        range: config.range,
        tags: config.tags,
        includeFormatting: config.includeFormatting
      }, 'Auto-' + config.frequency, true);
      // A retention policy, once switched on, decides what is pruned; otherwise the schedule's own limit applies.
      const policy = getRetentionPolicy();
      if (policy.enabled) applyRetentionPolicy_(policy);
      else pruneAutoSnapshots_(config.keep);
      writeScheduleState_({ lastSlot: slot, lastRunAt: now.getTime(), lastSnapshotName: snapshot.name, lastError: '' });
    });
  } catch (error) {
    console.error('SheetScribe automatic snapshot failed:', error);
    const state = readScheduleState_();
    writeScheduleState_({ lastSlot: state.lastSlot || '', lastRunAt: now.getTime(), lastSnapshotName: state.lastSnapshotName || '', lastError: error.message });
  }
}

function validateSchedule_(data) {
  const enabled = data.enabled === true;
  const frequency = FREQUENCIES.indexOf(data.frequency) === -1 ? 'daily' : data.frequency;
  const hour = Number(data.hour);
  if (!Number.isInteger(hour) || hour < 0 || hour > 23) throw new Error('Choose an hour between 0 and 23.');
  const weekday = WEEKDAYS.indexOf(String(data.weekday || '').toUpperCase()) === -1 ? 'MONDAY' : String(data.weekday).toUpperCase();
  let monthDay = String(data.monthDay === undefined || data.monthDay === null ? '1' : data.monthDay);
  if (monthDay !== 'last') {
    const day = Number(monthDay);
    if (!Number.isInteger(day) || day < 1 || day > 28) throw new Error('Choose a day of the month from 1 to 28, or the last day.');
    monthDay = String(day);
  }
  const keep = Number(data.keep === undefined || data.keep === '' ? 10 : data.keep);
  if (!Number.isInteger(keep) || keep < 1 || keep > 100) throw new Error('Keep between 1 and 100 automatic snapshots.');
  const tags = String(data.tags || '').trim();
  if (tags.length > 200) throw new Error('The tags are too long (200 characters at most).');
  const sourceSheet = String(data.sourceSheet || '').trim();
  const range = String(data.range || '').trim();
  if (enabled) {
    if (!sourceSheet) throw new Error('Choose the sheet to snapshot automatically.');
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sourceSheet);
    if (!sheet || isSheetScribeSheet_(sourceSheet)) throw new Error('The sheet "' + sourceSheet + '" does not exist.');
    if (range) {
      try {
        sheet.getRange(range);
      } catch (error) {
        throw new Error('"' + range + '" is not a valid range. Use A1 notation such as A1:F200 or B:D, or leave it empty for the whole sheet.');
      }
    }
  }
  return {
    enabled: enabled,
    frequency: frequency,
    hour: hour,
    weekday: weekday,
    monthDay: monthDay,
    sourceSheet: sourceSheet,
    range: range,
    keep: keep,
    tags: tags,
    includeFormatting: data.includeFormatting !== false
  };
}

/** Editor add-ons may have one time-driven trigger per user and document, firing at most hourly. */
function replaceScheduleTrigger_(config) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getUserTriggers(spreadsheet)
    .filter(trigger => trigger.getHandlerFunction() === TRIGGER_HANDLER)
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  if (!config.enabled) return;
  const builder = ScriptApp.newTrigger(TRIGGER_HANDLER).timeBased();
  if (config.frequency === 'hourly') builder.everyHours(1).create();
  else builder.everyDays(1).atHour(config.hour).inTimezone(spreadsheetTimeZone_()).create();
}

function removeTrigger_(triggerUid) {
  if (!triggerUid) return;
  ScriptApp.getUserTriggers(SpreadsheetApp.getActiveSpreadsheet())
    .filter(trigger => trigger.getUniqueId() === triggerUid)
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
}

/** Daily triggers fire every day at the chosen hour; weekly and monthly schedules pick their day here. */
function scheduleIsDue_(config, now, timeZone) {
  if (config.frequency === 'weekly') return Utilities.formatDate(now, timeZone, 'u') === String(WEEKDAYS.indexOf(config.weekday) + 1);
  if (config.frequency === 'monthly') {
    if (config.monthDay === 'last') return Utilities.formatDate(new Date(now.getTime() + 24 * 60 * 60 * 1000), timeZone, 'd') === '1';
    return Utilities.formatDate(now, timeZone, 'd') === String(config.monthDay);
  }
  return true;
}

function describeSchedule_(config, timeZone) {
  if (!config.enabled) return 'Off';
  const time = (config.hour < 10 ? '0' : '') + config.hour + ':00';
  const zone = ' (' + timeZone + ')';
  if (config.frequency === 'hourly') return 'Every hour';
  if (config.frequency === 'weekly') return 'Every ' + config.weekday.charAt(0) + config.weekday.slice(1).toLowerCase() + ' at ' + time + zone;
  if (config.frequency === 'monthly') return (config.monthDay === 'last' ? 'On the last day of every month' : 'On day ' + config.monthDay + ' of every month') + ' at ' + time + zone;
  return 'Every day at ' + time + zone;
}

function readSchedule_() {
  const defaults = { enabled: false, frequency: 'daily', hour: 9, weekday: 'MONDAY', monthDay: '1', sourceSheet: '', range: '', keep: 10, tags: 'auto', includeFormatting: true, owner: '' };
  const stored = PropertiesService.getDocumentProperties().getProperty(SCHEDULE_KEY);
  if (!stored) return defaults;
  try {
    const config = Object.assign({}, defaults, JSON.parse(stored));
    // Version 1.0 stored maxSnapshots and allowed -1 for "last day" (which Apps Script rejects).
    if (config.maxSnapshots && !JSON.parse(stored).keep) config.keep = config.maxSnapshots;
    if (String(config.monthDay) === '-1') config.monthDay = 'last';
    config.monthDay = String(config.monthDay);
    delete config.maxSnapshots;
    return config;
  } catch (error) {
    return defaults;
  }
}

function readScheduleState_() {
  try {
    return JSON.parse(PropertiesService.getDocumentProperties().getProperty(SCHEDULE_STATE_KEY) || '{}') || {};
  } catch (error) {
    return {};
  }
}

function writeScheduleState_(state) {
  PropertiesService.getDocumentProperties().setProperty(SCHEDULE_STATE_KEY, JSON.stringify(state));
}

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------

function getSettings() {
  const properties = PropertiesService.getDocumentProperties().getProperties();
  const settings = {};
  Object.keys(SETTINGS).forEach(name => {
    const spec = SETTINGS[name];
    const stored = properties[spec.key];
    if (typeof spec.fallback === 'boolean') {
      settings[name] = stored === undefined ? spec.fallback : stored === 'true';
    } else {
      const number = parseInt(stored, 10);
      settings[name] = isNaN(number) ? spec.fallback : Math.min(spec.max, Math.max(spec.min, number));
    }
  });
  return settings;
}

function saveSettings(settings) {
  try {
    settings = settings || {};
    const days = Number(settings.cleanupDays);
    if (settings.cleanupDays === '' || !Number.isInteger(days) || days < 1 || days > 3650) {
      throw new Error('"Delete snapshots older than" must be a whole number of days from 1 to 3650.');
    }
    const values = {};
    Object.keys(SETTINGS).forEach(name => {
      values[SETTINGS[name].key] = name === 'cleanupDays' ? String(days) : String(settings[name] === true);
    });
    const properties = PropertiesService.getDocumentProperties();
    properties.setProperties(values);
    OBSOLETE_SETTING_KEYS.forEach(key => properties.deleteProperty(key));
    return { success: true, message: 'Settings saved.', settings: getSettings() };
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: error.message };
  }
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function isSheetScribeSheet_(name) {
  return name === METADATA_SHEET_NAME || name === LEGACY_SETTINGS_SHEET_NAME || SNAPSHOT_SHEET_PATTERN.test(name) ||
    LEGACY_SNAPSHOT_PATTERN.test(name) || isDiffSheet_(name);
}

function isDiffSheet_(name) {
  return name.indexOf(DIFF_SHEET_PREFIX + ' ') === 0 || LEGACY_DIFF_PATTERN.test(name);
}

/**
 * True only for comparison sheets this add-on wrote: the name matches AND the first cell carries the
 * title SheetScribe writes. A sheet of the user's that merely has a similar name is never touched.
 */
function isOwnDiffSheet_(sheet) {
  const name = sheet.getName();
  if (!isDiffSheet_(name) || sheet.getLastRow() < 1) return false;
  const title = cellText_(sheet.getRange(1, 1).getValue());
  if (title === COMPARISON_TITLE) return true;
  return LEGACY_DIFF_PATTERN.test(name) && /^(Comparison Report|Changed cells):/.test(title);
}

/** True for sheets that hold a snapshot (the metadata sheet decides which ones are real snapshots). */
function isSnapshotSheetName_(name) {
  return SNAPSHOT_SHEET_PATTERN.test(name) || LEGACY_SNAPSHOT_PATTERN.test(name);
}

function uniqueSheetName_(spreadsheet, base, separator) {
  let name = base;
  for (let n = 2; spreadsheet.getSheetByName(name); n++) name = base + separator + n;
  return name;
}

/** Resizes a new sheet to exactly the cells it needs. */
function sizeSheet_(sheet, rows, columns) {
  const maxRows = sheet.getMaxRows();
  const maxColumns = sheet.getMaxColumns();
  if (rows > maxRows) sheet.insertRowsAfter(maxRows, rows - maxRows);
  else if (rows < maxRows) sheet.deleteRows(rows + 1, maxRows - rows);
  if (columns > maxColumns) sheet.insertColumnsAfter(maxColumns, columns - maxColumns);
  else if (columns < maxColumns) sheet.deleteColumns(columns + 1, maxColumns - columns);
}

function rangeStart_(a1) {
  const match = /^\$?([A-Za-z]+)?\$?(\d+)?/.exec(String(a1 || ''));
  let column = 0;
  String(match && match[1] ? match[1] : 'A').toUpperCase().split('').forEach(letter => {
    column = column * 26 + letter.charCodeAt(0) - 64;
  });
  return { row: match && match[2] ? Number(match[2]) : 1, column: column };
}

/** A value to store in a sheet exactly as it was: text that Sheets would parse stays text. */
function storedValue_(value) {
  return typeof value === 'string' ? asText_(value) : value;
}

function asText_(value) {
  const text = value === undefined || value === null ? '' : String(value);
  return needsTextPrefix_(text) ? "'" + text : text;
}

function needsTextPrefix_(text) {
  if (text === '') return false;
  if (/^[=+\-@']/.test(text)) return true;
  const trimmed = text.trim();
  return /^(true|false)$/i.test(trimmed) ||
    /^#(N\/A|REF!|VALUE!|DIV\/0!|NUM!|NAME\?|NULL!|ERROR!)$/i.test(trimmed) ||
    /^[(]?[$€£¥₹]?\s*[\d.,]*\d[\d.,]*\s*%?[)]?$/.test(trimmed) ||
    /^\d+(\.\d+)?e[-+]?\d+$/i.test(trimmed) ||
    /^\d{1,4}[\/.\-]\d{1,2}([\/.\-]\d{1,4})?(\s+\d{1,2}:\d{2}(:\d{2})?(\s*[ap]\.?m\.?)?)?$/i.test(trimmed) ||
    /^\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?(\s*[ap]\.?m\.?)?$/i.test(trimmed) ||
    /^(\d{1,2}[\s\-\/])?(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?([\s\-\/,]+\d{1,4}){0,2}$/i.test(trimmed);
}

function displayValue_(value, timeZone) {
  if (value === '' || value === null || value === undefined) return '';
  if (isDate_(value)) {
    const hasTime = Utilities.formatDate(value, timeZone, 'HH:mm:ss') !== '00:00:00';
    return Utilities.formatDate(value, timeZone, hasTime ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function cellText_(value) {
  if (value === undefined || value === null) return '';
  if (isDate_(value)) return formatDateTime_(value, spreadsheetTimeZone_());
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function formatDateTime_(value, timeZone) {
  if (!isDate_(value) || isNaN(value.getTime())) return value === undefined || value === null ? '' : String(value);
  return Utilities.formatDate(value, timeZone, 'MMM d, yyyy HH:mm');
}

function isDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]';
}

function isTrue_(value) {
  return value === true || String(value).toUpperCase() === 'TRUE';
}

function spreadsheetTimeZone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

function rangeLabel_(sheetName, a1) {
  const name = /^[A-Za-z0-9_]+$/.test(sheetName) ? sheetName : "'" + String(sheetName).replace(/'/g, "''") + "'";
  return name + '!' + a1;
}

function escapeHtml_(text) {
  return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function clip_(text) {
  const value = String(text);
  return value.length > 120 ? value.slice(0, 119) + '…' : value;
}

function plural_(count, noun) {
  return count + ' ' + noun + (count === 1 ? '' : 's');
}

function activeUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (error) {
    return '';
  }
}

function withDocumentLock_(work) {
  const lock = LockService.getDocumentLock();
  if (!lock) return work(); // not running in a document (cannot happen for an editor add-on)
  if (!lock.tryLock(30000)) {
    throw new Error('Another SheetScribe action is still running in this spreadsheet. Try again in a moment.');
  }
  try {
    return work();
  } finally {
    lock.releaseLock();
  }
}
