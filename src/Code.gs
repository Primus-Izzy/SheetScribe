/**
 * SheetScribe - Snapshot and Version Comparison System for Google Sheets
 * A comprehensive tool for capturing data snapshots and generating visual diffs
 * Author: Isreal Oyarinde
 */

const SNAPSHOT_PREFIX = 'snapshot_';
const DIFF_PREFIX = 'diff_';
const SETTINGS_SHEET_NAME = 'SheetScribe Settings';
const METADATA_SHEET_NAME = 'SheetScribe Metadata';

function onInstall(e) {
  onOpen(e);
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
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
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('SheetScribe - Snapshot & Diff Tool')
    .setWidth(450);
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setTitle('SheetScribe Settings')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function initializeSheetScribe() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    
    // Create Metadata Sheet (hidden)
    const metadataSheet = getOrCreateSheet(METADATA_SHEET_NAME);
    if (metadataSheet.getLastRow() <= 1) {
      const metadataHeaders = [
        'Snapshot ID', 'Name', 'Description', 'Source Sheet', 'Source Range', 
        'Created Date', 'Created By', 'File Size (KB)', 'Row Count', 'Column Count',
        'Tags', 'Auto Generated', 'Trigger Type'
      ];
      
      metadataSheet.getRange(1, 1, 1, metadataHeaders.length).setValues([metadataHeaders]);
      metadataSheet.getRange(1, 1, 1, metadataHeaders.length).setFontWeight('bold');
      metadataSheet.getRange(1, 1, 1, metadataHeaders.length).setBackground('#4285f4');
      metadataSheet.getRange(1, 1, 1, metadataHeaders.length).setFontColor('white');
      metadataSheet.setFrozenRows(1);
      
      // Hide the metadata sheet
      metadataSheet.hideSheet();
    }
    
    getOrCreateSheet(SETTINGS_SHEET_NAME);
    initializeSettings();
    
    SpreadsheetApp.getUi().alert('Success', 'SheetScribe initialized successfully! You can now take snapshots and compare data versions.', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error initializing SheetScribe:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to initialize SheetScribe: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function takeSnapshot(snapshotData) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sourceSheet = snapshotData.sourceSheet ? spreadsheet.getSheetByName(snapshotData.sourceSheet) : SpreadsheetApp.getActiveSheet();
    
    if (!sourceSheet) {
      return { success: false, message: 'Source sheet not found.' };
    }
    
    // Determine the range to snapshot
    let range;
    if (snapshotData.range && snapshotData.range.trim()) {
      try {
        range = sourceSheet.getRange(snapshotData.range);
      } catch (rangeError) {
        return { success: false, message: 'Invalid range specified: ' + snapshotData.range };
      }
    } else {
      range = sourceSheet.getDataRange();
    }
    
    if (range.getNumRows() === 0 || range.getNumColumns() === 0) {
      return { success: false, message: 'Selected range is empty.' };
    }
    
    // Generate snapshot ID
    const timestamp = new Date().getTime();
    const snapshotId = `${SNAPSHOT_PREFIX}${timestamp}`;
    
    // Create snapshot sheet
    const snapshotSheet = spreadsheet.insertSheet(snapshotId);
    
    // Copy data to snapshot sheet
    const values = range.getValues();
    const numRows = values.length;
    const numCols = values[0].length;
    
    snapshotSheet.getRange(1, 1, numRows, numCols).setValues(values);
    
    // Copy formatting if requested (falls back to the saved default setting)
    const includeFormatting = (snapshotData.includeFormatting === undefined || snapshotData.includeFormatting === null)
      ? getSettings().defaultIncludeFormatting
      : snapshotData.includeFormatting !== false;
    if (includeFormatting) {
      try {
        range.copyTo(snapshotSheet.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      } catch (formatError) {
        console.warn('Failed to copy formatting:', formatError);
      }
    }
    
    // Add metadata header
    snapshotSheet.insertRowBefore(1);
    const headerInfo = [
      `Snapshot: ${snapshotData.name}`,
      `Source: ${sourceSheet.getName()}!${range.getA1Notation()}`,
      `Created: ${new Date().toLocaleString()}`,
      `By: ${Session.getActiveUser().getEmail()}`
    ];
    
    snapshotSheet.getRange(1, 1, 1, headerInfo.length).setValues([headerInfo]);
    snapshotSheet.getRange(1, 1, 1, headerInfo.length).setBackground('#f0f0f0');
    snapshotSheet.getRange(1, 1, 1, headerInfo.length).setFontWeight('bold');
    snapshotSheet.setFrozenRows(1);
    
    // Hide the snapshot sheet
    snapshotSheet.hideSheet();
    
    // Record metadata
    const metadata = {
      snapshotId: snapshotId,
      name: snapshotData.name || `Snapshot ${new Date().toLocaleString()}`,
      description: snapshotData.description || '',
      sourceSheet: sourceSheet.getName(),
      sourceRange: range.getA1Notation(),
      createdDate: new Date(),
      createdBy: Session.getActiveUser().getEmail(),
      fileSizeKB: Math.round((numRows * numCols * 20) / 1024), // Rough estimate
      rowCount: numRows,
      columnCount: numCols,
      tags: snapshotData.tags || '',
      autoGenerated: snapshotData.autoGenerated || false,
      triggerType: snapshotData.triggerType || 'Manual'
    };
    
    saveSnapshotMetadata(metadata);
    
    return { 
      success: true, 
      message: `Snapshot "${metadata.name}" created successfully!`,
      snapshotId: snapshotId,
      metadata: metadata
    };
    
  } catch (error) {
    console.error('Error taking snapshot:', error);
    return { success: false, message: 'Failed to take snapshot: ' + error.message };
  }
}

function takeQuickSnapshot() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const range = sheet.getActiveRange();
  
  const snapshotData = {
    name: `Quick Snapshot - ${sheet.getName()} - ${new Date().toLocaleString()}`,
    description: 'Quick snapshot taken from menu',
    sourceSheet: sheet.getName(),
    range: range.getA1Notation(),
    includeFormatting: true,
    autoGenerated: false,
    triggerType: 'Quick'
  };
  
  const result = takeSnapshot(snapshotData);
  
  if (result.success) {
    SpreadsheetApp.getUi().alert('Success', result.message, SpreadsheetApp.getUi().ButtonSet.OK);
  } else {
    SpreadsheetApp.getUi().alert('Error', result.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function getSnapshots() {
  try {
    const metadataSheet = getOrCreateSheet(METADATA_SHEET_NAME);
    const data = metadataSheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, snapshots: [] };
    }
    
    const headers = data[0];
    const snapshots = data.slice(1).map(row => {
      const snapshot = {};
      headers.forEach((header, index) => {
        snapshot[header.toLowerCase().replace(/\s+/g, '')] = row[index];
      });
      return snapshot;
    });
    
    // Sort by creation date descending
    snapshots.sort((a, b) => new Date(b.createddate) - new Date(a.createddate));
    
    return { success: true, snapshots: snapshots };
    
  } catch (error) {
    console.error('Error getting snapshots:', error);
    return { success: false, message: 'Failed to get snapshots: ' + error.message };
  }
}

function deleteSnapshot(snapshotId) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    
    // Delete snapshot sheet
    const snapshotSheet = spreadsheet.getSheetByName(snapshotId);
    if (snapshotSheet) {
      spreadsheet.deleteSheet(snapshotSheet);
    }
    
    // Remove from metadata
    const metadataSheet = getOrCreateSheet(METADATA_SHEET_NAME);
    const data = metadataSheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === snapshotId) {
        metadataSheet.deleteRow(i + 1);
        break;
      }
    }
    
    return { success: true, message: 'Snapshot deleted successfully!' };
    
  } catch (error) {
    console.error('Error deleting snapshot:', error);
    return { success: false, message: 'Failed to delete snapshot: ' + error.message };
  }
}

/**
 * Reads the stored data of a snapshot sheet.
 *
 * Row 1 of a snapshot sheet is the metadata header SheetScribe writes, so the
 * captured values start at row 2. The recorded row and column counts are used
 * rather than getLastRow/getLastColumn, because the metadata header is four
 * cells wide and would otherwise widen a narrower snapshot.
 * @param {Object} metadata - Snapshot metadata row
 * @return {Array<Array>} The captured values
 */
function readSnapshotValues_(metadata) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(metadata.snapshotid);

  if (!sheet) {
    throw new Error(`The sheet holding snapshot "${metadata.name || metadata.snapshotid}" no longer exists.`);
  }

  const rowCount = parseInt(metadata.rowcount, 10);
  const columnCount = parseInt(metadata.columncount, 10);

  if (!rowCount || !columnCount || rowCount < 1 || columnCount < 1) {
    throw new Error('This snapshot has no recorded size, so it cannot be read back.');
  }

  // One batched read of the whole snapshot.
  return sheet.getRange(2, 1, rowCount, columnCount).getValues();
}

/**
 * Finds a snapshot's metadata by ID.
 * @param {string} snapshotId - Snapshot ID
 * @return {Object|null} Metadata object or null
 */
function findSnapshotMetadata_(snapshotId) {
  const result = getSnapshots();
  if (!result.success) return null;
  return result.snapshots.filter(function(s) { return s.snapshotid === snapshotId; })[0] || null;
}

/**
 * Restores a sheet to the state captured in a snapshot.
 *
 * Before anything is overwritten the user must answer YES to a confirmation
 * naming the target sheet, the range and the row count, and a safety snapshot of
 * the current contents is taken first so the restore itself can be undone.
 * @param {string} snapshotId - Snapshot to restore
 * @param {Object} [options] - {skipSafetySnapshot: boolean, confirmed: boolean}
 * @return {Object} Result object
 */
function restoreSnapshot(snapshotId, options) {
  try {
    const settings = options || {};
    const metadata = findSnapshotMetadata_(snapshotId);

    if (!metadata) {
      return { success: false, message: 'Snapshot not found.' };
    }

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const targetSheet = spreadsheet.getSheetByName(metadata.sourcesheet);

    if (!targetSheet) {
      return {
        success: false,
        message: `The sheet this snapshot came from ("${metadata.sourcesheet}") no longer exists, so there is nothing to restore into.`
      };
    }

    const values = readSnapshotValues_(metadata);
    const rowCount = values.length;
    const columnCount = values[0].length;

    // Where the snapshot came from: restore into the same top-left corner.
    const anchor = targetSheet.getRange(metadata.sourcerange);
    const targetRange = targetSheet.getRange(anchor.getRow(), anchor.getColumn(), rowCount, columnCount);
    const targetNotation = targetRange.getA1Notation();

    const ui = SpreadsheetApp.getUi();
    const question =
      `Restore "${metadata.name}" (taken ${metadata.createddate}) into sheet "${metadata.sourcesheet}"?\n\n` +
      `This overwrites ${targetNotation} — ${rowCount} row(s) x ${columnCount} column(s) — with the snapshot's values.\n\n` +
      (settings.skipSafetySnapshot === true
        ? 'No safety snapshot will be taken first.\n\n'
        : 'A safety snapshot of the current contents will be taken first, so this can be undone.\n\n') +
      'Restore now?';

    const response = ui.alert('SheetScribe: restore to a point in time', question, ui.ButtonSet.YES_NO);

    if (response !== ui.Button.YES) {
      return { success: false, cancelled: true, message: 'Cancelled. Nothing was restored.' };
    }

    let safetySnapshotId = null;
    if (settings.skipSafetySnapshot !== true) {
      const safety = takeSnapshot({
        name: `Before restore of ${metadata.name}`,
        description: `Automatic safety snapshot taken before restoring snapshot ${snapshotId}`,
        sourceSheet: metadata.sourcesheet,
        range: targetNotation,
        includeFormatting: true,
        autoGenerated: false,
        triggerType: 'Pre-restore',
        tags: 'pre-restore'
      });

      if (!safety.success) {
        return {
          success: false,
          message: 'The safety snapshot failed, so nothing was restored: ' + safety.message
        };
      }
      safetySnapshotId = safety.snapshotId;
    }

    // One batched write for the whole restored block.
    targetRange.setValues(values);

    return {
      success: true,
      message: `Restored ${rowCount} row(s) x ${columnCount} column(s) into ${metadata.sourcesheet}!${targetNotation}.` +
        (safetySnapshotId ? ' A safety snapshot of the previous contents was taken first.' : ''),
      restoredRows: rowCount,
      restoredColumns: columnCount,
      targetSheet: metadata.sourcesheet,
      targetRange: targetNotation,
      safetySnapshotId: safetySnapshotId
    };

  } catch (error) {
    console.error('Error restoring snapshot:', error);
    return { success: false, message: 'Failed to restore snapshot: ' + error.message };
  }
}

/**
 * Builds a list of only the cells that differ between two captured grids.
 * @param {Array<Array>} data1 - Values from the older snapshot
 * @param {Array<Array>} data2 - Values from the newer snapshot
 * @param {Object} options - {caseSensitive, ignoreWhitespace}
 * @return {Object} {cells: Array, summary: Object}
 */
function generateChangedCells_(data1, data2, options) {
  const caseSensitive = options && options.caseSensitive !== false;
  const ignoreWhitespace = !!(options && options.ignoreWhitespace);

  const maxRows = Math.max(data1.length, data2.length);
  const maxCols = Math.max(
    data1.length > 0 ? data1[0].length : 0,
    data2.length > 0 ? data2[0].length : 0
  );

  const cells = [];
  let added = 0;
  let removed = 0;
  let modified = 0;

  for (let row = 0; row < maxRows; row++) {
    const row1 = data1[row] || null;
    const row2 = data2[row] || null;

    for (let col = 0; col < maxCols; col++) {
      const val1 = row1 ? (row1[col] === undefined ? '' : row1[col]) : '';
      const val2 = row2 ? (row2[col] === undefined ? '' : row2[col]) : '';

      let str1 = String(val1);
      let str2 = String(val2);

      if (!caseSensitive) {
        str1 = str1.toLowerCase();
        str2 = str2.toLowerCase();
      }
      if (ignoreWhitespace) {
        str1 = str1.trim();
        str2 = str2.trim();
      }

      if (str1 === str2) continue;

      let status;
      if (!row1) {
        status = 'Added';
        added++;
      } else if (!row2) {
        status = 'Removed';
        removed++;
      } else {
        status = 'Modified';
        modified++;
      }

      cells.push({
        row: row + 1,
        col: col + 1,
        cell: snapshotCellNotation_(row + 1, col + 1),
        before: val1,
        after: val2,
        status: status
      });
    }
  }

  return {
    cells: cells,
    summary: {
      changedCells: cells.length,
      addedCells: added,
      removedCells: removed,
      modifiedCells: modified
    }
  };
}

/**
 * A1 notation for a cell inside a captured grid, relative to its top-left.
 * @param {number} row - 1-based row within the snapshot
 * @param {number} col - 1-based column within the snapshot
 * @return {string} e.g. "C4"
 */
function snapshotCellNotation_(row, col) {
  let letters = '';
  let remaining = col;

  while (remaining > 0) {
    const modulo = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + modulo) + letters;
    remaining = Math.floor((remaining - modulo) / 26);
  }

  return letters + row;
}

/**
 * Compares two snapshots and reports only the cells that actually changed,
 * one row per changed cell, highlighted by the kind of change.
 * @param {string} snapshot1Id - Older snapshot
 * @param {string} snapshot2Id - Newer snapshot
 * @param {Object} comparisonOptions - {caseSensitive, ignoreWhitespace}
 * @return {Object} Result object
 */
function compareSnapshotChangedCells(snapshot1Id, snapshot2Id, comparisonOptions) {
  try {
    const meta1 = findSnapshotMetadata_(snapshot1Id);
    const meta2 = findSnapshotMetadata_(snapshot2Id);

    if (!meta1 || !meta2) {
      return { success: false, message: 'One or both snapshots could not be found.' };
    }

    const data1 = readSnapshotValues_(meta1);
    const data2 = readSnapshotValues_(meta2);

    const savedSettings = getSettings();
    const mergedOptions = Object.assign({
      caseSensitive: savedSettings.comparisonCaseSensitive,
      ignoreWhitespace: savedSettings.comparisonIgnoreWhitespace
    }, comparisonOptions || {});

    const diff = generateChangedCells_(data1, data2, mergedOptions);

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const diffId = `${DIFF_PREFIX}cells_${new Date().getTime()}`;
    const diffSheet = spreadsheet.insertSheet(diffId);

    const rows = [];
    rows.push([`Changed cells: ${meta1.name} vs ${meta2.name}`, '', '', '', '']);
    rows.push([`Generated`, new Date().toLocaleString(), '', '', '']);
    rows.push([`Changed cells`, diff.summary.changedCells, `Modified`, diff.summary.modifiedCells, '']);
    rows.push([`Added`, diff.summary.addedCells, `Removed`, diff.summary.removedCells, '']);
    rows.push(['', '', '', '', '']);
    rows.push(['Cell', 'Row', 'Column', 'Before', 'After']);

    const headerRows = rows.length;

    diff.cells.forEach(function(change) {
      rows.push([change.cell, change.row, change.col, change.before, change.after]);
    });

    if (diff.cells.length === 0) {
      rows.push(['No cells differ between these two snapshots.', '', '', '', '']);
    }

    // One batched write for values, one for backgrounds.
    const range = diffSheet.getRange(1, 1, rows.length, 5);
    range.setValues(rows);

    const backgrounds = rows.map(function(_, index) {
      if (index === 0) return ['#4285f4', '#ffffff', '#ffffff', '#ffffff', '#ffffff'];
      if (index === headerRows - 1) return ['#e8f0fe', '#e8f0fe', '#e8f0fe', '#e8f0fe', '#e8f0fe'];
      if (index < headerRows) return ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'];

      const change = diff.cells[index - headerRows];
      if (!change) return ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'];

      const colour = change.status === 'Added' ? '#d4edda'
        : (change.status === 'Removed' ? '#f8d7da' : '#fff3cd');
      return ['#ffffff', '#ffffff', '#ffffff', colour, colour];
    });

    range.setBackgrounds(backgrounds);
    diffSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setFontColor('white');
    diffSheet.getRange(headerRows, 1, 1, 5).setFontWeight('bold');
    diffSheet.setFrozenRows(headerRows);
    diffSheet.autoResizeColumns(1, 5);

    SpreadsheetApp.setActiveSheet(diffSheet);

    return {
      success: true,
      message: `${diff.summary.changedCells} cell(s) differ between these snapshots.`,
      diffSheetName: diffId,
      summary: diff.summary
    };

  } catch (error) {
    console.error('Error comparing changed cells:', error);
    return { success: false, message: 'Failed to compare snapshots: ' + error.message };
  }
}

function compareSnapshots(snapshot1Id, snapshot2Id, comparisonOptions) {
  if (comparisonOptions && comparisonOptions.changedCellsOnly === true) {
    return compareSnapshotChangedCells(snapshot1Id, snapshot2Id, comparisonOptions);
  }

  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    
    const snapshot1Sheet = spreadsheet.getSheetByName(snapshot1Id);
    const snapshot2Sheet = spreadsheet.getSheetByName(snapshot2Id);
    
    if (!snapshot1Sheet || !snapshot2Sheet) {
      return { success: false, message: 'One or both snapshot sheets not found.' };
    }
    
    // Get snapshot data (skip the header row)
    const data1 = snapshot1Sheet.getRange(2, 1, snapshot1Sheet.getLastRow() - 1, snapshot1Sheet.getLastColumn()).getValues();
    const data2 = snapshot2Sheet.getRange(2, 1, snapshot2Sheet.getLastRow() - 1, snapshot2Sheet.getLastColumn()).getValues();
    
    // Get snapshot metadata
    const snapshots = getSnapshots();
    const snapshot1Meta = snapshots.snapshots.find(s => s.snapshotid === snapshot1Id);
    const snapshot2Meta = snapshots.snapshots.find(s => s.snapshotid === snapshot2Id);
    
    // Create diff sheet
    const diffId = `${DIFF_PREFIX}${new Date().getTime()}`;
    const diffSheet = spreadsheet.insertSheet(diffId);
    
    // Prepare diff results (saved settings provide defaults; explicit options win)
    const savedSettings = getSettings();
    const mergedOptions = Object.assign({
      caseSensitive: savedSettings.comparisonCaseSensitive,
      ignoreWhitespace: savedSettings.comparisonIgnoreWhitespace
    }, comparisonOptions || {});
    const diffResult = generateDiff(data1, data2, mergedOptions);
    
    // Write header information
    const headerInfo = [
      [`Comparison Report: ${snapshot1Meta?.name || snapshot1Id} vs ${snapshot2Meta?.name || snapshot2Id}`],
      [`Generated: ${new Date().toLocaleString()}`],
      [`Changes Found: ${diffResult.summary.totalChanges}`],
      [`Added Rows: ${diffResult.summary.addedRows} | Removed Rows: ${diffResult.summary.removedRows} | Modified Rows: ${diffResult.summary.modifiedRows}`],
      [''],
      ['Legend: 🟢 Added | 🔴 Removed | 🟡 Modified | ⚪ Unchanged']
    ];
    
    // Write header
    diffSheet.getRange(1, 1, headerInfo.length, 1).setValues(headerInfo);
    diffSheet.getRange(1, 1, headerInfo.length, 1).setFontWeight('bold');
    diffSheet.getRange(1, 1).setBackground('#4285f4').setFontColor('white');
    
    const startRow = headerInfo.length + 2;
    
    // Write diff data
    if (diffResult.diffData.length > 0) {
      const numCols = diffResult.diffData[0].length;
      const diffRange = diffSheet.getRange(startRow, 1, diffResult.diffData.length, numCols);
      diffRange.setValues(diffResult.diffData);

      // Apply formatting in two batched writes rather than two API calls per changed cell
      const backgrounds = diffResult.diffData.map(row => row.map(() => null));
      const fontColors = diffResult.diffData.map(row => row.map(() => null));

      diffResult.formatting.forEach(format => {
        if (format.row < 0 || format.row >= backgrounds.length) {
          return;
        }
        if (format.col < 0 || format.col >= numCols) {
          return;
        }
        backgrounds[format.row][format.col] = format.backgroundColor;
        if (format.fontColor) {
          fontColors[format.row][format.col] = format.fontColor;
        }
      });

      diffRange.setBackgrounds(backgrounds);
      diffRange.setFontColors(fontColors);
    }
    
    // Auto-resize columns
    for (let i = 1; i <= diffSheet.getLastColumn(); i++) {
      diffSheet.autoResizeColumn(i);
    }
    
    // Set active sheet to show results
    SpreadsheetApp.setActiveSheet(diffSheet);
    
    return {
      success: true,
      message: `Comparison complete! Found ${diffResult.summary.totalChanges} changes.`,
      diffSheetName: diffId,
      summary: diffResult.summary
    };
    
  } catch (error) {
    console.error('Error comparing snapshots:', error);
    return { success: false, message: 'Failed to compare snapshots: ' + error.message };
  }
}

function generateDiff(data1, data2, options) {
  const caseSensitive = options?.caseSensitive !== false;
  const ignoreWhitespace = options?.ignoreWhitespace || false;
  const showOnlyChanges = options?.showOnlyChanges || false;
  
  const maxRows = Math.max(data1.length, data2.length);
  const maxCols = Math.max(
    data1.length > 0 ? data1[0].length : 0,
    data2.length > 0 ? data2[0].length : 0
  );
  
  const diffData = [];
  const formatting = [];
  let addedRows = 0;
  let removedRows = 0;
  let modifiedRows = 0;
  
  for (let row = 0; row < maxRows; row++) {
    const row1 = data1[row] || [];
    const row2 = data2[row] || [];
    const diffRow = [];
    let hasChanges = false;
    let rowStatus = 'unchanged';
    
    // Determine row status
    if (!data1[row] && data2[row]) {
      rowStatus = 'added';
      addedRows++;
      hasChanges = true;
    } else if (data1[row] && !data2[row]) {
      rowStatus = 'removed';
      removedRows++;
      hasChanges = true;
    } else {
      // Check for modifications
      for (let col = 0; col < maxCols; col++) {
        const val1 = row1[col] || '';
        const val2 = row2[col] || '';
        
        let str1 = val1.toString();
        let str2 = val2.toString();
        
        if (!caseSensitive) {
          str1 = str1.toLowerCase();
          str2 = str2.toLowerCase();
        }
        
        if (ignoreWhitespace) {
          str1 = str1.trim();
          str2 = str2.trim();
        }
        
        if (str1 !== str2) {
          hasChanges = true;
          if (rowStatus === 'unchanged') {
            rowStatus = 'modified';
            modifiedRows++;
          }
        }
      }
    }
    
    // Skip unchanged rows if showOnlyChanges is true
    if (showOnlyChanges && !hasChanges) {
      continue;
    }
    
    // Build row data and formatting
    for (let col = 0; col < maxCols; col++) {
      const val1 = row1[col] || '';
      const val2 = row2[col] || '';
      
      let cellValue;
      let backgroundColor = '#ffffff';
      let fontColor = null;
      
      if (rowStatus === 'added') {
        cellValue = val2;
        backgroundColor = '#d4edda'; // Light green
        fontColor = '#155724';
      } else if (rowStatus === 'removed') {
        cellValue = val1;
        backgroundColor = '#f8d7da'; // Light red
        fontColor = '#721c24';
      } else {
        // Check individual cell changes
        let str1 = val1.toString();
        let str2 = val2.toString();
        
        if (!caseSensitive) {
          str1 = str1.toLowerCase();
          str2 = str2.toLowerCase();
        }
        
        if (ignoreWhitespace) {
          str1 = str1.trim();
          str2 = str2.trim();
        }
        
        if (str1 !== str2) {
          cellValue = `${val1} → ${val2}`;
          backgroundColor = '#fff3cd'; // Light yellow
          fontColor = '#856404';
        } else {
          cellValue = val2;
        }
      }
      
      diffRow.push(cellValue);
      formatting.push({
        row: diffData.length,
        col: col,
        backgroundColor: backgroundColor,
        fontColor: fontColor
      });
    }
    
    diffData.push(diffRow);
  }
  
  const totalChanges = addedRows + removedRows + modifiedRows;
  
  return {
    diffData: diffData,
    formatting: formatting,
    summary: {
      totalChanges: totalChanges,
      addedRows: addedRows,
      removedRows: removedRows,
      modifiedRows: modifiedRows
    }
  };
}

function exportDiff(diffSheetName, exportOptions) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const diffSheet = spreadsheet.getSheetByName(diffSheetName);
    
    if (!diffSheet) {
      return { success: false, message: 'Diff sheet not found.' };
    }
    
    if (exportOptions.format === 'pdf') {
      // Export as PDF
      const pdfBlob = spreadsheet.getAs('application/pdf');
      const filename = `${diffSheetName}_${new Date().toISOString().split('T')[0]}.pdf`;
      
      // Save to Drive
      const file = DriveApp.createFile(pdfBlob.setName(filename));
      
      return {
        success: true,
        message: 'PDF exported successfully!',
        fileId: file.getId(),
        fileUrl: file.getUrl()
      };
      
    } else if (exportOptions.format === 'sheet') {
      // Create new spreadsheet
      const newSpreadsheet = SpreadsheetApp.create(`${diffSheetName}_Export`);
      const newSheet = newSpreadsheet.getActiveSheet();
      
      // Copy data
      const sourceRange = diffSheet.getDataRange();
      sourceRange.copyTo(newSheet.getRange(1, 1));
      
      return {
        success: true,
        message: 'New spreadsheet created successfully!',
        fileId: newSpreadsheet.getId(),
        fileUrl: newSpreadsheet.getUrl()
      };
    }
    
    return { success: false, message: 'Unsupported export format.' };
    
  } catch (error) {
    console.error('Error exporting diff:', error);
    return { success: false, message: 'Failed to export diff: ' + error.message };
  }
}

function scheduleAutoSnapshot(scheduleData) {
  try {
    // Delete existing triggers for this sheet if any
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'autoSnapshotTrigger') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    
    if (scheduleData.enabled) {
      let trigger;
      
      if (scheduleData.frequency === 'daily') {
        trigger = ScriptApp.newTrigger('autoSnapshotTrigger')
          .timeBased()
          .everyDays(1)
          .atHour(scheduleData.hour || 9)
          .create();
      } else if (scheduleData.frequency === 'weekly') {
        trigger = ScriptApp.newTrigger('autoSnapshotTrigger')
          .timeBased()
          .everyWeeks(1)
          .onWeekDay(ScriptApp.WeekDay[scheduleData.weekday || 'MONDAY'])
          .atHour(scheduleData.hour || 9)
          .create();
      } else if (scheduleData.frequency === 'monthly') {
        trigger = ScriptApp.newTrigger('autoSnapshotTrigger')
          .timeBased()
          .onMonthDay(scheduleData.monthDay || 1)
          .atHour(scheduleData.hour || 9)
          .create();
      }
      
      // Save schedule settings
      const properties = PropertiesService.getDocumentProperties();
      properties.setProperty('SS_AUTO_SNAPSHOT_CONFIG', JSON.stringify(scheduleData));
      
      return { success: true, message: 'Auto-snapshot scheduled successfully!' };
    } else {
      // Clear schedule settings
      const properties = PropertiesService.getDocumentProperties();
      properties.deleteProperty('SS_AUTO_SNAPSHOT_CONFIG');
      
      return { success: true, message: 'Auto-snapshot scheduling disabled.' };
    }
    
  } catch (error) {
    console.error('Error scheduling auto-snapshot:', error);
    return { success: false, message: 'Failed to schedule auto-snapshot: ' + error.message };
  }
}

function autoSnapshotTrigger() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const configStr = properties.getProperty('SS_AUTO_SNAPSHOT_CONFIG');
    
    if (!configStr) return;
    
    const config = JSON.parse(configStr);
    
    const snapshotData = {
      name: `Auto Snapshot - ${new Date().toLocaleString()}`,
      description: `Automatically generated ${config.frequency} snapshot`,
      sourceSheet: config.sourceSheet || SpreadsheetApp.getActiveSheet().getName(),
      range: config.range || '',
      includeFormatting: config.includeFormatting !== false,
      autoGenerated: true,
      triggerType: `Auto-${config.frequency}`,
      tags: config.tags || 'auto-generated'
    };
    
    takeSnapshot(snapshotData);

    // A retention policy, once enabled, governs pruning for every snapshot it
    // covers. Without one, fall back to the older "keep N auto snapshots" rule.
    const policy = getRetentionPolicy();
    if (policy.enabled) {
      applyRetentionPolicy();
    } else {
      const maxSnapshots = (config.maxSnapshots && config.maxSnapshots > 0)
        ? config.maxSnapshots
        : getSettings().maxAutoSnapshots;
      if (maxSnapshots > 0) {
        cleanOldAutoSnapshots(maxSnapshots);
      }
    }

  } catch (error) {
    console.error('Error in auto-snapshot trigger:', error);
  }
}

function cleanOldAutoSnapshots(keepCount) {
  try {
    const snapshots = getSnapshots();
    if (!snapshots.success) return;
    
    const autoSnapshots = snapshots.snapshots.filter(s => s.autogenerated);
    autoSnapshots.sort((a, b) => new Date(b.createddate) - new Date(a.createddate));
    
    // Delete excess snapshots
    for (let i = keepCount; i < autoSnapshots.length; i++) {
      deleteSnapshot(autoSnapshots[i].snapshotid);
    }
    
  } catch (error) {
    console.error('Error cleaning old auto snapshots:', error);
  }
}

/**
 * Retention policy
 *
 * A retention policy prunes snapshots automatically: keep at most N snapshots,
 * and/or drop anything older than N days. It runs after every scheduled
 * snapshot, and can be run on demand from the sidebar.
 */

const RETENTION_POLICY_KEY = 'SS_RETENTION_POLICY';

/**
 * Reads the stored retention policy.
 * @return {Object} {enabled, maxSnapshots, maxAgeDays, includeManual}
 */
function getRetentionPolicy() {
  const defaults = { enabled: false, maxSnapshots: 20, maxAgeDays: 90, includeManual: false };

  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(RETENTION_POLICY_KEY);
    if (!raw) return defaults;

    const stored = JSON.parse(raw);
    return {
      enabled: stored.enabled === true,
      maxSnapshots: parseInt(stored.maxSnapshots, 10) > 0 ? parseInt(stored.maxSnapshots, 10) : 0,
      maxAgeDays: parseInt(stored.maxAgeDays, 10) > 0 ? parseInt(stored.maxAgeDays, 10) : 0,
      includeManual: stored.includeManual === true
    };
  } catch (error) {
    console.error('Error reading retention policy:', error);
    return defaults;
  }
}

/**
 * Saves the retention policy.
 * @param {Object} policy - {enabled, maxSnapshots, maxAgeDays, includeManual}
 * @return {Object} Result object
 */
function saveRetentionPolicy(policy) {
  try {
    const next = {
      enabled: policy && policy.enabled === true,
      maxSnapshots: policy && parseInt(policy.maxSnapshots, 10) > 0 ? parseInt(policy.maxSnapshots, 10) : 0,
      maxAgeDays: policy && parseInt(policy.maxAgeDays, 10) > 0 ? parseInt(policy.maxAgeDays, 10) : 0,
      includeManual: policy && policy.includeManual === true
    };

    if (next.enabled && next.maxSnapshots === 0 && next.maxAgeDays === 0) {
      return { success: false, message: 'A retention policy needs either a maximum number of snapshots or a maximum age.' };
    }

    PropertiesService.getDocumentProperties().setProperty(RETENTION_POLICY_KEY, JSON.stringify(next));

    return { success: true, message: 'Retention policy saved.', policy: next };

  } catch (error) {
    console.error('Error saving retention policy:', error);
    return { success: false, message: 'Failed to save retention policy: ' + error.message };
  }
}

/**
 * Works out which snapshots the current policy would remove, without removing
 * anything.
 * @param {Object} [policy] - Policy to test; the stored one is used if omitted
 * @return {Object} {success, policy, doomed: Array, kept: number}
 */
function previewRetentionPolicy(policy) {
  try {
    const active = policy || getRetentionPolicy();
    const listed = getSnapshots();

    if (!listed.success) {
      return { success: false, message: listed.message };
    }

    const candidates = listed.snapshots.filter(function(snapshot) {
      return active.includeManual === true || snapshot.autogenerated === true || snapshot.autogenerated === 'TRUE';
    });

    // getSnapshots already sorts newest first.
    const doomed = [];

    if (active.maxAgeDays > 0) {
      const cutoff = new Date(Date.now() - active.maxAgeDays * 24 * 60 * 60 * 1000);
      candidates.forEach(function(snapshot) {
        if (new Date(snapshot.createddate) < cutoff) doomed.push(snapshot);
      });
    }

    if (active.maxSnapshots > 0) {
      candidates.slice(active.maxSnapshots).forEach(function(snapshot) {
        if (doomed.indexOf(snapshot) === -1) doomed.push(snapshot);
      });
    }

    return {
      success: true,
      policy: active,
      doomed: doomed.map(function(snapshot) {
        return { snapshotId: snapshot.snapshotid, name: snapshot.name, createdDate: String(snapshot.createddate) };
      }),
      considered: candidates.length,
      kept: candidates.length - doomed.length
    };

  } catch (error) {
    console.error('Error previewing retention policy:', error);
    return { success: false, message: 'Failed to preview retention policy: ' + error.message };
  }
}

/**
 * Applies the retention policy.
 * @param {Object} [options] - {confirm: boolean} — confirm:true asks the user
 *     YES/NO first, naming the snapshots and counts. The scheduled path passes
 *     nothing and runs silently.
 * @return {Object} Result object
 */
function applyRetentionPolicy(options) {
  try {
    const settings = options || {};
    const policy = getRetentionPolicy();

    if (!policy.enabled) {
      return { success: false, message: 'No retention policy is enabled.' };
    }

    const preview = previewRetentionPolicy(policy);
    if (!preview.success) return preview;

    if (preview.doomed.length === 0) {
      return { success: true, deletedCount: 0, message: 'Nothing to prune: every snapshot is within the policy.' };
    }

    if (settings.confirm === true) {
      const ui = SpreadsheetApp.getUi();
      const names = preview.doomed.slice(0, 12).map(function(s) { return `${s.name} (${s.createdDate})`; }).join('\n  ');
      const extra = preview.doomed.length > 12 ? `\n  ...and ${preview.doomed.length - 12} more` : '';

      const response = ui.alert(
        'SheetScribe: apply retention policy',
        `Delete ${preview.doomed.length} snapshot(s), keeping ${preview.kept}?\n\n` +
        `Each deleted snapshot removes its hidden sheet and its metadata row. This cannot be undone.\n\n` +
        `To delete:\n  ${names}${extra}\n\nDelete them now?`,
        ui.ButtonSet.YES_NO
      );

      if (response !== ui.Button.YES) {
        return { success: false, cancelled: true, message: 'Cancelled. No snapshots were deleted.' };
      }
    }

    const deleted = deleteSnapshots_(preview.doomed.map(function(s) { return s.snapshotId; }));

    return {
      success: true,
      deletedCount: deleted,
      keptCount: preview.kept,
      message: `Pruned ${deleted} snapshot(s); ${preview.kept} kept.`
    };

  } catch (error) {
    console.error('Error applying retention policy:', error);
    return { success: false, message: 'Failed to apply retention policy: ' + error.message };
  }
}

/**
 * Deletes several snapshots, rewriting the metadata sheet in one batched write
 * rather than deleting a row per snapshot.
 * @param {Array<string>} snapshotIds - Snapshot IDs to remove
 * @return {number} How many snapshot sheets were removed
 */
function deleteSnapshots_(snapshotIds) {
  if (!snapshotIds || snapshotIds.length === 0) return 0;

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const doomed = {};
  snapshotIds.forEach(function(id) { doomed[id] = true; });

  let removed = 0;
  snapshotIds.forEach(function(id) {
    const sheet = spreadsheet.getSheetByName(id);
    if (sheet) {
      spreadsheet.deleteSheet(sheet);
      removed++;
    }
  });

  const metadataSheet = getOrCreateSheet(METADATA_SHEET_NAME);
  const data = metadataSheet.getDataRange().getValues();

  if (data.length > 1) {
    const headers = data[0];
    const survivors = data.slice(1).filter(function(row) { return !doomed[row[0]]; });

    // Rewrite the metadata block in one operation.
    metadataSheet.getRange(2, 1, data.length - 1, headers.length).clearContent();
    if (survivors.length > 0) {
      metadataSheet.getRange(2, 1, survivors.length, headers.length).setValues(survivors);
    }
  }

  return removed;
}

function cleanOldSnapshots() {
  const ui = SpreadsheetApp.getUi();
  const cleanupDays = getSettings().autoCleanupDays;
  const result = ui.alert('Clean Old Snapshots',
    `This will delete snapshots older than ${cleanupDays} days. Continue?`,
    ui.ButtonSet.YES_NO);

  if (result === ui.Button.YES) {
    try {
      const snapshots = getSnapshots();
      if (!snapshots.success) {
        ui.alert('Error', 'Failed to get snapshots list', ui.ButtonSet.OK);
        return;
      }

      const cutoffDate = new Date(Date.now() - cleanupDays * 24 * 60 * 60 * 1000);
      let deletedCount = 0;

      snapshots.snapshots.forEach(snapshot => {
        const createdDate = new Date(snapshot.createddate);
        if (createdDate < cutoffDate) {
          deleteSnapshot(snapshot.snapshotid);
          deletedCount++;
        }
      });
      
      ui.alert('Success', `Cleaned ${deletedCount} old snapshots.`, ui.ButtonSet.OK);
      
    } catch (error) {
      console.error('Error cleaning old snapshots:', error);
      ui.alert('Error', 'Failed to clean snapshots: ' + error.message, ui.ButtonSet.OK);
    }
  }
}

function viewSnapshotsList() {
  try {
    const snapshots = getSnapshots();
    if (!snapshots.success || snapshots.snapshots.length === 0) {
      SpreadsheetApp.getUi().alert('Info', 'No snapshots found.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    let message = 'Available Snapshots:\n\n';
    snapshots.snapshots.slice(0, 10).forEach((snapshot, index) => {
      const createdDate = new Date(snapshot.createddate).toLocaleString();
      message += `${index + 1}. ${snapshot.name}\n   Created: ${createdDate}\n   Source: ${snapshot.sourcesheet}\n\n`;
    });
    
    if (snapshots.snapshots.length > 10) {
      message += `... and ${snapshots.snapshots.length - 10} more snapshots.`;
    }
    
    SpreadsheetApp.getUi().alert('Snapshots List', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error viewing snapshots list:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to get snapshots list: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function saveSnapshotMetadata(metadata) {
  try {
    const metadataSheet = getOrCreateSheet(METADATA_SHEET_NAME);
    
    const newRow = [
      metadata.snapshotId,
      metadata.name,
      metadata.description,
      metadata.sourceSheet,
      metadata.sourceRange,
      metadata.createdDate,
      metadata.createdBy,
      metadata.fileSizeKB,
      metadata.rowCount,
      metadata.columnCount,
      metadata.tags,
      metadata.autoGenerated,
      metadata.triggerType
    ];
    
    metadataSheet.appendRow(newRow);
    
  } catch (error) {
    console.error('Error saving snapshot metadata:', error);
  }
}

function initializeSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const defaultSettings = {
    'SS_DEFAULT_INCLUDE_FORMATTING': 'true',
    'SS_AUTO_CLEANUP_DAYS': '30',
    'SS_MAX_AUTO_SNAPSHOTS': '10',
    'SS_COMPARISON_CASE_SENSITIVE': 'true',
    'SS_COMPARISON_IGNORE_WHITESPACE': 'false'
  };
  
  Object.entries(defaultSettings).forEach(([key, value]) => {
    if (!properties.getProperty(key)) {
      properties.setProperty(key, value);
    }
  });
}

function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  return {
    defaultIncludeFormatting: properties.getProperty('SS_DEFAULT_INCLUDE_FORMATTING') === 'true',
    autoCleanupDays: parseInt(properties.getProperty('SS_AUTO_CLEANUP_DAYS')) || 30,
    maxAutoSnapshots: parseInt(properties.getProperty('SS_MAX_AUTO_SNAPSHOTS')) || 10,
    comparisonCaseSensitive: properties.getProperty('SS_COMPARISON_CASE_SENSITIVE') === 'true',
    comparisonIgnoreWhitespace: properties.getProperty('SS_COMPARISON_IGNORE_WHITESPACE') === 'true'
  };
}

function saveSettings(settings) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    
    properties.setProperties({
      'SS_DEFAULT_INCLUDE_FORMATTING': settings.defaultIncludeFormatting ? 'true' : 'false',
      'SS_AUTO_CLEANUP_DAYS': (settings.autoCleanupDays || 30).toString(),
      'SS_MAX_AUTO_SNAPSHOTS': (settings.maxAutoSnapshots || 10).toString(),
      'SS_COMPARISON_CASE_SENSITIVE': settings.comparisonCaseSensitive ? 'true' : 'false',
      'SS_COMPARISON_IGNORE_WHITESPACE': settings.comparisonIgnoreWhitespace ? 'true' : 'false'
    });
    
    return { success: true, message: 'Settings saved successfully!' };
    
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: 'Failed to save settings: ' + error.message };
  }
}

function getCurrentSelection() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    
    return {
      success: true,
      sheetName: sheet.getName(),
      range: range.getA1Notation(),
      numRows: range.getNumRows(),
      numCols: range.getNumColumns()
    };
    
  } catch (error) {
    console.error('Error getting current selection:', error);
    return { success: false, message: 'Failed to get current selection: ' + error.message };
  }
}

function getAvailableSheets() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = spreadsheet.getSheets();
    
    const sheetNames = sheets
      .filter(sheet => !sheet.isSheetHidden())
      .filter(sheet => !sheet.getName().startsWith(SNAPSHOT_PREFIX))
      .filter(sheet => !sheet.getName().startsWith(DIFF_PREFIX))
      .filter(sheet => sheet.getName() !== METADATA_SHEET_NAME)
      .filter(sheet => sheet.getName() !== SETTINGS_SHEET_NAME)
      .map(sheet => sheet.getName());
    
    return { success: true, sheets: sheetNames };
    
  } catch (error) {
    console.error('Error getting available sheets:', error);
    return { success: false, message: 'Failed to get available sheets: ' + error.message };
  }
}

function getOrCreateSheet(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  
  return sheet;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
/**
 * The auto-snapshot schedule as it was actually saved.
 *
 * scheduleAutoSnapshot has been writing SS_AUTO_SNAPSHOT_CONFIG since the
 * beginning, and nothing ever read it back. The schedule panel filled itself in
 * with hardcoded defaults instead, so a user set a weekly Friday schedule,
 * reopened the panel, and was told it was off and daily. The schedule was
 * running correctly the whole time; only the screen was lying about it.
 */
function getAutoSnapshotSchedule() {
  var fallback = {
    enabled: false, frequency: 'daily', hour: 9,
    weekday: 'MONDAY', monthDay: 1, maxSnapshots: 10, tags: 'auto-generated'
  };

  try {
    var raw = PropertiesService.getDocumentProperties().getProperty('SS_AUTO_SNAPSHOT_CONFIG');
    if (!raw) return fallback;

    var saved = JSON.parse(raw);

    // A stored schedule is only meaningful while its trigger still exists: a
    // trigger can be removed from the Apps Script dashboard behind our back.
    var live = ScriptApp.getProjectTriggers().some(function (t) {
      return t.getHandlerFunction() === 'autoSnapshotTrigger';
    });

    return {
      enabled: !!saved.enabled && live,
      frequency: saved.frequency || fallback.frequency,
      hour: saved.hour === undefined ? fallback.hour : saved.hour,
      weekday: saved.weekday || fallback.weekday,
      monthDay: saved.monthDay || fallback.monthDay,
      maxSnapshots: saved.maxSnapshots || fallback.maxSnapshots,
      tags: saved.tags || fallback.tags,
      triggerMissing: !!saved.enabled && !live
    };

  } catch (error) {
    console.error('Could not read the auto-snapshot schedule:', error);
    return fallback;
  }
}

/**
 * Brings a snapshot's sheet to the front.
 *
 * The sidebar used to answer "view" with an alert reciting the row and column
 * counts, which the list already showed. Every snapshot is stored in a real
 * sheet, so viewing one should put the user in front of it.
 */
function openSnapshotSheet(snapshotId) {
  try {
    var metadata = findSnapshotMetadata_(snapshotId);
    if (!metadata) {
      return { success: false, message: 'That snapshot is no longer stored.' };
    }

    var sheetName = metadata.sheetname || metadata.snapshotsheetname || metadata.storagesheet;
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = sheetName ? spreadsheet.getSheetByName(sheetName) : null;

    if (!sheet) {
      return {
        success: false,
        message: 'The sheet holding that snapshot could not be found. It may have been renamed or deleted.'
      };
    }

    SpreadsheetApp.setActiveSheet(sheet);
    return { success: true, sheetName: sheet.getName(), message: 'Opened "' + sheet.getName() + '".' };

  } catch (error) {
    return { success: false, message: error.message || error.toString() };
  }
}
