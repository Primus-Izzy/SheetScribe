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
    
    // Copy formatting if requested
    if (snapshotData.includeFormatting !== false) {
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

function compareSnapshots(snapshot1Id, snapshot2Id, comparisonOptions) {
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
    
    // Prepare diff results
    const diffResult = generateDiff(data1, data2, comparisonOptions);
    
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
      diffSheet.getRange(startRow, 1, diffResult.diffData.length, numCols).setValues(diffResult.diffData);
      
      // Apply formatting
      diffResult.formatting.forEach(format => {
        const range = diffSheet.getRange(startRow + format.row, format.col + 1);
        range.setBackground(format.backgroundColor);
        if (format.fontColor) {
          range.setFontColor(format.fontColor);
        }
      });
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
    
    // Clean old snapshots if configured
    if (config.maxSnapshots && config.maxSnapshots > 0) {
      cleanOldAutoSnapshots(config.maxSnapshots);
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

function cleanOldSnapshots() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.alert('Clean Old Snapshots', 
    'This will delete snapshots older than 30 days. Continue?', 
    ui.ButtonSet.YES_NO);
  
  if (result === ui.Button.YES) {
    try {
      const snapshots = getSnapshots();
      if (!snapshots.success) {
        ui.alert('Error', 'Failed to get snapshots list', ui.ButtonSet.OK);
        return;
      }
      
      const thirtyDaysAgo = new Date(Date.now() - 30 * 24 * 60 * 60 * 1000);
      let deletedCount = 0;
      
      snapshots.snapshots.forEach(snapshot => {
        const createdDate = new Date(snapshot.createddate);
        if (createdDate < thirtyDaysAgo) {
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