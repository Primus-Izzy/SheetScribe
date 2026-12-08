// Unit tests for SheetScribe's server code, run in the Apps Script mock (tools/gas-mock).
// Sidebar calls go through rt.callFromClient, which behaves like google.script.run (JSON in,
// null out when the result contains a Date).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime, isDate } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const day = (y, m, d) => new Date(Date.UTC(y, m - 1, d, 12));
const METADATA = 'SheetScribe Metadata';

function orders(options = {}) {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: {
      name: 'Orders 2024',
      sheets: {
        Orders: [
          ['ID', 'Customer', 'Amount', 'Status', 'Due'],
          [101, 'Ada', 120.5, 'Open', day(2024, 6, 15)],
          [102, 'Alan', 0, 'Paid', day(2024, 6, 20)],
          [103, 'Grace', 99, 'Open', day(2024, 7, 1)],
          [104, 'Edsger', 15, 'Open', day(2024, 7, 2)],
        ],
        Notes: [['Note'], ['Call back']],
        Empty: [],
      },
    },
    selection: 'Orders!A1',
    ...options,
  });
  rt.open('FULL');
  return rt;
}

const snap = (rt, data) => {
  const result = rt.callFromClient('takeSnapshot', { sourceSheet: 'Orders', ...data });
  assert.equal(result.success, true, result.message);
  return result.snapshot.id;
};
const compare = (rt, a, b, options = {}) => rt.callFromClient('compareSnapshots', a, b, options);
const edit = (rt, code) => rt.eval(`(function () { var s = SpreadsheetApp.getActive().getSheetByName('Orders'); ${code} })()`);
const table = (rt, name) => {
  const values = rt.values(name);
  const header = values.findIndex(row => row[0] === 'Change');
  return values.slice(header).map(row => row.map(v => (isDate(v) ? 'date' : v)));
};
const plain = value => JSON.parse(JSON.stringify(value));
const activeSheet = rt => rt.callFromClient('getCurrentSelection').sheetName;
/** Freezes the script's clock (new Date() and Date.now()) at the given time. */
const freezeClock = (rt, iso) => rt.eval(`(function () {
  var Real = globalThis.__RealDate || Date; globalThis.__RealDate = Real; var fixed = new Real('${iso}').getTime();
  function Fixed() { return arguments.length ? new (Function.prototype.bind.apply(Real, [null].concat([].slice.call(arguments))))() : new Real(fixed); }
  Fixed.prototype = Real.prototype; Fixed.now = function () { return fixed; }; Fixed.UTC = Real.UTC; Fixed.parse = Real.parse;
  globalThis.Date = Fixed;
})()`);

test('the menu opens the sidebar and Settings; Initialize sets up the hidden metadata sheet and keeps data', () => {
  const rt = orders();
  rt.setValues('SheetScribe Settings', []);
  rt.select('Orders!A1');
  assert.deepEqual(rt.menuItems().map(i => i.functionName), ['openSidebar', 'initializeSheetScribe', 'takeQuickSnapshot', 'viewSnapshotsList', 'cleanOldSnapshots', 'openSettings']);
  rt.call('openSidebar');
  assert.deepEqual([rt.lastUi().type, rt.lastUi().file], ['sidebar', 'Sidebar']);
  rt.call('openSettings');
  assert.deepEqual([rt.lastUi().type, rt.lastUi().file, rt.lastUi().title], ['modal', 'Settings', 'SheetScribe Settings']);

  rt.call('initializeSheetScribe');
  assert.deepEqual(rt.values(METADATA)[0], ['Snapshot ID', 'Name', 'Description', 'Source Sheet', 'Source Range', 'Created Date', 'Created By', 'Cell Count', 'Row Count', 'Column Count', 'Tags', 'Auto Generated', 'Trigger Type', 'Whole Sheet']);
  assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('${METADATA}').isSheetHidden()`), true);
  assert.ok(!rt.sheetNames().includes('SheetScribe Settings'), 'the empty settings sheet of version 1.0 is removed');
  assert.equal(activeSheet(rt), 'Orders');
  snap(rt, { name: 'Kept' });
  rt.call('initializeSheetScribe');
  assert.match(rt.state.alerts.at(-1).prompt, /1 snapshot kept/);
  assert.equal(rt.callFromClient('getSnapshots').snapshots.length, 1);
});

test('a snapshot stores the values exactly in a small, hidden, protected sheet', () => {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Types', sheets: { Data: [['Code', 'Formula', 'Flag', 'When', 'Note'], ["'007", '=1+1', true, day(2024, 6, 15), "'=SUM(A1)"], ["'TRUE", 5, false, '', "'6/15/2024"]] } },
    selection: 'Data!B2',
  });
  rt.open('FULL');
  const result = rt.callFromClient('takeSnapshot', { name: '  Before <b>cleanup</b> ', sourceSheet: 'Data', tags: 'q2, final, q2', description: 'First' });
  assert.notEqual(result, null, 'the result reaches the sidebar (no Date objects)');
  assert.match(result.message, /Saved the snapshot "Before <b>cleanup<\/b>": 3 rows × 5 columns of Data!A1:E3\./);
  const id = result.snapshot.id;
  assert.match(id, /^snap_\d{8}-\d{6}$/);
  assert.deepEqual(rt.values(id).map(row => row.map(v => (isDate(v) ? 'date' : v))), [
    ['Code', 'Formula', 'Flag', 'When', 'Note'],
    ['007', 2, true, 'date', '=SUM(A1)'],
    ['TRUE', 5, false, '', '6/15/2024'],
  ]);
  assert.deepEqual(rt.formulas(id), [], 'formulas are stored as their values and text never becomes a formula');
  const info = plain(rt.eval(`(function () { var s = SpreadsheetApp.getActive().getSheetByName('${id}'); var p = s.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0]; return [s.getMaxRows(), s.getMaxColumns(), s.isSheetHidden(), p.isWarningOnly()]; })()`));
  assert.deepEqual(info, [3, 5, true, true], 'the sheet has exactly 3 x 5 cells, is hidden and warns before edits');
  assert.equal(activeSheet(rt), 'Data', 'the user stays on their sheet');
  const meta = rt.values(METADATA)[1];
  assert.deepEqual([meta[0], meta[1], meta[3], meta[4], meta[7], meta[8], meta[9], meta[10], meta[11], meta[12], meta[13]], [id, 'Before <b>cleanup</b>', 'Data', 'A1:E3', 15, 3, 5, 'q2, final', false, 'Manual', true]);
});

test('snapshots refuse empty, invalid, oversized or SheetScribe ranges with clear messages', () => {
  const rt = orders();
  const fail = data => rt.callFromClient('takeSnapshot', data).message;
  assert.match(fail({ sourceSheet: 'Empty' }), /There is nothing to snapshot: Empty!the sheet is empty/);
  assert.match(fail({ sourceSheet: 'Missing' }), /The sheet "Missing" does not exist/);
  assert.match(fail({ sourceSheet: 'Orders', range: 'not a range' }), /"not a range" is not a valid range/);
  assert.match(fail({ sourceSheet: 'Orders', range: 'H1:H9' }), /nothing to snapshot/);
  assert.match(fail({ sourceSheet: 'Orders', name: 'x'.repeat(101) }), /name is too long/);
  const id = snap(rt, { range: 'B:C' });
  assert.equal(rt.callFromClient('getSnapshots').snapshots[0].source, 'Orders!B1:C5', 'whole columns are limited to the filled rows');
  assert.match(fail({ sourceSheet: id }), /belongs to SheetScribe/);
  assert.equal(snap(rt, { sourceSheet: 'Orders', range: 'Notes!A1:A2' }).length > 0, true, 'a range on another sheet is taken from that sheet');

  rt.eval(`SpreadsheetApp.getActive().getSheetByName('Notes').insertRowsAfter(2, 400000)`);
  assert.match(fail({ sourceSheet: 'Orders' }), /over Google Sheets' limit of 10 million cells/);
  rt.eval(`(function () { var s = SpreadsheetApp.getActive().getSheetByName('Notes'); s.deleteRows(3, 400000); s.insertColumnsAfter(26, 980); s.insertRowsAfter(1000, 5); s.getRange(1001, 1001).setValue('x'); })()`);
  assert.match(fail({ sourceSheet: 'Notes' }), /a snapshot can hold at most 1,000,000/);
});

test('the snapshot list reaches the sidebar as plain data, newest first, without creating sheets', () => {
  const rt = orders({ timeZone: 'Europe/Berlin' });
  assert.deepEqual(rt.callFromClient('getSnapshots'), { success: true, snapshots: [] });
  assert.ok(!rt.sheetNames().includes(METADATA), 'listing creates no sheet');
  freezeClock(rt, '2026-03-01T08:00:00Z');
  const first = snap(rt, { name: 'March' });
  freezeClock(rt, '2026-04-01T08:00:00Z');
  snap(rt, { name: 'April', range: 'A1:B3' });
  const list = rt.callFromClient('getSnapshots').snapshots;
  assert.deepEqual(list.map(s => [s.name, s.source, s.created, s.rows, s.columns, s.auto, s.available]), [
    ['April', 'Orders!A1:B3', 'Apr 1, 2026 10:00', 3, 2, false, true],
    ['March', 'Orders!A1:E5 (whole sheet)', 'Mar 1, 2026 09:00', 5, 5, false, true],
  ]);
  rt.eval(`SpreadsheetApp.getActive().deleteSheet(SpreadsheetApp.getActive().getSheetByName('${first}'))`);
  assert.equal(rt.callFromClient('getSnapshots').snapshots[1].available, false);
  const data = rt.callFromClient('getSidebarData');
  assert.notEqual(data, null);
  assert.deepEqual(data.sheets.sheets, ['Orders', 'Notes', 'Empty']);
});

test('comparing finds added, removed and changed rows even when rows move, including 0 and FALSE becoming blank', () => {
  const rt = orders();
  const before = snap(rt, { name: 'Before' });
  edit(rt, `s.insertRowBefore(2); s.getRange(2, 1, 1, 5).setValues([[100, 'Linus', 42, 'Open', '2024-07-05']]);
    s.getRange(4, 3).setValue(''); s.deleteRow(5); s.getRange(5, 4).setValue('Paid');`);
  const after = snap(rt, { name: 'After' });
  const result = compare(rt, before, after);
  assert.notEqual(result, null);
  assert.equal(result.success, true, result.message);
  assert.deepEqual(plain(result.summary), {
    addedRows: 1, removedRows: 1, modifiedRows: 2, unchangedRows: 1, changedRows: 4, changedCells: 2,
    addedColumns: [], removedColumns: [], matchedBy: 'position and content', approximate: false, columnsByName: true,
  });
  assert.deepEqual(table(rt, result.diffSheetName), [
    ['Change', 'Old row', 'New row', 'ID', 'Customer', 'Amount', 'Status', 'Due'],
    ['Added', '', 2, 100, 'Linus', 42, 'Open', 'date'],
    ['Unchanged', 2, 3, 101, 'Ada', 120.5, 'Open', 'date'],
    ['Changed', 3, 4, 102, 'Alan', '0 → (empty)', 'Paid', 'date'],
    ['Removed', 4, '', 103, 'Grace', 99, 'Open', 'date'],
    ['Changed', 5, 5, 104, 'Edsger', 15, 'Open → Paid', 'date'],
  ]);
  assert.equal(activeSheet(rt), result.diffSheetName, 'the comparison sheet is shown');
  const header = rt.values(result.diffSheetName).findIndex(row => row[0] === 'Change') + 1;
  const colors = plain(rt.eval(`SpreadsheetApp.getActive().getSheetByName('${result.diffSheetName}').getRange(${header + 1}, 1, 5, 8).getBackgrounds()`));
  assert.deepEqual(colors.map(row => [row[0], row[5], row[6]]), [
    ['#d9ead3', '#d9ead3', '#d9ead3'],
    ['#ffffff', '#ffffff', '#ffffff'],
    ['#fff2cc', '#fff2cc', '#ffffff'],
    ['#f4cccc', '#f4cccc', '#f4cccc'],
    ['#fff2cc', '#ffffff', '#fff2cc'],
  ]);
  assert.deepEqual(result.changes.map(c => [c.status, c.oldRow, c.newRow, c.cells.map(x => `${x.column}: ${x.before} → ${x.after}`)]), [
    ['added', null, 2, []],
    ['modified', 3, 4, ['Amount: 0 → ']],
    ['removed', 4, null, []],
    ['modified', 5, 5, ['Status: Open → Paid']],
  ]);

  // A row deleted and a different record added in the same place is not mistaken for an edit,
  // even when the two rows share a value (Status "Open").
  const swap = orders();
  const start = snap(swap, {});
  edit(swap, `s.getRange(3, 3).setValue(40); s.deleteRow(4); s.appendRow([105, 'Barbara', 15, 'Open', '']);`);
  const swapped = compare(swap, start, 'current');
  assert.deepEqual(swapped.changes.map(c => [c.status, c.sample]), [
    ['modified', '102 · Alan · 40'],
    ['removed', '103 · Grace · 99'],
    ['added', '105 · Barbara · 15'],
  ]);

  const flags = createAddonRuntime(SRC, { spreadsheet: { name: 'F', sheets: { Orders: [['Item', 'Done', 'Count'], ['Tea', false, 0]] } }, selection: 'Orders!A1' });
  flags.open('FULL');
  const a = snap(flags, {});
  flags.setValues('Orders', [[], ['Tea', '', '']]);
  flags.select('Orders!A1');
  assert.equal(compare(flags, a, 'current').summary.changedCells, 2);
});

test('columns are matched by header name: a new or removed column is reported, not counted as a change', () => {
  const rt = orders();
  const before = snap(rt, {});
  edit(rt, `s.insertColumnAfter(2); s.getRange(1, 3, 5, 1).setValues([['Region'], ['EU'], ['UK'], ['US'], ['NL']]); s.deleteColumn(6);`);
  const result = compare(rt, before, 'current');
  assert.deepEqual([result.summary.addedColumns, result.summary.removedColumns, result.summary.changedRows], [['Region'], ['Due'], 0]);
  assert.deepEqual(table(rt, result.diffSheetName)[0], ['Change', 'Old row', 'New row', 'ID', 'Customer', 'Region (new column)', 'Amount', 'Status', 'Due (removed column)']);
  assert.deepEqual(table(rt, result.diffSheetName)[1], ['Unchanged', 2, 2, 101, 'Ada', 'EU', 120.5, 'Open', 'date']);

  const noHeader = compare(rt, before, 'current', { headerRow: false });
  assert.equal(noHeader.summary.columnsByName, false);
  assert.equal(noHeader.summary.modifiedRows, 5, 'without a header row columns are compared by position');
  assert.equal(table(rt, noHeader.diffSheetName)[0][3], 'Column 1');
});

test('a key column matches sorted rows; case, spaces, duplicates and "only changes" are handled', () => {
  const rt = orders();
  const before = snap(rt, {});
  edit(rt, `s.getRange(2, 1, 4, 5).sort({ column: 2, ascending: false }); s.getRange(2, 2).setValue('grace  ');`);
  const automatic = compare(rt, before, 'current');
  assert.ok(automatic.summary.changedRows >= 3, 'sorting looks like many changes without a key');
  const keyed = compare(rt, before, 'current', { keyColumn: 'id' });
  assert.deepEqual([keyed.summary.matchedBy, keyed.summary.modifiedRows, keyed.summary.addedRows, keyed.summary.removedRows], ['the "ID" column', 1, 0, 0]);
  assert.deepEqual(keyed.changes[0].cells, [{ column: 'Customer', before: 'Grace', after: 'grace  ' }]);
  const relaxed = compare(rt, before, 'current', { keyColumn: 'ID', caseSensitive: false, ignoreWhitespace: true, showOnlyChanges: true });
  assert.equal(relaxed.summary.changedRows, 0);
  assert.equal(relaxed.summary.unchangedRows, 4);
  assert.deepEqual(table(rt, relaxed.diffSheetName).length, 1, 'only the header row: unchanged rows are not listed');
  assert.match(compare(rt, before, 'current', { keyColumn: 'Region' }).message, /The key column "Region" is not in both snapshots/);

  const dup = createAddonRuntime(SRC, { spreadsheet: { name: 'D', sheets: { Orders: [['Key', 'Value'], ['a', 1], ['a', 2], ['b', 3]] } }, selection: 'Orders!A1' });
  dup.open('FULL');
  const base = snap(dup, {});
  dup.setValues('Orders', [['Key', 'Value'], ['b', 3], ['a', 1], ['a', 5]]);
  dup.select('Orders!A1');
  const byKey = compare(dup, base, 'current', { keyColumn: 'Key' });
  assert.deepEqual([byKey.summary.modifiedRows, byKey.summary.unchangedRows], [1, 2], 'duplicate keys are matched in order');
});

test('the older snapshot is always the base, and comparing with current data follows the snapshot range', () => {
  const rt = orders();
  freezeClock(rt, '2026-05-01T10:00:00Z');
  const older = snap(rt, { name: 'Older' });
  freezeClock(rt, '2026-05-02T10:00:00Z');
  edit(rt, `s.appendRow([105, 'Barbara', 7, 'Open', '']);`);
  const newer = snap(rt, { name: 'Newer' });
  const fixed = snap(rt, { name: 'Two rows', range: 'A1:E3' });
  const reversed = compare(rt, newer, older);
  assert.equal(reversed.summary.addedRows, 1, 'selecting the newer snapshot first still compares old → new');
  assert.match(reversed.olderLabel, /^"Older"/);
  edit(rt, `s.appendRow([106, 'Ken', 1, 'Open', '']); s.getRange(3, 2).setValue('Alan T.');`);
  const whole = compare(rt, newer, 'current');
  assert.deepEqual([whole.summary.addedRows, whole.summary.modifiedRows], [1, 1], 'a whole-sheet snapshot sees rows added since');
  assert.match(whole.newerLabel, /current data of Orders!A1:E7/);
  const ranged = compare(rt, fixed, 'current');
  assert.deepEqual([ranged.summary.addedRows, ranged.summary.modifiedRows], [0, 1], 'a fixed range is compared with the same cells');
  assert.match(compare(rt, older, older).message, /Choose two different snapshots/);
  rt.eval(`SpreadsheetApp.getActive().deleteSheet(SpreadsheetApp.getActive().getSheetByName('Orders'))`);
  assert.match(compare(rt, older, 'current').message, /The sheet "Orders" no longer exists/);
});

test('large tables are compared quickly; a huge reshuffle is aligned approximately and says so', () => {
  const rows = [['ID', 'Value']].concat(Array.from({ length: 3000 }, (_, i) => [i + 1, `value ${i + 1}`]));
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'Big', sheets: { Orders: rows } }, selection: 'Orders!A1' });
  rt.open('FULL');
  const base = snap(rt, {});
  edit(rt, `s.insertRowsAfter(1500, 2); s.getRange(1501, 1, 2, 2).setValues([['new', 'x'], ['new', 'y']]); s.getRange(2600, 2).setValue('edited');`);
  const started = Date.now();
  const result = compare(rt, base, 'current');
  assert.ok(Date.now() - started < 15000);
  assert.deepEqual([result.summary.addedRows, result.summary.modifiedRows, result.summary.unchangedRows], [2, 1, 2999]);

  const shuffled = [['ID', 'Value']].concat(rows.slice(1, 2101).reverse());
  rt.setValues('Orders', shuffled.concat(Array.from({ length: 900 }, () => ['', ''])));
  rt.select('Orders!A1');
  const huge = compare(rt, base, 'current');
  assert.equal(huge.summary.approximate, true);
  const s = huge.summary;
  assert.equal(s.unchangedRows + s.modifiedRows + s.removedRows, 3000, 'every old row is accounted for');
});

test('comparison sheets are saved to Drive as PDF or CSV; cell text cannot become a formula', () => {
  const rt = orders();
  const before = snap(rt, {});
  edit(rt, `s.getRange(2, 2).setValue("'=HYPERLINK(\\"http://example.com\\")"); s.getRange(3, 2).setValue('Alan, "the" analyst');`);
  const result = compare(rt, before, 'current');
  assert.deepEqual(rt.formulas(result.diffSheetName), [], 'changed text is written as text');
  const pdf = rt.callFromClient('exportDiff', result.diffSheetName, { format: 'pdf' });
  assert.equal(pdf.success, true, pdf.message);
  assert.match(pdf.fileName, /^Orders 2024 - SheetScribe diff .*\.pdf$/);
  const csv = rt.callFromClient('exportDiff', result.diffSheetName, { format: 'csv' });
  assert.match(csv.fileUrl, /^https:\/\/drive\.google\.com\//);
  assert.deepEqual(rt.state.created.map(file => file.mimeType), ['application/pdf', 'text/csv']);
  const text = rt.eval(`DriveApp.getFileById('${rt.state.created[1].id}').getBlob().getDataAsString()`);
  assert.match(text, /^SheetScribe comparison,*\r\n/);
  assert.match(text, /"Alan → Alan, ""the"" analyst"/);
  assert.match(text, /'Ada → =HYPERLINK|Ada → =HYPERLINK/);
  assert.doesNotMatch(text, /\r\n=HYPERLINK/);
  assert.match(rt.callFromClient('exportDiff', 'Orders', { format: 'pdf' }).message, /comparison sheet no longer exists/);
});

test('snapshots and comparison sheets can be deleted one by one, by age, automatic ones, or all comparisons', () => {
  const rt = orders({ uiResponses: { alert: ['NO', 'YES'] } });
  const keep = snap(rt, { name: 'Keep' });
  const remove = snap(rt, { name: 'Remove' });
  assert.match(rt.callFromClient('deleteSnapshot', remove).message, /Deleted the snapshot "Remove"/);
  assert.ok(!rt.sheetNames().includes(remove));
  assert.deepEqual(rt.callFromClient('getSnapshots').snapshots.map(s => s.name), ['Keep']);
  assert.match(rt.callFromClient('deleteSnapshot', remove).message, /no longer exists/);

  const old = snap(rt, { name: 'Old' });
  const row = rt.values(METADATA).findIndex(r => r[0] === old) + 1;
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('${METADATA}').getRange(${row}, 6).setValue(new Date(Date.now() - 45 * 86400000))`);
  rt.call('cleanOldSnapshots');
  assert.match(rt.state.alerts.at(-1).prompt, /Delete 1 snapshot older than 30 days\?/);
  assert.ok(rt.sheetNames().includes(old), 'answering No keeps it');
  rt.call('cleanOldSnapshots');
  assert.match(rt.state.alerts.at(-1).prompt, /Deleted 1 snapshot older than 30 days/);
  assert.ok(!rt.sheetNames().includes(old));
  assert.match(rt.callFromClient('deleteOldSnapshots').message, /No snapshot is older than 30 days/);

  compare(rt, keep, 'current');
  compare(rt, keep, 'current');
  assert.equal(rt.sheetNames().filter(n => n.startsWith('SheetScribe diff')).length, 2);
  assert.match(rt.callFromClient('deleteComparisonSheets').message, /Deleted 2 comparison sheets/);
  assert.match(rt.callFromClient('deleteAutoSnapshots').message, /There are no automatic snapshots/);
  assert.deepEqual(rt.callFromClient('getSnapshots').snapshots.map(s => s.name), ['Keep']);
});

test('the schedule is validated and keeps exactly one trigger per user in the spreadsheet time zone', () => {
  const rt = orders({ timeZone: 'Asia/Tokyo' });
  const save = data => rt.callFromClient('scheduleAutoSnapshot', { enabled: true, frequency: 'daily', hour: 9, sourceSheet: 'Orders', keep: 5, ...data });
  assert.match(save({ sourceSheet: '' }).message, /Choose the sheet to snapshot/);
  assert.match(save({ sourceSheet: 'Missing' }).message, /does not exist/);
  assert.match(save({ hour: 24 }).message, /hour between 0 and 23/);
  assert.match(save({ frequency: 'monthly', monthDay: 31 }).message, /from 1 to 28, or the last day/);
  assert.match(save({ keep: 0 }).message, /between 1 and 100/);
  assert.match(save({ range: 'oops' }).message, /not a valid range/);
  assert.equal(rt.state.triggers.length, 0);

  const daily = save({ hour: 18 });
  assert.equal(daily.success, true, daily.message);
  assert.equal(daily.message, 'Automatic snapshots are on: Every day at 18:00 (Asia/Tokyo).');
  assert.deepEqual(rt.state.triggers.map(t => t._spec), [{ handler: 'autoSnapshotTrigger', everyDays: 1, atHour: 18, tz: 'Asia/Tokyo' }]);
  save({ frequency: 'hourly' });
  assert.deepEqual(rt.state.triggers.map(t => t._spec), [{ handler: 'autoSnapshotTrigger', everyHours: 1 }], 'saving again replaces the trigger');
  const monthly = save({ frequency: 'monthly', monthDay: 'last', hour: 7 });
  assert.equal(monthly.schedule.description, 'On the last day of every month at 07:00 (Asia/Tokyo)');
  assert.equal(monthly.schedule.ownedByMe, true);
  const off = rt.callFromClient('scheduleAutoSnapshot', { enabled: false, hour: 9 });
  assert.equal(off.message, 'Automatic snapshots are off.');
  assert.equal(rt.state.triggers.length, 0);
  assert.equal(rt.callFromClient('getSchedule').schedule.monthDay, 'last', 'the settings are kept for next time');
});

test('the trigger takes due snapshots once per slot, keeps the latest ones and reports problems', () => {
  const rt = orders();
  const fire = () => rt.call('autoSnapshotTrigger', { triggerUid: rt.state.triggers[0]?.getUniqueId() });
  rt.callFromClient('scheduleAutoSnapshot', { enabled: true, frequency: 'weekly', weekday: 'TUESDAY', hour: 9, sourceSheet: 'Orders', keep: 2, tags: 'auto' });
  freezeClock(rt, '2026-11-30T14:30:00Z'); // Monday 09:30 in New York
  fire();
  assert.equal(rt.callFromClient('getSnapshots').snapshots.length, 0, 'not due on a Monday');
  rt.callFromClient('scheduleAutoSnapshot', { enabled: true, frequency: 'monthly', monthDay: 'last', hour: 9, sourceSheet: 'Orders', keep: 2, tags: 'auto' });
  fire();
  fire();
  let list = rt.callFromClient('getSnapshots').snapshots;
  assert.deepEqual(list.map(s => [s.name, s.auto, s.trigger, s.tags]), [['Auto snapshot 2026-11-30 09:30', true, 'Auto-monthly', 'auto']], 'November 30 is the last day; the second run in the same slot does nothing');

  rt.callFromClient('scheduleAutoSnapshot', { enabled: true, frequency: 'hourly', hour: 9, sourceSheet: 'Orders', keep: 2 });
  for (const hour of ['15', '16', '17']) {
    freezeClock(rt, `2026-11-30T${hour}:05:00Z`);
    fire();
  }
  list = rt.callFromClient('getSnapshots').snapshots;
  assert.deepEqual(list.map(s => s.name), ['Auto snapshot 2026-11-30 12:05', 'Auto snapshot 2026-11-30 11:05'], 'only the latest two automatic snapshots are kept');
  snap(rt, { name: 'Manual' });
  freezeClock(rt, '2026-11-30T18:05:00Z');
  fire();
  assert.ok(rt.callFromClient('getSnapshots').snapshots.some(s => s.name === 'Manual'), 'manual snapshots are never pruned');

  rt.eval(`SpreadsheetApp.getActive().getSheetByName('Orders').setName('Orders (old)')`);
  freezeClock(rt, '2026-11-30T19:05:00Z');
  fire();
  const schedule = rt.callFromClient('getSchedule').schedule;
  assert.match(schedule.lastError, /The sheet "Orders" does not exist/);
  assert.equal(schedule.lastRun, 'Nov 30, 2026 14:05');

  rt.state.properties.document.set('SS_AUTO_SNAPSHOT_CONFIG', JSON.stringify({ enabled: false }));
  fire();
  assert.equal(rt.state.triggers.length, 0, 'a trigger whose schedule was turned off (by anyone) removes itself');
});

test('snapshots and schedules saved by version 1.0 are read, repaired and compared', () => {
  const rt = orders();
  const legacyId = 'snapshot_1717000000000';
  rt.setValues(legacyId, [['Snapshot: Old', 'Source: Orders!A1:E3', 'Created: 5/29/2024', 'By: old@example.com'], ['ID', 'Customer', 'Amount', 'Status', 'Due'], [101, 'Ada', 120.5, 'Open', ''], [102, 'Alan', 1, 'Paid', '']]);
  rt.setValues(METADATA, [[legacyId, 'Old', '', 'Orders', 'A1:E3', day(2024, 5, 29), 'old@example.com', 1, 3, 5, '', false, 'Manual']]);
  rt.state.properties.document.set('SS_AUTO_SNAPSHOT_CONFIG', JSON.stringify({ enabled: false, frequency: 'monthly', monthDay: -1, maxSnapshots: 7, hour: 9 }));
  rt.select('Orders!A1');
  const list = rt.callFromClient('getSnapshots').snapshots;
  assert.deepEqual(list.map(s => [s.id, s.name, s.rows, s.columns]), [[legacyId, 'Old', 3, 5]], 'the header-less metadata sheet is repaired');
  assert.equal(rt.values(METADATA)[0][0], 'Snapshot ID');
  const result = compare(rt, legacyId, 'current');
  assert.deepEqual([result.summary.modifiedRows, result.summary.unchangedRows], [2, 0], 'the 1.0 header row is not data (Due and Amount differ)');
  const schedule = rt.callFromClient('getSchedule').schedule;
  assert.deepEqual([schedule.monthDay, schedule.keep], ['last', 7]);

  const old = orders();
  old.setValues(METADATA, [
    ['Snapshot ID', 'Name', 'Description', 'Source Sheet', 'Source Range', 'Created Date', 'Created By', 'File Size (KB)', 'Row Count', 'Column Count', 'Tags', 'Auto Generated', 'Trigger Type'],
    ['snapshot_1', 'A', '', 'Orders', 'A1:B2', day(2024, 1, 1), '', 9, 2, 2, '', false, 'Manual'],
  ]);
  old.select('Orders!A1');
  snap(old, { name: 'New' });
  const values = old.values(METADATA);
  assert.deepEqual([values[0][7], values[0][13], values[1][7]], ['Cell Count', 'Whole Sheet', 4], 'the size estimate becomes the real cell count');

  const foreign = orders();
  foreign.setValues(METADATA, [['Budget', 1200]]);
  foreign.select('Orders!A1');
  assert.match(foreign.callFromClient('takeSnapshot', { sourceSheet: 'Orders' }).message, /holds other data/);
});

test('settings are validated, saved and used as comparison defaults', () => {
  const rt = orders();
  rt.state.properties.document.set('SS_MAX_AUTO_SNAPSHOTS', '10');
  assert.deepEqual(rt.callFromClient('getSettings'), { includeFormatting: true, cleanupDays: 30, headerRow: true, caseSensitive: true, ignoreWhitespace: false, showOnlyChanges: false });
  assert.match(rt.callFromClient('saveSettings', { cleanupDays: 0 }).message, /whole number of days from 1 to 3650/);
  const saved = rt.callFromClient('saveSettings', { includeFormatting: false, cleanupDays: '7', headerRow: true, caseSensitive: false, ignoreWhitespace: true, showOnlyChanges: true });
  assert.deepEqual(saved.settings, { includeFormatting: false, cleanupDays: 7, headerRow: true, caseSensitive: false, ignoreWhitespace: true, showOnlyChanges: true });
  assert.equal(rt.state.properties.document.has('SS_MAX_AUTO_SNAPSHOTS'), false);
  const before = snap(rt, {});
  edit(rt, `s.getRange(2, 2).setValue('  ADA ');`);
  const result = compare(rt, before, 'current');
  assert.equal(result.summary.changedRows, 0, 'case and spaces are ignored by default now');
  assert.equal(table(rt, result.diffSheetName).length, 1, 'unchanged rows are not listed by default');
});

test('the menu takes quick snapshots, lists snapshots and the sidebar can show a snapshot sheet', () => {
  const rt = orders({ selection: 'Orders!B2' });
  rt.call('takeQuickSnapshot');
  assert.match(rt.state.alerts.at(-1).prompt, /Saved the snapshot "Quick snapshot of Orders .*": 5 rows × 5 columns of Orders!A1:E5\./);
  rt.select('Orders!A1:B3');
  rt.call('takeQuickSnapshot');
  assert.match(rt.state.alerts.at(-1).prompt, /3 rows × 2 columns of Orders!A1:B3/);
  rt.call('viewSnapshotsList');
  const listed = rt.state.alerts.at(-1);
  assert.equal(listed.title, 'Snapshots (newest first)');
  assert.match(listed.prompt, /1\. Quick snapshot of Orders [^\n]+\n {4}Orders!A1:B3 · /);
  const id = rt.callFromClient('getSnapshots').snapshots[0].id;
  assert.match(rt.callFromClient('viewSnapshot', id).message, /Showing the snapshot/);
  assert.equal(activeSheet(rt), id);
  assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('${id}').isSheetHidden()`), false);
  assert.deepEqual(rt.callFromClient('getSnapshotColumns', id).columns, ['ID', 'Customer']);
});
