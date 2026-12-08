// Tests for the features of the owner's August 2026 version that were merged into SheetScribe
// (restore to a point in time, changed-cells comparison, retention policy) and for the guards that
// keep the add-on from deleting or overwriting sheets it did not create.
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
        ],
        Notes: [['Note'], ['Call back']],
      },
    },
    selection: 'Orders!A1',
    ...options,
  });
  rt.open('FULL');
  return rt;
}
const snap = (rt, data = {}) => {
  const result = rt.callFromClient('takeSnapshot', { sourceSheet: 'Orders', ...data });
  assert.equal(result.success, true, result.message);
  return result.snapshot.id;
};
const edit = (rt, code) => rt.eval(`(function () { var s = SpreadsheetApp.getActive().getSheetByName('Orders'); ${code} })()`);
const plain = value => JSON.parse(JSON.stringify(value));
const metaRow = (rt, id) => rt.values(METADATA).findIndex(row => row[0] === id) + 1;
const setCreated = (rt, id, daysAgo) =>
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('${METADATA}').getRange(${metaRow(rt, id)}, 6).setValue(new Date(Date.now() - ${daysAgo} * 86400000))`);
const ordersValues = rt => rt.values('Orders').map(row => row.map(v => (isDate(v) ? 'date' : v)));

test('restore puts a snapshot back into its range, keeps text exact, and saves a safety snapshot first', () => {
  const rt = orders({ spreadsheet: { name: 'R', sheets: { Orders: [['Code', 'Amount'], ["'007", 5], ['b', 6]], Other: [['x']] } } });
  const id = snap(rt, { name: 'Good' });
  edit(rt, `s.getRange(2, 1).setValue('changed'); s.getRange(3, 2).setValue(99); s.getRange(5, 1).setValue('outside the range');`);
  const preview = rt.callFromClient('previewRestore', id);
  assert.equal(preview.success, true);
  assert.match(preview.message, /Restore "Good" .* into the sheet "Orders"\?/);
  assert.match(preview.message, /overwrites A1:B3 \(3 rows × 2 columns\)/);
  assert.match(preview.message, /safety snapshot of the current contents is taken first/);
  const result = rt.callFromClient('restoreSnapshot', id, { confirmed: true });
  assert.equal(result.success, true, result.message);
  assert.match(result.message, /Restored 3 rows × 2 columns into Orders!A1:B3\. A safety snapshot/);
  assert.deepEqual(rt.values('Orders').slice(0, 3), [['Code', 'Amount'], ['007', 5], ['b', 6]], 'text such as 007 stays text');
  assert.equal(typeof rt.values('Orders')[1][0], 'string');
  assert.equal(rt.values('Orders')[4][0], 'outside the range', 'cells outside the snapshot range are not touched');
  const list = rt.callFromClient('getSnapshots').snapshots;
  const safety = list.find(s => s.trigger === 'Pre-restore');
  assert.ok(safety, 'a safety snapshot exists');
  assert.equal(safety.tags, 'pre-restore');
  // The safety snapshot can bring the previous state back.
  rt.callFromClient('restoreSnapshot', safety.id, { confirmed: true });
  assert.deepEqual(rt.values('Orders').slice(0, 3), [['Code', 'Amount'], ['changed', 5], ['b', 99]]);
});

test('restore asks Yes/No when it is not confirmed inline, and does nothing on No', () => {
  const rt = orders({ uiResponses: { alert: ['NO', 'YES'] } });
  const id = snap(rt, { name: 'Before' });
  edit(rt, `s.getRange(2, 2).setValue('Zed');`);
  const no = rt.callFromClient('restoreSnapshot', id);
  assert.equal(no.cancelled, true);
  assert.match(no.message, /Nothing was restored/);
  assert.equal(rt.values('Orders')[1][1], 'Zed');
  assert.match(rt.state.alerts.at(-1).prompt, /overwrites A1:E4/);
  const yes = rt.callFromClient('restoreSnapshot', id, { skipSafetySnapshot: true });
  assert.equal(yes.success, true, yes.message);
  assert.equal(rt.values('Orders')[1][1], 'Ada');
  assert.equal(yes.safetySnapshotId, null);
  assert.equal(rt.callFromClient('getSnapshots').snapshots.length, 1, 'no safety snapshot when it was switched off');
});

test('restore refuses missing snapshots, deleted target sheets and never writes into SheetScribe sheets', () => {
  const rt = orders();
  assert.match(rt.callFromClient('restoreSnapshot', 'nope', { confirmed: true }).message, /no longer exists/);
  const id = snap(rt, { name: 'A' });
  // A metadata row edited by hand to point at the metadata sheet must not make the add-on overwrite it.
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('${METADATA}').getRange(${metaRow(rt, id)}, 4).setValue('${METADATA}')`);
  const before = rt.values(METADATA);
  const refused = rt.callFromClient('restoreSnapshot', id, { confirmed: true });
  assert.equal(refused.success, false);
  assert.match(refused.message, /belongs to SheetScribe and cannot be restored into/);
  assert.deepEqual(rt.values(METADATA), before);
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('${METADATA}').getRange(${metaRow(rt, id)}, 4).setValue('Orders')`);
  rt.eval(`SpreadsheetApp.getActive().deleteSheet(SpreadsheetApp.getActive().getSheetByName('Orders'))`);
  assert.match(rt.callFromClient('restoreSnapshot', id, { confirmed: true }).message, /"Orders"\) no longer exists, so there is nothing to restore into|"Orders" no longer exists, so there is nothing to restore into/);
});

test('restore grows the sheet when rows or columns were deleted since the snapshot', () => {
  const rt = orders();
  const id = snap(rt, { name: 'Wide' });
  edit(rt, `s.deleteColumns(4, 2); s.deleteRows(3, 2);`);
  const result = rt.callFromClient('restoreSnapshot', id, { confirmed: true });
  assert.equal(result.success, true, result.message);
  assert.deepEqual(ordersValues(rt), [
    ['ID', 'Customer', 'Amount', 'Status', 'Due'],
    [101, 'Ada', 120.5, 'Open', 'date'],
    [102, 'Alan', 0, 'Paid', 'date'],
    [103, 'Grace', 99, 'Open', 'date'],
  ]);
});

test('"list only changed cells" lists each differing cell with its real address and a colour', () => {
  const rt = orders();
  const before = snap(rt, { name: 'Before' });
  edit(rt, `s.getRange(3, 3).setValue(5); s.getRange(4, 2).setValue(''); s.getRange(5, 1, 1, 4).setValues([[104, "'=1+1", 7, 'New']]);
    s.getRange(1, 6).setValue('Region'); s.getRange(2, 6).setValue('North');`);
  const result = rt.callFromClient('compareSnapshots', before, 'current', { changedCellsOnly: true });
  assert.equal(result.success, true, result.message);
  assert.equal(result.summary.cellMode, true);
  assert.deepEqual([result.summary.cellsModified, result.summary.cellsAdded, result.summary.cellsRemoved], [2, 5, 0]);
  assert.match(result.message, /7 cells differ \(2 modified, 5 added, 0 removed\)/);
  const rows = rt.values(result.diffSheetName);
  assert.equal(rows[0][0], 'SheetScribe comparison (changed cells only)');
  const start = rows.findIndex(row => row[0] === 'Cell');
  assert.deepEqual(rows.slice(start), [
    ['Cell', 'Row', 'Column', 'Before', 'After', 'Change'],
    ['C3', 3, 'Amount', '0', '5', 'Modified'],
    ['B4', 4, 'Customer', 'Grace', '', 'Modified'],
    ['A5', 5, 'ID', '', '104', 'Added'],
    ['B5', 5, 'Customer', '', '=1+1', 'Added'],
    ['C5', 5, 'Amount', '', '7', 'Added'],
    ['D5', 5, 'Status', '', 'New', 'Added'],
    ['F2', 2, 'Region', '', 'North', 'Added'],
  ]);
  assert.deepEqual(rt.formulas(result.diffSheetName), [], 'text such as =1+1 stays text');
  const colours = plain(rt.eval(`(function () { var s = SpreadsheetApp.getActive().getSheetByName('${result.diffSheetName}'); return [s.getRange(${start + 2}, 4).getBackground(), s.getRange(${start + 4}, 5).getBackground(), s.getRange(${start + 2}, 1).getBackground()]; })()`));
  assert.deepEqual(colours, ['#fff2cc', '#d9ead3', '#ffffff'], 'modified cells are yellow, added cells green, the address cell is not coloured');
  const rowMode = rt.callFromClient('compareSnapshots', before, 'current', {});
  assert.equal(rowMode.summary.cellMode, undefined, 'the default comparison is still per row');
});

test('changed-cells comparison reports removed rows and an unchanged table', () => {
  const rt = orders();
  const before = snap(rt, { name: 'Before' });
  const same = rt.callFromClient('compareSnapshots', before, 'current', { changedCellsOnly: true });
  assert.match(same.message, /No cells differ/);
  assert.equal(rt.values(same.diffSheetName).at(-1)[0], 'No cells differ between these two versions.');
  edit(rt, `s.deleteRow(3);`);
  const removed = rt.callFromClient('compareSnapshots', before, 'current', { changedCellsOnly: true });
  assert.deepEqual([removed.summary.cellsRemoved, removed.summary.cellsAdded, removed.summary.cellsModified], [5, 0, 0]);
  assert.ok(rt.values(removed.diffSheetName).some(row => row[0] === 'B3' && row[3] === 'Alan' && row[5] === 'Removed'));
});

test('the retention policy is validated, saved, previewed and applied to automatic snapshots only', () => {
  const rt = orders({ uiResponses: { alert: ['NO', 'YES'] } });
  const save = policy => rt.callFromClient('saveRetentionPolicy', policy);
  assert.match(save({ enabled: true, maxSnapshots: 0, maxAgeDays: 0 }).message, /needs a maximum number of snapshots or a maximum age/);
  assert.match(save({ enabled: true, maxSnapshots: -1 }).message, /whole number from 0 to 500/);
  assert.match(save({ enabled: true, maxAgeDays: 'x' }).message, /whole number from 0 to 3650/);
  assert.deepEqual(rt.callFromClient('getRetentionPolicy'), { enabled: false, maxSnapshots: 20, maxAgeDays: 90, includeManual: false });
  assert.match(rt.callFromClient('applyRetentionPolicy', { confirmed: true }).message, /Switch the retention policy on/);

  const auto = [];
  for (let i = 0; i < 4; i++) {
    const id = rt.eval(`createSnapshot_({ sourceSheet: 'Orders', name: 'Auto ${i}' }, 'Auto-daily', true).id`);
    setCreated(rt, id, i * 10);
    auto.push(id);
  }
  const manual = snap(rt, { name: 'Manual old' });
  setCreated(rt, manual, 200);

  assert.equal(save({ enabled: true, maxSnapshots: 3, maxAgeDays: 25 }).success, true);
  const preview = rt.callFromClient('previewRetentionPolicy');
  assert.deepEqual(preview.doomed.map(d => d.name), ['Auto 3'], 'the 30-day-old automatic snapshot; the old manual one is protected');
  assert.equal(preview.kept, 3);
  assert.equal(preview.considered, 4);
  const fromForm = rt.callFromClient('previewRetentionPolicy', { maxSnapshots: 2, maxAgeDays: 0, includeManual: true });
  assert.deepEqual(fromForm.doomed.map(d => d.name), ['Auto 2', 'Auto 3', 'Manual old'], 'the unsaved form values are previewed, here including manual snapshots');
  assert.match(rt.callFromClient('previewRetentionPolicy', { maxSnapshots: 0, maxAgeDays: 0 }).message, /needs a maximum/);

  assert.match(rt.callFromClient('applyRetentionPolicy', {}).message, /Confirm first/);
  assert.ok(rt.sheetNames().includes(auto[3]));
  const cancelled = rt.callFromClient('applyRetentionPolicy', { confirm: true });
  assert.equal(cancelled.cancelled, true);
  assert.ok(rt.sheetNames().includes(auto[3]), 'answering No deletes nothing');
  const applied = rt.callFromClient('applyRetentionPolicy', { confirm: true });
  assert.equal(applied.success, true);
  assert.match(applied.message, /Deleted 1 snapshot; 3 kept/);
  assert.ok(!rt.sheetNames().includes(auto[3]));
  assert.ok(rt.sheetNames().includes(manual), 'manual snapshots are kept unless the policy includes them');
  assert.equal(rt.callFromClient('getSnapshots').snapshots.length, 4);

  save({ enabled: true, maxSnapshots: 0, maxAgeDays: 100, includeManual: true });
  assert.match(rt.callFromClient('applyRetentionPolicy', { confirmed: true }).message, /Deleted 1 snapshot; 3 kept/);
  assert.ok(!rt.sheetNames().includes(manual));
  assert.match(rt.callFromClient('applyRetentionPolicy', { confirmed: true }).message, /Nothing to delete/);
});

test('the scheduled snapshot applies the retention policy instead of the schedule limit while it is on', () => {
  const rt = orders();
  const fire = () => rt.call('autoSnapshotTrigger', { triggerUid: rt.state.triggers[0]?.getUniqueId() });
  rt.callFromClient('scheduleAutoSnapshot', { enabled: true, frequency: 'hourly', sourceSheet: 'Orders', keep: 1, hour: 9 });
  rt.callFromClient('saveRetentionPolicy', { enabled: true, maxSnapshots: 3, maxAgeDays: 0 });
  rt.eval(`(function () {
    var Real = globalThis.__RealDate || Date; globalThis.__RealDate = Real;
    function at(iso) { var fixed = new Real(iso).getTime(); function Fixed() { return arguments.length ? new (Function.prototype.bind.apply(Real, [null].concat([].slice.call(arguments))))() : new Real(fixed); } Fixed.prototype = Real.prototype; Fixed.now = function () { return fixed; }; Fixed.UTC = Real.UTC; Fixed.parse = Real.parse; globalThis.Date = Fixed; }
    globalThis.__at = at;
  })()`);
  for (const hour of ['10', '11', '12', '13']) {
    rt.eval(`__at('2026-11-30T${hour}:05:00Z')`);
    fire();
  }
  assert.equal(rt.callFromClient('getSnapshots').snapshots.length, 3, 'the policy keeps 3 although the schedule says 1');
  rt.callFromClient('saveRetentionPolicy', { enabled: false, maxSnapshots: 3, maxAgeDays: 0 });
  rt.eval(`__at('2026-11-30T14:05:00Z')`);
  fire();
  assert.equal(rt.callFromClient('getSnapshots').snapshots.length, 1, 'without a policy the schedule limit applies again');
});

test('SheetScribe never deletes or shows a sheet it did not create', () => {
  const rt = orders();
  const id = snap(rt, { name: 'Real' });
  // A user's sheet that only looks like a comparison sheet (similar name, different first cell).
  rt.setValues('SheetScribe diff budget', [['Budget'], [1000]]);
  rt.setValues('diff_20240101', [['My own notes'], ['keep']]);
  rt.setValues('snapshot_123', [['Mine'], ['keep']]);
  rt.setValues('snap_20200101-000000', [['Mine too'], ['keep']]);
  const compare = rt.callFromClient('compareSnapshots', id, 'current', {});
  assert.equal(rt.callFromClient('deleteComparisonSheets').deleted, 1, 'only the real comparison sheet goes');
  assert.ok(!rt.sheetNames().includes(compare.diffSheetName));
  for (const name of ['SheetScribe diff budget', 'diff_20240101', 'snapshot_123', 'snap_20200101-000000']) {
    assert.ok(rt.sheetNames().includes(name), name + ' is kept');
  }
  assert.match(rt.callFromClient('exportDiff', 'SheetScribe diff budget', { format: 'csv' }).message, /no longer exists/);
  assert.match(rt.callFromClient('openComparisonSheet', 'SheetScribe diff budget').message, /no longer exists/);
  assert.equal(rt.state.created.length, 0, 'nothing was exported');

  // Metadata rows edited by hand (or left by a mix-up) must not point deletion at the user's sheets.
  for (const target of ['Orders', 'Notes', 'SheetScribe diff budget']) {
    const again = snap(rt, { name: 'Tampered ' + target });
    rt.eval(`SpreadsheetApp.getActive().getSheetByName('${METADATA}').getRange(${metaRow(rt, again)}, 1).setValue('${target}')`);
    assert.equal(rt.callFromClient('deleteSnapshot', target).success, true);
    assert.ok(rt.sheetNames().includes(target), target + ' survives deleteSnapshot');
    assert.ok(!rt.callFromClient('getSnapshots').snapshots.some(s => s.id === target), 'the row itself is removed from the list');
    assert.match(rt.callFromClient('viewSnapshot', 'x').message, /no longer exists/);
  }
  assert.deepEqual(plain(rt.values('Orders')).length, 4, 'the user data is intact');

  // Age-based and automatic clean-up and the retention policy go through the same guard.
  for (const method of ['old', 'auto', 'retention']) {
    const marked = rt.eval(`createSnapshot_({ sourceSheet: 'Orders', name: 'Tampered ${method}' }, 'Auto-daily', true).id`);
    setCreated(rt, marked, 400);
    rt.eval(`SpreadsheetApp.getActive().getSheetByName('${METADATA}').getRange(${metaRow(rt, marked)}, 1).setValue('Notes')`);
    if (method === 'old') rt.callFromClient('deleteOldSnapshots');
    else if (method === 'auto') rt.callFromClient('deleteAutoSnapshots');
    else {
      rt.callFromClient('saveRetentionPolicy', { enabled: true, maxSnapshots: 0, maxAgeDays: 30 });
      rt.callFromClient('applyRetentionPolicy', { confirmed: true });
    }
    assert.ok(rt.sheetNames().includes('Notes'), 'Notes survives ' + method);
    assert.deepEqual(rt.values('Notes'), [['Note'], ['Call back']]);
  }
  // viewSnapshot never unhides a user's sheet either.
  const view = snap(rt, { name: 'View me' });
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('Notes').hideSheet(); SpreadsheetApp.getActive().getSheetByName('${METADATA}').getRange(${metaRow(rt, view)}, 1).setValue('Notes')`);
  assert.match(rt.callFromClient('viewSnapshot', 'Notes').message, /was deleted/);
  assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Notes').isSheetHidden()`), true);
});
