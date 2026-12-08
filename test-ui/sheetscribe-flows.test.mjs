// Browser test of SheetScribe's main flows, driven step by step (the generic ui.test.mjs clicks
// buttons at random): take snapshots, compare with the current data and between snapshots, export,
// schedule automatic snapshots, clean up, and the Settings dialog. google.script.run is wired to
// the real server code running in tools/gas-mock.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const day = (y, m, d) => new Date(Date.UTC(y, m - 1, d, 12));

function bridgeScript(serverFunctions) {
  return `(() => {
    const names = ${JSON.stringify(serverFunctions)};
    window.__pending = 0;
    const runner = (success, failure) => {
      const r = { withSuccessHandler: fn => runner(fn, failure), withFailureHandler: fn => runner(success, fn), withUserObject: () => r };
      for (const name of names) {
        r[name] = (...args) => {
          window.__pending++;
          window.__gasCall(name, JSON.stringify(args)).then(raw => {
            const res = JSON.parse(raw);
            setTimeout(() => {
              window.__pending--;
              if (res.ok) { if (success) success(res.value); }
              else if (failure) failure(new Error(res.error));
              else console.error('google.script.run.' + name + ' failed without a failure handler: ' + res.error);
            }, 0);
          });
        };
      }
      return r;
    };
    window.google = { script: { run: runner(null, null), host: { close: () => {}, setHeight() {}, setWidth() {} } } };
  })();`;
}

async function openUi(browser, rt, ui, width) {
  const page = await browser.newPage({ viewport: { width, height: 1000 } });
  const errors = [];
  page.on('pageerror', error => errors.push(`${error.name}: ${error.message}`));
  page.on('console', message => message.type() === 'error' && !/Failed to load resource|net::ERR_/.test(message.text()) && errors.push(message.text()));
  page.on('dialog', dialog => {
    errors.push(`unexpected browser dialog: ${dialog.message()}`);
    dialog.dismiss();
  });
  await page.route('**/*', route => (/^(data:|about:blank)/.test(route.request().url()) ? route.continue() : route.abort()));
  await page.exposeBinding('__gasCall', async (_source, name, json) => {
    try {
      const value = rt.callFromClient(name, ...JSON.parse(json));
      for (const problem of rt.state.clientProblems.splice(0)) errors.push(`unsendable return value from ${problem.fn}()`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (error) {
      return JSON.stringify({ ok: false, error: String(error.message) });
    }
  });
  const html = ui.html.replace(/<head[^>]*>/i, head => `${head}<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`);
  await page.setContent(html, { waitUntil: 'load' });
  await settle(page);
  return { page, errors };
}

async function settle(page) {
  await page.waitForTimeout(60);
  for (let i = 0; i < 200 && (await page.evaluate(() => window.__pending).catch(() => 0)); i++) await page.waitForTimeout(25);
  await page.waitForTimeout(60);
}

test('snapshots are taken, compared, exported, scheduled and cleaned up from the sidebar', { skip: !pw && 'playwright is not installed', timeout: 240000 }, async t => {
  const browser = await pw.chromium.launch();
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
    selection: 'Orders!A1:B3',
  });
  rt.open('FULL');
  try {
    rt.call('openSidebar');
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), 300);
    const message = () => page.locator('#message').innerText();

    await t.test('the sidebar starts with the selection, the sheets and an empty list', async () => {
      assert.match(await page.locator('#selection-text').innerText(), /Selection: Orders!A1:B3 \(3 rows × 2 columns\)/);
      assert.deepEqual(await page.locator('#snapshot-sheet option').allInnerTexts(), ['Orders', 'Notes']);
      assert.match(await page.locator('#snapshots-list').innerText(), /No snapshots yet/);
    });

    await t.test('a snapshot is taken and listed with its details, shown as text', async () => {
      await page.fill('#snapshot-name', 'Before <b>review</b>');
      await page.click('summary:has-text("More options")');
      await page.fill('#snapshot-tags', 'q2, final');
      await page.click('#take-button');
      await settle(page);
      assert.match(await message(), /Saved the snapshot "Before <b>review<\/b>": 4 rows × 5 columns of Orders!A1:E4\./);
      const card = page.locator('#snapshots-list .card').first();
      assert.match(await card.innerText(), /Before <b>review<\/b>[\s\S]*Manual[\s\S]*Orders!A1:E4 \(whole sheet\)[\s\S]*4 rows × 5 columns[\s\S]*Tags: q2, final/);
      assert.equal(await card.locator('b').count(), 0, 'the name is shown as text');
      await page.click('button:has-text("Use selection")');
      assert.equal(await page.inputValue('#snapshot-range'), 'A1:B3');
      await page.fill('#snapshot-range', '');
    });

    await t.test('comparing with the current data by ID shows the changes and exports them', async () => {
      rt.eval(`(function () { var s = SpreadsheetApp.getActive().getSheetByName('Orders');
        s.getRange(2, 1, 3, 5).sort({ column: 2, ascending: false }); s.appendRow([104, 'Edsger', 15, 'Open', '']); s.getRange(3, 3).setValue(''); })()`);
      await page.locator('#snapshots-list .card').first().locator('button:has-text("Compare with current")').click();
      await settle(page);
      assert.equal(await page.locator('#compare-tab').isVisible(), true);
      assert.equal(await page.inputValue('#compare-other'), 'current');
      assert.deepEqual(await page.locator('#compare-key option').allInnerTexts(), ['Position and content (automatic)', 'The "ID" column', 'The "Customer" column', 'The "Amount" column', 'The "Status" column', 'The "Due" column']);
      await page.selectOption('#compare-key', 'ID');
      await page.click('#compare-button');
      await settle(page);
      const result = page.locator('#comparison-result');
      assert.match(await message(), /Found 2 changed rows \(1 added, 0 removed, 1 changed \(1 cell\)\)/);
      assert.match(await result.innerText(), /1\s*Added\s*0\s*Removed\s*1\s*Changed/);
      assert.match(await result.innerText(), /Rows matched by the "ID" column/);
      assert.match(await result.innerText(), /Changed\s+row 3\n[\s\S]*Amount: 0 → \(empty\)/);
      assert.match(await result.innerText(), /Added\s+row 5[\s\S]*104 · Edsger · 15/);
      assert.ok(rt.sheetNames().some(name => name.startsWith('SheetScribe diff')));

      await page.click('#export-pdf');
      await settle(page);
      assert.match(await message(), /Saved "Orders 2024 - SheetScribe diff .*\.pdf" to your Google Drive/);
      assert.match(await page.locator('#export-result a').getAttribute('href'), /^https:\/\/drive\.google\.com\/file\/d\//);
      await page.click('#export-csv');
      await settle(page);
      assert.match(await page.locator('#export-result a').innerText(), /\.csv$/);
    });

    await t.test('two snapshots are compared old to new whichever is picked first', async () => {
      await page.click('.tab[data-tab="snapshots"]');
      await settle(page);
      await page.fill('#snapshot-name', 'After review');
      await page.click('#take-button');
      await settle(page);
      await page.click('.tab[data-tab="compare"]');
      const options = await page.locator('#compare-base option').allInnerTexts();
      assert.match(options[0], /^After review · /);
      await page.selectOption('#compare-base', { index: 0 });
      await page.selectOption('#compare-other', { index: 2 });
      await page.selectOption('#compare-key', '');
      await page.check('#opt-only');
      await page.click('#compare-button');
      await settle(page);
      assert.match(await page.locator('#comparison-result').innerText(), /Older: "Before <b>review<\/b>"[\s\S]*Newer: "After review"/);
    });

    await t.test('automatic snapshots are scheduled, described and turned off again', async () => {
      await page.click('.tab[data-tab="schedule"]');
      await settle(page);
      assert.match(await page.locator('#schedule-status').innerText(), /Automatic snapshots are off/);
      await page.check('#schedule-enabled');
      await page.selectOption('#schedule-frequency', 'weekly');
      assert.equal(await page.isVisible('#schedule-weekday'), true);
      assert.equal(await page.isVisible('#schedule-monthday'), false);
      await page.selectOption('#schedule-weekday', 'FRIDAY');
      await page.selectOption('#schedule-hour', '18');
      await page.selectOption('#schedule-sheet', 'Orders');
      await page.fill('#schedule-keep', '5');
      await page.click('#schedule-button');
      await settle(page);
      assert.match(await message(), /Automatic snapshots are on: Every Friday at 18:00 \(America\/New_York\)/);
      assert.match(await page.locator('#schedule-status').innerText(), /Sheet: Orders \(whole sheet\), keeping the latest 5/);
      assert.deepEqual(rt.state.triggers.map(trigger => trigger._spec), [{ handler: 'autoSnapshotTrigger', everyDays: 1, atHour: 18, tz: 'America/New_York' }]);
      await page.selectOption('#schedule-frequency', 'hourly');
      assert.equal(await page.isVisible('#schedule-hour'), false);
      await page.uncheck('#schedule-enabled');
      await page.click('#schedule-button');
      await settle(page);
      assert.match(await message(), /Automatic snapshots are off/);
      assert.equal(rt.state.triggers.length, 0);
    });

    await t.test('comparison sheets and snapshots are deleted after an inline confirmation', async () => {
      await page.click('#cleanup-diffs');
      assert.match(await page.locator('#cleanup-confirm').innerText(), /Delete all SheetScribe comparison sheets\?/);
      await page.click('#cleanup-confirm button.btn-danger');
      await settle(page);
      assert.match(await message(), /Deleted 2 comparison sheets/);
      await page.click('.tab[data-tab="snapshots"]');
      await settle(page);
      await page.locator('#snapshots-list .card').first().locator('button:has-text("Delete")').click();
      await page.click('#snapshots-list button.btn-danger:has-text("Delete")');
      await settle(page);
      assert.match(await message(), /Deleted the snapshot "After review"/);
      assert.equal(await page.locator('#snapshots-list .card').count(), 1);
    });

    await page.close();
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('the Settings dialog validates and saves the settings', { skip: !pw && 'playwright is not installed', timeout: 120000 }, async () => {
  const browser = await pw.chromium.launch();
  const rt = createAddonRuntime(SRC);
  rt.open('FULL');
  try {
    rt.call('openSettings');
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), 440);
    assert.equal(await page.inputValue('#cleanup-days'), '30');
    await page.fill('#cleanup-days', '0');
    await page.click('#save-button');
    await settle(page);
    assert.match(await page.locator('#message').innerText(), /whole number of days from 1 to 3650/);
    await page.fill('#cleanup-days', '14');
    await page.uncheck('#case-sensitive');
    await page.check('#only-changes');
    await page.click('#save-button');
    await settle(page);
    assert.match(await page.locator('#message').innerText(), /Settings saved/);
    assert.deepEqual(rt.callFromClient('getSettings'), { includeFormatting: true, cleanupDays: 14, headerRow: true, caseSensitive: false, ignoreWhitespace: false, showOnlyChanges: true });
    await page.close();
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('restore, the changed-cells list and the retention policy work from the sidebar', { skip: !pw && 'playwright is not installed', timeout: 240000 }, async t => {
  const browser = await pw.chromium.launch();
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Orders 2024', sheets: { Orders: [['ID', 'Customer', 'Amount'], [101, 'Ada', 120.5], [102, 'Alan', 0], [103, 'Grace', 99]] } },
    selection: 'Orders!A1',
  });
  rt.open('FULL');
  try {
    rt.call('openSidebar');
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), 300);
    const message = () => page.locator('#message').innerText();
    const id = rt.callFromClient('takeSnapshot', { sourceSheet: 'Orders', name: 'Good copy' }).snapshot.id;
    await page.click('button:has-text("Refresh") >> nth=1');
    await settle(page);

    await t.test('Restore asks inline, names the range, and puts the old values back with a safety snapshot', async () => {
      rt.eval(`SpreadsheetApp.getActive().getSheetByName('Orders').getRange(3, 3).setValue(777)`);
      const card = page.locator('#snapshots-list .card').first();
      await card.locator('button:has-text("Restore")').click();
      await settle(page);
      const box = card.locator('.confirm-box');
      assert.match(await box.innerText(), /into the sheet "Orders"\?[\s\S]*overwrites A1:C4 \(4 rows × 3 columns\)[\s\S]*safety snapshot/);
      await box.locator('button:has-text("Cancel")').click();
      await settle(page);
      assert.equal(rt.values('Orders')[2][2], 777, 'Cancel changes nothing');
      await page.locator('#snapshots-list .card').first().locator('button:has-text("Restore")').click();
      await settle(page);
      await page.locator('#snapshots-list .card').first().locator('button:has-text("Restore now")').click();
      await settle(page);
      assert.match(await message(), /Restored 4 rows × 3 columns into Orders!A1:C4\. A safety snapshot/);
      assert.equal(rt.values('Orders')[2][2], 0);
      assert.equal(await page.locator('#snapshots-list .card').count(), 2);
      assert.match(await page.locator('#snapshots-list').innerText(), /Before restore of Good copy/);
    });

    await t.test('"List only changed cells" shows cell counts and the cell list', async () => {
      rt.eval(`SpreadsheetApp.getActive().getSheetByName('Orders').getRange(4, 2).setValue('Grace Hopper')`);
      await page.click('.tab[data-tab="compare"]');
      await page.selectOption('#compare-base', id);
      await page.selectOption('#compare-other', 'current');
      await page.check('#opt-cells');
      await page.click('#compare-button');
      await settle(page);
      const result = page.locator('#comparison-result');
      assert.match(await result.innerText(), /Comparison \(changed cells\)[\s\S]*0\s*Added cells\s*0\s*Removed cells\s*1\s*Changed cells/);
      assert.match(await message(), /1 cell differs \(1 modified, 0 added, 0 removed\)/);
      const sheetName = rt.sheetNames().find(name => name.startsWith('SheetScribe diff'));
      assert.deepEqual(rt.values(sheetName).at(-1), ['B4', 4, 'Customer', 'Grace', 'Grace Hopper', 'Modified']);
    });

    await t.test('the retention policy is saved, previewed and applied after an inline confirmation', async () => {
      for (let i = 0; i < 3; i++) rt.eval(`createSnapshot_({ sourceSheet: 'Orders', name: 'Auto ${i}' }, 'Auto-daily', true)`);
      await page.click('.tab[data-tab="schedule"]');
      await settle(page);
      await page.check('#retention-enabled');
      await page.fill('#retention-max', '0');
      await page.fill('#retention-age', '0');
      await page.click('#retention-save');
      await settle(page);
      assert.match(await message(), /needs a maximum number of snapshots or a maximum age/);
      await page.fill('#retention-max', '1');
      await page.click('#retention-preview');
      await settle(page);
      assert.match(await page.locator('#retention-result').innerText(), /2 snapshots would be deleted \(Auto \d, Auto \d\); 1 kept/);
      await page.click('#retention-save');
      await settle(page);
      assert.match(await message(), /Retention policy saved and switched on/);
      await page.click('#retention-apply');
      await settle(page);
      assert.match(await page.locator('#retention-confirm').innerText(), /Delete 2 snapshots now and keep 1\?/);
      await page.click('#retention-confirm button.btn-danger');
      await settle(page);
      assert.match(await message(), /Deleted 2 snapshots; 1 kept/);
      assert.equal(rt.callFromClient('getSnapshots').snapshots.filter(s => s.auto).length, 1);
      assert.equal(rt.callFromClient('getSnapshots').snapshots.filter(s => !s.auto).length, 2, 'manual snapshots stay');
    });

    await page.close();
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});
