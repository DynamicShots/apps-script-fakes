'use strict';
// Tests for the example project, written the way an independent user would: the package is required by NAME.
// Run them with `node examples/run.js` from the package folder (it installs a copy of the package next to a copy of this project).
const { test } = require('node:test');
const assert = require('node:assert');
const path = require('path');
const { createGasFakes } = require('apps-script-fakes');

const SRC = path.join(__dirname, '..', 'src');

function project(extra) {
  const gas = createGasFakes(Object.assign({ manifest: path.join(SRC, 'appsscript.json') }, extra));
  gas.loadDirectory(SRC);
  return gas;
}

test('spreadsheet: items are added, topped up and sorted', () => {
  const gas = project();
  gas.global.addStock('Bolts', 40);
  gas.global.addStock('Nuts', 100);
  assert.strictEqual(gas.global.addStock('bolts', 5), 45, 'same item, any case');
  gas.global.sortByQuantity();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(gas.rows('Stock'))), [['Item', 'Quantity'], ['Nuts', 100], ['Bolts', 45]]);
});

test('cache: the total is cached, invalidated by a write, and expires after five minutes', () => {
  const gas = project();
  gas.global.addStock('Bolts', 40);
  assert.strictEqual(gas.global.totalStock(), 40);
  gas.sheet('Stock').getRange(2, 2).setValue(41);            // a change the cache does not know about
  assert.strictEqual(gas.global.totalStock(), 40, 'still the cached value');
  gas.advance(301 * 1000);                                    // simulated clock: five minutes later
  assert.strictEqual(gas.global.totalStock(), 41, 'expired, recomputed');
  gas.global.addStock('Nuts', 1);
  assert.strictEqual(gas.global.totalStock(), 42, 'a write removes the cached total');
});

test('properties: each user has a separate store', () => {
  const gas = project();
  gas.global.rememberLastItem('Bolts');
  assert.strictEqual(gas.global.lastItem(), 'Bolts');
  assert.strictEqual(gas.controls.userProperties.get('lastItem'), 'Bolts');
  assert.strictEqual(gas.controls.scriptProperties.has('lastItem'), false);
});

test('lock: when another execution holds the document lock, addStock times out and writes nothing', () => {
  const gas = project();
  gas.controls.documentLockHeldElsewhere = true;
  assert.throws(() => gas.global.addStock('Bolts', 1), /Lock timeout/);
  assert.strictEqual(gas.sheet('Stock'), null, 'nothing was created');
  gas.controls.documentLockHeldElsewhere = false;
  assert.strictEqual(gas.global.addStock('Bolts', 1), 1);
  assert.deepStrictEqual(gas.controls.lockDepth(), { script: 0, user: 0, document: 0 }, 'released in finally');
});

test('custom service mock: UrlFetchApp is not faked by the package, so the test provides it', () => {
  const asked = [];
  const UrlFetchApp = {
    fetch: (url) => {
      asked.push(url);
      return url.includes('Bolts')
        ? { getResponseCode: () => 200, getContentText: () => JSON.stringify({ price: 0.12 }) }
        : { getResponseCode: () => 404, getContentText: () => '' };
    }
  };
  const gas = project({ globals: { UrlFetchApp } });
  assert.strictEqual(gas.global.reorderPrice('Bolts'), 0.12);
  assert.strictEqual(gas.global.reorderPrice('Gears'), null);
  assert.deepStrictEqual(asked, ['https://supplier.example.com/price?item=Bolts', 'https://supplier.example.com/price?item=Gears']);
});

test('scopes from the manifest: this project did not declare script.send_mail, so MailApp is refused', () => {
  const gas = project();
  assert.throws(() => gas.run('MailApp.sendEmail("a@example.com", "s", "b")'), /permission to call MailApp\.sendEmail/);
  assert.deepStrictEqual(Array.from(gas.controls.scopeViolations), ['MailApp.sendEmail']);
});

test('time zone from the manifest', () => {
  const gas = project({ now: '2026-07-01T10:00:00Z' });
  assert.strictEqual(gas.run('Session.getScriptTimeZone()'), 'Europe/Berlin');
  assert.strictEqual(gas.run('Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HH:mm")'), '12:00');
});
