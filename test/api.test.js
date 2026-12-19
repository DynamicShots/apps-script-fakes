'use strict';
// The public API of index.js: options, isolation between worlds, loading code, the clock, the control object.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { createGasFakes } = require('..');

const tmp = () => fs.mkdtempSync(path.join(os.tmpdir(), 'gas-fakes-test-'));

test('a world is isolated: two worlds share nothing, and the real globals are untouched', () => {
  const a = createGasFakes(), b = createGasFakes();
  a.run('PropertiesService.getScriptProperties().setProperty("K", "a")');
  assert.strictEqual(b.run('PropertiesService.getScriptProperties().getProperty("K")'), null);
  assert.strictEqual(typeof SpreadsheetApp, 'undefined'); assert.strictEqual(typeof PropertiesService, 'undefined');
  assert.strictEqual(typeof globalThis.__GAS_FAKES__, 'undefined');
  assert.notStrictEqual(a.controls, b.controls);
});

test('options are validated: an unknown option, a bad manifest or bad scopes fail loudly', () => {
  assert.throws(() => createGasFakes({ ownerMail: 'x@example.com' }), /unknown option "ownerMail"/);
  assert.throws(() => createGasFakes({ scopes: 'spreadsheets' }), /scopes must be an array/);
  assert.throws(() => createGasFakes({ manifest: 42 }), /manifest must be an object/);
  assert.throws(() => createGasFakes({ now: 'not a date' }), /options.now is not a date/);
});

test('ownerEmail and activeUserEmail reach Session; no scopes configured means everything is allowed', () => {
  const g = createGasFakes({ ownerEmail: 'owner@example.com', activeUserEmail: 'user@example.com' });
  assert.strictEqual(g.run('Session.getEffectiveUser().getEmail()'), 'owner@example.com');
  assert.strictEqual(g.run('Session.getActiveUser().getEmail()'), 'user@example.com');
  g.setActiveUser('other@example.com'); assert.strictEqual(g.run('Session.getActiveUser().getEmail()'), 'other@example.com');
  assert.doesNotThrow(() => g.run('DriveApp.createFolder("f")'));
});

test('the manifest option (an object, or the path of an appsscript.json) supplies the scopes and the time zone; options override it', () => {
  const manifest = { timeZone: 'Asia/Kolkata', oauthScopes: ['https://www.googleapis.com/auth/spreadsheets.currentonly'] };
  const g = createGasFakes({ manifest });
  assert.deepStrictEqual(Array.from(g.controls.scopes), manifest.oauthScopes); assert.strictEqual(g.run('Session.getScriptTimeZone()'), 'Asia/Kolkata');
  const dir = tmp(); const file = path.join(dir, 'appsscript.json'); fs.writeFileSync(file, JSON.stringify(manifest));
  const h = createGasFakes({ manifest: file, timeZone: 'UTC' });
  assert.strictEqual(h.controls.scopes.length, 1); assert.strictEqual(h.run('Session.getScriptTimeZone()'), 'UTC');
  assert.strictEqual(createGasFakes({ manifest, scopes: null }).controls.scopes, null, 'an explicit scopes option wins');
  assert.strictEqual(createGasFakes({ manifest: { timeZone: 'UTC' } }).controls.scopes, null, 'a manifest without oauthScopes allows everything');
});

test('loadSource, loadFile and loadDirectory run your code in the world; directories load in path order and report what they loaded', () => {
  const g = createGasFakes();
  g.loadSource('function add(a, b) { return a + b; }', 'inline.gs'); assert.strictEqual(g.global.add(2, 3), 5); assert.strictEqual(g.run('add(1, 1)'), 2);
  const dir = tmp(); fs.mkdirSync(path.join(dir, 'sub'));
  fs.writeFileSync(path.join(dir, '02-second.gs'), 'var order = (typeof order === "undefined" ? [] : order); order.push("second");');
  fs.writeFileSync(path.join(dir, '01-first.gs'), 'var order = (typeof order === "undefined" ? [] : order); order.push("first");');
  fs.writeFileSync(path.join(dir, 'sub', '03-third.js'), 'var order = (typeof order === "undefined" ? [] : order); order.push("third");');
  fs.writeFileSync(path.join(dir, 'ignored.html'), '<p>not code</p>');
  const files = g.loadDirectory(dir);
  assert.deepStrictEqual(files, ['01-first.gs', '02-second.gs', 'sub/03-third.js']); assert.deepStrictEqual(Array.from(g.run('order')), ['first', 'second', 'third']);
  const one = path.join(dir, 'one.gs'); fs.writeFileSync(one, 'function one() { return 1; }'); g.loadFile(one); assert.strictEqual(g.global.one(), 1);
  assert.throws(() => g.loadSource('throw new Error("from user code")', 'bad.gs'), /from user code/);
});

test('console output of the code under test is captured in logs, not printed', () => {
  const g = createGasFakes(); g.run('console.log("a", 1); console.error("b")');
  assert.deepStrictEqual(g.logs, [['log', 'a 1'], ['error', 'b']]);
});

test('the clock: now option, advance, setClock; Date and new Date() follow it', () => {
  const g = createGasFakes({ now: '2030-06-15T10:00:00Z' });
  const t0 = g.run('Date.now()'); assert.ok(Math.abs(t0 - Date.parse('2030-06-15T10:00:00Z')) < 5000, 'starts at the requested instant');
  g.advance(3600 * 1000); assert.ok(Math.abs(g.run('Date.now()') - Date.parse('2030-06-15T11:00:00Z')) < 5000);
  assert.strictEqual(g.run('new Date().getUTCFullYear()'), 2030); assert.strictEqual(g.run('new Date(0).getTime()'), 0, 'explicit dates are untouched');
  g.setClock('2031-01-01T00:00:00Z'); assert.ok(Math.abs(g.now() - Date.parse('2031-01-01T00:00:00Z')) < 5000);
  assert.throws(() => g.setClock('nope'), /not a date/);
});

// The frozen public contract (keys, defaults, validation) is pinned in test/contract.test.js.
