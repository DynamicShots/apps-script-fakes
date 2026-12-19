'use strict';
// The documented public contract (docs/API.md): option names and defaults, world members, and exactly which controls exist.
// A change here is a change to the public API and must be deliberate.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const pkg = require('..');
const { createGasFakes, FAKES_FILE } = pkg;

const CONTROLS = [
  'mail', 'mailQuota', 'failMail', 'beforeMail',
  'scriptLockHeldElsewhere', 'userLockHeldElsewhere', 'documentLockHeldElsewhere', 'lockDepth', 'lockStats',
  'scriptProperties', 'userProperties', 'documentProperties', 'scriptCache', 'userCache', 'documentCache',
  'activeSpreadsheet', 'addSpreadsheet', 'promptAnswers', 'failInsertSheet', 'formulaResult', 'formulaCells',
  'drive', 'driveHook', 'driveReadTransform', 'driveNewFileSharing',
  'scopes', 'scopeViolations', 'triggers',
  'sheetStats', 'cacheStats', 'propStats', 'underLock', 'resetStats', 'resetUnderLock'
];
const WORLD = ['context', 'global', 'controls', 'logs', 'run', 'loadSource', 'loadFile', 'loadDirectory', 'now', 'advance', 'setClock', 'setActiveUser', 'mail', 'sheet', 'rows'];

test('the package exports exactly createGasFakes and FAKES_FILE; FAKES_FILE is the shipped implementation', () => {
  assert.deepStrictEqual(Object.keys(pkg).sort(), ['FAKES_FILE', 'createGasFakes']);
  assert.ok(fs.existsSync(FAKES_FILE)); assert.strictEqual(path.basename(FAKES_FILE), 'fakes.js');
});

test('a world has exactly the documented members', () => {
  assert.deepStrictEqual(Object.keys(createGasFakes()).sort(), WORLD.slice().sort());
});

test('controls has exactly the documented keys, is frozen, and hides internals', () => {
  const c = createGasFakes().controls;
  assert.deepStrictEqual(Object.keys(c).sort(), CONTROLS.slice().sort());
  assert.ok(Object.isFrozen(c));
  assert.throws(() => { c.mailQouta = 0; }, TypeError, 'a typo cannot silently add a key');
  ['crypto', 'utf8', 'buf', 'fromBase64', 'readHtml', 'htmlReads', 'FakeFormula', 'quotePrefix', 'offsetMs', 'advance', 'ss', 'spreadsheets', 'props', 'userProps', 'documentProps',
    'lockHeldElsewhere', 'documentLockDepth', 'newSpreadsheet', 'ownerEmail', 'activeUserEmail', 'timeZone'].forEach((k) => assert.ok(!(k in c), 'internal key exposed: ' + k));
});

test('control defaults', () => {
  const c = createGasFakes().controls;
  assert.deepStrictEqual(Array.from(c.mail), []); assert.strictEqual(c.mailQuota, 100); assert.strictEqual(c.failMail, 0); assert.strictEqual(c.beforeMail, null);
  assert.strictEqual(c.scriptLockHeldElsewhere, false); assert.strictEqual(c.userLockHeldElsewhere, false); assert.strictEqual(c.documentLockHeldElsewhere, false);
  assert.deepStrictEqual(c.lockDepth(), { script: 0, user: 0, document: 0 });
  assert.strictEqual(c.scriptProperties.size, 0); assert.strictEqual(c.userProperties.size, 0); assert.strictEqual(c.documentProperties.size, 0);
  assert.strictEqual(c.activeSpreadsheet.getName(), 'Test Spreadsheet'); assert.strictEqual(c.activeSpreadsheet.getSheets().length, 0);
  assert.deepStrictEqual(Array.from(c.promptAnswers), []); assert.strictEqual(c.failInsertSheet, false); assert.strictEqual(c.formulaResult, '#ERROR!');
  assert.strictEqual(c.driveHook, null); assert.strictEqual(c.driveReadTransform, null); assert.strictEqual(c.driveNewFileSharing, 'PRIVATE');
  assert.strictEqual(c.scopes, null); assert.strictEqual(c.scopeViolations.length, 0); assert.strictEqual(c.triggers.length, 0);
});

test('option defaults: owner, active user, time zone, scopes', () => {
  const g = createGasFakes();
  assert.strictEqual(g.run('Session.getEffectiveUser().getEmail()'), 'owner@example.com');
  assert.strictEqual(g.run('Session.getActiveUser().getEmail()'), '');
  assert.strictEqual(g.run('Session.getScriptTimeZone()'), 'UTC');
  assert.strictEqual(g.controls.scopes, null);
});

test('options are validated', () => {
  assert.throws(() => createGasFakes('x'), /options must be an object/);
  assert.throws(() => createGasFakes({ timeZone: 'Mars/Olympus' }), /not an IANA time zone/);
  assert.throws(() => createGasFakes({ scopes: [1] }), /scopes must be an array/);
  assert.throws(() => createGasFakes({ globals: [] }), /globals must be an object/);
  assert.throws(() => createGasFakes({ htmlDir: path.join(os.tmpdir(), 'no-such-folder-' + Date.now()) }), /htmlDir is not a folder/);
  assert.throws(() => createGasFakes().advance(-1), /advance\(ms\)/);
});

test('setters keep the contract: scopes are validated, lock switches are booleans, promptAnswers must be an array', () => {
  const c = createGasFakes().controls;
  assert.throws(() => { c.scopes = 'all'; }, /scopes must be an array/); c.scopes = []; assert.deepStrictEqual(c.scopes, []); c.scopes = null;
  c.documentLockHeldElsewhere = 1; assert.strictEqual(c.documentLockHeldElsewhere, true);
  assert.throws(() => { c.promptAnswers = 'yes'; }, /promptAnswers must be an array/);
  c.failMail = 2; assert.strictEqual(c.failMail, 2);
});

test('globals option: a custom service mock is defined before your code loads, and can replace a built-in fake', () => {
  const calls = [];
  const UrlFetchApp = { fetch: (url) => { calls.push(url); return { getResponseCode: () => 200, getContentText: () => '{"ok":true}' }; } };
  const g = createGasFakes({ globals: { UrlFetchApp, MailApp: { sendEmail: () => 'custom' } } });
  g.loadSource('var STATUS = JSON.parse(UrlFetchApp.fetch("https://example.com/status").getContentText()).ok;', 'top-level.gs');
  assert.strictEqual(g.global.STATUS, true); assert.deepStrictEqual(calls, ['https://example.com/status']);
  assert.strictEqual(g.run('MailApp.sendEmail("a@example.com", "s", "b")'), 'custom');
  assert.strictEqual(createGasFakes().run('typeof UrlFetchApp'), 'undefined', 'other worlds are unaffected');
});
