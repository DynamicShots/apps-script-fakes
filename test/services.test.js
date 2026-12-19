'use strict';
// Properties, Cache, Lock, Mail, OAuth scopes, Drive, Utilities, Html, triggers. Ported from the original fidelity tests and extended through the public API.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { createGasFakes } = require('..');

const throws = (fn, re, what) => assert.throws(fn, (e) => re.test(String(e && e.message)), what);
const SCOPE = (s) => 'https://www.googleapis.com/auth/' + s;

// ---------------------------------------------------------------------------------------------------------------- PropertiesService
test('PropertiesService: script, user and document stores are three separate stores; controls.scriptProperties is the script store', () => {
  const g = createGasFakes(); const P = (n) => g.run('PropertiesService.get' + n + 'Properties()');
  const s = P('Script'), u = P('User'), d = P('Document');
  s.setProperty('K', 'script'); u.setProperty('K', 'user'); d.setProperty('K', 'document');
  assert.deepStrictEqual([s.getProperty('K'), u.getProperty('K'), d.getProperty('K')], ['script', 'user', 'document']);
  u.setProperty('ONLY_USER', '1'); assert.strictEqual(s.getProperty('ONLY_USER'), null); assert.strictEqual(d.getProperty('ONLY_USER'), null);
  d.deleteProperty('K'); assert.strictEqual(s.getProperty('K'), 'script'); assert.strictEqual(u.getProperty('K'), 'user');
  assert.strictEqual(g.controls.scriptProperties.get('K'), 'script'); assert.strictEqual(g.controls.userProperties.get('K'), 'user'); assert.strictEqual(g.controls.documentProperties.has('K'), false);
  assert.deepStrictEqual(Array.from(s.getKeys()), ['K']); assert.deepStrictEqual(Object.assign({}, s.getProperties()), { K: 'script' });
  s.setProperties({ A: 1, B: true }); assert.strictEqual(s.getProperty('A'), '1', 'values are stored as text');
});

test('PropertiesService limits (documented 9 KB per value, 500 KB per store): bytes are counted, the message follows the documented pattern, batches are all or nothing', () => {
  const g = createGasFakes(); const u = g.run('PropertiesService.getUserProperties()');
  u.setProperty('OK', 'a'.repeat(9 * 1024));
  throws(() => u.setProperty('BIG', 'a'.repeat(9 * 1024 + 1)), /^Limit exceeded: Properties value size$/); assert.strictEqual(u.getProperty('BIG'), null);
  throws(() => u.setProperty('MULTI', '€'.repeat(3 * 1024 + 1)), /Properties value size/);
  throws(() => u.setProperties({ A: 'x', B: 'a'.repeat(9 * 1024 + 1) }), /Properties value size/); assert.strictEqual(u.getProperty('A'), null);
  const s = g.run('PropertiesService.getScriptProperties()'), d = g.run('PropertiesService.getDocumentProperties()'); const v = 'v'.repeat(9 * 1024); let n = 0;
  for (; n < 80; n++) { try { s.setProperty('K' + n, v); } catch (e) { assert.ok(/Properties total storage/.test(e.message)); break; } }
  assert.ok(n > 50 && n < 60, 'about 500 KB fit: ' + n); const keys = Array.from(s.getKeys()).length;
  throws(() => s.setProperties({ N1: v, N2: v }), /Properties total storage/); assert.strictEqual(Array.from(s.getKeys()).length, keys);
  d.setProperty('FREE', v); assert.strictEqual(d.getProperty('FREE'), v, 'each store has its own 500 KB');
});

// ---------------------------------------------------------------------------------------------------------------- CacheService
test('CacheService: three separate caches; no scope can read, overwrite or remove another scope\'s key', () => {
  const g = createGasFakes(); const C = (n) => g.run('CacheService.get' + n + 'Cache()');
  const s = C('Script'), u = C('User'), d = C('Document');
  s.put('K', 'script'); u.put('K', 'user'); d.put('K', 'document');
  assert.deepStrictEqual([s.get('K'), u.get('K'), d.get('K')], ['script', 'user', 'document']);
  u.remove('K'); assert.strictEqual(u.get('K'), null); assert.strictEqual(s.get('K'), 'script');
  s.put('ONLY', '1'); assert.strictEqual(u.get('ONLY'), null); assert.deepStrictEqual(Object.assign({}, u.getAll(['ONLY'])), {});
  assert.strictEqual(g.controls.scriptCache.get('ONLY'), '1'); assert.strictEqual(g.controls.userCache.get('ONLY'), null);
});

test('CacheService limits and expiry: 250-char keys, 100 KB values, 600 s default, 21600 s maximum, expiry follows the simulated clock; getAll/putAll/removeAll', () => {
  const g = createGasFakes(); const s = g.run('CacheService.getScriptCache()'), u = g.run('CacheService.getUserCache()');
  throws(() => s.put('k'.repeat(251), 'v'), /Argument too large: key/); throws(() => s.put('k', 'v'.repeat(100 * 1024 + 1)), /Argument too large: value/);
  s.put('k'.repeat(250), 'v'.repeat(100 * 1024));
  s.put('A', 'x'); u.put('B', 'y', 21600);
  g.advance(599 * 1000); assert.strictEqual(s.get('A'), 'x'); g.advance(2 * 1000); assert.strictEqual(s.get('A'), null, 'expired after the 600 s default'); assert.strictEqual(u.get('B'), 'y');
  s.putAll({ P: '1', Q: '2' }, 30); assert.deepStrictEqual(Object.assign({}, s.getAll(['P', 'Q', 'R'])), { P: '1', Q: '2' }); s.removeAll(['P']); assert.strictEqual(s.get('P'), null);
  assert.strictEqual(g.controls.cacheStats.puts >= 5, true);
});

test('CacheService TTL above 21600 s is REJECTED here. Google documents the maximum but not what happens above it: a recorded assumption, pinned so a change is deliberate', () => {
  const g = createGasFakes(); const s = g.run('CacheService.getScriptCache()');
  s.put('AT_MAX', 'v', 21600); assert.strictEqual(s.get('AT_MAX'), 'v');
  throws(() => s.put('OVER', 'v', 21601), /Invalid argument: expirationInSeconds/); assert.strictEqual(s.get('OVER'), null);
  throws(() => s.putAll({ O: 'v' }, 21601), /expirationInSeconds/);
});

// ---------------------------------------------------------------------------------------------------------------- LockService
test('LockService: script, user and document locks are three different locks; contention is simulated per lock; waitLock times out, tryLock returns false', () => {
  const g = createGasFakes(); const L = (n) => g.run('LockService.get' + n + 'Lock()'); const sl = L('Script'), ul = L('User'), dl = L('Document');
  assert.ok(sl !== dl && ul !== dl && sl !== ul); assert.strictEqual(g.run('LockService.getDocumentLock() === LockService.getDocumentLock()'), true);
  dl.waitLock(1000); assert.strictEqual(dl.hasLock(), true); assert.strictEqual(sl.hasLock(), false); assert.strictEqual(g.controls.lockDepth().document, 1);
  assert.deepStrictEqual(g.controls.lockDepth(), { script: 0, user: 0, document: 1 }); dl.releaseLock(); assert.strictEqual(dl.hasLock(), false);
  g.controls.documentLockHeldElsewhere = true; assert.strictEqual(dl.tryLock(500), false); throws(() => dl.waitLock(500), /Lock timeout/);
  assert.strictEqual(sl.tryLock(500), true); sl.releaseLock(); assert.strictEqual(ul.tryLock(500), true); ul.releaseLock();
  g.controls.documentLockHeldElsewhere = false; g.controls.scriptLockHeldElsewhere = true; assert.strictEqual(dl.tryLock(500), true); dl.releaseLock(); assert.strictEqual(sl.tryLock(500), false);
  g.controls.scriptLockHeldElsewhere = false; g.controls.userLockHeldElsewhere = true; throws(() => ul.waitLock(10), /Lock timeout/); assert.strictEqual(sl.tryLock(10), true); sl.releaseLock();
});

test('LockService: nested acquisition is counted and statistics record acquire/release; a lock already held by this execution is not "held elsewhere"', () => {
  const g = createGasFakes(); const sl = g.run('LockService.getScriptLock()'); g.controls.resetStats();
  assert.strictEqual(sl.tryLock(1), true); g.controls.scriptLockHeldElsewhere = true; assert.strictEqual(sl.tryLock(1), true, 'nested while held'); assert.strictEqual(g.controls.lockDepth().script, 2);
  sl.releaseLock(); sl.releaseLock(); assert.strictEqual(sl.hasLock(), false);
  assert.strictEqual(g.controls.lockStats.acquired, 2); assert.strictEqual(g.controls.lockStats.released, 2); assert.strictEqual(g.controls.lockStats.nestedReleases, 1);
});

// ---------------------------------------------------------------------------------------------------------------- MailApp
test('MailApp: sends are recorded, the daily quota counts down and throws at zero, failMail simulates Gmail being down, beforeMail runs while the mail is in flight', () => {
  const g = createGasFakes();
  g.run('MailApp.sendEmail("a@example.com", "Subject", "Body")'); g.run('MailApp.sendEmail({ to: "b@example.com", subject: "S2", body: "B2" })');
  assert.deepStrictEqual(Array.from(g.mail().map((m) => m.to)), ['a@example.com', 'b@example.com']); assert.strictEqual(g.run('MailApp.getRemainingDailyQuota()'), 98);
  g.controls.mailQuota = 1; g.run('MailApp.sendEmail("c@example.com", "S", "B")');
  throws(() => g.run('MailApp.sendEmail("d@example.com", "S", "B")'), /^Exception: Service invoked too many times for one day: email\.$/); assert.strictEqual(g.mail().length, 3);
  g.controls.mailQuota = 5; g.controls.failMail = 1; throws(() => g.run('MailApp.sendEmail("e@example.com", "S", "B")'), /Service unavailable: Gmail/); g.run('MailApp.sendEmail("e@example.com", "S", "B")'); assert.strictEqual(g.mail().length, 4);
  let seen; g.controls.beforeMail = (m) => { seen = m.to; }; g.run('GmailApp.sendEmail("f@example.com", "S", "B")'); assert.strictEqual(seen, 'f@example.com');
});

// ---------------------------------------------------------------------------------------------------------------- OAuth scopes
test('OAuth scope enforcement: a service called without its scope in the manifest throws at call time and is recorded in scopeViolations', () => {
  const g = createGasFakes({ scopes: [SCOPE('spreadsheets.currentonly'), SCOPE('userinfo.email')] });
  assert.doesNotThrow(() => g.run('SpreadsheetApp.getActiveSpreadsheet()')); assert.doesNotThrow(() => g.run('Session.getActiveUser().getEmail()'));
  throws(() => g.run('MailApp.sendEmail("a@example.com", "s", "b")'), /You do not have permission to call MailApp\.sendEmail\. Required permissions: https:\/\/www\.googleapis\.com\/auth\/script\.send_mail/);
  throws(() => g.run('DriveApp.createFolder("f")'), /DriveApp\.createFolder/); throws(() => g.run('SpreadsheetApp.openById("x")'), /SpreadsheetApp\.openById.*auth\/spreadsheets$/);
  throws(() => g.run('SpreadsheetApp.getUi()'), /SpreadsheetApp\.getUi/); throws(() => g.run('ScriptApp.newTrigger("f")'), /ScriptApp\.newTrigger/); throws(() => g.run('CalendarApp.getDefaultCalendar()'), /CalendarApp/);
  assert.deepStrictEqual(Array.from(g.controls.scopeViolations).slice(0, 2).map(String), ['MailApp.sendEmail', 'DriveApp.createFolder']);
  assert.doesNotThrow(() => g.run('Utilities.getUuid()'), 'services without a scope requirement are open');
  const noEmail = createGasFakes({ scopes: [SCOPE('spreadsheets')] }); throws(() => noEmail.run('Session.getEffectiveUser().getEmail()'), /Session user email/);
  const wide = createGasFakes({ scopes: [SCOPE('spreadsheets'), SCOPE('drive'), SCOPE('script.send_mail')] }); assert.doesNotThrow(() => wide.run('DriveApp.createFolder("f")')); 
});

test('OAuth scopes: an empty list denies everything that needs a scope; null allows everything', () => {
  const none = createGasFakes({ scopes: [] }); throws(() => none.run('SpreadsheetApp.getActiveSpreadsheet()'), /permission/);
  assert.doesNotThrow(() => createGasFakes({ scopes: null }).run('MailApp.sendEmail("a@example.com", "s", "b")'));
});

// ---------------------------------------------------------------------------------------------------------------- Drive, triggers, HTML, Utilities
test('DriveApp: in-memory folders and files, trash, sharing default, failure injection and read corruption hooks', () => {
  const g = createGasFakes(); const folder = g.run('DriveApp.createFolder("backups")'); const f = folder.createFile('a.txt', 'hello');
  assert.strictEqual(g.run('DriveApp.getFileById("' + f.getId() + '")').getBlob().getDataAsString(), 'hello'); assert.strictEqual(f.getSize(), 5); assert.strictEqual(f.getSharingAccess(), 'PRIVATE');
  const it = folder.getFiles(); assert.strictEqual(it.hasNext(), true); assert.strictEqual(it.next().getName(), 'a.txt'); assert.strictEqual(it.hasNext(), false);
  f.setTrashed(true); assert.strictEqual(folder.getFiles().hasNext(), false); throws(() => g.run('DriveApp.getFileById("nope")'), /getFileById/);
  const ops = []; g.controls.driveHook = (op) => { ops.push(op); if (op === 'createFile') throw new Error('Exception: quota'); }; throws(() => folder.createFile('b', 'x'), /quota/); assert.deepStrictEqual(ops, ['createFile']);
  g.controls.driveHook = null; const h = folder.createFile('c', 'clean'); g.controls.driveReadTransform = (c) => c.toUpperCase(); assert.strictEqual(h.getBlob().getDataAsString(), 'CLEAN');
});

test('ScriptApp triggers: newTrigger(...).create() registers one, getProjectTriggers lists, deleteTrigger removes; the builder accepts any chained call', () => {
  const g = createGasFakes(); const t = g.run('ScriptApp.newTrigger("nightly").timeBased().everyDays(1).atHour(3).create()');
  assert.strictEqual(t.getHandlerFunction(), 'nightly'); assert.strictEqual(g.run('ScriptApp.getProjectTriggers().length'), 1); assert.strictEqual(g.controls.triggers.length, 1);
  g.run('ScriptApp.deleteTrigger(ScriptApp.getProjectTriggers()[0])'); assert.strictEqual(g.run('ScriptApp.getProjectTriggers().length'), 0);
});

test('HtmlService reads .html files from htmlDir by name only, evaluates <?!= expr ?> scriptlets, and fails for a missing file; without htmlDir it returns a placeholder', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'gas-fakes-html-')); fs.writeFileSync(path.join(dir, 'Page.html'), '<p><?!= 1 + 2 ?></p>');
  const g = createGasFakes({ htmlDir: dir });
  assert.strictEqual(g.run('HtmlService.createHtmlOutputFromFile("Page").getContent()'), '<p><?!= 1 + 2 ?></p>'); assert.strictEqual(g.run('HtmlService.createTemplateFromFile("Page").evaluate().getContent()'), '<p>3</p>');
  throws(() => g.run('HtmlService.createHtmlOutputFromFile("Missing")'), /No HTML file named Missing/); throws(() => g.run('HtmlService.createHtmlOutputFromFile("../Page")'), /No HTML file named/);
  assert.ok(/Page/.test(createGasFakes().run('HtmlService.createHtmlOutputFromFile("Page").getContent()')));
  assert.strictEqual(g.run('ContentService.createTextOutput("x").getContent()'), 'x');
});

test('Utilities: signed digest bytes like Apps Script, base64, uuid, blobs, formatDate in the script time zone or the zone given; sleep does nothing', () => {
  const g = createGasFakes({ timeZone: 'Asia/Kolkata' });
  const d = Array.from(g.run('Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "abc")')); assert.strictEqual(d.length, 32); assert.strictEqual(d[0], -70, 'ba as a signed byte'); assert.ok(d.some((b) => b < 0));
  assert.strictEqual(g.run('Utilities.base64Encode("hello")'), 'aGVsbG8='); assert.deepStrictEqual(Array.from(g.run('Utilities.base64Decode("aGk=")')), [104, 105]);
  assert.strictEqual(g.run('Utilities.base64EncodeWebSafe("??>>")'), 'Pz8-Pg=='); assert.match(g.run('Utilities.getUuid()'), /^[0-9a-f-]{36}$/); assert.strictEqual(g.run('Utilities.newBlob("txt").getDataAsString()'), 'txt');
  assert.strictEqual(g.run('Utilities.formatDate(new Date("2026-01-01T00:00:00Z"), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm")'), '2026-01-01 05:30');
  assert.strictEqual(g.run('Utilities.formatDate(new Date("2026-01-01T00:00:00Z"), "UTC", "dd/MM/yy HH:mm:ss")'), '01/01/26 00:00:00');
  assert.strictEqual(g.run('Utilities.formatDate(new Date("2026-07-01T12:00:00Z"), "America/New_York", "HH:mm")'), '08:00');
  assert.strictEqual(g.run('Utilities.sleep(1000)'), undefined); assert.ok(Array.isArray(Array.from(g.run('Utilities.computeHmacSha256Signature("v", "k")'))));
});

test('Session and small services: time zone default is UTC, ScriptApp ids, Logger, CalendarApp stubs', () => {
  const g = createGasFakes(); assert.strictEqual(g.run('Session.getScriptTimeZone()'), 'UTC'); assert.strictEqual(typeof g.run('ScriptApp.getScriptId()'), 'string');
  assert.doesNotThrow(() => g.run('Logger.log("x")')); assert.strictEqual(g.run('CalendarApp.getCalendarById("x")'), null); assert.ok(g.run('CalendarApp.getDefaultCalendar().createEvent()'));
});
