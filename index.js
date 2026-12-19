'use strict';
/* apps-script-fakes: public entry point. See README.md (use), docs/API.md (the public contract) and CONFORMANCE.md (what is and is not Google behaviour).
 *
 *   const { createGasFakes } = require('apps-script-fakes');
 *   const gas = createGasFakes({ manifest: 'src/appsscript.json' });
 *   gas.loadDirectory('src');                 // your .gs files, loaded in path order like clasp
 *   gas.global.myFunction();                  // functions declared at the top level of a script are properties of gas.global
 *   gas.controls.mailQuota = 0;               // steer the fakes: quotas, failures, locks held elsewhere...
 *
 * Every call to createGasFakes builds a NEW isolated world (a Node vm context): nothing leaks between worlds or into the real globals.
 * No dependency, no Google credentials, no network. */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

/** The one implementation of the fakes. Hosts that build their own vm context may evaluate this file in it (seed globalThis.__GAS_FAKES__ first). */
const FAKES_FILE = path.join(__dirname, 'lib', 'fakes.js');
const FAKES_SCRIPT = new vm.Script(fs.readFileSync(FAKES_FILE, 'utf8'), { filename: 'apps-script-fakes/lib/fakes.js' });

const OPTION_NAMES = ['ownerEmail', 'activeUserEmail', 'scopes', 'manifest', 'timeZone', 'now', 'htmlDir', 'globals'];
const fail = (msg) => { throw new Error('apps-script-fakes: ' + msg); };

function toMs(at, what) {
  const ms = typeof at === 'number' ? at : Date.parse(at);
  if (Number.isNaN(ms)) fail(what + ' is not a date: ' + at);
  return ms;
}
function checkScopes(s) { if (s !== null && !(Array.isArray(s) && s.every((x) => typeof x === 'string'))) fail('scopes must be an array of scope URLs, or null to allow everything'); return s; }
function checkTimeZone(tz) {
  try { new Intl.DateTimeFormat('en-US', { timeZone: tz }); } catch (e) { fail('timeZone "' + tz + '" is not an IANA time zone name this Node version knows'); }
  return tz;
}

/**
 * The public control surface. Every key is listed in docs/API.md; everything else on the internal object is private and may change.
 * Frozen: assigning an unknown key throws in strict mode (catches typos such as controls.mailQouta = 0).
 */
function makeControls(H) {
  const c = {};
  const def = (name, get, set) => Object.defineProperty(c, name, set ? { enumerable: true, get, set } : { enumerable: true, get });
  const fn = (name, f) => Object.defineProperty(c, name, { enumerable: true, value: f });
  const bool = (key) => [() => !!H[key], (v) => { H[key] = !!v; }];
  // mail
  def('mail', () => H.mail);
  def('mailQuota', () => H.mailQuota, (v) => { H.mailQuota = v; });
  def('failMail', () => H.failMail || 0, (v) => { H.failMail = v; });
  def('beforeMail', () => H.beforeMail || null, (v) => { H.beforeMail = v; });
  // locks
  def('scriptLockHeldElsewhere', ...bool('lockHeldElsewhere'));
  def('userLockHeldElsewhere', ...bool('userLockHeldElsewhere'));
  def('documentLockHeldElsewhere', ...bool('documentLockHeldElsewhere'));
  fn('lockDepth', () => Object.assign({}, H.lockDepth(), { document: H.documentLockDepth() }));
  def('lockStats', () => H.lockStats);
  // stores
  def('scriptProperties', () => H.props);
  def('userProperties', () => H.userProps);
  def('documentProperties', () => H.documentProps);
  def('scriptCache', () => H.scriptCache);
  def('userCache', () => H.userCache);
  def('documentCache', () => H.documentCache);
  // spreadsheets
  def('activeSpreadsheet', () => H.ss);
  fn('addSpreadsheet', (id, name) => H.newSpreadsheet(String(id), name));
  def('promptAnswers', () => H.promptAnswers, (v) => { H.promptAnswers = Array.isArray(v) ? v : fail('promptAnswers must be an array'); });
  def('failInsertSheet', ...bool('failInsertSheet'));
  def('formulaResult', () => H.formulaResult, (v) => { H.formulaResult = v; });
  fn('formulaCells', () => H.formulaCells());
  // drive
  def('drive', () => H.drive);
  def('driveHook', () => H.driveHook, (v) => { H.driveHook = v; });
  def('driveReadTransform', () => H.driveReadTransform, (v) => { H.driveReadTransform = v; });
  def('driveNewFileSharing', () => H.driveNewFileSharing || 'PRIVATE', (v) => { H.driveNewFileSharing = v; });
  // scopes, triggers
  def('scopes', () => H.scopes, (v) => { H.scopes = checkScopes(v); });
  def('scopeViolations', () => H.scopeViolations);
  def('triggers', () => H.triggers);
  // statistics
  def('sheetStats', () => H.sheetStats);
  def('cacheStats', () => H.cacheStats);
  def('propStats', () => H.propStats);
  def('underLock', () => H.underLock);
  fn('resetStats', () => H.resetStats());
  fn('resetUnderLock', () => H.resetUnderLock());
  return Object.freeze(c);
}

/**
 * Builds one isolated Apps Script world.
 * @param {object} [options]                                  every option is optional; unknown names throw
 * @param {string} [options.ownerEmail='owner@example.com']  Session.getEffectiveUser().getEmail()
 * @param {string} [options.activeUserEmail='']               Session.getActiveUser().getEmail()
 * @param {string[]|null} [options.scopes]                    OAuth scopes the script has. Default: the manifest's oauthScopes, else null (= everything allowed)
 * @param {object|string} [options.manifest]                  an appsscript.json object, or the path of one: its oauthScopes and timeZone are used
 * @param {string} [options.timeZone]                         IANA zone. Default: the manifest's timeZone, else 'UTC'
 * @param {string|number} [options.now]                       start the simulated clock at this instant (ISO string or ms); it then runs forward in real time
 * @param {string} [options.htmlDir]                          folder with the .html files HtmlService may read (by name, like Apps Script)
 * @param {object} [options.globals]                          extra globals (your own service mocks, e.g. { UrlFetchApp: {...} }), defined before your code loads
 */
function createGasFakes(options) {
  const o = options === undefined ? {} : options;
  if (!o || typeof o !== 'object' || Array.isArray(o)) fail('options must be an object');
  Object.keys(o).forEach((k) => { if (!OPTION_NAMES.includes(k)) fail('unknown option "' + k + '" (known: ' + OPTION_NAMES.join(', ') + ')'); });
  let manifest = null;
  if (o.manifest !== undefined) {
    manifest = typeof o.manifest === 'string' ? JSON.parse(fs.readFileSync(o.manifest, 'utf8')) : o.manifest;
    if (!manifest || typeof manifest !== 'object' || Array.isArray(manifest)) fail('manifest must be an object or the path of an appsscript.json file');
  }
  const scopes = checkScopes(o.scopes !== undefined ? o.scopes : (manifest && Array.isArray(manifest.oauthScopes) ? manifest.oauthScopes : null));
  const timeZone = checkTimeZone(o.timeZone || (manifest && manifest.timeZone) || 'UTC');
  if (o.globals !== undefined && (!o.globals || typeof o.globals !== 'object' || Array.isArray(o.globals))) fail('globals must be an object of name: value');
  if (o.htmlDir !== undefined && !(typeof o.htmlDir === 'string' && fs.existsSync(o.htmlDir) && fs.statSync(o.htmlDir).isDirectory())) fail('htmlDir is not a folder: ' + o.htmlDir);

  // The internal control object. Hosts seed it under globalThis.__GAS_FAKES__; lib/fakes.js fills in the rest.
  const H = {
    crypto,
    utf8: (s) => Buffer.from(s, 'utf8'),
    buf: (arr) => Buffer.from(arr),
    fromBase64: (s) => Array.from(Buffer.from(String(s), 'base64')),
    ownerEmail: o.ownerEmail || 'owner@example.com',
    scopes,
    timeZone,
    htmlReads: 0
  };
  if (o.htmlDir !== undefined) {
    const dir = path.resolve(o.htmlDir);
    H.readHtml = (name) => {
      H.htmlReads++;
      const p = path.join(dir, String(name) + '.html');
      if (!/^[A-Za-z0-9_]+$/.test(String(name)) || !fs.existsSync(p)) throw new Error('No HTML file named ' + name + ' was found.');
      return fs.readFileSync(p, 'utf8');
    };
  }
  const logs = [];
  const sandboxConsole = {
    log: (...a) => logs.push(['log', a.join(' ')]), info: (...a) => logs.push(['info', a.join(' ')]),
    warn: (...a) => logs.push(['warn', a.join(' ')]), error: (...a) => logs.push(['error', a.join(' ')])
  };
  const context = vm.createContext({ console: sandboxConsole, __GAS_FAKES__: H });
  FAKES_SCRIPT.runInContext(context);
  if (o.activeUserEmail) H.activeUserEmail = String(o.activeUserEmail);
  if (o.now !== undefined) H.offsetMs = toMs(o.now, 'options.now') - Date.now();
  const global = vm.runInContext('globalThis', context);
  if (o.globals) Object.keys(o.globals).forEach((k) => { global[k] = o.globals[k]; });

  const world = {
    /** The vm context the fakes and your code live in. */
    context,
    /** Its global object: top-level functions of loaded scripts are properties of it; assign to it to add or replace a service. */
    global,
    /** The public control surface (frozen). See docs/API.md. */
    controls: makeControls(H),
    /** Anything the code under test wrote with console.log/info/warn/error: array of [level, text]. */
    logs,
    /** Evaluates JavaScript in the world and returns the result. */
    run(code, filename) { return new vm.Script(String(code), { filename: filename || 'apps-script-fakes/run.js' }).runInContext(context); },
    /** Same as run, for the text of a script file (use a filename so stack traces name it). */
    loadSource(code, filename) { return world.run(code, filename); },
    /** Loads one .gs or .js file. */
    loadFile(file) { const abs = path.resolve(file); return world.loadSource(fs.readFileSync(abs, 'utf8'), abs); },
    /** Loads every .gs and .js file below a folder, in path order (clasp uploads in path order). Returns the list of files loaded. */
    loadDirectory(dir, opts) {
      const exts = (opts && opts.extensions) || ['.gs', '.js'];
      const walk = (d, base) => fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => {
        const rel = base ? base + '/' + e.name : e.name;
        if (e.isDirectory()) return walk(path.join(d, e.name), rel);
        return exts.includes(path.extname(e.name)) ? [rel] : [];
      });
      const root = path.resolve(dir); const files = walk(root, '').sort();
      files.forEach((f) => world.loadFile(path.join(root, f)));
      return files;
    },
    /** The simulated "now" in ms. */
    now() { return Date.now() + H.offsetMs; },
    /** Moves the simulated clock forward (cache entries expire, new Date() moves). */
    advance(ms) { if (typeof ms !== 'number' || !(ms >= 0)) fail('advance(ms) needs a number of milliseconds >= 0'); H.advance(ms); },
    /** Sets the simulated clock to an instant (ISO string or ms). */
    setClock(at) { H.offsetMs = toMs(at, 'setClock argument') - Date.now(); },
    /** Changes Session.getActiveUser().getEmail(). */
    setActiveUser(email) { H.activeUserEmail = email ? String(email) : ''; },
    /** The e-mails sent through MailApp / GmailApp so far. */
    mail() { return H.mail; },
    /** The sheet with that name in the active spreadsheet, or null. */
    sheet(name) { return H.ss.getSheetByName(name); },
    /** Copy of the stored cells of that sheet (array of rows), or null. */
    rows(name) { const s = H.ss.getSheetByName(name); return s ? s.rows.map((r) => r.slice()) : null; }
  };
  return world;
}

module.exports = { createGasFakes, FAKES_FILE };
