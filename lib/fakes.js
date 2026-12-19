/* apps-script-fakes: in-memory fakes of Google Apps Script services for local tests. NOT the Google runtime: see CONFORMANCE.md for what is documented and what is assumed.
 * This file is evaluated as a script INSIDE the target realm (a vm context, created by index.js), so Dates and Arrays share one realm with the code under test.
 * Behaviour mirrored where it matters for correctness:
 *  - Sheets coerce numeric strings to numbers and "TRUE"/"FALSE" to booleans on write.
 *  - setValues() throws when the data shape does not match the range.
 *  - CacheService enforces TTL (max 6h), 250-char keys and 100 KB values; script, user and document caches are separate.
 *  - PropertiesService has separate script, user and document stores with the documented 9 KB / 500 KB limits.
 *  - Utilities.computeDigest returns SIGNED bytes like Apps Script.
 *  - A call without its OAuth scope in the manifest throws.
 * The control object is seeded by the host under globalThis.__GAS_FAKES__ before this file runs. index.js exposes a documented subset of it as
 * `controls`; every other key is internal and may change. This file is the single implementation: hosts load it, they do not copy it.
 */
(function (g) {
  'use strict';
  const H = g.__GAS_FAKES__ = g.__GAS_FAKES__ || {};
  H.timeZone = H.timeZone || 'UTC';
  H.offsetMs = 0;
  H.mail = [];
  H.mailQuota = 100;
  H.ownerEmail = H.ownerEmail || 'owner@example.com';
  H.activeUserEmail = '';
  H.lockStats = { acquired: 0, released: 0, nestedReleases: 0 };
  // What a piece of code costs on Google: Sheets calls (each is a remote call), cells moved, cache and property calls. H.resetStats() zeroes them; tests read the deltas.
  const blankSheetStats = () => ({ getValues: 0, setValues: 0, cellsRead: 0, cellsWritten: 0, appends: 0, meta: 0, bySheet: {} });
  H.sheetStats = blankSheetStats(); H.cacheStats = { gets: 0, hits: 0, puts: 0, removes: 0 }; H.propStats = { gets: 0, sets: 0 };
  H.resetStats = () => { H.sheetStats = blankSheetStats(); H.cacheStats = { gets: 0, hits: 0, puts: 0, removes: 0 }; H.propStats = { gets: 0, sets: 0 }; H.lockStats = { acquired: 0, released: 0, nestedReleases: 0 }; };
  // What ran while each lock was held (sheet reads, sheet writes, e-mails sent): lets a test show that slow work stays outside a lock. Reset with H.resetUnderLock().
  const blankUnder = () => ({ reads: 0, writes: 0, mail: 0 });
  H.underLock = { script: blankUnder(), user: blankUnder() };
  H.resetUnderLock = () => { H.underLock = { script: blankUnder(), user: blankUnder() }; };
  const underLock = (what) => { ['script', 'user'].forEach((n) => { if (locks[n].depth > 0) H.underLock[n][what]++; }); };

  // ---------- Controllable clock ----------
  const RealDate = Date;
  class FakeDate extends RealDate {
    constructor(...a) { if (a.length === 0) super(RealDate.now() + H.offsetMs); else super(...a); }
    static now() { return RealDate.now() + H.offsetMs; }
  }
  g.Date = FakeDate;
  H.advance = (ms) => { H.offsetMs += ms; };
  const isDate = (v) => Object.prototype.toString.call(v) === '[object Date]';
  // A string written with setValues is parsed like typed input. Text that begins with = (and, in the worst case assumed here,
  // + - @ when it is not a plain number) becomes a FORMULA: the cell keeps the formula and every read returns its result, never the
  // text. The harness cannot compute results, so a read returns H.formulaResult. [Assumed: Google behaviour not re-checked, see CONFORMANCE.md]
  class FakeFormula { constructor(text) { this.formula = text; } }
  H.FakeFormula = FakeFormula;
  H.formulaResult = '#ERROR!';
  H.formulaCells = () => { const out = []; (H.ss ? H.ss.sheets : []).forEach((s) => s.rows.forEach((row, i) => row.forEach((v, j) => { if (v instanceof FakeFormula) out.push({ sheet: s.name, row: i + 1, col: j + 1, formula: v.formula }); }))); return out; };
  // A leading apostrophe means "this is text" and is not part of the value ('strip', assumed default) — or, if Google kept it, 'keep'.
  H.quotePrefix = 'strip';
  const cloneVal = (v) => (isDate(v) ? new FakeDate(v.getTime()) : (v instanceof FakeFormula ? H.formulaResult : v));

  // ---------- Time zone helpers (Intl; the zone is the H.timeZone option, UTC by default) ----------
  // Offset in ms of a zone at an instant: what the wall clock there shows minus UTC.
  function tzOffsetMs(tz, ms) {
    try {
      const parts = {}; new Intl.DateTimeFormat('en-US', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' })
        .formatToParts(new RealDate(ms)).forEach((p) => { parts[p.type] = p.value; });
      return RealDate.UTC(+parts.year, +parts.month - 1, +parts.day, +parts.hour, +parts.minute, +parts.second) - Math.floor(ms / 1000) * 1000;
    } catch (e) { return 0; }
  }
  // A date written as yyyy-mm-dd becomes a date at midnight in the script time zone (offset taken at that day; daylight-saving edges are approximate).
  function midnightIn(ymd) { const ms = RealDate.parse(ymd + 'T00:00:00Z'); return new FakeDate(ms - tzOffsetMs(H.timeZone, ms)); }

  // ---------- Spreadsheet ----------
  function coerce(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'string') {
      if (v.charAt(0) === "'") return H.quotePrefix === 'keep' ? v : v.slice(1); // text marker: never a number, date or formula
      const t = v.trim();
      if (t !== '' && /^[+-]?\d+(\.\d+)?$/.test(t)) return Number(t); // Sheets drops leading zeros (and a leading +) too
      if (/^\s*[=+\-@]/.test(v)) return new FakeFormula(v);
      if (/^\d{4}-\d{2}-\d{2}$/.test(t)) return midnightIn(t);
      if (t.toUpperCase() === 'TRUE') return true;
      if (t.toUpperCase() === 'FALSE') return false;
      return v;
    }
    if (Array.isArray(v) || (typeof v === 'object' && !isDate(v))) {
      throw new Error('Exception: Cannot convert object to a cell value (apps-script-fakes: write JSON strings instead).');
    }
    return cloneVal(v);
  }
  function a1ToRC(a1) {
    const m = /^([A-Z]+)(\d+)$/.exec(String(a1).toUpperCase());
    if (!m) throw new Error('Exception: Range not found');
    let c = 0;
    for (const ch of m[1]) c = c * 26 + (ch.charCodeAt(0) - 64);
    return [Number(m[2]), c];
  }
  const colLetters = (c) => { let s = ''; for (let n = c; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  // Display text of a stored value. Google formats by the cell's number format and the spreadsheet locale; neither is simulated. ASSUMED defaults:
  // numbers as JavaScript prints them, booleans TRUE/FALSE, dates M/d/yyyy (plus H:mm:ss when not midnight) in the script time zone.
  function displayOf(v) {
    if (v instanceof FakeFormula) v = H.formulaResult;
    if (v === '' || v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (isDate(v)) {
      const w = new RealDate(v.getTime() + tzOffsetMs(H.timeZone, v.getTime()));
      const day = (w.getUTCMonth() + 1) + '/' + w.getUTCDate() + '/' + w.getUTCFullYear();
      const h = w.getUTCHours(), mi = w.getUTCMinutes(), s = w.getUTCSeconds();
      return h || mi || s ? day + ' ' + h + ':' + String(mi).padStart(2, '0') + ':' + String(s).padStart(2, '0') : day;
    }
    return String(v);
  }
  // Sort order (ASSUMED, not documented on the Range/Sheet pages): numbers and dates, then text (case-insensitive), then booleans; blank cells always last.
  function sortRank(v) { if (v instanceof FakeFormula) v = H.formulaResult; if (v === '' || v === null || v === undefined) return 3; if (typeof v === 'number' || isDate(v)) return 0; if (typeof v === 'string') return 1; return 2; }
  function compareCells(a, b, ascending) {
    const ra = sortRank(a), rb = sortRank(b);
    if (ra === 3 || rb === 3) return ra === rb ? 0 : (ra === 3 ? 1 : -1); // blanks last in both directions
    let d;
    if (ra !== rb) d = ra - rb;
    else if (ra === 0) d = Number(a) - Number(b);
    else if (ra === 1) d = String(a).localeCompare(String(b), 'en', { sensitivity: 'base' });
    else d = (a === b ? 0 : (a ? 1 : -1));
    return ascending ? d : -d;
  }
  // A sort spec as Range.sort accepts it: a column number, {column, ascending}, or an array of those. Column numbers are SHEET columns (assumed).
  function sortKeys(spec) {
    const list = Array.isArray(spec) ? spec : [spec];
    if (!list.length) throw new Error('Exception: Invalid argument: sortSpecObj');
    return list.map((s) => {
      if (typeof s === 'number') return { column: s, ascending: true };
      if (s && typeof s.column === 'number') return { column: s.column, ascending: s.ascending !== false };
      throw new Error('Exception: Invalid argument: sortSpecObj');
    });
  }
  function sortRows(rows, keys, colOf) {
    return rows.map((row, i) => ({ row, i })).sort((x, y) => {
      for (const k of keys) { const d = compareCells(colOf(x.row, k.column), colOf(y.row, k.column), k.ascending); if (d) return d; }
      return x.i - y.i; // stable
    }).map((e) => e.row);
  }
  class FakeRange {
    constructor(sheet, r, c, nr, nc) { Object.assign(this, { sheet, r, c, nr, nc }); }
    _countRead() { H.sheetStats.getValues++; H.sheetStats.cellsRead += this.nr * this.nc; { const b = H.sheetStats.bySheet[this.sheet.name] || (H.sheetStats.bySheet[this.sheet.name] = { reads: 0, cells: 0 }); b.reads++; b.cells += this.nr * this.nc; } underLock('reads'); }
    _grid(fn) { const out = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(fn(this.sheet._get(this.r + i, this.c + j))); out.push(row); } return out; }
    getValues() { this._countRead(); return this._grid(cloneVal); }
    getValue() { return this.getValues()[0][0]; }
    // Each of these is one read call, counted like getValues in sheetStats.
    getDisplayValues() { this._countRead(); return this._grid(displayOf); }
    getDisplayValue() { return this.getDisplayValues()[0][0]; }
    getFormulas() { this._countRead(); return this._grid((v) => (v instanceof FakeFormula ? v.formula : '')); }
    getFormula() { return this.getFormulas()[0][0]; }
    // Formula writes go through setValues (same coercion, shape and bounds checks; counted as setValues). References are NOT adjusted per cell
    // when one formula is set on a multi-cell range: Google does not document that case here, and the fake does not compute formulas anyway.
    setFormula(f) { const grid = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(String(f)); grid.push(row); } return this.setValues(grid); }
    setFormulas(grid) { return this.setValues(Array.isArray(grid) ? grid.map((row) => (Array.isArray(row) ? row.map((f) => (f === null || f === undefined ? '' : String(f))) : row)) : grid); }
    getSheet() { return this.sheet; }
    getLastRow() { return this.r + this.nr - 1; }
    getLastColumn() { return this.c + this.nc - 1; }
    getA1Notation() { const a = colLetters(this.c) + this.r; return this.nr === 1 && this.nc === 1 ? a : a + ':' + colLetters(this.getLastColumn()) + this.getLastRow(); }
    sort(spec) {
      const keys = sortKeys(spec);
      keys.forEach((k) => { if (k.column < this.c || k.column > this.getLastColumn()) throw new Error('Exception: The column ' + k.column + ' is outside the range.'); });
      underLock('writes');
      const rows = this._grid((v) => v);
      sortRows(rows, keys, (row, col) => row[col - this.c]).forEach((row, i) => row.forEach((v, j) => this.sheet._set(this.r + i, this.c + j, v)));
      return this;
    }
    setValues(data) {
      underLock('writes');
      // Google checks the whole range first and writes nothing when it reaches past the last column
      if (this.c + this.nc - 1 > this.sheet.maxCols) throw new Error(`Exception: Those columns are out of bounds (col ${this.c + this.nc - 1} > ${this.sheet.maxCols}).`);
      H.sheetStats.setValues++; H.sheetStats.cellsWritten += this.nr * this.nc;
      if (!Array.isArray(data) || data.length !== this.nr) throw new Error(`Exception: The number of rows in the data does not match the number of rows in the range. The data has ${data && data.length} but the range has ${this.nr}.`);
      data.forEach((row, i) => {
        if (!Array.isArray(row) || row.length !== this.nc) throw new Error(`Exception: The number of columns in the data does not match the number of columns in the range. The data has ${row && row.length} but the range has ${this.nc}.`);
        row.forEach((v, j) => this.sheet._set(this.r + i, this.c + j, coerce(v)));
      });
      return this;
    }
    setValue(v) { return this.setValues([[v]]); }
    clear() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sheet._set(this.r + i, this.c + j, ''); return this; }
    clearContent() { return this.clear(); }
    getNumRows() { return this.nr; } getNumColumns() { return this.nc; } getRow() { return this.r; } getColumn() { return this.c; }
  }
  ['setBackground', 'setFontColor', 'setFontWeight', 'setHorizontalAlignment', 'setVerticalAlignment', 'setNumberFormat', 'setDataValidation', 'setNote', 'setWrap', 'clearFormat']
    .forEach((m) => { FakeRange.prototype[m] = function () { return this; }; });

  class FakeSheet {
    constructor(name) { this.name = name; this.rows = []; this.maxCols = 26; this.maxRows = 1000; this.frozen = 0; }
    _get(r, c) { const row = this.rows[r - 1]; return row && row[c - 1] !== undefined ? row[c - 1] : ''; }
    _set(r, c, v) {
      if (c > this.maxCols) throw new Error(`Exception: Those columns are out of bounds (col ${c} > ${this.maxCols}).`);
      while (this.rows.length < r) this.rows.push([]);
      const row = this.rows[r - 1]; while (row.length < c) row.push(''); row[c - 1] = v;
      if (r > this.maxRows) this.maxRows = r;
    }
    getName() { return this.name; }
    getLastRow() { H.sheetStats.meta++; for (let i = this.rows.length; i > 0; i--) if (this.rows[i - 1].some((v) => v !== '')) return i; return 0; }
    getLastColumn() { H.sheetStats.meta++; let m = 0; this.rows.forEach((row) => { for (let j = row.length; j > 0; j--) if (row[j - 1] !== '') { m = Math.max(m, j); break; } }); return m; }
    getMaxColumns() { return this.maxCols; } getMaxRows() { return this.maxRows; }
    insertColumnsAfter(after, n) { this.maxCols += n; return this; }
    getRange(r, c, nr, nc) {
      if (typeof r === 'string') {
        // A1 notation: one cell ("B3") or a rectangle ("A1:C10"). Whole columns/rows ("A:A", "1:1"), sheet prefixes and R1C1 are not supported.
        const parts = r.split(':'); if (parts.length > 2) throw new Error('Exception: Range not found');
        const [r1, c1] = a1ToRC(parts[0]); const [r2, c2] = parts.length === 2 ? a1ToRC(parts[1]) : [r1, c1];
        return new FakeRange(this, Math.min(r1, r2), Math.min(c1, c2), Math.abs(r2 - r1) + 1, Math.abs(c2 - c1) + 1);
      }
      nr = nr === undefined ? 1 : nr; nc = nc === undefined ? 1 : nc;
      if (r < 1 || c < 1 || nr < 1 || nc < 1) throw new Error(`Exception: The coordinates of the range are outside the dimensions of the sheet (r=${r},c=${c},nr=${nr},nc=${nc}).`);
      return new FakeRange(this, r, c, nr, nc);
    }
    getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
    appendRow(arr) { underLock('writes'); H.sheetStats.appends++; H.sheetStats.cellsWritten += arr.length; const r = this.getLastRow() + 1; if (arr.length > this.maxCols) this.maxCols = arr.length; arr.forEach((v, j) => this._set(r, j + 1, coerce(v))); return this; }
    deleteRow(r) { this.rows.splice(r - 1, 1); return this; }
    deleteRows(r, n) { this.rows.splice(r - 1, n); }
    // Row insertion shifts the rows below down by n blank rows and grows the sheet (getMaxRows) by n, like Google. deleteRow(s) does not shrink getMaxRows (simplification).
    _insertBlank(before, n) { n = n === undefined ? 1 : n; if (before < 1 || n < 1) throw new Error('Exception: Those rows are out of bounds.'); if (before - 1 < this.rows.length) this.rows.splice(before - 1, 0, ...Array.from({ length: n }, () => [])); this.maxRows += n; return this; }
    insertRowBefore(p) { return this._insertBlank(p, 1); }
    insertRowAfter(p) { return this._insertBlank(p + 1, 1); }
    insertRowsBefore(p, n) { return this._insertBlank(p, n); }
    insertRowsAfter(after, n) { return this._insertBlank(after + 1, n); }
    insertRows(p, n) { this._insertBlank(p, n); }
    // Sorts the rows with content below the frozen rows by one column (ASSUMED: frozen rows stay in place, as in the Sheets UI; the reference table does not say).
    sort(col, ascending) {
      underLock('writes');
      const from = this.frozen; const body = this.rows.slice(from, this.getLastRow());
      const sorted = sortRows(body, [{ column: col, ascending: ascending !== false }], (row, c) => (row[c - 1] !== undefined ? row[c - 1] : ''));
      this.rows.splice(from, sorted.length, ...sorted);
      return this;
    }
    getSheetName() { return this.name; }
    getFrozenRows() { return this.frozen; }
    setFrozenRows(n) { this.frozen = n; return this; }
    setTabColor() { return this; } setColumnWidth() { return this; } autoResizeColumns() { return this; } hideSheet() { return this; }
    clear() { this.rows = []; return this; }
  }
  class FakeSpreadsheet {
    constructor(id, name) { this.sheets = []; this.id = id || 'TEST-SPREADSHEET-ID'; this.title = name || 'Test Spreadsheet'; }
    getId() { return this.id; } getName() { return this.title; } getUrl() { return 'https://example.invalid/ss'; }
    getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }
    getSheets() { return this.sheets.slice(); }
    insertSheet(n) { if (H.failInsertSheet) throw new Error('Exception: simulated failure creating a sheet.'); if (this.getSheetByName(n)) throw new Error(`Exception: A sheet with the name "${n}" already exists.`); const s = new FakeSheet(n); this.sheets.push(s); this.active = s; return s; }
    deleteSheet(s) { this.sheets = this.sheets.filter((x) => x !== s); if (this.active === s) this.active = null; }
    // Active sheet (ASSUMED: a newly inserted sheet becomes active; otherwise the first sheet). No sheet at all gives null.
    getActiveSheet() { return this.active && this.sheets.includes(this.active) ? this.active : (this.sheets[0] || null); }
    setActiveSheet(s) { if (!this.sheets.includes(s)) throw new Error('Exception: The sheet is not part of this spreadsheet.'); this.active = s; return s; }
  }
  H.ss = new FakeSpreadsheet();
  // More than one spreadsheet can exist. H.ss stays the CONTAINER-bound one (what getActiveSpreadsheet returns); H.newSpreadsheet adds another that only openById can reach, like Google.
  H.spreadsheets = new Map([[H.ss.id, H.ss]]);
  H.newSpreadsheet = (id, name) => { if (H.spreadsheets.has(id)) throw new Error('apps-script-fakes: spreadsheet ' + id + ' exists'); const s = new FakeSpreadsheet(id, name); H.spreadsheets.set(id, s); return s; };
  // ui.prompt answers come from H.promptAnswers (array of strings; null = Cancel), like a person typing into the dialog.
  H.promptAnswers = [];
  const ui = { alert: () => 'YES', Button: { YES: 'YES', NO: 'NO', OK: 'OK', CANCEL: 'CANCEL' }, ButtonSet: { YES_NO: 'YES_NO', OK: 'OK', OK_CANCEL: 'OK_CANCEL' },
    prompt: () => { const a = H.promptAnswers.length ? H.promptAnswers.shift() : null; return { getSelectedButton: () => (a === null ? 'CANCEL' : 'OK'), getResponseText: () => String(a === null ? '' : a) }; },
    createMenu: () => ({ addItem() { return this; }, addToUi() {} }) };
  g.SpreadsheetApp = { getActiveSpreadsheet: () => H.ss, getActive: () => H.ss, getActiveSheet: () => H.ss.getActiveSheet(), flush: () => {}, getUi: () => ui };

  // ---------- LockService (script lock and user lock are two independent locks; each tracks nesting) ----------
  // H.lockHeldElsewhere / H.userLockHeldElsewhere = true simulate another Apps Script execution holding that lock
  // (waiting for it times out). H.lockDepth() shows which locks the running execution holds, e.g. while an e-mail is
  // in flight (H.beforeMail). Single-threaded: real parallel executions are NOT simulated.
  const locks = {};
  function makeLock(name) {
    const L = { depth: 0 };
    const blocked = () => L.depth === 0 && (name === 'script' ? H.lockHeldElsewhere : name === 'document' ? H.documentLockHeldElsewhere : H.userLockHeldElsewhere);
    const taken = () => { L.depth++; H.lockStats.acquired++; };
    L.waitLock = () => { if (blocked()) throw new Error('Lock timeout: another process was holding the lock for too long.'); taken(); };
    L.tryLock = () => { if (blocked()) return false; taken(); return true; };
    L.releaseLock = () => { if (L.depth > 1) H.lockStats.nestedReleases++; L.depth = Math.max(0, L.depth - 1); H.lockStats.released++; };
    L.hasLock = () => L.depth > 0;
    locks[name] = L;
    return L;
  }
  const scriptLock = makeLock('script');
  const userLock = makeLock('user');
  // The document lock is its own lock (Google: "prevents any user of the current document from concurrently running a section of code"): it is not the script lock.
  // H.documentLockHeldElsewhere = true simulates another execution holding it. H.lockDepth() keeps its original two keys (existing tests compare it); the document lock's nesting is H.documentLockDepth().
  const documentLock = makeLock('document');
  H.lockDepth = () => ({ script: scriptLock.depth, user: userLock.depth });
  H.documentLockDepth = () => documentLock.depth;
  g.LockService = { getScriptLock: () => scriptLock, getDocumentLock: () => documentLock, getUserLock: () => userLock };

  // ---------- CacheService ----------
  function makeCache() {
    const m = new Map();
    const live = (k) => { const e = m.get(k); if (!e) return null; if (e.exp <= RealDate.now() + H.offsetMs) { m.delete(k); return null; } return e.v; };
    const check = (k, v, ttl) => {
      if (String(k).length > 250) throw new Error('Exception: Argument too large: key');
      if (String(v).length > 100 * 1024) throw new Error('Exception: Argument too large: value');
      // A TTL above 21600 is REJECTED here. Google documents the maximum (21600 s) but does NOT state whether a larger value is capped or rejected: this is an unverified choice
      // (conformance document, CacheService row "TTL above the maximum"). The wording of the message is also not documented.
      if (ttl !== undefined && ttl > 21600) throw new Error('Exception: Invalid argument: expirationInSeconds');
    };
    return {
      _map: m,
      get: (k) => { H.cacheStats.gets++; const v = live(k); if (v !== null) H.cacheStats.hits++; return v; },
      getAll: (ks) => { const o = {}; ks.forEach((k) => { H.cacheStats.gets++; const v = live(k); if (v !== null) { H.cacheStats.hits++; o[k] = v; } }); return o; },
      put: (k, v, ttl) => { H.cacheStats.puts++; check(k, v, ttl); m.set(k, { v: String(v), exp: RealDate.now() + H.offsetMs + 1000 * (ttl === undefined ? 600 : ttl) }); },
      putAll: (o, ttl) => { Object.keys(o).forEach((k) => { H.cacheStats.puts++; check(k, o[k], ttl); m.set(k, { v: String(o[k]), exp: RealDate.now() + H.offsetMs + 1000 * (ttl === undefined ? 600 : ttl) }); }); },
      remove: (k) => { H.cacheStats.removes++; m.delete(k); }, removeAll: (ks) => ks.forEach((k) => m.delete(k))
    };
  }
  // Three independent caches (Google: scoped to the script, to the current user and script, to the current document and script). H.scriptCache keeps its name and shape.
  H.scriptCache = makeCache(); H.userCache = makeCache(); H.documentCache = makeCache();
  g.CacheService = { getScriptCache: () => H.scriptCache, getUserCache: () => H.userCache, getDocumentCache: () => H.documentCache };

  // ---------- PropertiesService ----------
  // Three independent stores (script, user, document). H.props stays the SCRIPT store's Map. Google's documented limits (Apps Script quotas page): 9 KB per value and
  // 500 KB per property store. The pages do not say whether KB counts bytes or characters, whether the 500 KB includes keys, or the exact error wording; this fake counts UTF-8 bytes
  // of keys plus values and throws "Limit exceeded: <quota name>" (the documented message pattern, quota names from the quotas table). See CONFORMANCE.md.
  const PROP_VALUE_MAX = 9 * 1024, PROP_STORE_MAX = 500 * 1024;
  const bytes = (s) => H.utf8(String(s)).length;
  const makePropStore = (props) => {
    const total = (m) => { let n = 0; m.forEach((v, k) => { n += bytes(k) + bytes(v); }); return n; };
    const checkOne = (v) => { if (bytes(v) > PROP_VALUE_MAX) throw new Error('Limit exceeded: Properties value size'); };
    const checkTotal = (m) => { if (total(m) > PROP_STORE_MAX) throw new Error('Limit exceeded: Properties total storage'); };
    const store = {
      getProperty: (k) => { H.propStats.gets++; return props.has(k) ? props.get(k) : null; },
      setProperty: (k, v) => { H.propStats.sets++; checkOne(v); const next = new Map(props); next.set(k, String(v)); checkTotal(next); props.set(k, String(v)); return store; },
      deleteProperty: (k) => { props.delete(k); return store; }, getProperties: () => Object.fromEntries(props),
      setProperties: (o) => { const next = new Map(props); Object.keys(o).forEach((k) => { checkOne(o[k]); next.set(k, String(o[k])); }); checkTotal(next); next.forEach((v, k) => props.set(k, v)); return store; }, // all or nothing
      getKeys: () => [...props.keys()]
    };
    return store;
  };
  const props = new Map(); H.props = props; H.userProps = new Map(); H.documentProps = new Map();
  const propStore = makePropStore(props), userPropStore = makePropStore(H.userProps), docPropStore = makePropStore(H.documentProps);
  g.PropertiesService = { getScriptProperties: () => propStore, getDocumentProperties: () => docPropStore, getUserProperties: () => userPropStore };

  // ---------- Utilities ----------
  const nodeCrypto = H.crypto;
  const toBytes = (v) => (typeof v === 'string' ? Array.from(H.utf8(v)) : Array.from(v).map((b) => b & 0xff));
  const signed = (arr) => arr.map((b) => (b > 127 ? b - 256 : b));
  g.Utilities = {
    DigestAlgorithm: { SHA_256: 'sha256', SHA_1: 'sha1', MD5: 'md5', SHA_512: 'sha512' },
    Charset: { UTF_8: 'utf8', US_ASCII: 'ascii' },
    getUuid: () => nodeCrypto.randomUUID(),
    computeDigest: (alg, value) => signed(Array.from(nodeCrypto.createHash(alg).update(H.buf(toBytes(value))).digest())),
    computeHmacSha256Signature: (value, key) => signed(Array.from(nodeCrypto.createHmac('sha256', H.buf(toBytes(key))).update(H.buf(toBytes(value))).digest())),
    base64Encode: (v) => H.buf(toBytes(v)).toString('base64'),
    base64Decode: (s) => signed(H.fromBase64(s)), // signed bytes, as Apps Script returns them
    base64EncodeWebSafe: (v) => H.buf(toBytes(v)).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
    newBlob: (data) => ({ getBytes: () => signed(toBytes(data)), getDataAsString: () => (typeof data === 'string' ? data : H.buf(toBytes(data)).toString('utf8')) }),
    sleep: () => {},
    formatDate: (d, tz, fmt) => {
      const ist = new RealDate(d.getTime() + tzOffsetMs(tz === 'GMT' ? 'UTC' : (tz || H.timeZone), d.getTime()));
      const p = (n, l = 2) => String(n).padStart(l, '0');
      return fmt.replace(/yyyy|yy|MM|dd|HH|mm|ss/g, (t) => ({ yyyy: ist.getUTCFullYear(), yy: p(ist.getUTCFullYear() % 100), MM: p(ist.getUTCMonth() + 1), dd: p(ist.getUTCDate()), HH: p(ist.getUTCHours()), mm: p(ist.getUTCMinutes()), ss: p(ist.getUTCSeconds()) }[t]));
    }
  };

  // ---------- Session ----------
  g.Session = {
    getEffectiveUser: () => ({ getEmail: () => H.ownerEmail }),
    getActiveUser: () => ({ getEmail: () => H.activeUserEmail || '' }),
    getScriptTimeZone: () => H.timeZone, getTemporaryActiveUserKey: () => 'tmp-key'
  };

  // ---------- MailApp / GmailApp ----------
  // H.beforeMail(msg) runs while the e-mail is "in flight" (it may throw, or run other calls: no lock is held then);
  // H.failMail = n makes the next n sends throw, like Gmail being unavailable.
  const send = (a, b, c, opts) => {
    underLock('mail');
    if (H.beforeMail) H.beforeMail(typeof a === 'object' ? a : { to: a });
    if (H.failMail > 0) { H.failMail--; throw new Error('Exception: Service unavailable: Gmail.'); }
    if (H.mailQuota <= 0) throw new Error('Exception: Service invoked too many times for one day: email.');
    const msg = typeof a === 'object' ? a : Object.assign({ to: a, subject: b, body: c }, opts || {});
    H.mailQuota--; H.mail.push(JSON.parse(JSON.stringify(msg)));
  };
  g.MailApp = { sendEmail: send, getRemainingDailyQuota: () => H.mailQuota };
  g.GmailApp = { sendEmail: send };

  // ---------- Script / Html / Content services ----------
  const chain = () => new Proxy({}, { get: (t, p) => (p === 'create' ? () => ({ getHandlerFunction: () => 'x', getUniqueId: () => 'id' }) : () => chain()) });
  // A trigger store: newTrigger(handler)....create() adds one, getProjectTriggers() lists them, deleteTrigger() removes one. H.triggers is readable by tests.
  H.triggers = []; let triggerSeq = 0;
  const newTrigger = (handler) => { const spec = { handler: handler, calls: [] }; const b = new Proxy({}, { get: (t, p) => (p === 'create' ? () => { const id = 'TRG-' + (++triggerSeq); const tr = { getHandlerFunction: () => handler, getUniqueId: () => id, spec: spec }; H.triggers.push(tr); return tr; } : (...a) => { spec.calls.push([p, a]); return b; }) }); return b; };
  g.ScriptApp = { getProjectTriggers: () => H.triggers.slice(), deleteTrigger: (t) => { H.triggers = H.triggers.filter((x) => x !== t && x.getUniqueId() !== (t && t.getUniqueId && t.getUniqueId())); }, newTrigger: newTrigger, WeekDay: { SUNDAY: 'SUNDAY' }, getService: () => ({ getUrl: () => 'https://example.invalid/exec' }), getScriptId: () => 'TEST-SCRIPT' };
  const textOut = (s) => ({ _content: s, setMimeType() { return this; }, getContent() { return this._content; } });
  g.ContentService = { createTextOutput: (s) => textOut(s), MimeType: { JSON: 'JSON', TEXT: 'TEXT' } };
  const htmlOut = (s) => ({ _content: s, setTitle() { return this; }, addMetaTag() { return this; }, setXFrameOptionsMode() { return this; }, getContent() { return this._content; }, evaluate() { return this; } });
  // Real file contents (H.readHtml, set from the htmlDir option) and real template evaluation: <?!= expr ?> runs in this script's
  // global scope, like Apps Script scriptlets. A missing file throws, as in Apps Script.
  const readHtml = (f) => (H.readHtml ? H.readHtml(String(f)) : '<!-- ' + f + ' -->');
  g.HtmlService = {
    createHtmlOutput: (s) => htmlOut(String(s || '')),
    createHtmlOutputFromFile: (f) => htmlOut(readHtml(f)),
    createTemplateFromFile: (f) => {
      const src = H.readHtml ? readHtml(f) : '<html><!-- ' + f + ' --></html>';
      return { evaluate: () => htmlOut(src.replace(/<\?!=([\s\S]*?)\?>/g, (m, expr) => String((0, eval)(expr.trim().replace(/;$/, ''))))) };
    },
    XFrameOptionsMode: { ALLOWALL: 'ALLOWALL', DEFAULT: 'DEFAULT' }
  };
  g.CalendarApp = { getCalendarById: () => null, getDefaultCalendar: () => ({ createEvent: () => ({ getId: () => 'ev' }), getEventById: () => null }) };
  // An in-memory Google Drive: folders, files with text content, trash, sharing. H.drive is readable by tests. Fault injection: H.driveHook(op, info) runs first
  // in every operation (it may throw, like a quota or network error); H.driveReadTransform(content, file) changes what a read returns (simulated corruption).
  const driveStore = { files: new Map(), folders: new Map(), seq: 0 }; H.drive = driveStore; H.driveHook = null; H.driveReadTransform = null;
  const hook = (op, info) => { if (H.driveHook) H.driveHook(op, info || {}); };
  class FakeFile {
    constructor(name, content, parent) { this.id = 'FILE' + String(++driveStore.seq).padStart(12, '0'); this.name = name; this.content = String(content); this.description = ''; this.trashed = false; this.parent = parent; this.sharing = H.driveNewFileSharing || 'PRIVATE'; this.created = new RealDate(RealDate.now() + H.offsetMs); }
    getId() { return this.id; } getName() { return this.name; } getDescription() { return this.description; } getSize() { return H.utf8(this.content).length; }
    setName(n) { hook('setName', { file: this }); this.name = String(n); return this; } setDescription(d) { this.description = String(d); return this; }
    setTrashed(b) { hook('setTrashed', { file: this }); this.trashed = b === true; return this; } isTrashed() { return this.trashed; } getSharingAccess() { return this.sharing; }
    getBlob() { hook('read', { file: this }); const c = H.driveReadTransform ? H.driveReadTransform(this.content, this) : this.content; return { getDataAsString: () => c, getBytes: () => Array.from(H.utf8(c)) }; }
  }
  class FakeFolder {
    constructor(name) { this.id = 'FOLD' + String(++driveStore.seq).padStart(12, '0'); this.name = name; this.trashed = false; this.sharing = 'PRIVATE'; }
    getId() { return this.id; } getName() { return this.name; } isTrashed() { return this.trashed; } setTrashed(b) { this.trashed = b === true; return this; } getSharingAccess() { return this.sharing; }
    createFile(name, content) { hook('createFile', { name: name, folder: this }); const f = new FakeFile(name, content, this.id); driveStore.files.set(f.id, f); return f; }
    getFiles() { const list = [...driveStore.files.values()].filter((f) => f.parent === this.id && !f.trashed); let i = 0; return { hasNext: () => i < list.length, next: () => list[i++] }; }
  }
  g.DriveApp = { Access: { PRIVATE: 'PRIVATE', ANYONE: 'ANYONE', DOMAIN: 'DOMAIN' },
    createFolder: (name) => { hook('createFolder', { name: name }); const f = new FakeFolder(name); driveStore.folders.set(f.id, f); return f; },
    getFolderById: (id) => { hook('getFolder', { id: id }); const f = driveStore.folders.get(String(id)); if (!f) throw new Error('Exception: Unexpected error while getting the method or property getFolderById on object DriveApp.'); return f; },
    getFileById: (id) => { hook('getFile', { id: id }); const f = driveStore.files.get(String(id)); if (!f) throw new Error('Exception: Unexpected error while getting the method or property getFileById on object DriveApp.'); return f; } };
  g.Logger = { log: () => {} };

  // ---------- OAuth scope enforcement (mirrors Apps Script: a call without its scope throws) ----------
  // H.scopes === null  -> manifest has no oauthScopes (auto-detect), everything allowed.
  const need = (svcName, any) => {
    if (!H.scopes) return;
    if (!any.some((s) => H.scopes.includes('https://www.googleapis.com/auth/' + s))) {
      H.scopeViolations.push(svcName);
      throw new Error('Exception: You do not have permission to call ' + svcName + '. Required permissions: https://www.googleapis.com/auth/' + any[0]);
    }
  };
  H.scopeViolations = [];
  const guard = (obj, name, scopes, only) => {
    Object.keys(obj).forEach((k) => {
      if (typeof obj[k] !== 'function' || (only && !only.includes(k))) return;
      const f = obj[k]; obj[k] = function () { need(name + '.' + k, scopes); return f.apply(this, arguments); };
    });
  };
  guard(g.SpreadsheetApp, 'SpreadsheetApp', ['spreadsheets', 'spreadsheets.currentonly'], ['getActiveSpreadsheet', 'getActive', 'getActiveSheet']);
  guard(g.SpreadsheetApp, 'SpreadsheetApp', ['script.container.ui'], ['getUi']);
  g.SpreadsheetApp.openById = function (id) { need('SpreadsheetApp.openById', ['spreadsheets']); const s = H.spreadsheets.get(String(id)); if (!s) throw new Error('Exception: Unexpected error while getting the method or property openById on object SpreadsheetApp.'); return s; };
  guard(g.MailApp, 'MailApp', ['script.send_mail']);
  guard(g.GmailApp, 'GmailApp', ['gmail.send', 'gmail.modify', 'mail.google.com']);
  guard(g.CalendarApp, 'CalendarApp', ['calendar']);
  guard(g.DriveApp, 'DriveApp', ['drive']);
  guard(g.ScriptApp, 'ScriptApp', ['script.scriptapp'], ['getProjectTriggers', 'newTrigger', 'deleteTrigger']);
  const userEmail = (u) => ({ getEmail: () => { need('Session user email', ['userinfo.email']); return u(); } });
  g.Session.getEffectiveUser = () => userEmail(() => H.ownerEmail);
  g.Session.getActiveUser = () => userEmail(() => H.activeUserEmail || '');
})(globalThis);
