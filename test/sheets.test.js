'use strict';
// SpreadsheetApp fakes: writes are coerced like typed input, shapes and bounds are checked, formulas are never silently computed.
const { test } = require('node:test');
const assert = require('node:assert');
const { createGasFakes } = require('..');

const sheetIn = (g, name) => g.run('SpreadsheetApp.getActiveSpreadsheet().insertSheet(' + JSON.stringify(name || 'T') + ')');
const throws = (fn, re, what) => assert.throws(fn, (e) => re.test(String(e && e.message)), what);

test('sheets: create, find, duplicate name refused, container-bound and openById spreadsheets', () => {
  const g = createGasFakes(); const ss = g.run('SpreadsheetApp.getActiveSpreadsheet()');
  const s = ss.insertSheet('Data'); assert.strictEqual(ss.getSheetByName('Data'), s); assert.strictEqual(ss.getSheetByName('Nope'), null);
  throws(() => ss.insertSheet('Data'), /already exists/); assert.strictEqual(ss.getSheets().length, 1);
  const other = g.controls.addSpreadsheet('OTHER-ID', 'Other'); assert.strictEqual(g.run('SpreadsheetApp.openById("OTHER-ID")'), other);
  throws(() => g.run('SpreadsheetApp.openById("MISSING")'), /openById/);
  assert.strictEqual(g.run('SpreadsheetApp.getActive()'), ss);
});

test('setValues coerces like typed input: numeric text becomes a number, TRUE/FALSE booleans, an apostrophe keeps text, dates become dates in the script time zone', () => {
  const g = createGasFakes({ timeZone: 'Asia/Kolkata' }); const s = sheetIn(g);
  s.getRange(1, 1, 1, 6).setValues([['007', 'TRUE', 'false', "'123", '2026-03-01', 'plain']]);
  const [row] = g.rows('T');
  assert.strictEqual(row[0], 7); assert.strictEqual(row[1], true); assert.strictEqual(row[2], false); assert.strictEqual(row[3], '123');
  assert.strictEqual(row[4].toISOString(), '2026-02-28T18:30:00.000Z', 'midnight in Asia/Kolkata'); assert.strictEqual(row[5], 'plain');
  const u = createGasFakes(); const t = sheetIn(u); t.getRange('A1').setValue('2026-03-01'); assert.strictEqual(u.rows('T')[0][0].toISOString(), '2026-03-01T00:00:00.000Z', 'UTC by default');
});

test('setValues checks the shape before writing: wrong row or column counts throw and nothing is written; objects are refused', () => {
  const g = createGasFakes(); const s = sheetIn(g);
  throws(() => s.getRange(1, 1, 2, 2).setValues([[1, 2]]), /number of rows in the data does not match/);
  throws(() => s.getRange(1, 1, 1, 2).setValues([[1, 2, 3]]), /number of columns in the data does not match/);
  throws(() => s.getRange(1, 1, 1, 1).setValues([[{ a: 1 }]]), /Cannot convert object/); throws(() => s.getRange(1, 1, 1, 1).setValues([[[1]]]), /Cannot convert object/);
  assert.strictEqual(s.getLastRow(), 0, 'nothing was written');
});

test('ranges are bounds-checked: columns past the sheet, and impossible coordinates, throw', () => {
  const g = createGasFakes(); const s = sheetIn(g);
  throws(() => s.getRange(1, 27, 1, 1).setValues([['x']]), /out of bounds/); throws(() => s.getRange(1, 25, 1, 3).setValues([[1, 2, 3]]), /out of bounds/);
  assert.strictEqual(s.getLastRow(), 0, 'a range that reaches past the last column writes nothing');
  throws(() => s.getRange(0, 1), /outside the dimensions/); throws(() => s.getRange(1, 1, 0, 1), /outside the dimensions/);
  s.insertColumnsAfter(26, 4); assert.doesNotThrow(() => s.getRange(1, 27, 1, 1).setValues([['now fits']]));
});

test('formulas: text starting with = is stored as a formula, never computed; reads return H.formulaResult; formulaCells lists them', () => {
  const g = createGasFakes(); const s = sheetIn(g);
  s.getRange(1, 1, 1, 2).setValues([['=SUM(1,2)', 'ok']]);
  assert.strictEqual(s.getRange(1, 1).getValue(), '#ERROR!'); assert.strictEqual(s.getRange(1, 2).getValue(), 'ok');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(g.controls.formulaCells())), [{ sheet: 'T', row: 1, col: 1, formula: '=SUM(1,2)' }]);
  g.controls.formulaResult = 3; assert.strictEqual(s.getRange(1, 1).getValue(), 3);
});

test('getValues, getLastRow, getLastColumn, getDataRange, appendRow, deleteRow, clear and range sizes behave', () => {
  const g = createGasFakes(); const s = sheetIn(g);
  assert.strictEqual(s.getLastRow(), 0); s.appendRow(['a', '2', 'c']); s.appendRow(['d', 'e']);
  assert.strictEqual(s.getLastRow(), 2); assert.strictEqual(s.getLastColumn(), 3);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(s.getDataRange().getValues())), [['a', 2, 'c'], ['d', 'e', '']]);
  const r = s.getRange(1, 1, 2, 3); assert.deepStrictEqual([r.getNumRows(), r.getNumColumns(), r.getRow(), r.getColumn()], [2, 3, 1, 1]);
  s.deleteRow(1); assert.strictEqual(s.getLastRow(), 1); s.getRange(1, 1, 1, 2).clearContent(); assert.strictEqual(s.getLastRow(), 0);
  s.appendRow(['x']); s.clear(); assert.strictEqual(s.getLastRow(), 0);
  assert.strictEqual(s.getRange('B3').getRow(), 3); assert.strictEqual(s.getRange('B3').getColumn(), 2);
});

test('formatting calls are accepted and ignored (chainable)', () => {
  const g = createGasFakes(); const s = sheetIn(g); const r = s.getRange(1, 1);
  assert.strictEqual(r.setBackground('#fff').setFontWeight('bold').setNumberFormat('0.00'), r); assert.doesNotThrow(() => { s.setFrozenRows(1); s.setTabColor('red'); s.setColumnWidth(1, 100); });
});

test('statistics count sheet calls and cells so a test can assert what code costs; resetStats zeroes them; underLock shows what ran while a lock was held', () => {
  const g = createGasFakes(); const s = sheetIn(g); g.controls.resetStats();
  s.getRange(1, 1, 2, 3).setValues([[1, 2, 3], [4, 5, 6]]); s.getDataRange().getValues();
  const st = g.controls.sheetStats; assert.strictEqual(st.setValues, 1); assert.strictEqual(st.cellsWritten, 6); assert.strictEqual(st.getValues, 1); assert.strictEqual(st.cellsRead, 6);
  g.controls.resetStats(); assert.strictEqual(g.controls.sheetStats.setValues, 0);
  const lock = g.run('LockService.getScriptLock()'); lock.waitLock(1000); s.getRange(1, 1).setValue('w'); s.getRange(1, 1).getValue(); lock.releaseLock();
  s.getRange(1, 1).setValue('outside');
  assert.strictEqual(g.controls.underLock.script.writes, 1); assert.strictEqual(g.controls.underLock.script.reads, 1);
});

test('ui prompts are answered from controls.promptAnswers (null = Cancel); alert answers YES', () => {
  const g = createGasFakes(); const ui = g.run('SpreadsheetApp.getUi()');
  g.controls.promptAnswers = ['typed', null];
  let p = ui.prompt('q'); assert.strictEqual(p.getSelectedButton(), 'OK'); assert.strictEqual(p.getResponseText(), 'typed');
  p = ui.prompt('q'); assert.strictEqual(p.getSelectedButton(), 'CANCEL'); assert.strictEqual(ui.alert('x'), 'YES');
});

test('failInsertSheet simulates a sheet that cannot be created', () => {
  const g = createGasFakes(); g.controls.failInsertSheet = true;
  throws(() => g.run('SpreadsheetApp.getActiveSpreadsheet().insertSheet("X")'), /simulated failure/);
});
