'use strict';
// The Sheets methods added for common-script compatibility. Each test says whether the behaviour is from Google's reference table or assumed (see CONFORMANCE.md).
const { test } = require('node:test');
const assert = require('node:assert');
const { createGasFakes } = require('..');

const plain = (x) => JSON.parse(JSON.stringify(x));
function world(opts) {
  const g = createGasFakes(opts);
  const s = g.run('SpreadsheetApp.getActiveSpreadsheet().insertSheet("T")');
  return { g, s };
}

test('getRange accepts a rectangle in A1 notation; getA1Notation, getSheet and the range end row/column (Google: "Returns the end row position")', () => {
  const { s } = world();
  const r = s.getRange('B2:D5');
  assert.deepStrictEqual([r.getRow(), r.getColumn(), r.getNumRows(), r.getNumColumns()], [2, 2, 4, 3]);
  assert.deepStrictEqual([r.getLastRow(), r.getLastColumn()], [5, 4]);
  assert.strictEqual(r.getA1Notation(), 'B2:D5'); assert.strictEqual(s.getRange('c7').getA1Notation(), 'C7'); assert.strictEqual(s.getRange('D5:B2').getA1Notation(), 'B2:D5');
  assert.strictEqual(r.getSheet(), s); assert.strictEqual(s.getRange(1, 27).getA1Notation(), 'AA1');
  assert.throws(() => s.getRange('A:A'), /Range not found/); assert.throws(() => s.getRange('nonsense'), /Range not found/);
});

test('getFormula / getFormulas return the formula text, or "" for a cell without one (Google reference table)', () => {
  const { s } = world();
  s.getRange('A1:B2').setValues([['=SUM(1,2)', 5], ['', '=A1*2']]);
  assert.strictEqual(s.getRange('A1').getFormula(), '=SUM(1,2)'); assert.strictEqual(s.getRange('B1').getFormula(), '');
  assert.strictEqual(s.getRange('A1:B2').getFormula(), '=SUM(1,2)', 'top-left cell');
  assert.deepStrictEqual(plain(s.getRange('A1:B2').getFormulas()), [['=SUM(1,2)', ''], ['', '=A1*2']]);
});

test('setFormula / setFormulas store formulas (never computed); shapes are checked like setValues; one formula on a multi-cell range is copied as text', () => {
  const { g, s } = world();
  s.getRange('C1').setFormula('=A1+B1');
  assert.strictEqual(s.getRange('C1').getFormula(), '=A1+B1'); assert.strictEqual(s.getRange('C1').getValue(), '#ERROR!');
  g.controls.formulaResult = 42; assert.strictEqual(s.getRange('C1').getValue(), 42);
  s.getRange('D1:D2').setFormula('=1');
  assert.deepStrictEqual(plain(s.getRange('D1:D2').getFormulas()), [['=1'], ['=1']], 'ASSUMED: references are not adjusted per cell');
  s.getRange('A3:B3').setFormulas([['=X', '']]);
  assert.deepStrictEqual(plain(s.getRange('A3:B3').getFormulas()), [['=X', '']]);
  assert.throws(() => s.getRange('A4:B4').setFormulas([['=X']]), /number of columns in the data does not match/);
  assert.throws(() => s.getRange('A4:B5').setFormulas([['=X', '=Y']]), /number of rows in the data does not match/);
});

test('getDisplayValues / getDisplayValue return text (formats are NOT simulated; the defaults used are assumptions)', () => {
  const { g, s } = world({ timeZone: 'Asia/Kolkata' });
  s.getRange('A1:E1').setValues([['12', 'TRUE', '2026-03-01', '=1+1', 'text']]);
  s.getRange('F1').setValue(new (g.global.Date)('2026-03-01T10:05:09+05:30'));
  assert.deepStrictEqual(plain(s.getRange('A1:G1').getDisplayValues()), [['12', 'TRUE', '3/1/2026', '#ERROR!', 'text', '3/1/2026 10:05:09', '']]);
  assert.strictEqual(s.getRange('A1').getDisplayValue(), '12');
  assert.strictEqual(typeof s.getRange('A1').getValue(), 'number', 'values keep their type; only display values are text');
});

test('reads through getDisplayValues and getFormulas are counted as Sheets read calls', () => {
  const { g, s } = world(); g.controls.resetStats();
  s.getRange('A1:B2').getDisplayValues(); s.getRange('A1:B2').getFormulas();
  assert.strictEqual(g.controls.sheetStats.getValues, 2); assert.strictEqual(g.controls.sheetStats.cellsRead, 8);
});

test('insertRowBefore/After, insertRowsBefore/After and insertRows shift rows down and grow the sheet (Google reference table)', () => {
  const { g, s } = world();
  s.getRange('A1:A3').setValues([['a'], ['b'], ['c']]);
  const max = s.getMaxRows();
  assert.strictEqual(s.insertRowBefore(2), s, 'returns the sheet');
  assert.deepStrictEqual(plain(s.getRange('A1:A4').getValues()), [['a'], [''], ['b'], ['c']]);
  s.insertRowAfter(1); assert.deepStrictEqual(plain(s.getRange('A1:A5').getValues()), [['a'], [''], [''], ['b'], ['c']]);
  s.insertRowsBefore(1, 2); assert.strictEqual(s.getRange('A3').getValue(), 'a');
  s.insertRowsAfter(s.getLastRow(), 3); assert.strictEqual(s.getLastRow(), 7, 'blank rows after the data do not count as content');
  assert.strictEqual(s.insertRows(1), undefined, 'insertRows returns nothing'); assert.strictEqual(s.getRange('A4').getValue(), 'a');
  assert.strictEqual(s.getMaxRows(), max + 1 + 1 + 2 + 3 + 1);
  assert.throws(() => s.insertRowsBefore(0, 1), /out of bounds/);
  assert.ok(g);
});

test('deleteRow / deleteRows remove rows and move the rest up', () => {
  const { s } = world();
  s.getRange('A1:A5').setValues([['a'], ['b'], ['c'], ['d'], ['e']]);
  assert.strictEqual(s.deleteRow(1), s); s.deleteRows(2, 2);
  assert.deepStrictEqual(plain(s.getDataRange().getValues()), [['b'], ['e']]);
});

test('Range.sort: a column number, {column, ascending} or an array; columns are sheet columns; cells outside the range stay put', () => {
  const { s } = world();
  s.getRange('A1:C5').setValues([['Name', 'Qty', 'x'], ['pear', '3', 'x'], ['Apple', '10', 'x'], ['fig', '3', 'x'], ['kiwi', '', 'x']]);
  s.getRange('A2:B5').sort(2);
  assert.deepStrictEqual(plain(s.getRange('A1:B5').getValues()), [['Name', 'Qty'], ['pear', 3], ['fig', 3], ['Apple', 10], ['kiwi', '']], 'stable; blanks last');
  s.getRange('A2:B5').sort([{ column: 2, ascending: false }, 1]);
  assert.deepStrictEqual(plain(s.getRange('A2:B5').getValues()), [['Apple', 10], ['fig', 3], ['pear', 3], ['kiwi', '']], 'blank still last when descending; text compared without case');
  s.getRange('A2:A5').sort({ column: 1, ascending: true });
  assert.deepStrictEqual(plain(s.getRange('A2:A5').getValues()).map((r) => r[0]), ['Apple', 'fig', 'kiwi', 'pear']);
  assert.deepStrictEqual(plain(s.getRange('C1:C5').getValues()).map((r) => r[0]), ['x', 'x', 'x', 'x', 'x']);
  assert.throws(() => s.getRange('A2:B5').sort(3), /outside the range/); assert.throws(() => s.getRange('A2:B5').sort('B'), /sortSpecObj/);
});

test('Sheet.sort sorts whole rows below the frozen rows (ASSUMED: frozen header rows stay, as in the Sheets UI)', () => {
  const { s } = world();
  s.appendRow(['Name', 'Qty']); s.appendRow(['b', 2]); s.appendRow(['a', 3]); s.appendRow(['c', 1]);
  s.setFrozenRows(1);
  assert.strictEqual(s.sort(2), s);
  assert.deepStrictEqual(plain(s.getDataRange().getValues()), [['Name', 'Qty'], ['c', 1], ['b', 2], ['a', 3]]);
  s.sort(1, false); assert.deepStrictEqual(plain(s.getDataRange().getValues()).map((r) => r[0]), ['Name', 'c', 'b', 'a']);
});

test('active sheet: SpreadsheetApp.getActiveSheet and Spreadsheet.getActiveSheet/setActiveSheet (ASSUMED: a new sheet becomes active)', () => {
  const g = createGasFakes(); const ss = g.controls.activeSpreadsheet;
  assert.strictEqual(g.run('SpreadsheetApp.getActiveSheet()'), null, 'no sheet yet');
  const a = ss.insertSheet('A'); const b = ss.insertSheet('B');
  assert.strictEqual(g.run('SpreadsheetApp.getActiveSheet()'), b);
  assert.strictEqual(ss.setActiveSheet(a), a); assert.strictEqual(ss.getActiveSheet(), a);
  ss.deleteSheet(a); assert.strictEqual(ss.getActiveSheet(), b);
  assert.throws(() => ss.setActiveSheet(a), /not part of this spreadsheet/);
  assert.strictEqual(a.getSheetName(), 'A');
});

test('getActiveSheet needs a spreadsheet scope like getActiveSpreadsheet', () => {
  const g = createGasFakes({ scopes: ['https://www.googleapis.com/auth/script.send_mail'] });
  assert.throws(() => g.run('SpreadsheetApp.getActiveSheet()'), /permission to call SpreadsheetApp\.getActiveSheet/);
});

test('clear, clearContent and clearFormat exist on a range; formats are not stored, so clearFormat changes nothing', () => {
  const { s } = world();
  s.getRange('A1:B1').setValues([['a', 'b']]);
  assert.strictEqual(s.getRange('A1').clearFormat().getValue(), 'a');
  s.getRange('A1').clearContent(); s.getRange('B1').clear();
  assert.strictEqual(s.getLastRow(), 0);
});
