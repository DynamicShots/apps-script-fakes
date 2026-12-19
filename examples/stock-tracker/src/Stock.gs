/**
 * A tiny, ordinary container-bound Apps Script project: a stock list in a sheet called "Stock".
 * Nothing here knows about tests. It is the kind of code the fakes are meant to exercise.
 */

var SHEET = 'Stock';
var CACHE_KEY = 'stock-total';

function stockSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
}

/** Adds (or tops up) an item. Holds the document lock so two users cannot interleave their writes. */
function addStock(item, quantity) {
  if (!item || !(quantity > 0)) throw new Error('addStock: an item name and a positive quantity are needed');
  var lock = LockService.getDocumentLock();
  lock.waitLock(5000); // throws "Lock timeout ..." when someone else keeps the lock
  try {
    var sheet = stockSheet_();
    if (sheet.getLastRow() === 0) sheet.appendRow(['Item', 'Quantity']);
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).toLowerCase() === String(item).toLowerCase()) {
        sheet.getRange(i + 1, 2).setValue(rows[i][1] + quantity);
        CacheService.getScriptCache().remove(CACHE_KEY);
        return rows[i][1] + quantity;
      }
    }
    sheet.appendRow([item, quantity]);
    CacheService.getScriptCache().remove(CACHE_KEY);
    return quantity;
  } finally {
    lock.releaseLock();
  }
}

/** Total quantity, cached for five minutes. */
function totalStock() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get(CACHE_KEY);
  if (hit !== null) return Number(hit);
  var rows = stockSheet_().getDataRange().getValues().slice(1);
  var total = rows.reduce(function (sum, r) { return sum + (Number(r[1]) || 0); }, 0);
  cache.put(CACHE_KEY, String(total), 300);
  return total;
}

/** Sorts the list by quantity, largest first, keeping the header row. */
function sortByQuantity() {
  var sheet = stockSheet_();
  if (sheet.getLastRow() < 3) return;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).sort({ column: 2, ascending: false });
}

/** Remembers, per user, the last item they looked at. */
function rememberLastItem(item) { PropertiesService.getUserProperties().setProperty('lastItem', String(item)); }
function lastItem() { return PropertiesService.getUserProperties().getProperty('lastItem'); }

/** Asks a (fictional) supplier service for a reorder price. In the tests UrlFetchApp is a mock you provide. */
function reorderPrice(item) {
  var res = UrlFetchApp.fetch('https://supplier.example.com/price?item=' + encodeURIComponent(item), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return null;
  return JSON.parse(res.getContentText()).price;
}
