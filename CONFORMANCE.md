# Conformance record

For each simulated behaviour this file records what Google documents, what the fake does, and how well the two are known to match.

**This is not a claim of Google runtime compatibility.** The fakes were written to make tests meaningful. Nothing here was compared with a real Apps Script execution; the "documented" column comes from reading Google's pages, not from running code.

## Status words

| Status | Meaning |
|---|---|
| **Verified** | The official Google page was read on 2026-12-19 and states the behaviour, and the fake matches it. |
| **Partially verified** | Google states part of the behaviour (for example the limit) but not the rest (the error wording, or whether a unit means bytes or characters). The fake's choice for the missing part is an assumption. |
| **Assumed** | Not covered by a Google page read for this record. The behaviour comes from earlier development knowledge and is not confirmed. |
| **Test aid** | Not a Google behaviour: a control that exists so tests can steer the fake. |

Official pages read (2026-12-19; none showed a "last updated" date; Google may have changed since):
[Cache](https://developers.google.com/apps-script/reference/cache/cache) ·
[CacheService](https://developers.google.com/apps-script/reference/cache/cache-service) ·
[Properties](https://developers.google.com/apps-script/reference/properties/properties) ·
[PropertiesService](https://developers.google.com/apps-script/reference/properties/properties-service) ·
[Quotas](https://developers.google.com/apps-script/guides/services/quotas) ·
[Lock](https://developers.google.com/apps-script/reference/lock/lock) ·
[LockService](https://developers.google.com/apps-script/reference/lock/lock-service).
The SpreadsheetApp [Range](https://developers.google.com/apps-script/reference/spreadsheet/range) and [Sheet](https://developers.google.com/apps-script/reference/spreadsheet/sheet) pages were read for section 4 (method tables verbatim, detail sections partly in summary). Pages for OAuth scopes, `MailApp`, `Utilities.formatDate`, `DriveApp` and `HtmlService` were **not** read, so those rows are "Assumed".

## 1. PropertiesService

| Behaviour | Google documents | The fake does | Status |
|---|---|---|---|
| Three stores: script, user, document | Each is "scoped to one script, one user of a script, or one document"; the script store is accessible to all users, the user store only to the current or effective user | Three independent stores (`controls.props`, `userProps`, `documentProps`) | **Verified** (isolation) |
| Value size | "Properties value size: 9 KB / val" | A value over 9 × 1024 bytes is refused | **Partially verified**: the limit is documented; whether "KB" is 1,024 bytes and whether it counts bytes or characters is not stated. The fake counts UTF-8 bytes |
| Total storage | "Properties total storage: 500 KB / property store" | Key plus value bytes in one store may not exceed 500 × 1024; each store has its own | **Partially verified**: whether keys count is not stated (assumed yes) |
| Error on exceeding a limit | "your script throws an exception and execution stops"; the message is "similar to" `Limit exceeded: <quota name>` (the page's example is for another quota) | Throws `Limit exceeded: Properties value size` or `Limit exceeded: Properties total storage` | **Partially verified**: the pattern is documented, the exact Properties text is not |
| `setProperties` atomic | Not stated | All or nothing | **Assumed** |
| Per-key size limit | Not stated | None | Not implemented |
| Document store outside a document | `getDocumentProperties()` returns `null` | Never `null` (a document is always simulated) | Known difference |
| Read/write daily quota | 50,000 (consumer) / 500,000 (Workspace) per day | Not simulated | Not implemented |

## 2. CacheService

| Behaviour | Google documents | The fake does | Status |
|---|---|---|---|
| Three caches: script, user (and script), document (and script) | Scoped as named | Three independent caches (`controls.scriptCache`, `userCache`, `documentCache`) | **Verified** (isolation) |
| Key length | "The maximum length of a key is 250 characters." | More than 250 throws `Exception: Argument too large: key` | **Partially verified**: wording not documented |
| Value size | "100KB" per key | More than 100 × 1024 characters throws `Exception: Argument too large: value` | **Partially verified**: unit (bytes or characters) and wording not stated. The fake counts characters |
| Default TTL | "600 seconds (10 minutes)" | 600 seconds | **Verified** |
| Maximum TTL | "the maximum is 21600 seconds (6 hours)" | 21600 accepted | **Verified** |
| **TTL above the maximum** | **Not stated.** Neither capping nor an error is documented | **Rejected** with `Exception: Invalid argument: expirationInSeconds` | **Assumed.** Code that passes a TTL above 21600 may behave differently on Google |
| Minimum TTL (1 second) | "The minimum is 1 second" | Not enforced | Not implemented |
| Expiry | Expiry is "only a suggestion"; data may disappear earlier; callers "must be prepared to get back `null`" | Expires exactly at its time, never earlier; the simulated clock moves time | **Verified** that late expiry is allowed; early eviction not simulated |
| 1,000-item cap | "If more than 1,000 items are written, the cache stores the 900 items farthest from expiration" | Not simulated | Not implemented |
| `getDocumentCache()` outside a document | Returns `null` | Never `null` | Known difference |

## 3. LockService

| Behaviour | Google documents | The fake does | Status |
|---|---|---|---|
| Three kinds of lock | Script lock: no user may run the section at the same time. User lock: different users may, but one execution per user. Document lock: no user of the current document | Three separate lock objects; contention switches are per lock | **Verified** (independence) |
| `tryLock(timeout)` | Returns `true` if acquired, `false` otherwise; "no effect if the lock has already been acquired" | `false` when that lock's `…HeldElsewhere` switch is set; otherwise acquires. Nested acquisition is counted; the timeout argument is ignored | **Partially verified** |
| `waitLock(timeout)` | Throws an `Error` "if the method timed out before the lock was acquired" | Throws `Lock timeout: another process was holding the lock for too long.` | **Partially verified**: the throw is documented, the message text is not |
| `hasLock()`, `releaseLock()` | `hasLock` true only after a successful acquire; `releaseLock` has no effect if not acquired | Same, with nesting counts | **Verified** |
| Release when the script ends | "automatically released when the script terminates" | A new world starts with all locks free | **Verified** |
| Real concurrency | Locks serialise parallel executions | Single-threaded; contention only through the switches | Known limit |
| `getDocumentLock()` outside a document | Returns `null` | Never `null` | Known difference |

## 4. SpreadsheetApp (Range and Sheet)

Source: the method tables of the [Range](https://developers.google.com/apps-script/reference/spreadsheet/range) and [Sheet](https://developers.google.com/apps-script/reference/spreadsheet/sheet) reference pages, read on 2026-12-19. Both pages are long. The method tables were read verbatim; parts of the detailed sections were read only in summary. A row is "Verified" only where the quoted table text states the behaviour.

| Behaviour | Google documents | The fake does | Status |
|---|---|---|---|
| `setValues` dimensions | "Sets a rectangular grid of values (must match dimensions of this range)." No error text is given | Throws `Exception: The number of rows/columns in the data does not match …` and writes nothing | **Partially verified**: the requirement is documented, the error text is not |
| A string starting with `=` | `setValues`, `appendRow`: "If a value begins with `=`, it's interpreted as a formula" (appendRow detail; setValues detail read in summary) | Stored as a formula; never computed; reads return `controls.formulaResult` | **Partially verified** (computation is a test aid) |
| Other coercion on write | Not stated on these pages | Numeric text becomes a number, `TRUE`/`FALSE` a boolean, a leading apostrophe keeps text, `yyyy-mm-dd` becomes midnight in the script time zone; text starting with `+ - @` that is not a number is treated as a formula; objects and arrays are refused | **Assumed** |
| Out-of-bounds columns, bad coordinates | Not stated | Throw; nothing is written | **Assumed** |
| `getValue` / `getValues` | "Returns the value of the top-left cell" / "the rectangular grid of values" | Same; empty cells give `''` | **Verified** for the shape; the empty-cell value was read in summary only |
| `getFormula` | "Returns the formula (A1 notation) for the top-left cell of the range, or an empty string if the cell is empty or doesn't contain a formula." | Same | **Verified** |
| `getFormulas` | "Returns the formulas (A1 notation) for the cells in the range." | Formula text per cell, `''` where there is none | **Verified** for the shape; `''` for non-formula cells read in summary only |
| `setFormula` on several cells | "Updates the formula for this range." Whether every cell gets it, and whether relative references are adjusted, is **not stated** | Every cell gets the same text; references are **not** adjusted | **Assumed** |
| `setFormulas` | "Sets a rectangular grid of formulas (must match dimensions of this range)." | Shape checked like `setValues` | **Partially verified** |
| `getDisplayValue(s)` | Returns the displayed value / the grid of displayed values (`String[][]`); formatting applies | Numbers as JavaScript prints them, `TRUE`/`FALSE`, dates `M/d/yyyy` (plus ` H:mm:ss` when not midnight) in the script time zone, formulas show `formulaResult`; no number formats or locale | **Partially verified**: the type is documented; every formatting choice is an assumption |
| `clear` / `clearContent` / `clearFormat` | "Clears the range of contents and formats" / "…the content of the range, leaving the formatting intact" / "Clears formatting for this range." | Formats are not stored: `clear` and `clearContent` both empty the cells; `clearFormat` changes nothing | **Verified** for content |
| `Range.getLastRow` / `getLastColumn` | "Returns the end row position" / "end column position" | Same (the range's own end) | **Verified** |
| `Sheet.getLastRow` / `getLastColumn` | "Returns the position of the last row/column that has content." | Same | **Verified** |
| `Range.sort(spec)` | "Sorts the cells in the given range, by column and order specified." Examples use a column number and `[{column: 2, ascending: false}, 1]`. Whether the column is a sheet or a range index is **not stated** | Accepts a number, `{column, ascending}` or an array; the column is a **sheet** column and must lie inside the range | **Partially verified**: the argument forms are documented; the column base is assumed |
| Sort order | **Not stated** | Numbers and dates, then text (case-insensitive), then booleans; blank cells last in both directions; stable | **Assumed** |
| `Sheet.sort(column, ascending)` | "Sorts a sheet by column." Frozen rows are not mentioned in the table | Sorts the rows with content below the frozen rows | **Assumed** (frozen rows staying in place) |
| `insertRowBefore/After`, `insertRowsBefore/After` | Insert rows at the position; return the Sheet | Shift the rows below down, grow `getMaxRows`, return the Sheet | **Verified** |
| `insertRows(rowIndex[, numRows])` | Inserts blank row(s); returns nothing | Same | **Verified** |
| `deleteRow` / `deleteRows` | Delete row(s); `deleteRow` returns the Sheet, `deleteRows` nothing | Same; `getMaxRows` does not shrink | **Verified** apart from `getMaxRows` (simplified) |
| `getRange` overloads | `(row, column[, numRows[, numColumns]])` and A1 or R1C1 notation | Row/column forms and A1 cells or rectangles; no whole columns/rows, sheet prefixes or R1C1 | **Partially verified** (subset) |
| Active sheet | Not read for this record | `insertSheet` makes the new sheet active; otherwise the first sheet; `null` without sheets | **Assumed** |

## 5. Other behaviours not checked against Google pages (Assumed)

| Service | The fake does | Status |
|---|---|---|
| OAuth scopes | `SpreadsheetApp.openById`, `getUi`, `MailApp`, `GmailApp`, `CalendarApp`, `DriveApp`, trigger calls and `Session` user email throw `You do not have permission to call …` when the manifest lacks the scope. Which scope each call needs and the wording were not re-checked | **Assumed** |
| `MailApp` quota | A counter (default 100) decrements per send and throws `Service invoked too many times for one day: email.` at zero | **Assumed** (quota value and wording not re-checked; real quotas differ by account type) |
| `Utilities.formatDate` | Supports the common pattern letters (`yyyy MM dd HH mm ss` and a few more) in any IANA zone via `Intl`; `GMT` is treated as UTC | **Assumed**: not all Java `SimpleDateFormat` letters are supported |
| `Utilities.computeDigest` | Returns signed bytes (−128…127) like Apps Script | **Assumed** |
| `DriveApp`, `HtmlService`, `ContentService`, `CalendarApp` | Small in-memory or stub implementations | **Assumed**: they implement the calls the tests needed, not the whole service |
| Simulated clock | `advance` / `setClock` shift `Date` and cache expiry | Test aid |

## 6. Differences from the earlier internal version

When this package was extracted, one assumption was replaced: dates and `formatDate` were fixed to one particular regional time zone. They now follow the `timeZone` option (default `UTC`), via the platform's `Intl` data. A zone other than UTC changes which instant a date-only cell string means.

## 7. Remaining gaps

- TTL above the maximum (section 2) is undocumented by Google; the fake rejects. It needs a run against real Apps Script or a Google statement to settle.
- Property and cache size units and the exact error messages are not documented.
- `null` results outside a document are not simulated.
- Cache minimum TTL, the 1,000-item cap and early eviction are not simulated.
- Properties daily read/write quotas are not simulated.
- Section 5, and the rows marked Assumed in section 4, are unverified against Google documentation.
- Number formats, locales and formula results are not simulated.
- No real concurrency, no network services, no `UrlFetchApp` (supply your own through the `globals` option).

Tests that pin the behaviour above: `test/services.test.js`, `test/sheets.test.js`, `test/sheets-surface.test.js`, `test/api.test.js`, `test/contract.test.js`.
