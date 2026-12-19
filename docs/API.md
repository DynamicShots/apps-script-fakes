# API reference

This is the whole public contract. Anything not listed here is internal and may change. The contract is pinned by `test/contract.test.js`. The package is unreleased (0.0.0), so the contract is frozen for the first release, but no stability promise has been published.

```js
const { createGasFakes, FAKES_FILE } = require('apps-script-fakes');
```

| Export | Meaning |
|---|---|
| `createGasFakes(options?)` | Builds one isolated world (below). |
| `FAKES_FILE` | Absolute path of `lib/fakes.js`, the single implementation. Only for hosts that build their own `vm` context: seed `globalThis.__GAS_FAKES__ = {}` (an internal control object) in it, then evaluate the file there. Everyone else uses `createGasFakes`. |

## `createGasFakes(options?) → world`

Every option is optional. Unknown option names, and values of the wrong type, throw `apps-script-fakes: …`.

| Option | Type | Default | Meaning |
|---|---|---|---|
| `manifest` | object or file path | none | An `appsscript.json`. Its `oauthScopes` and `timeZone` are used unless the options below are given. |
| `scopes` | string[] or `null` | the manifest's `oauthScopes`, else `null` | OAuth scopes the script has. `null` allows every service; `[]` allows none that needs a scope. |
| `timeZone` | IANA name | the manifest's `timeZone`, else `'UTC'` | `Session.getScriptTimeZone()`, the `Utilities.formatDate` default, date-only cell text, display values. Invalid names throw. |
| `now` | ISO string or ms | real time | Start of the simulated clock. It then runs forward in real time. |
| `ownerEmail` | string | `'owner@example.com'` | `Session.getEffectiveUser().getEmail()` |
| `activeUserEmail` | string | `''` | `Session.getActiveUser().getEmail()`. Google returns `''` when the address is not available to the script. |
| `htmlDir` | folder | none | Where `HtmlService.createHtmlOutputFromFile(name)` / `createTemplateFromFile(name)` read `<name>.html`. Without it they return a placeholder. |
| `globals` | object | none | Extra globals defined after the fakes and before your code, for services this package does not fake (for example `UrlFetchApp`) or to replace a fake. Replaced services are not scope-checked. |

## The world

| Member | Meaning |
|---|---|
| `run(code, filename?)` | Evaluate JavaScript in the world and return the result. |
| `loadSource(code, filename?)` | Evaluate script text (give a filename for readable stack traces). |
| `loadFile(path)` | Evaluate one file. |
| `loadDirectory(dir, { extensions }?)` | Evaluate every `.gs` / `.js` file below `dir` (recursive, sorted by path). Returns the relative paths loaded. All files share one global scope, as in Apps Script. |
| `global` | The world's global object. Top-level `function` declarations and `var`s of loaded code are properties of it (`world.global.myFunction()`). `let`/`const` at top level are not. Assigning to it adds or replaces a global. |
| `context` | The Node `vm` context. |
| `controls` | The control surface (below). |
| `logs` | `console.log/info/warn/error` output of the code under test: `[['log', 'text'], …]`. Nothing is printed. |
| `now()` / `advance(ms)` / `setClock(at)` | Read, move forward, or set the simulated clock. `Date`, `new Date()` and cache expiry follow it. |
| `setActiveUser(email)` | Change `Session.getActiveUser().getEmail()`. |
| `mail()` | Messages sent through `MailApp` / `GmailApp.sendEmail`. |
| `sheet(name)` / `rows(name)` | A sheet of the active spreadsheet, or a copy of its stored cells (array of rows); `null` if missing. |

**Realm note.** Values created inside the world (arrays, plain objects, dates) come from another JavaScript realm. `assert.deepStrictEqual(worldArray, [1, 2])` fails on the prototype even when the contents match. Compare `Array.from(x)` or `JSON.parse(JSON.stringify(x))`.

## `controls`

A frozen object: its keys cannot be added or removed, and assigning an unknown key throws in strict mode. Read-only keys are marked "read".

### Mail
| Key | Default | Meaning |
|---|---|---|
| `mail` (read) | `[]` | Sent messages. |
| `mailQuota` | `100` | Remaining daily quota. At 0 a send throws `Exception: Service invoked too many times for one day: email.` |
| `failMail` | `0` | The next *n* sends throw `Exception: Service unavailable: Gmail.` |
| `beforeMail` | `null` | `fn(message)` called while a send is in flight (before quota and failure checks). |

### Locks
| Key | Default | Meaning |
|---|---|---|
| `scriptLockHeldElsewhere`, `userLockHeldElsewhere`, `documentLockHeldElsewhere` | `false` | `true`: another execution holds that lock. `tryLock` returns `false`; `waitLock` throws `Lock timeout: another process was holding the lock for too long.` A lock this execution already holds is unaffected (nested acquisition). |
| `lockDepth()` | `{ script: 0, user: 0, document: 0 }` | How deeply this execution holds each lock. |
| `lockStats` (read) | | `{ acquired, released, nestedReleases }` |

### Stores
| Key | Meaning |
|---|---|
| `scriptProperties`, `userProperties`, `documentProperties` (read) | The three property stores as `Map`s of string to string. Use them to seed or inspect. Writing to a `Map` directly bypasses the size limits. |
| `scriptCache`, `userCache`, `documentCache` (read) | The three caches, with the Apps Script `Cache` methods (`get`, `put`, `getAll`, `putAll`, `remove`, `removeAll`). Members starting with `_` are internal. |

### Spreadsheets
| Key | Default | Meaning |
|---|---|---|
| `activeSpreadsheet` (read) | an empty spreadsheet named `Test Spreadsheet` | What `SpreadsheetApp.getActiveSpreadsheet()` returns. |
| `addSpreadsheet(id, name?)` | | Create another spreadsheet, reachable only through `SpreadsheetApp.openById(id)`. |
| `promptAnswers` | `[]` | Answers for `getUi().prompt()`, in order: a string means OK plus that text; `null` means Cancel. Empty means Cancel. |
| `failInsertSheet` | `false` | `true`: `insertSheet` throws. |
| `formulaResult` | `'#ERROR!'` | What reading a formula cell returns (formulas are never computed). |
| `formulaCells()` | | `[{ sheet, row, col, formula }]` for every formula cell in the active spreadsheet. |

### Drive
| Key | Default | Meaning |
|---|---|---|
| `drive` (read) | | The in-memory store `{ files: Map, folders: Map }`. |
| `driveHook` | `null` | `fn(operation, info)` called first in every Drive operation. Throw from it to inject a failure. |
| `driveReadTransform` | `null` | `fn(content, file)` changes what a read returns (simulated corruption). |
| `driveNewFileSharing` | `'PRIVATE'` | Sharing of newly created files. |

### Scopes and triggers
| Key | Default | Meaning |
|---|---|---|
| `scopes` | from options | Current scope list or `null`. Can be reassigned between calls (validated). |
| `scopeViolations` (read) | `[]` | Names of calls refused for a missing scope, in order. |
| `triggers` (read) | `[]` | Triggers created through `ScriptApp.newTrigger(…).create()`. |

### Statistics
| Key | Meaning |
|---|---|
| `sheetStats` (read) | `{ getValues, setValues, cellsRead, cellsWritten, appends, meta, bySheet }`. Every range read (`getValues`, `getDisplayValues`, `getFormulas`, …) counts as one `getValues` call; formula writes count as `setValues`. |
| `cacheStats`, `propStats` (read) | Cache `{ gets, hits, puts, removes }`, properties `{ gets, sets }`. |
| `underLock` (read) | `{ script: {reads, writes, mail}, user: {…} }`: what ran while each lock was held. |
| `resetStats()`, `resetUnderLock()` | Zero the counters. |

## Services and the supported Sheets surface

| Service | Supported |
|---|---|
| `SpreadsheetApp` | `getActiveSpreadsheet`, `getActive`, `getActiveSheet`, `openById`, `getUi` (`alert`, `prompt`, `createMenu`), `flush` |
| Spreadsheet | `getId`, `getName`, `getUrl`, `getSheets`, `getSheetByName`, `insertSheet`, `deleteSheet`, `getActiveSheet`, `setActiveSheet` |
| Sheet | `getName`, `getSheetName`, `getRange(row, col[, numRows[, numCols]])`, `getRange("B3")` / `getRange("A1:C10")`, `getDataRange`, `getLastRow`, `getLastColumn`, `getMaxRows`, `getMaxColumns`, `appendRow`, `deleteRow`, `deleteRows`, `insertRowBefore`, `insertRowAfter`, `insertRowsBefore`, `insertRowsAfter`, `insertRows`, `insertColumnsAfter`, `sort(column[, ascending])`, `clear`, `setFrozenRows`, `getFrozenRows`; formatting calls accepted and ignored |
| Range | `getValue(s)`, `setValue(s)`, `getDisplayValue(s)`, `getFormula(s)`, `setFormula(s)`, `clear`, `clearContent`, `clearFormat`, `sort(spec)`, `getRow`, `getColumn`, `getNumRows`, `getNumColumns`, `getLastRow`, `getLastColumn`, `getA1Notation`, `getSheet`; formatting setters accepted and ignored |
| Not supported | Whole-column/row A1 (`A:A`, `1:1`), sheet-prefixed A1 (`Sheet1!A1`), R1C1, named ranges, `copyTo`, `moveTo`, `getRangeList`, filters, data validation reads, `TextFinder`, column insertion/deletion beyond `insertColumnsAfter`, formats and number formats, charts, protection. A call to a method that is not listed fails with a `TypeError` (`… is not a function`). |
| Others | `PropertiesService`, `CacheService`, `LockService`, `MailApp`, `GmailApp.sendEmail`, `Session`, `Utilities` (digests, HMAC, base64, uuid, blobs, `formatDate`, `sleep`), `ScriptApp` (triggers, ids), `DriveApp` (folders and text files), `HtmlService`, `ContentService`, `CalendarApp` (stubs), `Logger`. No `UrlFetchApp`, `DocumentApp`, `FormApp`, advanced services: supply your own through `globals`. |

What each behaviour is based on (Google documentation or assumption): [CONFORMANCE.md](../CONFORMANCE.md).
