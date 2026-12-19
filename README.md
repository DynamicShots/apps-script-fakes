# apps-script-fakes

In-memory fakes of Google Apps Script services for testing Apps Script code in plain Node.js. No Google account, credentials, network or `clasp` is needed, and the package has **no dependencies**.

> **Status: new, early-stage project (version 0.0.0).** Not published to npm. MIT licensed (see [Licence](#licence)).

**This is not a claim of Google runtime compatibility.** The fakes model documented limits and some assumed behaviour. Nothing here was compared with a real Apps Script execution. [CONFORMANCE.md](CONFORMANCE.md) lists, per behaviour, what Google documents, what the fake does, and what is only an assumption.

## What it is for

You write Apps Script (`.gs` / `.js`) that calls `SpreadsheetApp`, `PropertiesService`, `CacheService`, `LockService`, `MailApp` and so on. `createGasFakes()` builds an isolated Node `vm` world that has those globals, then loads **your** source files into it. Your tests call your functions and steer or inspect the fakes through `controls`.

Behaviours that simple mocks usually skip, and that are simulated here:

- **Separate script / user / document stores** for `PropertiesService` and `CacheService`, with documented size limits (9 KB per property, 500 KB per store; 250-character cache keys, 100 KB values, 600 s default and 21600 s maximum TTL).
- **Three independent locks** (`getScriptLock`, `getUserLock`, `getDocumentLock`) with a per-lock "held by someone else" switch, so `waitLock` timeouts and `tryLock` failures are testable.
- **MailApp / GmailApp** with a daily quota counter, injectable failures and an in-flight hook.
- **OAuth scope enforcement** from your `appsscript.json`: calling a service without its declared scope throws at call time.
- **A simulated clock**: `Date`, cache expiry and the script time zone follow a clock you control.
- **Strict `Range.setValues`**: shape and bounds errors, value coercion like typed input, formulas stored but never computed.
- Failure injection (mail, sheet creation, Drive operations) and call statistics.

## Quick start

Not on npm. Clone the repository next to your project and install it from there:

```
git clone https://github.com/DynamicShots/apps-script-fakes.git
cd your-project
npm install ../apps-script-fakes
```

Then, in a test run by `node --test`:

```js
const test = require('node:test');
const assert = require('node:assert');
const { createGasFakes } = require('apps-script-fakes');

test('stock total', () => {
  const gas = createGasFakes({ manifest: 'src/appsscript.json' }); // scopes and time zone come from the manifest
  gas.loadDirectory('src');                                       // every .gs / .js file, in path order

  gas.global.addStock('Bolts', 40);                               // call your own functions
  assert.strictEqual(gas.global.totalStock(), 40);

  gas.controls.documentLockHeldElsewhere = true;                  // another user "holds" the document lock
  assert.throws(() => gas.global.addStock('Nuts', 1), /Lock timeout/);

  gas.advance(10 * 60 * 1000);                                    // ten minutes later: cache entries have expired
});
```

Each call to `createGasFakes()` gives a fresh, fully isolated world (its own `Date`, stores and spreadsheets). Nothing is added to the real Node globals.

A complete independent example project, with tests for spreadsheet, cache, properties, lock, a custom service mock, scopes and time zone, is in [examples/](examples/README.md). Run it with `npm run example`.

## Services this package does not fake: bring your own

`UrlFetchApp`, `DocumentApp`, advanced services and anything else not listed are simply undefined. Supply your own mock with the `globals` option. It is defined before your code loads, so top-level code can use it:

```js
const UrlFetchApp = {
  fetch: (url) => ({ getResponseCode: () => 200, getContentText: () => '{"price": 0.12}' })
};
const gas = createGasFakes({ globals: { UrlFetchApp } });
```

`globals` can also replace a built-in fake. A replaced service is not scope-checked.

## Spreadsheets: what is supported

`getRange` (row/column or A1, including rectangles such as `A1:C10`), `getValue(s)`, `setValue(s)`, `getDisplayValue(s)`, `getFormula(s)`, `setFormula(s)`, `clear`, `clearContent`, `clearFormat`, `Range.sort`, `Sheet.sort`, `appendRow`, `deleteRow(s)`, `insertRow(s)Before/After`, `insertRows`, `getLastRow`, `getLastColumn`, `getDataRange`, the active sheet, and more. The full list, and what is not supported (whole-column A1, R1C1, `copyTo`, filters, formats and others), is in [docs/API.md](docs/API.md#services-and-the-supported-sheets-surface).

Formulas are stored, never computed. Number formats are not simulated: display values use fixed defaults (see CONFORMANCE.md).

## Public API

`createGasFakes(options)` with the options `manifest`, `scopes`, `timeZone`, `now`, `ownerEmail`, `activeUserEmail`, `htmlDir` and `globals`. The world has `run`, `loadSource`, `loadFile`, `loadDirectory`, `global`, `controls`, `logs`, `now`, `advance`, `setClock`, `setActiveUser`, `mail`, `sheet` and `rows`. `controls` is a frozen object of documented switches and counters. Everything, with defaults: [docs/API.md](docs/API.md). The contract is pinned by `test/contract.test.js`.

## Node versions

`engines`: Node **22 or newer**.

| Node | Result |
|---|---|
| 24.18.0 | Package tests and example pass (local run) |
| 22.13.1 | Package tests and example pass (local run) |
| 20, 18 | **Not tested.** No such runtime was available. Both are past their end-of-life, and the test command relies on `node --test` expanding a glob, which Node 20 and earlier do not do. |

## Limitations

- Not a Google runtime: no concurrency, no real quotas, no network. See [CONFORMANCE.md](CONFORMANCE.md) for every behaviour that is only assumed.
- `getDocumentProperties()`, `getDocumentCache()` and `getDocumentLock()` never return `null` (a document is always simulated).
- Only a common subset of the Sheets API (above). Formulas are not evaluated, formats are not stored, and display values use assumed defaults.
- Cache TTL above 21600 s is rejected. Google does not document what happens, so this is unverified.
- Several strictness behaviours (scope names, error wording, the mail quota of 100, sort order) are assumed, not verified against Google.
- No TypeScript types. Code is loaded into a `vm` context, so debuggers and coverage tools see it as evaluated code.

## Tests

```
npm test            # node --test test/*.test.js : the package's own tests
npm run example     # the example project, run outside this folder against a copy of the published files
```

The tests use only `node:test` and `node:assert`. They need no network and no credentials, and write only to the OS temporary folder.

## Licence

[MIT](LICENSE). Copyright (c) 2026 Karthick P S.

`package.json` keeps `"private": true` until an npm release is decided, so the package cannot be published to the npm registry by accident. This does not limit use under the licence.
