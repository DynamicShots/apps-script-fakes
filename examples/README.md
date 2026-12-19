# Example: stock-tracker

An ordinary container-bound Apps Script project ([src/Stock.gs](stock-tracker/src/Stock.gs), [src/appsscript.json](stock-tracker/src/appsscript.json)) and the tests an independent developer would write for it ([test/stock.test.js](stock-tracker/test/stock.test.js)).

It shows:

| What | Where in the test |
|---|---|
| Spreadsheet writes, reads and `Range.sort` | "spreadsheet" |
| `CacheService` with expiry on the simulated clock | "cache" |
| `PropertiesService` user store | "properties" |
| `LockService` document lock held by "someone else" | "lock" |
| A service the package does not fake (`UrlFetchApp`) supplied as your own mock through the `globals` option | "custom service mock" |
| OAuth scopes and time zone read from `appsscript.json` | "scopes", "time zone" |

## Run it

From the package folder, with Node 22 or newer:

```
node examples/run.js
```

`run.js` creates a temporary folder outside the repository and copies only the files the package would publish into `node_modules/apps-script-fakes` there. It then copies this project next to them and runs its tests with `node --test`. Afterwards it deletes the folder; pass `--keep` to inspect it. It needs no npm, no network and no Google account.

## In your own project

The test requires the package by name (`require('apps-script-fakes')`). The package is not published, so in your own project you would point to a local copy, for example `npm install ../path/to/apps-script-fakes`. Then run `node --test`.
