'use strict';
/* Outside-in check of the example project.
 *
 *   node examples/run.js            (from the package folder; uses the Node that runs it)
 *
 * 1. Makes an empty temporary folder outside this repository.
 * 2. Copies ONLY what the package would publish (package.json "files", plus package.json) to <tmp>/node_modules/apps-script-fakes,
 *    so a file missing from "files" makes the example fail here.
 * 3. Copies examples/stock-tracker to <tmp>/stock-tracker and runs its tests there with `node --test`.
 * 4. Deletes the temporary folder (pass --keep to inspect it).
 * No network, no npm, no credentials. Exit code is the test run's. */
const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawnSync } = require('child_process');

const PKG_ROOT = path.join(__dirname, '..');
const EXAMPLE = path.join(__dirname, 'stock-tracker');
const keep = process.argv.includes('--keep');

const pkg = JSON.parse(fs.readFileSync(path.join(PKG_ROOT, 'package.json'), 'utf8'));
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'apps-script-fakes-example-'));
let status = 1;
try {
  const installed = path.join(tmp, 'node_modules', pkg.name);
  fs.mkdirSync(installed, { recursive: true });
  for (const entry of ['package.json'].concat(pkg.files)) {
    const from = path.join(PKG_ROOT, entry);
    if (!fs.existsSync(from)) throw new Error('package.json "files" lists ' + entry + ' but it does not exist');
    fs.cpSync(from, path.join(installed, entry), { recursive: true });
  }
  const project = path.join(tmp, 'stock-tracker');
  fs.cpSync(EXAMPLE, project, { recursive: true });
  const tests = fs.readdirSync(path.join(project, 'test')).filter((f) => f.endsWith('.test.js')).map((f) => path.join('test', f));
  console.log('node ' + process.version + ' | package copied from "files" to ' + installed + ' | running ' + tests.join(', '));
  const run = spawnSync(process.execPath, ['--test'].concat(tests), { cwd: project, stdio: 'inherit' });
  status = run.status === null ? 1 : run.status;
} finally {
  if (keep) console.log('kept: ' + tmp);
  else fs.rmSync(tmp, { recursive: true, force: true });
}
process.exit(status);
