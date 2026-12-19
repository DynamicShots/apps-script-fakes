'use strict';
// The package must stand alone: no reference to the project it was extracted from, no file outside the folder, no dependency.
const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const files = [];
(function walk(d) {
  for (const e of fs.readdirSync(d, { withFileTypes: true })) {
    if (e.name === 'node_modules' || e.name === '.git') continue;
    const p = path.join(d, e.name); e.isDirectory() ? walk(p) : files.push(p);
  }
})(root);
const text = (f) => fs.readFileSync(f, 'utf8');
const rel = (f) => path.relative(root, f).replace(/\\/g, '/');

test('no file mentions the originating project, its people, its business, its paths or its private data', () => {
  const forbidden = [/ds-?bos/i, /dynamic\s*shots/i, /founder/i, /wedding/i, /photograph/i, /_KNOWLEDGE_PRIVATE/, /\bdocs\/knowledge\b/, /tests\/harness/, /__HARNESS__/, /\bKolkata\b(?![\s\S]{0,0}x)/,
    /C:\\Users\\/i, /\/Users\/[a-z]/i, /AKIA[0-9A-Z]{12}/, /-----BEGIN [A-Z ]*PRIVATE KEY/, /\bpassword\s*[:=]\s*['"][^'"]+['"]/i];
  const found = [];
  for (const f of files) {
    if (rel(f) === 'test/independence.test.js') continue;
    for (const re of forbidden) {
      const t = text(f);
      // "Asia/Kolkata" is allowed in tests and docs as an example time zone; nothing else about it is.
      // The publisher's GitHub account name may appear only where a publisher belongs: package.json (repository links) and LICENSE (copyright line).
      let u = t.replace(/Asia\/Kolkata/g, '').replace(/github\.com\/DynamicShots\/apps-script-fakes/g, ''); // the repository's own URL is fine anywhere
      if (rel(f) === 'package.json' || rel(f) === 'LICENSE') u = u.replace(/DynamicShots/g, '');
      const m = u.match(re); if (m) found.push(rel(f) + ': ' + re + ' -> ' + m[0]);
    }
  }
  assert.deepStrictEqual(found, []);
});

test('library code requires only Node built-ins and the package itself', () => {
  const builtin = new Set(['fs', 'path', 'vm', 'crypto', 'os', 'node:test', 'node:assert']);
  for (const f of files.filter((x) => /\.js$/.test(x) && !rel(x).startsWith('test/') && !rel(x).startsWith('examples/'))) {
    const t = text(f).replace(/^\s*\*.*$/gm, ''); const re = /require\(\s*['"]([^'"]+)['"]\s*\)/g; let m;
    while ((m = re.exec(t))) assert.ok(builtin.has(m[1]) || /^\.\.?\//.test(m[1]) && path.resolve(path.dirname(f), m[1]).startsWith(root), rel(f) + ' requires ' + m[1]);
  }
  for (const f of files.filter((x) => /^test\//.test(rel(x)))) {
    const t = text(f).replace(/^\s*\*.*$/gm, ''); const re = /require\(\s*['"]([^'"]+)['"]\s*\)/g; let m;
    while ((m = re.exec(t))) assert.ok(builtin.has(m[1]) || m[1] === '..', rel(f) + ' requires ' + m[1]);
  }
  // The example behaves like an outside project: it reaches the package by its NAME only, never by a relative path into the package.
  const exampleOk = new Set(['fs', 'path', 'os', 'child_process', 'node:test', 'node:assert', 'apps-script-fakes']);
  for (const f of files.filter((x) => /^examples\/.*\.js$/.test(rel(x)))) {
    const t = text(f).replace(/^\s*\*.*$/gm, ''); const re = /require\(\s*['"]([^'"]+)['"]\s*\)/g; let m;
    while ((m = re.exec(t))) assert.ok(exampleOk.has(m[1]), rel(f) + ' requires ' + m[1]);
  }
});

test('examples are not shipped, and the package does not need them', () => {
  const pkg = JSON.parse(text(path.join(root, 'package.json')));
  assert.ok(!pkg.files.some((f) => /^examples/.test(f)));
});

test('package.json has no dependencies, is not publishable by accident, and ships only the intended files', () => {
  const pkg = JSON.parse(text(path.join(root, 'package.json')));
  assert.deepStrictEqual(pkg.dependencies || {}, {}); assert.deepStrictEqual(pkg.devDependencies || {}, {});
  // private stays true until an npm release is separately approved; the licence must match the LICENSE file.
  assert.strictEqual(pkg.private, true); assert.strictEqual(pkg.license, 'MIT'); assert.match(pkg.name, /^[a-z0-9-]+$/);
  const lic = text(path.join(root, 'LICENSE'));
  assert.match(lic, /^MIT License\n\nCopyright \(c\) \d{4} \S/); assert.ok(lic.includes('Copyright (c) 2026 ' + pkg.author + '\n'), 'LICENSE holder matches package.json author');
  for (const f of pkg.files) assert.ok(fs.existsSync(path.join(root, f)), 'listed in files but missing: ' + f);
});

test('the library never reads outside its folder at load time (only the one fakes file and the files you ask for)', () => {
  const src = text(path.join(root, 'index.js'));
  assert.ok(!/\.\.\/\.\.\//.test(src), 'no parent-directory climbing'); assert.ok(!/process\.env/.test(src)); assert.ok(!/child_process|https?:\/\/|require\(['"]net['"]\)/.test(src));
});
