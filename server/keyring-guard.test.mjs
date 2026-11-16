// keyring-guard.test.mjs — the guard that keeps every test of this repository off the real keyring (mail-assistant ML-036 repair, the
// security seat's Low): no-keyring.mjs stands a refusing module in for @napi-rs/keyring, and the source of every test file is
// checked for a CredentialVault built without a stand-in Entry, a test file that imports the real keyring, and a test file that
// loads vault.js, imap-client.js or index.js before the guard.
//
// Run from server/: node --test keyring-guard.test.mjs
// Nothing here reaches a keyring, a bus, the network or a credential. This file builds one vault without an Entry on purpose, to
// show that the refusing stand-in catches it, and imports the keyring module to show that it is the stand-in; so it is not among
// the files whose source is scanned (the run-time guard still covers it).
import { TEST_SERVICE, TEST_SERVICE_PREFIX, keyringAttempts, RefusedEntry } from './test-env.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { Entry } from '@napi-rs/keyring';
import { CredentialVault } from './vault.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const SELF = path.basename(fileURLToPath(import.meta.url));
const testFiles = readdirSync(here).filter((name) => name.endsWith('.test.mjs') && name !== SELF).sort();
const sourceOf = (name) => readFileSync(path.join(here, name), 'utf8').replace(/^\s*\/\/.*$/gm, '');

// The text between the parentheses of every `new <name>(...)` in `source`; it throws if one is not closed.
function argumentsOfConstructions(source, name) {
  const open = `new ${name}(`;
  const found = [];
  for (let at = source.indexOf(open); at !== -1; at = source.indexOf(open, at + 1)) {
    let depth = 1;
    let i = at + open.length;
    for (; i < source.length && depth > 0; i += 1) {
      if (source[i] === '(') depth += 1;
      else if (source[i] === ')') depth -= 1;
    }
    if (depth !== 0) throw new Error(`an unclosed new ${name}( at offset ${at}`);
    found.push(source.slice(at + open.length, i - 1));
  }
  return found;
}
const handsOverAnEntry = (argumentText) => /\bEntry\b/.test(argumentText);

test('the keyring module a test file sees is test-env\'s refusing one: its Entry is refused and recorded, never built', () => {
  assert.equal(Entry, RefusedEntry, 'the real Entry is not the one imported, so none is constructed below');
  assert.throws(() => new Entry(TEST_SERVICE, 'Acct'), { code: 'TestKeyringRefused' });
  assert.deepEqual(keyringAttempts.map((attempt) => [attempt.what, ...attempt.args]), [['Entry', TEST_SERVICE, 'Acct']]);
  keyringAttempts.length = 0;
});

test('a vault built with no Entry reaches only that refusing Entry, under the test-only service, and its throw cannot pass for an absent entry', () => {
  assert.equal(Entry, RefusedEntry, 'the real Entry is not the one a vault would take, so none is used below');
  const vault = new CredentialVault();
  assert.deepEqual(vault.lookup('Acct'), { state: 'error', code: 'TestKeyringRefused' });
  assert.equal(vault.get('Acct'), null, 'get swallows the throw, as it always has');
  assert.equal(vault.has('Acct'), false, 'so does has');
  assert.deepEqual(keyringAttempts.map((attempt) => [attempt.what, ...attempt.args]), [
    ['Entry', TEST_SERVICE, 'Acct'],
    ['Entry', TEST_SERVICE, 'Acct'],
    ['Entry', TEST_SERVICE, 'Acct'],
  ], 'the record is what shows it, and every attempt used the test-only service');
  assert.ok(TEST_SERVICE.startsWith(TEST_SERVICE_PREFIX));
  keyringAttempts.length = 0;
});

test('the scan of a source for a vault built without an Entry finds one, and does not trip on nested parentheses', () => {
  assert.deepEqual(argumentsOfConstructions('x = new CredentialVault()', 'CredentialVault'), ['']);
  const nested = 'a(new CredentialVault({ Entry: standIn({ get: throws(new Error("x")) }).Entry }).get("A"), 1); new CredentialVault({ service: "s" })';
  const found = argumentsOfConstructions(nested, 'CredentialVault');
  assert.equal(found.length, 2);
  assert.deepEqual(found.map(handsOverAnEntry), [true, false]);
  assert.equal(handsOverAnEntry(''), false);
  assert.equal(handsOverAnEntry('{ service: SVC }'), false);
  assert.equal(handsOverAnEntry('{ Entry }'), true);
  assert.throws(() => argumentsOfConstructions('new CredentialVault({ Entry', 'CredentialVault'), /unclosed/);
});

test('no test file builds a CredentialVault without handing it an Entry', () => {
  assert.ok(testFiles.includes('vault.test.mjs'), `the test files found: ${testFiles.join(', ')}`);
  let seen = 0;
  const without = [];
  for (const name of testFiles) {
    for (const argumentText of argumentsOfConstructions(sourceOf(name), 'CredentialVault')) {
      seen += 1;
      if (!handsOverAnEntry(argumentText)) without.push(`${name}: new CredentialVault(${argumentText})`);
    }
  }
  assert.ok(seen >= 25, `the scan found only ${seen} vaults, so it is not looking at vault.test.mjs`);
  assert.deepEqual(without, []);
});

test('no test file imports the real @napi-rs/keyring', () => {
  const importing = testFiles.filter((name) => /(?:from\s+|import\s*\(\s*|require\s*\(\s*)['"]@napi-rs\/keyring/.test(sourceOf(name)));
  assert.deepEqual(importing, []);
});

test('a test file that loads vault.js, imap-client.js or index.js imports test-env.mjs or no-keyring.mjs before it', () => {
  let loading = 0;
  const late = [];
  for (const name of testFiles) {
    const source = sourceOf(name);
    const moduleAt = source.search(/^import\s[^\n]*from\s+['"]\.\/(?:vault|imap-client|index)\.js['"]/m);
    if (moduleAt === -1) continue;
    loading += 1;
    const guardAt = source.search(/^import\s[^\n]*['"]\.\/(?:test-env|no-keyring)\.mjs['"]/m);
    if (guardAt === -1 || guardAt > moduleAt) late.push(name);
  }
  assert.ok(loading >= 3, `only ${loading} test files load one of those modules`);
  assert.deepEqual(late, []);
});

// A child process that imports the guard, checks the keyring module it sees is the refusing one (exit 3 if not, before it builds
// anything), then builds an Entry as a test file that forgot to inject one would, and ends. It is given only PATH, HOME and the
// test variables, and no session bus.
function runProbe(body) {
  const code = [
    "import { RefusedEntry, keyringAttempts } from './no-keyring.mjs';",
    "import { Entry } from '@napi-rs/keyring';",
    'if (Entry !== RefusedEntry) process.exit(3);',
    body,
  ].join('\n');
  return spawnSync(process.execPath, ['--input-type=module', '-e', code], {
    cwd: here,
    env: { PATH: process.env.PATH, HOME: process.env.HOME, IMAP_VAULT_SERVICE: TEST_SERVICE },
    encoding: 'utf8',
    timeout: 30000,
  });
}

test('a test file that leaves a refused keyring call behind fails at exit, with the call named on stderr, and one that made none exits 0', () => {
  const service = `${TEST_SERVICE_PREFIX}probe`;
  const made = runProbe(`try { new Entry('${service}', 'Acct'); } catch (e) { if (e.code !== 'TestKeyringRefused') process.exit(4); }\nif (keyringAttempts.length !== 1) process.exit(5);`);
  assert.equal(made.error, undefined);
  assert.equal(made.status, 1, `stderr: ${made.stderr}`);
  assert.match(made.stderr, new RegExp(`no-keyring: 1 call\\(s\\) of a test reached the real keyring, the first: Entry\\(${service}, Acct\\)`));
  const none = runProbe('if (keyringAttempts.length !== 0) process.exit(5);');
  assert.equal(none.error, undefined);
  assert.equal(none.status, 0, `stderr: ${none.stderr}`);
  assert.doesNotMatch(none.stderr, /no-keyring:/);
});

test('nothing in this file reached the real keyring beyond what the two guard tests above provoked and cleared', () => {
  assert.deepEqual(keyringAttempts, []);
});
