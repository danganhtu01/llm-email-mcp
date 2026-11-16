// no-keyring.mjs — imported FIRST by every test file that can reach vault.js (test-env.mjs imports it, and so does a test file that
// does not use test-env.mjs). Not a test itself: the Dockerfile's glob is '*.test.mjs'.
//
// It puts a refusing stand-in where the real @napi-rs/keyring module would be, so that no test, whatever it constructs and whatever
// its own assertions or guards do, can open a real keyring Entry, or even load the native binding.
//
// How: Node caches a CommonJS module under its resolved file name, and vault.js's `import { Entry } from '@napi-rs/keyring'` is
// served from that cache. While it links the import graph, before this file runs, Node has already put a not-yet-loaded module
// for the package in the cache (found on corsair, 2026-11-16: the cache entry exists, with loaded false, by the time this file
// evaluates). This file marks that module loaded and gives it exports of its own before vault.js is evaluated, so the package's
// index.js, which loads the native binding, never runs. If the cache holds a module that is already loaded, the real one got in
// first and this file throws.
//
// Every refused call is thrown and also recorded in keyringAttempts (service and account names only, never a password), because
// vault.js's get, has, lookup and delete catch what an Entry throws: the throw alone would be invisible to a test. A file that
// leaves a record behind fails at exit (the 'exit' handler below sets the exit code to 1); vault.test.mjs and
// keyring-guard.test.mjs also assert the record empty, and keyring-guard.test.mjs proves the stand-in is the one a test sees.
import Module, { createRequire } from 'node:module';

export const keyringAttempts = [];

function refuse(what, args) {
  keyringAttempts.push({ what, args: args.map((arg) => String(arg)) });
  throw Object.assign(new Error(`no-keyring: a test tried to use the real keyring (${what})`), { code: 'TestKeyringRefused' });
}

export class RefusedEntry {
  constructor(...args) {
    refuse('Entry', args);
  }
}

const require = createRequire(import.meta.url);
const file = require.resolve('@napi-rs/keyring');
const cached = require.cache[file];
if (cached?.loaded) {
  throw new Error('no-keyring: the real @napi-rs/keyring was loaded before the guard; import no-keyring.mjs or test-env.mjs first');
}
const standIn = cached ?? new Module(file);
standIn.filename = file;
standIn.loaded = true;
standIn.exports = {
  Entry: RefusedEntry,
  AsyncEntry: RefusedEntry,
  findCredentials: (...args) => refuse('findCredentials', args),
  findCredentialsAsync: (...args) => refuse('findCredentialsAsync', args),
};
require.cache[file] = standIn;

process.on('exit', () => {
  if (keyringAttempts.length === 0) return;
  process.stderr.write(`no-keyring: ${keyringAttempts.length} call(s) of a test reached the real keyring, the first: ${keyringAttempts[0].what}(${keyringAttempts[0].args.join(', ')})\n`);
  process.exitCode = 1;
});
