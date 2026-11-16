// vault.test.mjs — CredentialVault (vault.js): set refusing an empty password, get, has and delete mapping every keyring error as they
// always have, and lookup (mail-assistant ML-036): exactly one of present, absent or error with a code, never the secret.
//
// Run from server/: node --test vault.test.mjs
// Nothing here reaches a keyring, a bus, the network or a credential: every vault is built over a stand-in Entry class that the test
// passes in, never the real @napi-rs/keyring Entry, and test-env.mjs (imported first) names a test-only service and stands a
// refusing module in for the keyring (no-keyring.mjs), so that a vault built without an Entry would be refused and recorded. The last
// two tests check that no vault here reached it and that every service name a vault here used starts with the test-only prefix.
import { TEST_SERVICE, TEST_SERVICE_PREFIX, keyringAttempts } from './test-env.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { CredentialVault } from './vault.js';

const SECRET = 'placeholder-secret-sentinel-4821';
const SVC = `${TEST_SERVICE_PREFIX}svc`;
const ANOTHER = `${TEST_SERVICE_PREFIX}another`;
// Every service name a stand-in Entry was built with, over the whole file.
const servicesSeen = [];

// A stand-in Entry class. `on` maps an operation (new, set, get, delete) to what it does: a function called with the arguments of the
// call, whose return value or throw is the stand-in's answer. `calls` records every operation in order.
function standIn(on = {}) {
  const calls = [];
  class FakeEntry {
    constructor(service, account) {
      servicesSeen.push(service);
      calls.push(['new', service, account]);
      on.new?.(service, account);
    }
    setPassword(password) {
      calls.push(['set', password]);
      return on.set?.(password);
    }
    getPassword() {
      calls.push(['get']);
      return on.get ? on.get() : null;
    }
    deletePassword() {
      calls.push(['delete']);
      return on.delete ? on.delete() : false;
    }
  }
  return { Entry: FakeEntry, calls };
}
const throws = (error) => () => { throw error; };
const withCode = (message, code) => Object.assign(new Error(message), { code });

test('the vault goes by IMAP_VAULT_SERVICE, which the test environment set to a test-only name, unless a service is passed', () => {
  assert.equal(process.env.IMAP_VAULT_SERVICE, TEST_SERVICE);
  assert.notEqual(TEST_SERVICE, 'imap-mail');
  assert.ok(TEST_SERVICE.startsWith(TEST_SERVICE_PREFIX));
  const byEnv = standIn({ get: () => SECRET });
  new CredentialVault({ Entry: byEnv.Entry }).get('Acct');
  assert.deepEqual(byEnv.calls[0], ['new', TEST_SERVICE, 'Acct']);
  const byArgument = standIn({ get: () => SECRET });
  new CredentialVault({ Entry: byArgument.Entry, service: ANOTHER }).get('Acct');
  assert.deepEqual(byArgument.calls[0], ['new', ANOTHER, 'Acct']);
});

test('the methods keep their arguments: set(account, password), get(account), has(account), delete(account), and lookup(account)', () => {
  assert.equal(CredentialVault.prototype.set.length, 2);
  for (const method of ['get', 'has', 'delete', 'lookup']) assert.equal(CredentialVault.prototype[method].length, 1, method);
});

// ── set ──────────────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('set stores the password under the service and the account name', () => {
  const { Entry, calls } = standIn();
  new CredentialVault({ Entry, service: SVC }).set('Acct', SECRET);
  assert.deepEqual(calls, [['new', SVC, 'Acct'], ['set', SECRET]]);
});

test('set refuses an empty password, and touches no entry', () => {
  for (const password of ['', null, undefined, 0, false]) {
    const { Entry, calls } = standIn();
    assert.throws(() => new CredentialVault({ Entry }).set('Acct', password), { message: 'Password must be a non-empty string.' }, JSON.stringify(password) ?? 'undefined');
    assert.deepEqual(calls, [], 'no entry is built and nothing is stored');
  }
});

test('set lets a keyring error through, as it always has', () => {
  const { Entry } = standIn({ set: throws(withCode('store is locked', 'PlatformFailure')) });
  assert.throws(() => new CredentialVault({ Entry }).set('Acct', SECRET), { message: 'store is locked', code: 'PlatformFailure' });
});

// ── get, has, delete: every keyring error is a null or a false, as before ─────────────────────────────────────────────────────
test('get returns the stored password, and null when the keyring has none', () => {
  assert.equal(new CredentialVault({ Entry: standIn({ get: () => SECRET }).Entry }).get('Acct'), SECRET);
  assert.equal(new CredentialVault({ Entry: standIn({ get: () => null }).Entry }).get('Acct'), null);
});

test('get returns null for every error: a throw of the entry, of the read, of a string, or of nothing', () => {
  for (const error of [new Error('no secret service'), withCode('locked', 'PlatformFailure'), 'a thrown string', null, undefined]) {
    assert.equal(new CredentialVault({ Entry: standIn({ get: throws(error) }).Entry }).get('Acct'), null, String(error));
  }
  assert.equal(new CredentialVault({ Entry: standIn({ new: throws(new Error('bad entry')) }).Entry }).get('Acct'), null, 'the Entry constructor throws');
});

test('has is true when get found a password, false when it found none or failed', () => {
  assert.equal(new CredentialVault({ Entry: standIn({ get: () => SECRET }).Entry }).has('Acct'), true);
  assert.equal(new CredentialVault({ Entry: standIn({ get: () => null }).Entry }).has('Acct'), false);
  assert.equal(new CredentialVault({ Entry: standIn({ get: throws(new Error('down')) }).Entry }).has('Acct'), false);
  assert.equal(new CredentialVault({ Entry: standIn({ new: throws(new Error('bad entry')) }).Entry }).has('Acct'), false);
});

test('delete returns what the keyring says, and false for every error', () => {
  assert.equal(new CredentialVault({ Entry: standIn({ delete: () => true }).Entry }).delete('Acct'), true);
  assert.equal(new CredentialVault({ Entry: standIn({ delete: () => false }).Entry }).delete('Acct'), false);
  assert.equal(new CredentialVault({ Entry: standIn({ delete: throws(new Error('down')) }).Entry }).delete('Acct'), false);
  assert.equal(new CredentialVault({ Entry: standIn({ new: throws(new Error('bad entry')) }).Entry }).delete('Acct'), false);
});

// ── lookup ───────────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('lookup: a password the keyring answered with is present', () => {
  const { Entry, calls } = standIn({ get: () => SECRET });
  assert.deepEqual(new CredentialVault({ Entry, service: SVC }).lookup('Acct'), { state: 'present' });
  assert.deepEqual(calls, [['new', SVC, 'Acct'], ['get']], 'it reads, and changes nothing');
});

test('lookup: an empty string the keyring answered with is still an entry, so present', () => {
  assert.deepEqual(new CredentialVault({ Entry: standIn({ get: () => '' }).Entry }).lookup('Acct'), { state: 'present' });
});

test('lookup: a keyring that answered with no entry, null or nothing and no throw, is absent', () => {
  assert.deepEqual(new CredentialVault({ Entry: standIn({ get: () => null }).Entry }).lookup('Acct'), { state: 'absent' });
  assert.deepEqual(new CredentialVault({ Entry: standIn({ get: () => undefined }).Entry }).lookup('Acct'), { state: 'absent' });
});

test('lookup: any throw is an error with the error\'s code, where get says null and has says false', () => {
  const vault = new CredentialVault({ Entry: standIn({ get: throws(withCode('no secret service on the bus', 'PlatformFailure')) }).Entry });
  assert.deepEqual(vault.lookup('Acct'), { state: 'error', code: 'PlatformFailure' });
  assert.equal(vault.get('Acct'), null, 'get cannot tell it from absent');
  assert.equal(vault.has('Acct'), false, 'nor can has');
});

test('lookup: an error with no code gives its name, and an error that is neither gives Error', () => {
  const named = (name) => Object.assign(new Error('x'), { name });
  const code = (error) => new CredentialVault({ Entry: standIn({ get: throws(error) }).Entry }).lookup('Acct').code;
  assert.equal(code(new TypeError('x')), 'TypeError');
  assert.equal(code(named('NoStorageAccess')), 'NoStorageAccess');
  assert.equal(code(Object.assign(new Error('x'), { code: '' })), 'Error', 'an empty code is no code, and the name of a plain Error is Error');
  assert.equal(code(Object.assign(new TypeError('x'), { code: 5 })), 'TypeError', 'a code that is not a string is no code');
  assert.equal(code(Object.assign(new TypeError('x'), { code: 'ERR_X' })), 'ERR_X', 'the code wins over the name');
  for (const thrown of ['a thrown string', null, undefined, 42, {}, []]) assert.equal(code(thrown), 'Error', JSON.stringify(thrown) ?? 'undefined');
});

test('lookup never throws, even when reading the error throws', () => {
  const hostile = { get code() { throw new Error('getter'); }, get name() { throw new Error('getter'); } };
  assert.deepEqual(new CredentialVault({ Entry: standIn({ get: throws(hostile) }).Entry }).lookup('Acct'), { state: 'error', code: 'Error' });
  assert.deepEqual(new CredentialVault({ Entry: standIn({ new: throws(withCode('bad entry', 'InvalidArgument')) }).Entry }).lookup('Acct'), { state: 'error', code: 'InvalidArgument' }, 'the Entry constructor throws');
});

test('lookup: an answer that is neither a string nor nothing is an error, not absent and not present', () => {
  for (const answer of [5, true, {}, [SECRET], Buffer.from(SECRET)]) {
    const result = new CredentialVault({ Entry: standIn({ get: () => answer }).Entry }).lookup('Acct');
    assert.deepEqual(result, { state: 'error', code: 'UnexpectedAnswer' });
    assert.equal(JSON.stringify(result).includes(SECRET), false);
  }
});

test('lookup never returns the secret, and never the error\'s message', () => {
  const present = new CredentialVault({ Entry: standIn({ get: () => SECRET }).Entry }).lookup('Acct');
  assert.deepEqual(Object.keys(present), ['state']);
  assert.equal(JSON.stringify(present).includes(SECRET), false);
  const failed = new CredentialVault({ Entry: standIn({ get: throws(withCode(`the store said ${SECRET}`, 'PlatformFailure')) }).Entry }).lookup('Acct');
  assert.deepEqual(Object.keys(failed).sort(), ['code', 'state']);
  assert.equal(JSON.stringify(failed).includes(SECRET), false);
  assert.equal(JSON.stringify(failed).includes('the store said'), false);
});

test('lookup writes nothing to stdout or stderr', () => {
  const written = [];
  const out = process.stdout.write;
  const err = process.stderr.write;
  process.stdout.write = (chunk) => { written.push(String(chunk)); return true; };
  process.stderr.write = (chunk) => { written.push(String(chunk)); return true; };
  try {
    new CredentialVault({ Entry: standIn({ get: () => SECRET }).Entry }).lookup('Acct');
    new CredentialVault({ Entry: standIn({ get: throws(withCode(`the store said ${SECRET}`, 'PlatformFailure')) }).Entry }).lookup('Acct');
  } finally {
    process.stdout.write = out;
    process.stderr.write = err;
  }
  assert.deepEqual(written, []);
});

// ── the two checks that need the whole file to have run: these must stay the last tests ─────────────────────────────────────────
test('every service name a vault in this file was given starts with the test-only prefix, the default included', () => {
  assert.ok(servicesSeen.length > 20, `the stand-in Entry was built ${servicesSeen.length} times`);
  assert.deepEqual(servicesSeen.filter((service) => !service.startsWith(TEST_SERVICE_PREFIX)), []);
  assert.ok(servicesSeen.includes(TEST_SERVICE), 'the default service, taken from IMAP_VAULT_SERVICE, was used');
});

test('no vault in this file reached the real keyring: test-env.mjs refuses and records every such call, and the record is empty', () => {
  assert.deepEqual(keyringAttempts, []);
});
