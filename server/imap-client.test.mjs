// imap-client.test.mjs — mark_read_graph (ImapManager.graphMarkRead) and the optional per-account `signInUser` (mail-assistant ML-033
// Low y): Graph's /me is the signed-in identity's own mailbox, so an account that signs in as another identity than its mailbox is
// refused, before any token or network call.
//
// Run from server/: node --test imap-client.test.mjs
// Nothing here reaches Microsoft, a mail server, a token cache or a credential: the Ms365Auth and the vault are stand-ins, and
// the global fetch is replaced by a recorder for each test and put back after it. The keyring is stood in for first (no-keyring.mjs),
// so that an ImapManager given no vault could not reach a real one.
import './no-keyring.mjs';
import { test, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { ImapManager } from './imap-client.js';

const CLIENT = '00000000-0000-0000-0000-000000000000';
const BOX = 'box@example.invalid';
const OWNER = 'owner@example.invalid';
const account = (extra = {}) => ({ name: 'Test', user: BOX, authType: 'oauth2', clientId: CLIENT, tenantId: 'common', ...extra });

const realFetch = globalThis.fetch;
afterEach(() => { globalThis.fetch = realFetch; });

// An ImapManager over `acct` whose Ms365Auth hands out a placeholder token and whose vault is empty; `calls` records each token
// request and each fetch (its URL and method), so a test can see that a refused call made none.
function managerFor(acct) {
  const calls = [];
  const ms365 = { getAccessToken: async (a) => { calls.push(`token:${a.name}`); return 'placeholder-token'; } };
  globalThis.fetch = async (url, init) => { calls.push(`fetch:${init?.method} ${url}`); return { ok: true, status: 200, text: async () => '' }; };
  return { manager: new ImapManager([acct], ms365, {}), calls };
}

test('an account without signInUser marks read through Graph /me, as before', async () => {
  const { manager, calls } = managerFor(account());
  const r = await manager.graphMarkRead('Test', ['AAMkAG1'], true);
  assert.equal(r.ok, true);
  assert.equal(r.updated, 1);
  assert.deepEqual(calls, ['token:Test', 'fetch:PATCH https://graph.microsoft.com/v1.0/me/messages/AAMkAG1']);
});

test('an account whose signInUser is another identity than its user is refused before any token or network call', async () => {
  const { manager, calls } = managerFor(account({ signInUser: OWNER }));
  await assert.rejects(
    manager.graphMarkRead('Test', ['AAMkAG1'], true),
    { message: `mark_read_graph: this account signs in as ${OWNER}, not its mailbox ${BOX}; Graph /me would act on the wrong mailbox` }
  );
  assert.deepEqual(calls, [], 'no token request and no fetch');
});

test('a padded signInUser is refused as its trimmed value, and one that is only the user in another case or padding is not', async () => {
  const padded = managerFor(account({ signInUser: `  ${OWNER}\t` }));
  await assert.rejects(padded.manager.graphMarkRead('Test', ['AAMkAG1'], true), { message: new RegExp(`signs in as ${OWNER}, not`) });
  assert.deepEqual(padded.calls, []);
  for (const signInUser of ['BOX@Example.INVALID', ` ${BOX} `]) {
    const { manager, calls } = managerFor(account({ signInUser }));
    assert.equal((await manager.graphMarkRead('Test', ['AAMkAG1'], true)).updated, 1, JSON.stringify(signInUser));
    assert.equal(calls.length, 2, JSON.stringify(signInUser));
  }
});

test('an empty, blank or non-string signInUser is not set: Graph is not refused', async () => {
  for (const signInUser of ['', '   ', '\t\n', undefined, null, 5, {}]) {
    const { manager, calls } = managerFor(account({ signInUser }));
    assert.equal((await manager.graphMarkRead('Test', ['AAMkAG1'], false)).updated, 1, JSON.stringify(signInUser) ?? 'undefined');
    assert.equal(calls.length, 2, JSON.stringify(signInUser) ?? 'undefined');
  }
});
