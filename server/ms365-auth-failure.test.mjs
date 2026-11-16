// ms365-auth-failure.test.mjs — the failure paths of ms365-auth.js (mail-assistant ML-036 item 3): getAccessToken when the silent
// refresh is refused (it becomes Ms365AuthRequiredError, and says nothing of why), and the token-cache plugin when the cache file
// cannot be read (the cache starts empty) or cannot be written (swallowed: the tokens just do not persist).
//
// Run from server/: node --test ms365-auth-failure.test.mjs
// Nothing here reaches Microsoft, a token cache of his or a credential: the MSAL application of each Ms365Auth is a stand-in, the
// cache plugin is driven with a stand-in token cache, and every cache file is in a directory made for the test under the test-only
// HOME that test-env.mjs (imported first) made.
import { TEST_HOME } from './test-env.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, writeFileSync, readFileSync, existsSync, statSync, chmodSync } from 'node:fs';
import path from 'node:path';
import { Ms365Auth, Ms365AuthRequiredError, GRAPH_SCOPES } from './ms365-auth.js';

const CLIENT = '00000000-0000-0000-0000-000000000000';
const BOX = 'box@example.invalid';
const LEAK = 'refresh-token-sentinel-7314';
const account = (extra = {}) => ({ name: 'Test', user: BOX, authType: 'oauth2', clientId: CLIENT, tenantId: 'common', ...extra });

// ── getAccessToken when the silent refresh is refused ────────────────────────────────────────────────────────────────────────
// A stand-in MSAL application whose cache holds BOX and whose silent refresh does what `refresh` says; `asked` records each request.
function authWhoseRefresh(refresh) {
  const asked = [];
  const auth = new Ms365Auth(path.join(TEST_HOME, 'never-opened-cache.json'));
  auth.apps.set(`common:${CLIENT}`, {
    getTokenCache: () => ({ getAllAccounts: async () => [{ username: BOX, homeAccountId: `${BOX}.tid` }] }),
    acquireTokenSilent: async (request) => {
      asked.push(request);
      return refresh(request);
    },
  });
  return { auth, asked };
}

test('getAccessToken: a refused silent refresh becomes Ms365AuthRequiredError, naming the account and the ms365_login tool', async () => {
  const { auth, asked } = authWhoseRefresh(async () => { throw new Error(`invalid_grant: ${LEAK}`); });
  const error = await auth.getAccessToken(account()).catch((e) => e);
  assert.ok(error instanceof Ms365AuthRequiredError, String(error));
  assert.equal(error.name, 'Ms365AuthRequiredError');
  assert.equal(error.accountName, 'Test');
  assert.match(error.message, /Microsoft 365 account "Test" is not signed in\./);
  assert.match(error.message, /ms365_login/);
  assert.equal(asked.length, 1, 'the refresh was asked once, and not retried');
});

test('getAccessToken: the error says nothing of why the refresh was refused', async () => {
  const { auth } = authWhoseRefresh(async () => { throw Object.assign(new Error(`invalid_grant: ${LEAK}`), { errorCode: 'invalid_grant', stack: `at ${LEAK}` }); });
  const error = await auth.getAccessToken(account()).catch((e) => e);
  assert.equal(error.message.includes(LEAK), false);
  assert.equal(String(error.stack).includes(LEAK), false);
  assert.equal('cause' in error, false);
});

test('getAccessToken: whatever the refresh throws or returns that is no token, a string, nothing, a null, is the same error', async () => {
  const refusals = [
    async () => { throw 'a thrown string'; },
    async () => { throw undefined; },
    async () => { throw Object.assign(new Error('interaction required'), { name: 'InteractionRequiredAuthError', errorCode: 'interaction_required' }); },
    async () => Promise.reject(new TypeError('network down')),
    async () => null,
  ];
  for (const refusal of refusals) {
    const { auth } = authWhoseRefresh(refusal);
    await assert.rejects(auth.getAccessToken(account()), Ms365AuthRequiredError);
  }
});

test('getAccessToken: a refused refresh for the Graph scopes is the same error, and the scopes reach the refresh as asked', async () => {
  const { auth, asked } = authWhoseRefresh(async () => { throw new Error('consent_required'); });
  await assert.rejects(auth.getAccessToken(account(), GRAPH_SCOPES), Ms365AuthRequiredError);
  assert.deepEqual(asked.map((request) => request.scopes), [GRAPH_SCOPES]);
  assert.equal(asked[0].account.username, BOX);
});

test('getAccessToken: a refresh that is granted returns its access token, so the refusal above is the refusal and not every path', async () => {
  const { auth } = authWhoseRefresh(async () => ({ accessToken: 'placeholder-access-token' }));
  assert.equal(await auth.getAccessToken(account()), 'placeholder-access-token');
});

// ── the token-cache plugin ───────────────────────────────────────────────────────────────────────────────────────────────────
const tempDir = () => mkdtempSync(path.join(TEST_HOME, 'cache-'));
// A stand-in for MSAL's token cache: `deserialize` records what it was given, `serialize` answers `serialized` (or throws).
function tokenCache({ serialized = '{"placeholder":"cache"}', deserializeThrows = false, serializeThrows = false } = {}) {
  const deserialized = [];
  return {
    deserialized,
    deserialize: (text) => {
      deserialized.push(text);
      if (deserializeThrows) throw new Error('corrupt cache');
    },
    serialize: () => {
      if (serializeThrows) throw new Error('cannot serialize');
      return serialized;
    },
  };
}
const pluginFor = (file) => new Ms365Auth(file)._cachePlugin();
const mode = (p) => statSync(p).mode & 0o777;

test('cache plugin, read: a cache file that is there is deserialized', async () => {
  const dir = tempDir();
  const file = path.join(dir, 'cache.json');
  writeFileSync(file, '{"AccessToken":{}}');
  const cache = tokenCache();
  await pluginFor(file).beforeCacheAccess({ tokenCache: cache });
  assert.deepEqual(cache.deserialized, ['{"AccessToken":{}}']);
});

test('cache plugin, read: no cache file means an empty cache, and no error', async () => {
  const cache = tokenCache();
  await pluginFor(path.join(tempDir(), 'absent.json')).beforeCacheAccess({ tokenCache: cache });
  assert.deepEqual(cache.deserialized, []);
});

test('cache plugin, read: a cache file that cannot be read is read as empty: no error, nothing deserialized', async () => {
  const dir = tempDir();
  const file = path.join(dir, 'cache.json');
  mkdirSync(file); // a directory where the file should be: existsSync is true, readFileSync throws EISDIR, as root or not
  const cache = tokenCache();
  await assert.doesNotReject(pluginFor(file).beforeCacheAccess({ tokenCache: cache }));
  assert.deepEqual(cache.deserialized, []);
});

test('cache plugin, read: a cache file with no read permission is read as empty (skipped when this process can read it anyway)', async (t) => {
  const dir = tempDir();
  const file = path.join(dir, 'cache.json');
  writeFileSync(file, '{"AccessToken":{}}');
  chmodSync(file, 0o000);
  let readable = true;
  try { readFileSync(file); } catch { readable = false; }
  if (readable) return t.skip('this process reads a mode 000 file (root)');
  const cache = tokenCache();
  await assert.doesNotReject(pluginFor(file).beforeCacheAccess({ tokenCache: cache }));
  assert.deepEqual(cache.deserialized, []);
});

test('cache plugin, read: a cache file whose content cannot be deserialized is read as empty, and no error', async () => {
  const dir = tempDir();
  const file = path.join(dir, 'cache.json');
  writeFileSync(file, 'not a cache');
  const cache = tokenCache({ deserializeThrows: true });
  await assert.doesNotReject(pluginFor(file).beforeCacheAccess({ tokenCache: cache }));
  assert.deepEqual(cache.deserialized, ['not a cache'], 'it was tried, and its failure swallowed');
});

test('cache plugin, write: a changed cache is written, the file for the owner only (0600) in a directory for the owner only (0700)', async () => {
  const dir = path.join(tempDir(), 'nested', 'imap-mail');
  const file = path.join(dir, 'cache.json');
  await pluginFor(file).afterCacheAccess({ tokenCache: tokenCache({ serialized: '{"RefreshToken":{}}' }), cacheHasChanged: true });
  assert.equal(readFileSync(file, 'utf8'), '{"RefreshToken":{}}');
  assert.equal(mode(file), 0o600);
  assert.equal(mode(dir), 0o700);
});

test('cache plugin, write: an existing cache file of wider mode is narrowed to 0600', async () => {
  const dir = tempDir();
  const file = path.join(dir, 'cache.json');
  writeFileSync(file, 'old', { mode: 0o644 });
  chmodSync(file, 0o644);
  await pluginFor(file).afterCacheAccess({ tokenCache: tokenCache({ serialized: 'new' }), cacheHasChanged: true });
  assert.equal(readFileSync(file, 'utf8'), 'new');
  assert.equal(mode(file), 0o600);
});

test('cache plugin, write: an unchanged cache writes nothing, not even its directory', async () => {
  const dir = path.join(tempDir(), 'not-made');
  const file = path.join(dir, 'cache.json');
  await pluginFor(file).afterCacheAccess({ tokenCache: tokenCache(), cacheHasChanged: false });
  assert.equal(existsSync(dir), false);
});

test('cache plugin, write: a write that fails is swallowed: the tokens just do not persist', async () => {
  const root = tempDir();
  // the directory of the cache file is a file: mkdirSync fails
  const notADir = path.join(root, 'a-file');
  writeFileSync(notADir, 'untouched');
  await assert.doesNotReject(pluginFor(path.join(notADir, 'cache.json')).afterCacheAccess({ tokenCache: tokenCache(), cacheHasChanged: true }));
  assert.equal(readFileSync(notADir, 'utf8'), 'untouched');
  // the cache file is a directory: writeFileSync fails
  const asDir = path.join(root, 'cache-as-dir');
  mkdirSync(asDir);
  await assert.doesNotReject(pluginFor(asDir).afterCacheAccess({ tokenCache: tokenCache(), cacheHasChanged: true }));
  assert.equal(statSync(asDir).isDirectory(), true);
  // the cache cannot be serialized
  const file = path.join(root, 'serialize-fails', 'cache.json');
  await assert.doesNotReject(pluginFor(file).afterCacheAccess({ tokenCache: tokenCache({ serializeThrows: true }), cacheHasChanged: true }));
  assert.equal(existsSync(file), false, 'nothing was written');
});
