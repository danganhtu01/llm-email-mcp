// ms365-auth.test.mjs — the optional per-account `signInUser`: the username the Microsoft 365 sign-in is cached under, when it is not
// the mailbox's own address (an alias or a shared mailbox; mail-assistant ML-033 item i), and its Lows x (login_accounts), y (the
// Graph refusal's rule) and z (a padded or blank value); and, at the end, that one account has one device login at a time (Low hh).
//
// Run from server/: node --test ms365-auth.test.mjs
// Nothing here reaches Microsoft, a mail server, a token cache or a credential: the MSAL application of each Ms365Auth is a stand-in that
// answers from a list of cached usernames given by the test, and the cache file named below is never opened.
import { test, mock } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { Ms365Auth, Ms365AuthRequiredError, signInUserOf, loginEntry, loginInstructions, graphMailboxRefusal } from './ms365-auth.js';

const CLIENT = '00000000-0000-0000-0000-000000000000';
const BOX = 'box@example.invalid';
const OWNER = 'owner@example.invalid';

// A stand-in for the MSAL application: the cache lists `usernames`, and a silent refresh answers with a placeholder token that names
// the cached account it was asked for. `asked` records every account the refresh was asked for.
function stubApp(usernames) {
  const asked = [];
  return {
    asked,
    getTokenCache: () => ({ getAllAccounts: async () => usernames.map((username) => ({ username, homeAccountId: `${username}.tid` })) }),
    acquireTokenSilent: async ({ account }) => {
      asked.push(account.username);
      return { accessToken: `placeholder-token-for-${account.username}` };
    },
    acquireTokenByDeviceCode: async ({ deviceCodeCallback }) => {
      deviceCodeCallback({ userCode: 'PLACEHOLDER', verificationUri: 'https://example.invalid/devicelogin', expiresIn: 900, message: 'placeholder' });
      return {};
    },
  };
}
// An Ms365Auth whose application (the one its own key would build) is the stand-in.
function authHolding(...usernames) {
  const auth = new Ms365Auth('/nonexistent/ms365-token-cache.json');
  const app = stubApp(usernames);
  auth.apps.set(`common:${CLIENT}`, app);
  return { auth, app };
}
const account = (extra = {}) => ({ name: 'Test', user: BOX, authType: 'oauth2', clientId: CLIENT, tenantId: 'common', ...extra });

test('an account without signInUser finds the sign-in cached under its user, as before', async () => {
  const { auth, app } = authHolding('other@example.invalid', BOX);
  assert.equal(await auth.getAccessToken(account()), `placeholder-token-for-${BOX}`);
  assert.deepEqual(app.asked, [BOX]);
  assert.equal(signInUserOf(account()), BOX);
});

test('an account without signInUser does not find a cache that holds only another identity', async () => {
  const { auth, app } = authHolding(OWNER);
  await assert.rejects(auth.getAccessToken(account()), Ms365AuthRequiredError);
  assert.deepEqual(app.asked, []);
});

test('an account with signInUser finds the sign-in cached under that identity', async () => {
  const { auth, app } = authHolding(OWNER);
  assert.equal(await auth.getAccessToken(account({ signInUser: OWNER })), `placeholder-token-for-${OWNER}`);
  assert.deepEqual(app.asked, [OWNER]);
  assert.equal(signInUserOf(account({ signInUser: OWNER })), OWNER);
});

test('an account with signInUser does not find a cache that matches only its user', async () => {
  const { auth, app } = authHolding(BOX);
  await assert.rejects(auth.getAccessToken(account({ signInUser: OWNER })), Ms365AuthRequiredError);
  assert.deepEqual(app.asked, [], 'the refresh is never asked for the alias');
});

test('with both identities cached, each account gets its own: signInUser for the one that has it, user for the one that has not', async () => {
  const { auth, app } = authHolding(BOX, OWNER);
  assert.equal(await auth.getAccessToken(account({ name: 'Alias', signInUser: OWNER })), `placeholder-token-for-${OWNER}`);
  assert.equal(await auth.getAccessToken(account({ name: 'Plain' })), `placeholder-token-for-${BOX}`);
  assert.deepEqual(app.asked, [OWNER, BOX]);
});

test('letter case does not matter, for user or for signInUser, on either side', async () => {
  const mixed = authHolding('Owner@Example.INVALID');
  assert.equal(await mixed.auth.getAccessToken(account({ signInUser: 'OWNER@example.invalid' })), 'placeholder-token-for-Owner@Example.INVALID');
  const lower = authHolding(OWNER);
  assert.equal(await lower.auth.getAccessToken(account({ signInUser: 'Owner@Example.INVALID' })), `placeholder-token-for-${OWNER}`);
  const plain = authHolding(BOX);
  assert.equal(await plain.auth.getAccessToken(account({ user: 'Box@Example.INVALID' })), `placeholder-token-for-${BOX}`);
});

test('a padded signInUser is used trimmed: it finds the sign-in cached under the bare address (ML-033 Low z)', async () => {
  for (const signInUser of [` ${OWNER} `, `${OWNER}\n`, `\t${OWNER}`, ` ${OWNER} `]) {
    assert.equal(signInUserOf(account({ signInUser })), OWNER, JSON.stringify(signInUser));
    const { auth, app } = authHolding(OWNER);
    assert.equal(await auth.getAccessToken(account({ signInUser })), `placeholder-token-for-${OWNER}`, JSON.stringify(signInUser));
    assert.deepEqual(app.asked, [OWNER]);
  }
});

test('a blank or whitespace-only signInUser is not set: the account goes by its user, and never fails to match on it (ML-033 Low z)', async () => {
  for (const signInUser of [' ', '   ', '\t\n', ' ']) {
    assert.equal(signInUserOf(account({ signInUser })), BOX, JSON.stringify(signInUser));
    const { auth } = authHolding(BOX);
    assert.equal(await auth.getAccessToken(account({ signInUser })), `placeholder-token-for-${BOX}`, JSON.stringify(signInUser));
  }
});

test('an empty or non-string signInUser is not set: the account goes by its user', async () => {
  for (const signInUser of ['', undefined, null, 0, 5, true, {}, [OWNER]]) {
    assert.equal(signInUserOf(account({ signInUser })), BOX, JSON.stringify(signInUser) ?? 'undefined');
    const { auth } = authHolding(BOX);
    assert.equal(await auth.getAccessToken(account({ signInUser })), `placeholder-token-for-${BOX}`, JSON.stringify(signInUser) ?? 'undefined');
  }
});

test('the device login tells him to sign in as the signInUser when the account has one, and as its user when not', async () => {
  const withField = authHolding();
  assert.equal((await withField.auth.beginDeviceLogin(account({ signInUser: OWNER }))).user, OWNER);
  const without = authHolding();
  assert.equal((await without.auth.beginDeviceLogin(account())).user, BOX);
  const padded = authHolding();
  assert.equal((await padded.auth.beginDeviceLogin(account({ signInUser: ` ${OWNER} ` }))).user, OWNER);
});

// ML-033 Low x: login_accounts reports the address to sign in with beside the mailbox, and tells him to sign in with it.
test('a login_accounts entry carries the mailbox as user and the sign-in address as signInUser, whatever its status', () => {
  assert.deepEqual(
    loginEntry(account({ signInUser: OWNER }), { status: 'awaiting_user', userCode: 'PLACEHOLDER' }),
    { account: 'Test', user: BOX, signInUser: OWNER, status: 'awaiting_user', userCode: 'PLACEHOLDER' }
  );
  assert.deepEqual(loginEntry(account(), { status: 'already_signed_in' }), { account: 'Test', user: BOX, signInUser: BOX, status: 'already_signed_in' });
  assert.deepEqual(loginEntry(account({ signInUser: ` ${OWNER} ` }), { status: 'error', error: 'x' }), { account: 'Test', user: BOX, signInUser: OWNER, status: 'error', error: 'x' });
  assert.equal(loginEntry(account({ signInUser: '  ' }), {}).signInUser, BOX);
});

test('login_accounts tells him to sign in with the signInUser address when an account waits, and says nothing is needed when none does', () => {
  const waiting = loginInstructions([loginEntry(account({ signInUser: OWNER }), { status: 'awaiting_user' }), loginEntry(account({ name: 'Other' }), { status: 'already_signed_in' })]);
  assert.match(waiting, /signing in with the address in its signInUser field/);
  assert.match(waiting, /1 account\(s\) need sign-in/);
  assert.doesNotMatch(waiting, /that account's address/, 'the old wording sent him to the mailbox address');
  assert.match(loginInstructions([loginEntry(account(), { status: 'already_signed_in' })]), /^No accounts need sign-in\./);
  assert.match(loginInstructions([]), /^No accounts need sign-in\./);
});

// index.js starts the server when it is imported, so it cannot be imported here: this reads its source and checks that the
// login_accounts case builds its entries and text with the two helpers above and not by hand.
test('index.js builds the login_accounts entries and instructions with loginEntry and loginInstructions', () => {
  const source = readFileSync(new URL('./index.js', import.meta.url), 'utf8');
  const start = source.indexOf("case 'login_accounts': {");
  const end = source.indexOf("case 'add_account': {");
  assert.ok(start > 0 && end > start, 'the login_accounts case is found');
  const block = source.slice(start, end);
  assert.equal(block.match(/loginEntry\(a, /g)?.length, 3, 'all three entries (signed in, waiting, error) go through loginEntry');
  assert.match(block, /instructions: loginInstructions\(logins\)/);
  assert.doesNotMatch(block, /user: a\.user/, 'no entry is built by hand with only the mailbox address');
});

// ML-033 Low y: Graph /me is the signed-in identity's own mailbox.
test('graphMailboxRefusal: null when the sign-in identity is the mailbox, the refusal text when it is another', () => {
  assert.equal(graphMailboxRefusal(account()), null);
  assert.equal(graphMailboxRefusal(account({ signInUser: BOX })), null);
  assert.equal(graphMailboxRefusal(account({ signInUser: 'BOX@Example.INVALID' })), null, 'case does not matter');
  assert.equal(graphMailboxRefusal(account({ signInUser: ` ${BOX} ` })), null, 'padding does not matter');
  assert.equal(graphMailboxRefusal(account({ signInUser: '  ' })), null, 'blank is not set');
  assert.equal(
    graphMailboxRefusal(account({ signInUser: OWNER })),
    `mark_read_graph: this account signs in as ${OWNER}, not its mailbox ${BOX}; Graph /me would act on the wrong mailbox`
  );
  assert.match(graphMailboxRefusal(account({ signInUser: ` ${OWNER} ` })), /signs in as owner@example\.invalid, not/);
});

// ML-033 Low cc: ms365_login_graph refuses the same account, naming itself.
test('graphMailboxRefusal names the tool it is asked for, and is still null when /me is the mailbox', () => {
  assert.equal(
    graphMailboxRefusal(account({ signInUser: OWNER }), 'ms365_login_graph'),
    `ms365_login_graph: this account signs in as ${OWNER}, not its mailbox ${BOX}; Graph /me would act on the wrong mailbox`
  );
  assert.equal(graphMailboxRefusal(account(), 'ms365_login_graph'), null);
  assert.equal(graphMailboxRefusal(account({ signInUser: ` ${BOX.toUpperCase()} ` }), 'ms365_login_graph'), null);
});

// index.js starts the server when it is imported, so it cannot be imported here: this reads its source and checks that the
// ms365_login_graph case refuses with graphMailboxRefusal, naming itself, before it starts the device login.
test('index.js refuses ms365_login_graph for an account that signs in as another address than its mailbox, before the device login', () => {
  const source = readFileSync(new URL('./index.js', import.meta.url), 'utf8');
  const start = source.indexOf("case 'ms365_login_graph': {");
  const end = source.indexOf("case 'delete_credential': {");
  assert.ok(start > 0 && end > start, 'the ms365_login_graph case is found');
  const block = source.slice(start, end);
  const refusal = block.indexOf("graphMailboxRefusal(account, 'ms365_login_graph')");
  const login = block.indexOf('beginDeviceLogin(');
  assert.ok(refusal > 0, 'the case asks graphMailboxRefusal, naming ms365_login_graph');
  assert.match(block, /if \(refusal\) throw new Error\(refusal\);/, 'and throws the refusal');
  assert.ok(login > refusal, 'the device login starts only after the refusal check');
  assert.match(source, /import \{[^}]*\bgraphMailboxRefusal\b[^}]*\} from '\.\/ms365-auth\.js'/, 'index.js imports it');
});

// ── one device login at a time for an account (ML-033 Low hh) ────────────────────────────────────────────────────────────────
// A stand-in for the MSAL application whose device-code request stays outstanding until the test settles it: `requests` holds one
// entry for each request made (pushed as it is made, so the count is exact the moment a call returns), each with issue(code) (the code
// arrives: the callback runs), finish() (the sign-in completes) and fail(err) (the request fails).
function heldApp() {
  const requests = [];
  return {
    requests,
    acquireTokenByDeviceCode: ({ scopes, deviceCodeCallback }) =>
      new Promise((resolve, reject) => {
        requests.push({
          scopes,
          issue: (code) => deviceCodeCallback({ userCode: code, verificationUri: 'https://example.invalid/devicelogin', expiresIn: 900, message: 'placeholder' }),
          finish: () => resolve({}),
          fail: reject,
        });
      }),
  };
}
function authWithHeldApp(options) {
  const auth = new Ms365Auth('/nonexistent/ms365-token-cache.json', options);
  const app = heldApp();
  auth.apps.set(`common:${CLIENT}`, app);
  return { auth, app };
}
const tick = () => new Promise((resolve) => setImmediate(resolve));
const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

test('concurrent device logins for one account make one request and get the same code, and a call after it finishes starts a new one', async () => {
  const { auth, app } = authWithHeldApp();
  const first = auth.beginDeviceLogin(account());
  const second = auth.beginDeviceLogin(account());
  const graph = auth.beginDeviceLogin(account(), ['placeholder-other-scope']);
  assert.equal(app.requests.length, 1, 'one request is made, though no code has come back when the second and third calls arrive');
  app.requests[0].issue('CODE-ONE');
  const [a, b, c] = await Promise.all([first, second, graph]);
  assert.equal(a.userCode, 'CODE-ONE');
  assert.equal(b, a, 'the second call got the first one\'s code info itself');
  assert.equal(c, a, 'and so did a call for other scopes, as for a login already pending');
  assert.equal(await auth.beginDeviceLogin(account()), a, 'a call after the code came, while the sign-in is pending, gets it too');
  assert.equal(app.requests.length, 1);
  app.requests[0].finish();
  await tick();
  assert.equal(auth.pendingLogins.size, 0, 'a finished sign-in leaves nothing pending');
  const again = auth.beginDeviceLogin(account());
  assert.equal(app.requests.length, 2, 'a later call starts a new sign-in');
  app.requests[1].issue('CODE-TWO');
  assert.equal((await again).userCode, 'CODE-TWO');
});

test('device logins for two accounts are separate: each has its own request and its own code', async () => {
  const { auth, app } = authWithHeldApp();
  const one = auth.beginDeviceLogin(account({ name: 'One' }));
  const two = auth.beginDeviceLogin(account({ name: 'Two' }));
  assert.equal(app.requests.length, 2);
  app.requests[1].issue('CODE-FOR-TWO');
  app.requests[0].issue('CODE-FOR-ONE');
  assert.equal((await one).userCode, 'CODE-FOR-ONE');
  assert.equal((await two).userCode, 'CODE-FOR-TWO');
});

test('a failed device-code request leaves nothing pending: each waiting call gets the error, and a later call tries again', async () => {
  const { auth, app } = authWithHeldApp();
  let pendingWhenFirstSawIt;
  const first = auth.beginDeviceLogin(account()).catch((e) => {
    pendingWhenFirstSawIt = auth.pendingLogins.size;
    return e;
  });
  const second = auth.beginDeviceLogin(account()).catch((e) => e);
  assert.equal(app.requests.length, 1, 'both calls wait on one request');
  assert.equal(auth.pendingLogins.size, 1);
  app.requests[0].fail(new Error('placeholder: device code refused'));
  const [e1, e2] = await Promise.all([first, second]);
  assert.match(e1.message, /device code refused/);
  assert.match(e2.message, /device code refused/);
  assert.equal(pendingWhenFirstSawIt, 0, 'nothing is pending by the time the first caller sees the error, so a retry on it starts a new request');
  assert.equal(auth.pendingLogins.size, 0);
  const retry = auth.beginDeviceLogin(account());
  assert.equal(app.requests.length, 2, 'a later call makes a new request');
  app.requests[1].issue('CODE-RETRY');
  assert.equal((await retry).userCode, 'CODE-RETRY');
});

test('a sign-in that fails after its code was issued also leaves nothing pending, and the next call starts a new one', async () => {
  const { auth, app } = authWithHeldApp();
  const login = auth.beginDeviceLogin(account());
  app.requests[0].issue('CODE-ONE');
  assert.equal((await login).userCode, 'CODE-ONE');
  assert.equal(auth.pendingLogins.size, 1, 'pending while the user has not approved');
  app.requests[0].fail(new Error('placeholder: code expired'));
  await tick();
  assert.equal(auth.pendingLogins.size, 0);
  const next = auth.beginDeviceLogin(account());
  assert.equal(app.requests.length, 2);
  app.requests[1].issue('CODE-TWO');
  assert.equal((await next).userCode, 'CODE-TWO');
});

test('a device-code request that throws at once, before a promise exists, leaves nothing pending either', async () => {
  const { auth, app } = authWithHeldApp();
  app.acquireTokenByDeviceCode = () => {
    throw new Error('placeholder: refused at once');
  };
  await assert.rejects(auth.beginDeviceLogin(account()), /refused at once/);
  assert.equal(auth.pendingLogins.size, 0);
});

test('a request that never issues a device code times out and a later call starts a new request', async () => {
  const { auth, app } = authWithHeldApp({ deviceCodeTimeoutMs: 20, loginTimeoutMs: 40 });
  const rejected = assert.rejects(auth.beginDeviceLogin(account()), /No device code came from Microsoft within 0\.02 seconds\. Please try again\./);
  // Keep the test alive while the production timer is unreferenced; also bound the regression's wait.
  await wait(40);
  assert.equal(auth.pendingLogins.size, 0);
  await rejected;
  const second = auth.beginDeviceLogin(account());
  assert.equal(app.requests.length, 2);
  app.requests[1].issue('CODE-RETRY');
  assert.equal((await second).userCode, 'CODE-RETRY');
  app.requests[1].finish();
  app.requests[0].finish();
  await tick();
});

test('a request that issues a code but never finishes releases the pending login after its cap', async () => {
  const { auth, app } = authWithHeldApp({ deviceCodeTimeoutMs: 20, loginTimeoutMs: 40 });
  const first = auth.beginDeviceLogin(account());
  app.requests[0].issue('CODE-ONE');
  assert.equal((await first).userCode, 'CODE-ONE');
  assert.equal(auth.pendingLogins.size, 1);
  await wait(60);
  assert.equal(auth.pendingLogins.size, 0);
  const second = auth.beginDeviceLogin(account());
  assert.equal(app.requests.length, 2);
  const pending = auth.pendingLogins.get(account().name);
  app.requests[0].finish();
  await tick();
  assert.equal(auth.pendingLogins.get(account().name), pending, 'the old flow cannot clear the new login');
  app.requests[1].issue('CODE-TWO');
  assert.equal((await second).userCode, 'CODE-TWO');
  app.requests[1].finish();
  await tick();
});

test('a device login that finishes before either timeout stays cleared after both deadlines', async () => {
  const { auth, app } = authWithHeldApp({ deviceCodeTimeoutMs: 20, loginTimeoutMs: 40 });
  const login = auth.beginDeviceLogin(account());
  app.requests[0].issue('CODE-DONE');
  assert.equal((await login).userCode, 'CODE-DONE');
  app.requests[0].finish();
  await tick();
  assert.equal(auth.pendingLogins.size, 0);
  // node:test also reports any unhandled rejection during this wait as a failure.
  await wait(60);
  assert.equal(auth.pendingLogins.size, 0);
  assert.equal(app.requests.length, 1);
});

test('a late callback after the no-code timeout cannot supply or clear a newer login', async () => {
  const { auth, app } = authWithHeldApp({ deviceCodeTimeoutMs: 20, loginTimeoutMs: 40 });
  const rejected = assert.rejects(auth.beginDeviceLogin(account()), /No device code came from Microsoft within 0\.02 seconds\. Please try again\./);
  await wait(40);
  assert.equal(auth.pendingLogins.size, 0);
  await rejected;
  const second = auth.beginDeviceLogin(account());
  assert.equal(app.requests.length, 2);
  const pending = auth.pendingLogins.get(account().name);
  let secondResolved = false;
  second.then(() => { secondResolved = true; });
  app.requests[0].issue('CODE-TOO-LATE');
  app.requests[0].finish();
  await tick();
  assert.equal(secondResolved, false, 'the second caller still waits for its own code');
  assert.equal(auth.pendingLogins.get(account().name), pending, 'late completion preserves the newer entry');
  app.requests[1].issue('CODE-NEW');
  assert.equal((await second).userCode, 'CODE-NEW');
  app.requests[1].finish();
  await tick();
});

test('a code without expiresIn keeps its pending login rather than dropping it at once', async () => {
  const auth = new Ms365Auth('/nonexistent/ms365-token-cache.json', { deviceCodeTimeoutMs: 20 });
  let finish;
  auth.apps.set(`common:${CLIENT}`, {
    acquireTokenByDeviceCode: ({ deviceCodeCallback }) => new Promise((resolve) => {
      deviceCodeCallback({ userCode: 'CODE-NO-EXPIRY', verificationUri: 'https://example.invalid/devicelogin', message: 'placeholder' });
      finish = () => resolve({});
    }),
  });
  assert.equal((await auth.beginDeviceLogin(account())).userCode, 'CODE-NO-EXPIRY');
  await wait(40);
  assert.equal(auth.pendingLogins.size, 1, 'a NaN delay would have cleared it already');
  finish();
  await tick();
  assert.equal(auth.pendingLogins.size, 0);
});

// The defaults themselves, on mocked timers: 60 s for a code, then the code's expiresIn plus 60 s, in milliseconds (seat Medium).
test('the default timeouts are 60 seconds for a code and expiresIn plus 60 seconds after it', async (t) => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const { auth, app } = authWithHeldApp();
  const noCode = auth.beginDeviceLogin(account()).catch((e) => e);
  t.mock.timers.tick(59_999);
  assert.equal(auth.pendingLogins.size, 1, 'still waiting just before 60 s');
  t.mock.timers.tick(1);
  assert.match((await noCode).message, /within 60 seconds/);
  assert.equal(auth.pendingLogins.size, 0);
  const withCode = auth.beginDeviceLogin(account());
  app.requests[1].issue('CODE-DEFAULT');
  assert.equal((await withCode).userCode, 'CODE-DEFAULT');
  t.mock.timers.tick((900 + 60) * 1000 - 1);
  assert.equal(auth.pendingLogins.size, 1, 'still pending just before expiresIn + 60 s');
  t.mock.timers.tick(1);
  assert.equal(auth.pendingLogins.size, 0);
  app.requests[0].finish();
  app.requests[1].finish();
  await tick();
});
