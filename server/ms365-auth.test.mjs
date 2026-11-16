// ms365-auth.test.mjs — the optional per-account `signInUser`: the username the Microsoft 365 sign-in is cached under, when it is not
// the mailbox's own address (an alias or a shared mailbox; mail-assistant ML-033 item i), and its Lows x (login_accounts), y (the
// Graph refusal's rule) and z (a padded or blank value).
//
// Run from server/: node --test ms365-auth.test.mjs
// Nothing here reaches Microsoft, a mail server, a token cache or a credential: the MSAL application of each Ms365Auth is a stand-in that
// answers from a list of cached usernames given by the test, and the cache file named below is never opened.
import { test } from 'node:test';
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
