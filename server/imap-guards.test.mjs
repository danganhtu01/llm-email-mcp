// imap-guards.test.mjs — the refusals of imap-client.js and the credential and delete handlers of index.js (mail-assistant ML-036
// item 4): buildAuth and _smtpTransport with no password, graphMarkRead when Graph is not granted, addAccount's validation, and the
// guards of deleteEmail, moveEmail and flagEmail.
//
// Run from server/: node --test imap-guards.test.mjs
// Nothing here reaches a mail server, Microsoft, a keyring, a token cache or a credential: the Ms365Auth and the vault of every
// ImapManager are stand-ins, its IMAP client is a stand-in handed out by a replaced _connectImap, nodemailer's createTransport and the
// global fetch are replaced for the one test that needs them and put back, and test-env.mjs (imported first) makes any socket connect
// and fetch throw. index.js, which starts its server when imported, is only read as text.
import './test-env.mjs';
import { test, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import nodemailer from 'nodemailer';
import { ImapManager } from './imap-client.js';
import { Ms365AuthRequiredError } from './ms365-auth.js';

const CLIENT = '00000000-0000-0000-0000-000000000000';
const BOX = 'box@example.invalid';
const PASSWORD = 'placeholder-password-not-a-secret';

const passwordAccount = (extra = {}) => ({ name: 'Pw', host: 'imap.example.invalid', user: BOX, ...extra });
const oauthAccount = (extra = {}) => ({ name: 'Oa', host: 'outlook.example.invalid', user: BOX, authType: 'oauth2', clientId: CLIENT, tenantId: 'common', ...extra });

// A stand-in vault: `get` answers `password` (null: none), and every call is recorded.
function vaultStub({ password = null, setThrows = null } = {}) {
  const calls = [];
  return {
    calls,
    get: (name) => { calls.push(['get', name]); return password; },
    set: (name, value) => { calls.push(['set', name, value]); if (setThrows) throw setThrows; },
  };
}
// A stand-in Ms365Auth: `getAccessToken` answers a placeholder or throws `rejects`, and records the scopes it was asked for.
function ms365Stub({ rejects = null } = {}) {
  const calls = [];
  return {
    calls,
    getAccessToken: async (account, scopes) => {
      calls.push(['token', account.name, scopes]);
      if (rejects) throw rejects;
      return 'placeholder-access-token';
    },
  };
}
// An ImapManager over stand-ins, with no DNS and no IMAP connection of its own: `_connectImap` hands out `client` (when given) and
// counts its calls in `connects.n`.
function managerFor(accounts, { vault = vaultStub(), ms365 = ms365Stub(), client = null } = {}) {
  const manager = new ImapManager(accounts, ms365, vault);
  manager.resolve6 = async () => { throw new Error('no DNS in a test'); };
  const connects = { n: 0 };
  manager._connectImap = async () => {
    connects.n += 1;
    if (!client) throw new Error('no IMAP connection in this test');
    return client;
  };
  return { manager, vault, ms365, connects };
}
// A stand-in IMAP client: `calls` records the operations in order; `existing` is the folders mailboxOpen finds; `folders` is what list
// answers (the special-use folders of the account).
function fakeClient({ readOnly = false, existing = ['INBOX', 'Archive', 'Trash'], folders = [{ path: 'INBOX', name: 'INBOX' }, { path: 'Trash', name: 'Trash', specialUse: '\\Trash' }], moveThrows = null, deleteThrows = null, flagsAnswer = true, flagsThrow = null } = {}) {
  const calls = [];
  return {
    calls,
    mailboxOpen: async (folder) => {
      calls.push(['mailboxOpen', folder]);
      if (!existing.includes(folder)) throw new Error(`no such folder ${folder}`);
      return { readOnly };
    },
    list: async () => folders,
    messageMove: async (range, destination, options) => {
      calls.push(['messageMove', range, destination, options]);
      if (moveThrows) throw moveThrows;
    },
    messageDelete: async (range, options) => {
      calls.push(['messageDelete', range, options]);
      if (deleteThrows) throw deleteThrows;
    },
    messageFlagsAdd: async (range, flags, options) => {
      calls.push(['messageFlagsAdd', range, flags, options]);
      if (flagsThrow) throw flagsThrow;
      return flagsAnswer;
    },
    messageFlagsRemove: async (range, flags, options) => {
      calls.push(['messageFlagsRemove', range, flags, options]);
      if (flagsThrow) throw flagsThrow;
      return flagsAnswer;
    },
    logout: async () => { calls.push(['logout']); },
  };
}
const changes = (client) => client.calls.filter(([op]) => ['messageMove', 'messageDelete', 'messageFlagsAdd', 'messageFlagsRemove'].includes(op));

const testFetch = globalThis.fetch;
const realCreateTransport = nodemailer.createTransport;
afterEach(() => {
  globalThis.fetch = testFetch;
  nodemailer.createTransport = realCreateTransport;
});

// ── buildAuth ────────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('buildAuth: a password account with no pass and nothing in the vault is refused, naming set_credential', async () => {
  const { manager, vault } = managerFor([passwordAccount()]);
  await assert.rejects(manager.buildAuth(manager.accounts[0]), { message: /^No password for "Pw"\. Store one with the "set_credential" tool, or add a "pass" field in accounts\.json\.$/ });
  assert.deepEqual(vault.calls, [['get', 'Pw']], 'the vault was asked once, under the account name');
});

test('buildAuth: an empty password from the vault is no password', async () => {
  const { manager } = managerFor([passwordAccount()], { vault: vaultStub({ password: '' }) });
  await assert.rejects(manager.buildAuth(manager.accounts[0]), /^Error: No password for "Pw"/);
});

test('buildAuth: the account\'s own pass is used and the vault is not asked; without it the vault\'s password is used', async () => {
  const own = managerFor([passwordAccount({ pass: PASSWORD })]);
  assert.deepEqual(await own.manager.buildAuth(own.manager.accounts[0]), { user: BOX, pass: PASSWORD });
  assert.deepEqual(own.vault.calls, []);
  const stored = managerFor([passwordAccount()], { vault: vaultStub({ password: 'placeholder-vault-password' }) });
  assert.deepEqual(await stored.manager.buildAuth(stored.manager.accounts[0]), { user: BOX, pass: 'placeholder-vault-password' });
});

test('buildAuth: an OAuth2 account goes by its token and never asks the vault; a refused sign-in is not turned into a password login', async () => {
  const signedIn = managerFor([oauthAccount()]);
  assert.deepEqual(await signedIn.manager.buildAuth(signedIn.manager.accounts[0]), { user: BOX, accessToken: 'placeholder-access-token' });
  assert.deepEqual(signedIn.vault.calls, []);
  const refused = managerFor([oauthAccount()], { ms365: ms365Stub({ rejects: new Ms365AuthRequiredError('Oa') }) });
  await assert.rejects(refused.manager.buildAuth(refused.manager.accounts[0]), Ms365AuthRequiredError);
  assert.deepEqual(refused.vault.calls, []);
});

test('withClient: an account with no password is refused before any connection is made', async () => {
  const { manager, connects } = managerFor([passwordAccount()], { client: fakeClient() });
  await assert.rejects(manager.listFolders('Pw'), /^Error: No password for "Pw"/);
  assert.equal(connects.n, 0);
});

// ── _smtpTransport ───────────────────────────────────────────────────────────────────────────────────────────────────────────
function stubTransport() {
  const made = [];
  nodemailer.createTransport = (options) => { made.push(options); return { close() {} }; };
  return made;
}

test('_smtpTransport: a password account with no pass and nothing in the vault is refused, and no transport is made', async () => {
  const made = stubTransport();
  const { manager, vault } = managerFor([passwordAccount()]);
  await assert.rejects(manager._smtpTransport(manager.accounts[0]), { message: 'No password for "Pw" to authenticate SMTP. Store one with set_credential.' });
  assert.deepEqual(made, []);
  assert.deepEqual(vault.calls, [['get', 'Pw']]);
});

test('_smtpTransport: a password account logs in with its pass, or the vault\'s, as its own user, over STARTTLS on 587 unless it says otherwise', async () => {
  const made = stubTransport();
  const own = managerFor([passwordAccount({ pass: PASSWORD })]);
  await own.manager._smtpTransport(own.manager.accounts[0]);
  const stored = managerFor([passwordAccount({ smtpPort: 465 })], { vault: vaultStub({ password: 'placeholder-vault-password' }) });
  await stored.manager._smtpTransport(stored.manager.accounts[0]);
  assert.equal(made.length, 2);
  assert.deepEqual(made[0].auth, { user: BOX, pass: PASSWORD });
  assert.equal(made[0].host, 'imap.example.invalid');
  assert.equal(made[0].port, 587);
  assert.equal(made[0].secure, false);
  assert.deepEqual(made[1].auth, { user: BOX, pass: 'placeholder-vault-password' });
  assert.equal(made[1].port, 465);
  assert.equal(made[1].secure, true);
  assert.deepEqual(own.vault.calls, [], 'the account\'s own pass was used without asking the vault');
});

test('_smtpTransport: an OAuth2 account uses an SMTP-scoped token and never the vault', async () => {
  const made = stubTransport();
  const { manager, vault, ms365 } = managerFor([oauthAccount()]);
  await manager._smtpTransport(manager.accounts[0]);
  assert.deepEqual(made[0].auth, { type: 'OAuth2', user: BOX, accessToken: 'placeholder-access-token' });
  assert.deepEqual(ms365.calls.map(([, , scopes]) => scopes), [['https://outlook.office365.com/SMTP.Send', 'offline_access']]);
  assert.deepEqual(vault.calls, []);
});

// ── graphMarkRead when Graph is not granted ──────────────────────────────────────────────────────────────────────────────────
test('graphMarkRead: when no Graph token can be had it says so, naming ms365_login_graph, and calls nothing', async () => {
  let fetched = 0;
  globalThis.fetch = async () => { fetched += 1; return { ok: true, status: 200, text: async () => '' }; };
  const { manager, ms365 } = managerFor([oauthAccount()], { ms365: ms365Stub({ rejects: new Ms365AuthRequiredError('Oa') }) });
  const result = await manager.graphMarkRead('Oa', ['AAMkAG1', 'AAMkAG2'], true);
  assert.equal(result.ok, false);
  assert.equal(result.updated, 0);
  assert.match(result.error, /^Microsoft Graph is not authorized for "Oa" \(Microsoft 365 account "Oa" is not signed in\./);
  assert.match(result.error, /Run ms365_login_graph for this account once to grant Mail\.ReadWrite, then retry\.$/);
  assert.equal(fetched, 0, 'no message was touched');
  assert.equal(ms365.calls.length, 1);
  assert.deepEqual(ms365.calls[0][2], ['https://graph.microsoft.com/Mail.ReadWrite', 'offline_access'], 'the token asked for was the Graph one');
});

test('graphMarkRead: a password account, an empty id list and a read that is not a boolean are refused before any token or call', async () => {
  let fetched = 0;
  globalThis.fetch = async () => { fetched += 1; return { ok: true, status: 200, text: async () => '' }; };
  const password = managerFor([passwordAccount()]);
  await assert.rejects(password.manager.graphMarkRead('Pw', ['AAMkAG1'], true), /^Error: mark_read_graph only works with Microsoft 365 \/ OAuth2 accounts\./);
  const oauth = managerFor([oauthAccount()]);
  for (const ids of [[], undefined, null, 'AAMkAG1', {}]) {
    await assert.rejects(oauth.manager.graphMarkRead('Oa', ids, true), { message: '"message_ids" must be a non-empty array of Graph message IDs.' }, JSON.stringify(ids) ?? 'undefined');
  }
  for (const read of ['true', 1, undefined, null]) {
    await assert.rejects(oauth.manager.graphMarkRead('Oa', ['AAMkAG1'], read), { message: '"read" must be a boolean (true = mark read, false = mark unread).' }, JSON.stringify(read) ?? 'undefined');
  }
  assert.deepEqual(password.ms365.calls, []);
  assert.deepEqual(oauth.ms365.calls, []);
  assert.equal(fetched, 0);
});

test('graphMarkRead: a message Graph refuses, or a call that fails, is reported, and none counts as updated', async () => {
  globalThis.fetch = async (url) => {
    if (String(url).endsWith('AAMkAG2')) throw new Error('connection reset');
    return { ok: false, status: 403, text: async () => 'Forbidden: placeholder body' };
  };
  const { manager } = managerFor([oauthAccount()]);
  const result = await manager.graphMarkRead('Oa', ['AAMkAG1', 'AAMkAG2'], false);
  assert.equal(result.ok, false);
  assert.equal(result.updated, 0);
  assert.equal(result.failed, 2);
  assert.deepEqual(result.errors, [{ id: 'AAMkAG1', status: 403, error: 'Forbidden: placeholder body' }, { id: 'AAMkAG2', error: 'connection reset' }]);
});

// ── addAccount ───────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('addAccount: a name and a user are required, and nothing is added or stored without them', () => {
  const { manager, vault } = managerFor([]);
  assert.throws(() => manager.addAccount({ type: 'imap', host: 'imap.example.invalid', user: BOX, password: PASSWORD }), { message: '"name" (a friendly label) is required.' });
  assert.throws(() => manager.addAccount({ type: 'imap', name: 'Pw', host: 'imap.example.invalid', password: PASSWORD }), { message: '"user" (the email address) is required.' });
  assert.throws(() => manager.addAccount({ type: 'imap', name: '', user: BOX, host: 'imap.example.invalid' }), /"name"/);
  assert.deepEqual(manager.accounts, []);
  assert.deepEqual(vault.calls, []);
});

test('addAccount: a name already taken, in any letter case, is refused, and the vault is not written', () => {
  const { manager, vault } = managerFor([passwordAccount()]);
  for (const name of ['Pw', 'pw', 'PW']) {
    assert.throws(() => manager.addAccount({ type: 'imap', name, user: 'other@example.invalid', host: 'imap.example.invalid', password: PASSWORD }), { message: `An account named "${name}" already exists.` });
  }
  assert.equal(manager.accounts.length, 1);
  assert.deepEqual(vault.calls, []);
});

test('addAccount: an unknown or missing type is refused, and the vault is not written', () => {
  const { manager, vault } = managerFor([]);
  for (const type of ['pop3', '', undefined, 'gmail']) {
    assert.throws(() => manager.addAccount({ type, name: 'New', user: BOX, host: 'imap.example.invalid', password: PASSWORD }), /^Error: Unknown account type /, JSON.stringify(type) ?? 'undefined');
  }
  assert.deepEqual(manager.accounts, []);
  assert.deepEqual(vault.calls, []);
});

test('addAccount: a Microsoft 365 account needs a clientId, gets the defaults, and never stores a password', () => {
  const { manager, vault } = managerFor([]);
  assert.throws(() => manager.addAccount({ type: 'microsoft365', name: 'Ms', user: BOX }), { message: 'Microsoft 365 accounts need a "clientId" from your Azure AD app registration.' });
  assert.deepEqual(manager.accounts, []);
  const entry = manager.addAccount({ type: 'M365', name: 'Ms', user: BOX, clientId: CLIENT, password: PASSWORD });
  assert.equal(entry.authType, 'oauth2');
  assert.equal(entry.host, 'outlook.office365.com');
  assert.equal(entry.port, 993);
  assert.equal(entry.secure, true);
  assert.equal(entry.tenantId, 'common');
  assert.equal(JSON.stringify(entry).includes(PASSWORD), false);
  assert.deepEqual(manager.accounts, [entry]);
  assert.deepEqual(vault.calls, [], 'a password given for an SSO account is not stored anywhere');
});

test('addAccount: an IMAP account needs a host, and its password goes to the vault under its name and not into the entry', () => {
  const { manager, vault } = managerFor([]);
  assert.throws(() => manager.addAccount({ type: 'imap', name: 'Pw', user: BOX, password: PASSWORD }), { message: 'IMAP accounts need a "host".' });
  assert.deepEqual(manager.accounts, []);
  assert.deepEqual(vault.calls, [], 'no password is stored for an account that was refused');
  const entry = manager.addAccount({ type: 'IMAP', name: 'Pw', user: BOX, host: 'imap.example.invalid', password: PASSWORD, secure: false, port: 143 });
  assert.deepEqual(vault.calls, [['set', 'Pw', PASSWORD]]);
  assert.equal(JSON.stringify(entry).includes(PASSWORD), false);
  assert.equal(entry.port, 143);
  assert.equal(entry.secure, false);
  assert.deepEqual(manager.accounts, [entry]);
  const without = manager.addAccount({ type: 'imap', name: 'NoPw', user: BOX, host: 'imap.example.invalid' });
  assert.equal(without.port, 993);
  assert.equal(without.secure, true);
  assert.deepEqual(vault.calls, [['set', 'Pw', PASSWORD]], 'no password given, none stored');
});

test('addAccount: when the vault cannot store the password the account is not added', () => {
  const { manager } = managerFor([], { vault: vaultStub({ setThrows: new Error('keyring locked') }) });
  assert.throws(() => manager.addAccount({ type: 'imap', name: 'Pw', user: BOX, host: 'imap.example.invalid', password: PASSWORD }), { message: 'keyring locked' });
  assert.deepEqual(manager.accounts, []);
});

// ── deleteEmail ──────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('deleteEmail: a missing folder or an empty or non-array uids is refused before any connection', async () => {
  const client = fakeClient();
  const { manager, connects } = managerFor([passwordAccount({ pass: PASSWORD })], { client });
  await assert.rejects(manager.deleteEmail('Pw', '', [1]), { message: '"folder" is required.' });
  for (const uids of [[], undefined, null, '1', 7]) {
    await assert.rejects(manager.deleteEmail('Pw', 'INBOX', uids), { message: '"uids" must be a non-empty array of email UIDs.' }, JSON.stringify(uids) ?? 'undefined');
  }
  assert.equal(connects.n, 0);
});

test('deleteEmail: a folder opened read-only is refused, whether the delete is permanent or not, and nothing is moved or deleted', async () => {
  for (const permanent of [false, true]) {
    const client = fakeClient({ readOnly: true });
    const { manager } = managerFor([passwordAccount({ pass: PASSWORD })], { client });
    const result = await manager.deleteEmail('Pw', 'INBOX', [1, 2], permanent);
    assert.equal(result.ok, false);
    assert.equal(result.deleted, 0);
    assert.equal(result.failed, 2);
    assert.match(result.message, /opened read-only; cannot delete messages\.$/);
    assert.deepEqual(changes(client), [], `permanent ${permanent}`);
  }
});

test('deleteEmail: by default it moves the messages to the Trash, reversibly, and expunges nothing', async () => {
  const client = fakeClient();
  const { manager } = managerFor([passwordAccount({ pass: PASSWORD })], { client });
  const result = await manager.deleteEmail('Pw', 'INBOX', [1, '2']);
  assert.equal(result.ok, true);
  assert.equal(result.permanent, false);
  assert.equal(result.trash_folder, 'Trash');
  assert.equal(result.deleted, 2);
  assert.deepEqual(changes(client), [['messageMove', '1,2', 'Trash', { uid: true }]]);
  assert.deepEqual(client.calls.at(-1), ['logout']);
});

test('deleteEmail: only permanent true expunges, and then it moves nothing', async () => {
  const client = fakeClient();
  const { manager } = managerFor([passwordAccount({ pass: PASSWORD })], { client });
  const result = await manager.deleteEmail('Pw', 'INBOX', [7], true);
  assert.equal(result.ok, true);
  assert.equal(result.permanent, true);
  assert.deepEqual(changes(client), [['messageDelete', '7', { uid: true }]]);
});

test('deleteEmail: with no Trash folder the soft delete is refused, and nothing is moved or deleted', async () => {
  const client = fakeClient({ folders: [{ path: 'INBOX', name: 'INBOX' }, { path: 'Archive', name: 'Archive' }] });
  const { manager } = managerFor([passwordAccount({ pass: PASSWORD })], { client });
  const result = await manager.deleteEmail('Pw', 'INBOX', [1]);
  assert.equal(result.ok, false);
  assert.equal(result.deleted, 0);
  assert.match(result.message, /^No Trash\/Deleted Items folder found\. Pass permanent:true to expunge/);
  assert.deepEqual(changes(client), []);
});

test('deleteEmail: messages already in the Trash are not moved into it, in any letter case, and nothing is deleted', async () => {
  for (const folder of ['Trash', 'trash', 'TRASH']) {
    const client = fakeClient({ existing: ['INBOX', 'Trash', 'trash', 'TRASH'] });
    const { manager } = managerFor([passwordAccount({ pass: PASSWORD })], { client });
    const result = await manager.deleteEmail('Pw', folder, [1]);
    assert.equal(result.ok, false, folder);
    assert.match(result.message, /already in the Trash folder/);
    assert.deepEqual(changes(client), [], folder);
  }
});

test('deleteEmail: a move or an expunge the server refuses is reported as not done, never thrown', async () => {
  const soft = fakeClient({ moveThrows: new Error('server said no') });
  const softResult = await managerFor([passwordAccount({ pass: PASSWORD })], { client: soft }).manager.deleteEmail('Pw', 'INBOX', [1, 2]);
  assert.deepEqual([softResult.ok, softResult.deleted, softResult.failed], [false, 0, 2]);
  assert.match(softResult.message, /^Failed to move messages to Trash: server said no$/);
  const hard = fakeClient({ deleteThrows: new Error('server said no') });
  const hardResult = await managerFor([passwordAccount({ pass: PASSWORD })], { client: hard }).manager.deleteEmail('Pw', 'INBOX', [1, 2], true);
  assert.deepEqual([hardResult.ok, hardResult.deleted, hardResult.failed], [false, 0, 2]);
  assert.match(hardResult.message, /^Failed to permanently delete: server said no$/);
});

// ── moveEmail ────────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('moveEmail: a missing source or destination or an empty uids is refused before any connection', async () => {
  const { manager, connects } = managerFor([passwordAccount({ pass: PASSWORD })], { client: fakeClient() });
  await assert.rejects(manager.moveEmail('Pw', '', 'Archive', [1]), { message: '"source_folder" is required.' });
  await assert.rejects(manager.moveEmail('Pw', 'INBOX', '', [1]), { message: '"destination_folder" is required.' });
  for (const uids of [[], undefined, null, '1']) await assert.rejects(manager.moveEmail('Pw', 'INBOX', 'Archive', uids), { message: '"uids" must be a non-empty array of email UIDs.' });
  assert.equal(connects.n, 0);
});

test('moveEmail: a source opened read-only, or a destination that does not exist, is refused and nothing is moved', async () => {
  const readOnly = fakeClient({ readOnly: true });
  const roResult = await managerFor([passwordAccount({ pass: PASSWORD })], { client: readOnly }).manager.moveEmail('Pw', 'INBOX', 'Archive', [1]);
  assert.deepEqual([roResult.ok, roResult.moved, roResult.failed], [false, 0, 1]);
  assert.match(roResult.message, /opened read-only; cannot move messages\.$/);
  assert.deepEqual(changes(readOnly), []);
  const missing = fakeClient();
  const missingResult = await managerFor([passwordAccount({ pass: PASSWORD })], { client: missing }).manager.moveEmail('Pw', 'INBOX', 'Nowhere', [1, 2]);
  assert.deepEqual([missingResult.ok, missingResult.moved, missingResult.failed], [false, 0, 2]);
  assert.match(missingResult.message, /^Destination folder "Nowhere" does not exist\./);
  assert.deepEqual(changes(missing), []);
});

test('moveEmail: it moves by UID to a destination that exists, and reports a refused move as not done', async () => {
  const client = fakeClient();
  const done = await managerFor([passwordAccount({ pass: PASSWORD })], { client }).manager.moveEmail('Pw', 'INBOX', 'Archive', [3, 4]);
  assert.deepEqual([done.ok, done.moved, done.failed], [true, 2, 0]);
  assert.deepEqual(changes(client), [['messageMove', '3,4', 'Archive', { uid: true }]]);
  const refused = fakeClient({ moveThrows: new Error('server said no') });
  const failed = await managerFor([passwordAccount({ pass: PASSWORD })], { client: refused }).manager.moveEmail('Pw', 'INBOX', 'Archive', [3]);
  assert.deepEqual([failed.ok, failed.moved, failed.failed], [false, 0, 1]);
  assert.match(failed.message, /^Failed to move messages: server said no$/);
});

// ── flagEmail ────────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('flagEmail: a flag that is not a boolean, or an empty uids, is refused before any connection', async () => {
  const { manager, connects } = managerFor([passwordAccount({ pass: PASSWORD })], { client: fakeClient() });
  for (const flagged of ['true', 1, 0, undefined, null]) {
    await assert.rejects(manager.flagEmail('Pw', 'INBOX', [1], flagged), { message: '"flagged" must be a boolean (true = add \\Flagged, false = remove it).' }, JSON.stringify(flagged) ?? 'undefined');
  }
  for (const uids of [[], undefined, null, '1']) await assert.rejects(manager.flagEmail('Pw', 'INBOX', uids, true), { message: '"uids" must be a non-empty array of email UIDs.' });
  assert.equal(connects.n, 0);
});

test('flagEmail: a folder opened read-only is refused and no flag is changed', async () => {
  const client = fakeClient({ readOnly: true });
  const result = await managerFor([passwordAccount({ pass: PASSWORD })], { client }).manager.flagEmail('Pw', 'INBOX', [1], true);
  assert.deepEqual([result.ok, result.updated, result.failed], [false, 0, 1]);
  assert.match(result.message, /opened read-only; cannot change flags\.$/);
  assert.deepEqual(changes(client), []);
});

test('flagEmail: true adds \\Flagged and false removes it, by UID; a server that does not apply it, or refuses it, is reported as not done', async () => {
  const add = fakeClient();
  const added = await managerFor([passwordAccount({ pass: PASSWORD })], { client: add }).manager.flagEmail('Pw', 'INBOX', [5, 6], true);
  assert.deepEqual([added.ok, added.updated], [true, 2]);
  assert.deepEqual(changes(add), [['messageFlagsAdd', '5,6', ['\\Flagged'], { uid: true }]]);
  const remove = fakeClient();
  const removed = await managerFor([passwordAccount({ pass: PASSWORD })], { client: remove }).manager.flagEmail('Pw', 'INBOX', [5], false);
  assert.equal(removed.ok, true);
  assert.deepEqual(changes(remove), [['messageFlagsRemove', '5', ['\\Flagged'], { uid: true }]]);
  const notApplied = await managerFor([passwordAccount({ pass: PASSWORD })], { client: fakeClient({ flagsAnswer: false }) }).manager.flagEmail('Pw', 'INBOX', [5], true);
  assert.deepEqual([notApplied.ok, notApplied.updated, notApplied.failed], [false, 0, 1]);
  const refused = await managerFor([passwordAccount({ pass: PASSWORD })], { client: fakeClient({ flagsThrow: new Error('server said no') }) }).manager.flagEmail('Pw', 'INBOX', [5], true);
  assert.deepEqual([refused.ok, refused.updated, refused.failed], [false, 0, 1]);
  assert.match(refused.message, /^Failed to update flags in "INBOX": server said no$/);
});

// ── index.js's handlers ──────────────────────────────────────────────────────────────────────────────────────────────────────
// index.js starts the server when it is imported, so it cannot be imported here: these read its source, as the other tests that
// touch it do, and check the lines of the delete and credential handlers that keep a request from doing more than it says.
const source = readFileSync(new URL('./index.js', import.meta.url), 'utf8');
// The text of `case '<name>':` up to the next occurrence of `endMarker` after it.
const caseBlock = (name, endMarker) => {
  const start = source.indexOf(`case '${name}':`);
  const end = source.indexOf(endMarker, start + 1);
  assert.ok(start > 0 && end > start, `the ${name} case is found`);
  return source.slice(start, end);
};

test('index.js: delete_email expunges only for permanent true exactly, not for any truthy value', () => {
  const block = caseBlock('delete_email', "case 'create_folder':");
  assert.match(block, /args\.permanent === true/);
  assert.doesNotMatch(block, /args\.permanent\s*[,)]/, 'the value is not passed on as it came');
});

test('index.js: set_credential and delete_credential name an account of the accounts file before they touch the vault, and set_credential never repeats the password', () => {
  const set = caseBlock('set_credential', "case 'list_credentials':");
  assert.ok(set.indexOf('manager.getAccount(args.account)') > 0 && set.indexOf('manager.getAccount(args.account)') < set.indexOf('vault.set('), 'set_credential resolves the account first');
  assert.match(set, /vault\.set\(account\.name, args\.password\)/, 'and stores under the account\'s own name');
  assert.equal(set.match(/args\.password/g).length, 1, 'the password is used once, to store it, and appears in no reply');
  const del = caseBlock('delete_credential', 'default:');
  assert.ok(del.indexOf('manager.getAccount(args.account)') > 0 && del.indexOf('manager.getAccount(args.account)') < del.indexOf('vault.delete('), 'delete_credential resolves the account first');
  assert.match(del, /vault\.delete\(account\.name\)/);
});

test('index.js: list_credentials and test_credential never read a password into their reply', () => {
  const list = caseBlock('list_credentials', "case 'test_credential':");
  assert.doesNotMatch(list, /vault\.get\(/);
  assert.match(list, /vault\.has\(a\.name\)/);
  const test_ = caseBlock('test_credential', "case 'mark_read':");
  assert.doesNotMatch(test_, /vault\./);
  assert.match(test_, /manager\.getAccount\(args\.account\)/);
});
