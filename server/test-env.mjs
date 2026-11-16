// test-env.mjs — imported FIRST by the ML-036 test files (vault, http-guard, ms365-auth-failure, imap-guards, keyring-guard), so that it runs before
// any module that reads the environment. Not a test itself: the Dockerfile's glob is '*.test.mjs'.
//
// It points HOME, the vault service, the accounts file and the token cache at throwaway names, removes the variables that would
// point a test at a session bus or a Microsoft tenant, and makes the two ways JavaScript has of opening a network connection, a
// socket connect (net, tls, http, nodemailer, imapflow) and fetch, throw, so that a test whose guard regressed still cannot reach
// anything. The keyring is stood in for by no-keyring.mjs, imported first below: the real @napi-rs/keyring module is never loaded,
// and a call that reaches its Entry is refused and recorded in keyringAttempts.
import './no-keyring.mjs';
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import net from 'node:net';

export { keyringAttempts, RefusedEntry } from './no-keyring.mjs';

export const TEST_HOME = mkdtempSync(path.join(tmpdir(), 'llm-email-mcp-test-'));
// Every service name a test gives a vault starts with TEST_SERVICE_PREFIX; TEST_SERVICE is the one IMAP_VAULT_SERVICE is set to.
export const TEST_SERVICE_PREFIX = 'llm-email-mcp-test-only-';
export const TEST_SERVICE = `${TEST_SERVICE_PREFIX}service`;

process.env.HOME = TEST_HOME;
process.env.USERPROFILE = TEST_HOME;
process.env.IMAP_VAULT_SERVICE = TEST_SERVICE;
process.env.IMAP_ACCOUNTS_FILE = path.join(TEST_HOME, 'accounts.json');
process.env.MS365_TOKEN_CACHE_FILE = path.join(TEST_HOME, 'ms365-token-cache.json');
process.env.IMAP_TOKEN_CACHE_FILE = path.join(TEST_HOME, 'ms365-token-cache.json');
for (const name of [
  'DBUS_SESSION_BUS_ADDRESS',
  'MS365_CLIENT_ID',
  'MS365_TENANT_ID',
  'MCP_HTTP_PORT',
  'MCP_HTTP_HOST',
  'MCP_HTTP_PATH',
  'MCP_HTTP_TOKEN',
  'MCP_HTTP_ALLOW_ORIGIN',
]) {
  delete process.env[name];
}

net.Socket.prototype.connect = function connect() {
  throw new Error('test-env: a test tried to open a network connection');
};
globalThis.fetch = async () => {
  throw new Error('test-env: a test tried to call fetch');
};
