// http-guard.test.mjs — the HTTP transport's decisions (http-guard.js; mail-assistant ML-036): the refusal to start on a host that is
// not loopback with no token, the bearer check (401), OPTIONS (403 with no CORS origin) and the path (404), and the lines of index.js
// that call them.
//
// Run from server/: node --test http-guard.test.mjs
// Nothing here starts a server or reaches a network, a keyring or a credential: the decisions are pure functions of strings, and
// index.js, which starts its server when it is imported, is only read as text.
import './test-env.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { isLoopbackHost, httpStartRefusal, httpGate } from './http-guard.js';

const TOKEN = 'placeholder-token-not-a-secret';
const config = (extra = {}) => ({ allowedToken: '', allowedOrigin: '', mcpPath: '/mcp', host: '127.0.0.1', ...extra });
const request = (extra = {}) => ({ method: 'POST', authorization: undefined, url: '/mcp', hostHeader: '127.0.0.1:3939', ...extra });

// ── loopback ─────────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('isLoopbackHost: localhost, 127.0.0.0/8, ::1 and ::ffff:127.x.x.x are loopback', () => {
  for (const host of ['127.0.0.1', '127.1.2.3', '127.255.255.254', 'localhost', 'LOCALHOST', 'Localhost', '::1', '[::1]', '0:0:0:0:0:0:0:1', '::ffff:127.0.0.1', '::FFFF:127.0.0.1']) {
    assert.equal(isLoopbackHost(host), true, host);
  }
});

test('isLoopbackHost: every other address or name, and every non-string, is not', () => {
  for (const host of [
    '0.0.0.0', '::', '192.168.1.5', '10.0.0.1', '172.16.0.1', '8.8.8.8', '126.255.255.255', '128.0.0.1', '169.254.1.1',
    'example.com', 'my-host.local', 'localhost.example.com', '127.0.0.1.example.com', 'localhost.', '127.1', '127.0.0',
    '::ffff:10.0.0.1', '::ffff:7f00:1', '::2', '::1%lo', '[::]', '', ' ', ' 127.0.0.1', '127.0.0.1 ', '127.0.0.1\n', '256.0.0.1', 'fe80::1',
  ]) {
    assert.equal(isLoopbackHost(host), false, JSON.stringify(host));
  }
  for (const host of [undefined, null, 127, true, {}, ['127.0.0.1']]) assert.equal(isLoopbackHost(host), false, JSON.stringify(host) ?? 'undefined');
});

// ── the refusal to start ─────────────────────────────────────────────────────────────────────────────────────────────────────
test('httpStartRefusal: a host that is not loopback with no token is refused, with a text that names the host and MCP_HTTP_TOKEN', () => {
  for (const host of ['0.0.0.0', '::', '192.168.1.5', 'example.com', 'mail.example.invalid']) {
    for (const token of [undefined, '', '   ', '\t\n', null]) {
      const refusal = httpStartRefusal(host, token);
      assert.equal(typeof refusal, 'string', `${host} with ${JSON.stringify(token) ?? 'undefined'}`);
      assert.match(refusal, /^Refusing to start the HTTP server/);
      assert.ok(refusal.includes(`"${host}"`), 'it names the host');
      assert.match(refusal, /MCP_HTTP_TOKEN/);
      assert.match(refusal, /127\.0\.0\.1/, 'and says what is allowed without a token');
    }
  }
});

test('httpStartRefusal: a host that is not loopback with a token starts', () => {
  for (const host of ['0.0.0.0', '::', '192.168.1.5', 'example.com']) assert.equal(httpStartRefusal(host, TOKEN), null, host);
});

test('httpStartRefusal: loopback starts with or without a token, as before', () => {
  for (const host of ['127.0.0.1', 'localhost', '::1', '127.9.9.9']) {
    assert.equal(httpStartRefusal(host, ''), null, host);
    assert.equal(httpStartRefusal(host, undefined), null, host);
    assert.equal(httpStartRefusal(host, TOKEN), null, host);
  }
});

test('httpStartRefusal: a token that is not a string is no token', () => {
  for (const token of [0, 5, true, {}, ['x']]) assert.equal(typeof httpStartRefusal('0.0.0.0', token), 'string', JSON.stringify(token));
});

// ── OPTIONS ──────────────────────────────────────────────────────────────────────────────────────────────────────────────────
test('httpGate: OPTIONS is 403 when no CORS origin is allowed, with no body, token or not', () => {
  assert.deepEqual(httpGate(request({ method: 'OPTIONS' }), config()), { status: 403 });
  assert.deepEqual(httpGate(request({ method: 'OPTIONS', authorization: `Bearer ${TOKEN}` }), config({ allowedToken: TOKEN })), { status: 403 });
  assert.deepEqual(httpGate(request({ method: 'OPTIONS' }), config({ allowedToken: TOKEN })), { status: 403 }, 'a preflight never carries the token');
  assert.deepEqual(httpGate(request({ method: 'OPTIONS', url: '/elsewhere' }), config()), { status: 403 });
});

test('httpGate: OPTIONS is 204 only when a CORS origin is allowed', () => {
  assert.deepEqual(httpGate(request({ method: 'OPTIONS' }), config({ allowedOrigin: 'https://example.invalid' })), { status: 204 });
  assert.deepEqual(httpGate(request({ method: 'OPTIONS' }), config({ allowedOrigin: 'https://example.invalid', allowedToken: TOKEN })), { status: 204 });
});

// ── the bearer check ─────────────────────────────────────────────────────────────────────────────────────────────────────────
const UNAUTHORIZED = { status: 401, body: { jsonrpc: '2.0', error: { code: -32001, message: 'Unauthorized' }, id: null } };

test('httpGate: with a token set, a request without exactly "Bearer <token>" is 401', () => {
  const cfg = config({ allowedToken: TOKEN });
  for (const authorization of [
    undefined, '', 'Bearer', 'Bearer ', `Bearer ${TOKEN}x`, `Bearer ${TOKEN.slice(0, -1)}`, `bearer ${TOKEN}`, `BEARER ${TOKEN}`, ` Bearer ${TOKEN}`,
    `Bearer  ${TOKEN}`, `Bearer ${TOKEN} `, TOKEN, `Basic ${TOKEN}`, 'Bearer wrong', `Bearer ${TOKEN.toUpperCase()}`,
  ]) {
    assert.deepEqual(httpGate(request({ authorization }), cfg), UNAUTHORIZED, JSON.stringify(authorization) ?? 'undefined');
  }
});

test('httpGate: with a token set, "Bearer <token>" goes on to the path check, and is not refused', () => {
  const cfg = config({ allowedToken: TOKEN });
  assert.equal(httpGate(request({ authorization: `Bearer ${TOKEN}` }), cfg), null);
  assert.equal(httpGate(request({ authorization: `Bearer ${TOKEN}`, method: 'GET' }), cfg), null);
  assert.equal(httpGate(request({ authorization: `Bearer ${TOKEN}`, method: 'DELETE' }), cfg), null);
});

test('httpGate: the bearer check comes before the path check, so a request without the token learns nothing of the path', () => {
  const cfg = config({ allowedToken: TOKEN });
  assert.deepEqual(httpGate(request({ url: '/not-the-mcp-path' }), cfg), UNAUTHORIZED);
  assert.equal(httpGate(request({ url: '/not-the-mcp-path', authorization: `Bearer ${TOKEN}` }), cfg).status, 404);
  assert.doesNotThrow(() => httpGate(request({ hostHeader: 'bad host' }), cfg), 'not even a bad Host header is looked at before the token');
});

test('httpGate: with no token set there is no bearer check, as before', () => {
  for (const authorization of [undefined, '', 'Bearer anything']) assert.equal(httpGate(request({ authorization }), config()), null);
});

// ── the path ─────────────────────────────────────────────────────────────────────────────────────────────────────────────────
const NOT_FOUND = { status: 404, body: { jsonrpc: '2.0', error: { code: -32000, message: 'Not found' }, id: null } };

test('httpGate: a path other than the MCP path is 404, and the query string is not part of the path', () => {
  for (const url of ['/', '/elsewhere', '/mcp/', '/mcp/extra', '/MCP', '/mcp.json', '/x/mcp']) assert.deepEqual(httpGate(request({ url }), config()), NOT_FOUND, url);
  for (const url of ['/mcp', '/mcp?x=1', '/mcp?a=b&c=d', '/mcp#frag']) assert.equal(httpGate(request({ url }), config()), null, url);
});

test('httpGate: the MCP path is the one configured', () => {
  const cfg = config({ mcpPath: '/custom/mcp' });
  assert.equal(httpGate(request({ url: '/custom/mcp' }), cfg), null);
  assert.deepEqual(httpGate(request({ url: '/mcp' }), cfg), NOT_FOUND);
});

test('httpGate: with no Host header the configured host stands in, and an invalid one throws for index.js to answer 500', () => {
  assert.equal(httpGate(request({ hostHeader: undefined }), config()), null);
  assert.throws(() => httpGate(request({ hostHeader: 'bad host' }), config()), TypeError);
});

// ── index.js ─────────────────────────────────────────────────────────────────────────────────────────────────────────────────
// index.js starts the server when it is imported, so it cannot be imported here: this reads its source and checks that the HTTP
// branch refuses to start through httpStartRefusal and answers through httpGate, and nothing else decides those answers by hand.
const source = readFileSync(new URL('./index.js', import.meta.url), 'utf8');
const httpBranch = source.slice(source.indexOf('if (httpPort) {'));

test('index.js imports the two decisions from http-guard.js', () => {
  assert.match(source, /import \{[^}]*\bhttpStartRefusal\b[^}]*\} from '\.\/http-guard\.js'/);
  assert.match(source, /import \{[^}]*\bhttpGate\b[^}]*\} from '\.\/http-guard\.js'/);
});

test('index.js refuses to start, exit 1 with the text on stderr, before it builds the server or listens', () => {
  const refusal = httpBranch.indexOf('httpStartRefusal(host, allowedToken)');
  const create = httpBranch.indexOf('createHttpServer(async');
  const listen = httpBranch.indexOf('httpServer.listen(');
  assert.ok(refusal > 0, 'the HTTP branch asks httpStartRefusal with the host and the token it read');
  assert.ok(create > refusal && listen > refusal, 'before the server is created and before it listens');
  const block = httpBranch.slice(refusal, create);
  assert.match(block, /if \(startRefusal\) \{[^}]*process\.stderr\.write\([^)]*startRefusal[^)]*\);[^}]*process\.exit\(1\);[^}]*\}/, 'a non-empty refusal is written and exits 1');
});

test('index.js reads the host (default 127.0.0.1) and the token from the environment the refusal is about', () => {
  assert.match(httpBranch, /const host = process\.env\.MCP_HTTP_HOST \|\| '127\.0\.0\.1';/);
  assert.match(httpBranch, /const allowedToken = process\.env\.MCP_HTTP_TOKEN \|\| '';/);
  assert.match(httpBranch, /const allowedOrigin = process\.env\.MCP_HTTP_ALLOW_ORIGIN \|\| '';/);
});

test('index.js answers OPTIONS, the bearer check and the path through httpGate, with the config it read, and by no check of its own', () => {
  assert.match(httpBranch, /httpGate\(\s*\{ method: req\.method, authorization: req\.headers\['authorization'\], url: req\.url, hostHeader: req\.headers\.host \},\s*\{ allowedToken, allowedOrigin, mcpPath, host \}\s*\)/);
  assert.doesNotMatch(httpBranch, /Unauthorized|Not found|Bearer \$\{|req\.method === 'OPTIONS'|pathname !==/, 'no 401, 404 or OPTIONS answer is built by hand');
  const gate = httpBranch.indexOf('httpGate(');
  const transport = httpBranch.indexOf('new StreamableHTTPServerTransport(');
  assert.ok(gate > 0 && transport > gate, 'the gate answers before the MCP transport is built');
  assert.match(httpBranch.slice(gate, transport), /if \(early && early\.body\) \{[\s\S]*?res\.writeHead\(early\.status[\s\S]*?return;/, 'a gate answer with a body is sent, and the request goes no further');
  assert.match(httpBranch.slice(gate, transport), /if \(early\) \{\s*res\.writeHead\(early\.status\);\s*res\.end\(\);\s*return;/, 'and one without a body is sent, and the request goes no further');
});

test('index.js sets a CORS header only when an origin is allowed: there is none by default', () => {
  assert.equal(httpBranch.match(/Access-Control-Allow-Origin/g)?.length, 1);
  assert.match(httpBranch, /if \(allowedOrigin\) \{\s*res\.setHeader\('Access-Control-Allow-Origin', allowedOrigin\);/);
});
