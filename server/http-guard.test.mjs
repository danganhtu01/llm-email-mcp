// http-guard.test.mjs — the HTTP transport's decisions (http-guard.js; mail-assistant ML-036): the refusal to start on a host that is
// not loopback with no token, with no token the refusal (403) of a Host or Origin that is not loopback (DNS rebinding; ML-033 Low tt),
// the bearer check (401), OPTIONS (403 with no CORS origin) and the path (404), and the lines of index.js that call them.
//
// Run from server/: node --test http-guard.test.mjs
// Nothing here starts a server or reaches a network, a keyring or a credential: the decisions are pure functions of strings, and
// index.js, which starts its server when it is imported, is only read as text.
import './test-env.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { isLoopbackHost, isLoopbackHostHeader, isLoopbackOrigin, httpStartRefusal, httpGate } from './http-guard.js';

const TOKEN = 'placeholder-token-not-a-secret';
const config = (extra = {}) => ({ allowedToken: '', allowedOrigin: '', mcpPath: '/mcp', host: '127.0.0.1', port: 3939, ...extra });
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

test('httpStartRefusal: wildcard origins need a token even on loopback, and the non-loopback refusal comes first', () => {
  for (const host of ['127.0.0.1', 'localhost', '[::1]']) {
    for (const token of [undefined, '', '   ', '\t\n', null]) {
      const refusal = httpStartRefusal(host, token, '*');
      assert.equal(typeof refusal, 'string', `${host} with ${JSON.stringify(token) ?? 'undefined'}`);
      assert.match(refusal, /^Refusing to start the HTTP server/);
      assert.match(refusal, /MCP_HTTP_ALLOW_ORIGIN "\*"/);
      assert.match(refusal, /no MCP_HTTP_TOKEN/);
      assert.match(refusal, /any web page reach the tools/);
      assert.match(refusal, /Set MCP_HTTP_TOKEN or name one origin/);
      assert.equal(httpStartRefusal(host, token, 'https://example.invalid'), null);
      assert.equal(httpStartRefusal(host, token, ''), null);
    }
    assert.equal(httpStartRefusal(host, TOKEN, '*'), null);
    assert.equal(httpStartRefusal(host, ` ${TOKEN} `, '*'), null, 'a token with non-whitespace starts');
  }
  for (const token of [undefined, '', '   ', '\t\n', null]) {
    assert.equal(
      httpStartRefusal('0.0.0.0', token, '*'),
      'Refusing to start the HTTP server: MCP_HTTP_HOST is "0.0.0.0", which is not a loopback address, and MCP_HTTP_TOKEN is not set. ' +
        'Set MCP_HTTP_TOKEN to a secret (clients then send "Authorization: Bearer <token>"), or bind to 127.0.0.1.',
      'the existing non-loopback refusal text takes precedence over the wildcard refusal'
    );
  }
  assert.equal(httpStartRefusal('0.0.0.0', TOKEN, '*'), null);
});

test('httpStartRefusal: the origin "null" (a sandboxed or file: page) needs a token like "*", in any case or padding', () => {
  for (const origin of ['null', 'NULL', ' null ', 'Null']) {
    const refusal = httpStartRefusal('127.0.0.1', '', origin);
    assert.equal(typeof refusal, 'string', JSON.stringify(origin));
    assert.ok(refusal.includes(`MCP_HTTP_ALLOW_ORIGIN "${origin}"`), JSON.stringify(origin));
    assert.equal(httpStartRefusal('127.0.0.1', TOKEN, origin), null, 'a token starts');
  }
  assert.equal(httpStartRefusal('127.0.0.1', '', 'https://null.example'), null, 'an origin that only contains null starts');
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

test('httpGate: with a token and no Host header the configured host stands in, and an invalid one throws for index.js to answer 500', () => {
  const cfg = config({ allowedToken: TOKEN });
  const authorization = `Bearer ${TOKEN}`;
  assert.equal(httpGate(request({ hostHeader: undefined, authorization }), cfg), null);
  assert.throws(() => httpGate(request({ hostHeader: 'bad host', authorization }), cfg), TypeError);
});

// ── the Host and Origin checks, with no token (DNS rebinding; ML-033 Low tt) ───────────────────────────────────────────────────
const FORBIDDEN_HOST = { status: 403, body: { jsonrpc: '2.0', error: { code: -32002, message: 'Forbidden host' }, id: null } };
const FORBIDDEN_ORIGIN = { status: 403, body: { jsonrpc: '2.0', error: { code: -32002, message: 'Forbidden origin' }, id: null } };

test('httpGate: with no token, a Host that is not a loopback name (a rebinding page\'s own name) is 403 and nothing goes on, whatever the method or path', () => {
  for (const hostHeader of [
    'rebind.example', 'rebind.example:3939', 'localhost.rebind.example:3939', '127.0.0.1.rebind.example', '192.168.1.5:3939', '10.0.0.1', '0.0.0.0:3939', '[::]:3939',
  ]) {
    for (const method of ['POST', 'GET', 'DELETE', 'OPTIONS']) {
      assert.deepEqual(httpGate(request({ method, hostHeader }), config()), FORBIDDEN_HOST, `${method} ${hostHeader}`);
    }
    assert.deepEqual(httpGate(request({ hostHeader, url: '/elsewhere' }), config()), FORBIDDEN_HOST, `${hostHeader} /elsewhere learns nothing of the path`);
  }
});

test('httpGate: with no token, a loopback Host, with the bound port or without a port, is let through', () => {
  for (const hostHeader of ['localhost', 'localhost:3939', 'LOCALHOST:3939', '127.0.0.1', '127.0.0.1:3939', '127.5.5.5:3939', '[::1]', '[::1]:3939', '[::ffff:127.0.0.1]:3939']) {
    assert.equal(httpGate(request({ hostHeader }), config()), null, hostHeader);
    assert.equal(httpGate(request({ hostHeader, method: 'GET' }), config()), null, `GET ${hostHeader}`);
  }
});

test('httpGate: with no token, a missing Host header is 403 (the configured host no longer stands in)', () => {
  for (const hostHeader of [undefined, null, '', 123, ['localhost']]) {
    assert.deepEqual(httpGate(request({ hostHeader }), config()), FORBIDDEN_HOST, JSON.stringify(hostHeader) ?? 'undefined');
  }
});

test('httpGate: with no token, a loopback name on another port, or with a malformed Host, is 403 and never throws', () => {
  for (const hostHeader of [
    'localhost:80', 'localhost:3940', 'localhost:39390', 'localhost:03939', 'localhost:', '127.0.0.1:1', '[::1]:3940', 'localhost:3939:3939',
    'bad host', ' localhost', 'localhost ', 'localhost:3939 ', '::1', '[::1', 'a@localhost', 'localhost@rebind.example', 'localhost/x', 'localhost?x', 'http://localhost:3939', '[localhost]',
  ]) {
    assert.deepEqual(httpGate(request({ hostHeader }), config()), FORBIDDEN_HOST, JSON.stringify(hostHeader));
  }
});

test('httpGate: the port is the one configured, and a config without one lets no Host that names a port through', () => {
  assert.equal(httpGate(request({ hostHeader: 'localhost:8080' }), config({ port: 8080 })), null);
  assert.deepEqual(httpGate(request({ hostHeader: 'localhost:3939' }), config({ port: 8080 })), FORBIDDEN_HOST);
  assert.deepEqual(httpGate(request({ hostHeader: 'localhost:3939' }), config({ port: undefined })), FORBIDDEN_HOST);
  assert.equal(httpGate(request({ hostHeader: 'localhost' }), config({ port: undefined })), null, 'a Host with no port names no wrong one');
});

test('httpGate: with a token set, the Host and Origin are not checked: only the bearer check and the path are, as before', () => {
  const cfg = config({ allowedToken: TOKEN });
  const authorization = `Bearer ${TOKEN}`;
  assert.equal(httpGate(request({ hostHeader: 'rebind.example', authorization }), cfg), null);
  assert.equal(httpGate(request({ hostHeader: 'rebind.example:80', authorization, origin: 'https://rebind.example' }), cfg), null);
  assert.deepEqual(httpGate(request({ hostHeader: 'rebind.example' }), cfg), UNAUTHORIZED, 'a rebinding page without the token gets 401, not the Host answer');
  assert.equal(httpGate(request({ hostHeader: 'rebind.example', authorization, url: '/elsewhere' }), cfg).status, 404);
});

test('httpGate: the Host check comes before OPTIONS, the bearer check and the path', () => {
  assert.deepEqual(httpGate(request({ method: 'OPTIONS', hostHeader: 'rebind.example' }), config({ allowedOrigin: 'https://example.invalid' })), FORBIDDEN_HOST, 'not a 204 preflight');
  assert.deepEqual(httpGate(request({ method: 'OPTIONS', hostHeader: 'rebind.example' }), config()), FORBIDDEN_HOST, 'a body, where an OPTIONS with a loopback Host has none');
  assert.deepEqual(httpGate(request({ method: 'OPTIONS' }), config()), { status: 403 });
});

test('isLoopbackHostHeader: a loopback name with the bound port or none; nothing else', () => {
  assert.equal(isLoopbackHostHeader('localhost:3939', 3939), true);
  assert.equal(isLoopbackHostHeader('localhost:3939', '3939'), true);
  assert.equal(isLoopbackHostHeader('[::1]', 3939), true);
  assert.equal(isLoopbackHostHeader('localhost:3939', 3940), false);
  assert.equal(isLoopbackHostHeader('rebind.example', 3939), false);
  assert.equal(isLoopbackHostHeader(undefined, 3939), false);
});

test('httpGate: with no token, an Origin that is not loopback is 403 even from a loopback Host, and a loopback Origin, or none, is let through', () => {
  for (const origin of ['https://rebind.example', 'http://rebind.example:3939', 'http://localhost.rebind.example', 'http://localhost@rebind.example', 'null', 'file://', 'ftp://localhost', 'localhost', 'http://192.168.1.5:3939']) {
    assert.deepEqual(httpGate(request({ origin }), config()), FORBIDDEN_ORIGIN, origin);
    assert.deepEqual(httpGate(request({ method: 'OPTIONS', origin }), config()), FORBIDDEN_ORIGIN, `OPTIONS ${origin}`);
  }
  for (const origin of ['http://localhost:3000', 'https://localhost', 'http://127.0.0.1:5173', 'http://[::1]:3000', 'HTTP://LOCALHOST:8080', undefined, '']) {
    assert.equal(httpGate(request({ origin }), config()), null, JSON.stringify(origin) ?? 'undefined');
  }
});

test('httpGate: with no token, a named Origin is let through (and its preflight is 204), but "*" does not allow other origins; with a token it is unchanged', () => {
  const cfg = config({ allowedOrigin: 'https://example.invalid' });
  assert.equal(httpGate(request({ origin: 'https://example.invalid' }), cfg), null);
  assert.deepEqual(httpGate(request({ method: 'OPTIONS', origin: 'https://example.invalid' }), cfg), { status: 204 });
  assert.deepEqual(httpGate(request({ origin: 'https://other.invalid' }), cfg), FORBIDDEN_ORIGIN);
  assert.equal(httpGate(request({ origin: 'http://localhost:3000' }), cfg), null);
  assert.deepEqual(httpGate(request({ origin: 'https://other.invalid' }), config({ allowedOrigin: '*' })), FORBIDDEN_ORIGIN);
  assert.deepEqual(httpGate(request({ method: 'OPTIONS', origin: 'https://other.invalid' }), config({ allowedOrigin: '*' })), FORBIDDEN_ORIGIN);
  assert.deepEqual(httpGate(request({ hostHeader: 'rebind.example', origin: 'https://other.invalid' }), config({ allowedOrigin: '*' })), FORBIDDEN_HOST, '"*" does not open the Host check');
  const tokenCfg = config({ allowedOrigin: '*', allowedToken: TOKEN });
  assert.equal(httpGate(request({ origin: 'https://other.invalid', authorization: `Bearer ${TOKEN}` }), tokenCfg), null);
  assert.deepEqual(httpGate(request({ origin: 'https://other.invalid' }), tokenCfg), UNAUTHORIZED);
  assert.deepEqual(httpGate(request({ method: 'OPTIONS', origin: 'https://other.invalid' }), tokenCfg), { status: 204 });
});

test('isLoopbackOrigin: http or https on a loopback name, any port; nothing else', () => {
  assert.equal(isLoopbackOrigin('http://localhost:3000'), true);
  assert.equal(isLoopbackOrigin('https://[::1]'), true);
  assert.equal(isLoopbackOrigin('http://127.1.2.3:80'), true);
  assert.equal(isLoopbackOrigin('http://rebind.example'), false);
  assert.equal(isLoopbackOrigin('null'), false);
  assert.equal(isLoopbackOrigin(''), false);
  assert.equal(isLoopbackOrigin(undefined), false);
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
  const refusal = httpBranch.indexOf('httpStartRefusal(host, allowedToken, allowedOrigin)');
  const create = httpBranch.indexOf('createHttpServer(async');
  const listen = httpBranch.indexOf('httpServer.listen(');
  assert.ok(refusal > 0, 'the HTTP branch asks httpStartRefusal with the host, token and allowed origin it read');
  const origin = httpBranch.indexOf("const allowedOrigin = process.env.MCP_HTTP_ALLOW_ORIGIN || '';");
  assert.ok(origin > 0 && origin < refusal, 'the allowed origin is read before the refusal');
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
  assert.match(httpBranch, /httpGate\(\s*\{ method: req\.method, authorization: req\.headers\['authorization'\], url: req\.url, hostHeader: req\.headers\.host, origin: req\.headers\.origin \},\s*\{ allowedToken, allowedOrigin, mcpPath, host, port: boundPort \}\s*\)/);
  assert.doesNotMatch(httpBranch, /Unauthorized|Not found|Bearer \$\{|req\.method === 'OPTIONS'|pathname !==/, 'no 401, 404 or OPTIONS answer is built by hand');
  const gate = httpBranch.indexOf('httpGate(');
  const transport = httpBranch.indexOf('new StreamableHTTPServerTransport(');
  assert.ok(gate > 0 && transport > gate, 'the gate answers before the MCP transport is built');
  assert.match(httpBranch.slice(gate, transport), /if \(early && early\.body\) \{[\s\S]*?res\.writeHead\(early\.status[\s\S]*?return;/, 'a gate answer with a body is sent, and the request goes no further');
  assert.match(httpBranch.slice(gate, transport), /if \(early\) \{\s*res\.writeHead\(early\.status\);\s*res\.end\(\);\s*return;/, 'and one without a body is sent, and the request goes no further');
});

test('index.js uses and logs the actual bound port, including when MCP_HTTP_PORT is 0', () => {
  const initial = httpBranch.indexOf('let boundPort = Number(httpPort);');
  const create = httpBranch.indexOf('createHttpServer(async');
  assert.ok(initial > 0 && initial < create, 'boundPort is initialized before the request handler is created');
  assert.match(httpBranch, /httpServer\.listen\(Number\(httpPort\), host, \(\) => \{\s*boundPort = httpServer\.address\(\)\.port;\s*process\.stderr\.write\(\s*`\[claude-email\] HTTP MCP server listening at http:\/\/\$\{host\}:\$\{boundPort\}\$\{mcpPath\}\\n`\s*\);\s*\}\);/, 'the listen callback sets the bound port before logging that port');
});

test('index.js sets a CORS header only when an origin is allowed: there is none by default', () => {
  assert.equal(httpBranch.match(/Access-Control-Allow-Origin/g)?.length, 1);
  assert.match(httpBranch, /if \(allowedOrigin\) \{\s*res\.setHeader\('Access-Control-Allow-Origin', allowedOrigin\);/);
});
