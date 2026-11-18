// The decisions of the HTTP transport (MCP_HTTP_PORT) that need no server, so a test can make them without starting one: whether a host
// is loopback, whether the server may start on a host with the token it was given, and what a request is answered with before the MCP
// transport sees it. index.js starts its server when it is imported, so these live here and index.js calls them.
//
// Used by: index.js (the HTTP branch of "Start"); tested by http-guard.test.mjs.
import net from 'node:net';

// True only for an address or name that is certainly this machine: localhost, 127.0.0.0/8, ::1 (also in its long form) and
// ::ffff:127.x.x.x. Anything else, a host name that is not localhost included, is not loopback: it may resolve to any interface, so
// the caller treats it as open to the network.
export function isLoopbackHost(host) {
  if (typeof host !== 'string') return false;
  let h = host.toLowerCase();
  if (h.startsWith('[') && h.endsWith(']')) h = h.slice(1, -1);
  if (h === 'localhost') return true;
  const kind = net.isIP(h);
  if (kind === 4) return h.split('.')[0] === '127';
  if (kind === 6) {
    if (h === '::1' || h === '0:0:0:0:0:0:0:1') return true;
    const mapped = /^::ffff:(\d+\.\d+\.\d+\.\d+)$/.exec(h);
    return !!mapped && net.isIP(mapped[1]) === 4 && mapped[1].split('.')[0] === '127';
  }
  return false;
}

// The refusal text when the HTTP transport may not start with `host`, `token` and `allowedOrigin` (MCP_HTTP_HOST, MCP_HTTP_TOKEN and
// MCP_HTTP_ALLOW_ORIGIN as index.js read them), or null when it may. With no token (nothing but whitespace is none), first refuse a
// host that is not loopback: it would serve every mail and credential tool to the network. Then refuse allowedOrigin "*" or "null", even on
// loopback: either would let any web page reach the tools ("null" is what a sandboxed or file: page sends).
export function httpStartRefusal(host, token, allowedOrigin) {
  if (typeof token === 'string' && token.trim() !== '') return null;
  if (!isLoopbackHost(host)) {
    return (
      `Refusing to start the HTTP server: MCP_HTTP_HOST is "${host}", which is not a loopback address, and MCP_HTTP_TOKEN is not set. ` +
      'Set MCP_HTTP_TOKEN to a secret (clients then send "Authorization: Bearer <token>"), or bind to 127.0.0.1.'
    );
  }
  // "null" is the Origin a sandboxed or file: page sends, so it opens the tools to any page as "*" does (seat Medium).
  if (allowedOrigin === '*' || (typeof allowedOrigin === 'string' && allowedOrigin.trim().toLowerCase() === 'null')) {
    return (
      `Refusing to start the HTTP server: MCP_HTTP_ALLOW_ORIGIN "${allowedOrigin}" with no MCP_HTTP_TOKEN would let any web page reach the tools. ` +
      'Set MCP_HTTP_TOKEN or name one origin in MCP_HTTP_ALLOW_ORIGIN.'
    );
  }
  return null;
}

// True when a Host header names this machine on the port the server is bound to (ML-033 Low tt): a loopback name (isLoopbackHost:
// localhost, 127.x.x.x, [::1]) followed by ":<port>" or by nothing. A missing or malformed header, a name that is not loopback, and
// a loopback name on another port are not. A page that DNS rebinding has made same-origin with the server still sends its own
// name as Host, so this is what tells it from a client on this machine.
export function isLoopbackHostHeader(hostHeader, port) {
  if (typeof hostHeader !== 'string') return false;
  const m = /^(\[[0-9a-fA-F:.]+\]|[^\s:[\]/@?#]+)(?::(\d{1,5}))?$/.exec(hostHeader);
  if (!m || !isLoopbackHost(m[1])) return false;
  return m[2] === undefined || m[2] === String(port);
}

// True when an Origin header names a loopback page (http or https, any port). "null", a malformed value and any other name are not.
export function isLoopbackOrigin(origin) {
  try {
    const u = new URL(origin);
    return (u.protocol === 'http:' || u.protocol === 'https:') && isLoopbackHost(u.hostname);
  } catch (_) {
    return false;
  }
}

const forbidden = (message) => ({ status: 403, body: { jsonrpc: '2.0', error: { code: -32002, message }, id: null } });

// What the server answers before it hands a request to the MCP transport, or null when it hands it over. `request` is
// { method, authorization, url, hostHeader, origin } (the Authorization, Host and Origin headers as received); `config` is
// { allowedToken, allowedOrigin, mcpPath, host, port }, with port the actual bound port. Returns { status, body? }, body an object to send as JSON:
//   no token is set and the Host header is not a loopback name on `port` (or has none)   403, whatever the method and path;
//   no token is set and an Origin header is sent that is not loopback and not allowedOrigin   403 ("*" allows no extra origin);
//   OPTIONS            204 when a CORS origin is allowed, 403 when none is (CORS is off by default);
//   a token is set and the Authorization header is not exactly "Bearer <token>"   401, whatever the path;
//   a path other than mcpPath (the query string does not count)   404.
// The order is the order of those checks: a request without the token never learns whether its path exists. With a token set the
// first two do not run: the token is what keeps out a page that does not know it (a rebinding page cannot), and a server bound off
// loopback with a token is allowed to start, whose Host is the machine's own name and no loopback one.
// Startup refuses allowedOrigin "*" and "null" without a token; the Origin check also refuses arbitrary origins as defence in depth.
export function httpGate({ method, authorization, url, hostHeader, origin }, { allowedToken, allowedOrigin, mcpPath, host, port }) {
  if (!allowedToken) {
    if (!isLoopbackHostHeader(hostHeader, port)) return forbidden('Forbidden host');
    if (typeof origin === 'string' && origin !== '' && origin !== allowedOrigin && !isLoopbackOrigin(origin)) {
      return forbidden('Forbidden origin');
    }
  }
  if (method === 'OPTIONS') return { status: allowedOrigin ? 204 : 403 };
  if (allowedToken) {
    if ((authorization || '') !== `Bearer ${allowedToken}`) {
      return { status: 401, body: { jsonrpc: '2.0', error: { code: -32001, message: 'Unauthorized' }, id: null } };
    }
  }
  const parsed = new URL(url, `http://${hostHeader || host}`);
  if (parsed.pathname !== mcpPath) {
    return { status: 404, body: { jsonrpc: '2.0', error: { code: -32000, message: 'Not found' }, id: null } };
  }
  return null;
}
