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

// The refusal text when the HTTP transport may not start on `host` with `token` (MCP_HTTP_HOST and MCP_HTTP_TOKEN as index.js read
// them), or null when it may. A host that is not loopback with no token (nothing but whitespace is none) would serve every mail and
// credential tool to the network to anyone who can reach the port, so it does not start.
export function httpStartRefusal(host, token) {
  if (isLoopbackHost(host)) return null;
  if (typeof token === 'string' && token.trim() !== '') return null;
  return (
    `Refusing to start the HTTP server: MCP_HTTP_HOST is "${host}", which is not a loopback address, and MCP_HTTP_TOKEN is not set. ` +
    'Set MCP_HTTP_TOKEN to a secret (clients then send "Authorization: Bearer <token>"), or bind to 127.0.0.1.'
  );
}

// What the server answers before it hands a request to the MCP transport, or null when it hands it over. `request` is
// { method, authorization, url, hostHeader } (the Authorization and Host headers as received); `config` is
// { allowedToken, allowedOrigin, mcpPath, host } as index.js read them. Returns { status, body? }, body an object to send as JSON:
//   OPTIONS            204 when a CORS origin is allowed, 403 when none is (CORS is off by default);
//   a token is set and the Authorization header is not exactly "Bearer <token>"   401, whatever the path;
//   a path other than mcpPath (the query string does not count)   404.
// The order is the order of those checks: a request without the token never learns whether its path exists.
export function httpGate({ method, authorization, url, hostHeader }, { allowedToken, allowedOrigin, mcpPath, host }) {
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
