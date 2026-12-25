// m365-ipv6.test.mjs — the Microsoft 365 IPv6 pin in IMAP and SMTP (mail-assistant CA-A-0493, R-3862).
//
// Run from server/: node --test m365-ipv6.test.mjs
// Nothing here reaches a mail server or reads a credential: DNS answers come from a stub, the
// access token is a placeholder, IMAP sockets go to a closed port on this machine and SMTP
// transports are stand-ins. The keyring is stood in for first (no-keyring.mjs), so that an ImapManager given no vault could not
// reach a real one.
import './no-keyring.mjs';
import { test, before } from 'node:test';
import assert from 'node:assert/strict';
import net from 'node:net';
import tls from 'node:tls';
import nodemailer from 'nodemailer';
import { overIpv6, imapRetryable, smtpRetryable, PIN, setPin } from './m365-ipv6.js';
import { ImapManager } from './imap-client.js';

// The pin is off as shipped. Read that first, then switch it on: most tests below are of the route as
// it works when on, and the two "pin off" tests switch it off for themselves.
const SHIPPED = PIN;
setPin(true);
const withPinOff = async (fn) => {
  setPin(false);
  try {
    return await fn();
  } finally {
    setPin(true);
  }
};

const DOC = ['2001:db8::1', '2001:db8::2', '2001:db8::3', '2001:db8::4'];
const resolve6 = async () => DOC;
const timeout = () => Object.assign(new Error('Connection timeout'), { code: 'ETIMEDOUT', command: 'CONN' });

let closedPort;
before(async () => {
  const s = net.createServer();
  await new Promise((r) => s.listen(0, '127.0.0.1', r));
  closedPort = s.address().port;
  await new Promise((r) => s.close(r));
});

test('the pin is off as shipped', () => assert.equal(SHIPPED, false));

test('with the pin off, a Microsoft 365 host goes by its name, once, and is never resolved', () =>
  withPinOff(async () => {
    let asked = 0;
    const routes = [];
    const err = await overIpv6(
      'outlook.office365.com',
      async (r) => {
        routes.push(r);
        throw timeout();
      },
      {
        retryable: imapRetryable,
        resolve6: async () => {
          asked += 1;
          return DOC;
        },
      }
    ).catch((e) => e);
    assert.deepEqual(routes, [{ host: 'outlook.office365.com' }]);
    assert.equal(asked, 0);
    assert.equal(err.tries, undefined);
  }));

test('three tries, each on a different IPv6 address, then the last error with its count', async () => {
  const routes = [];
  const err = await overIpv6(
    'outlook.office365.com',
    async (r) => {
      routes.push(r);
      throw timeout();
    },
    { retryable: imapRetryable, resolve6 }
  ).catch((e) => e);
  assert.equal(routes.length, 3);
  assert.equal(new Set(routes.map((r) => r.host)).size, 3);
  for (const r of routes) {
    assert.ok(DOC.includes(r.host));
    assert.equal(r.family, 6);
    assert.equal(r.servername, 'outlook.office365.com');
  }
  assert.equal(err.tries, 3);
});

test("a server's answer ends the tries", async () => {
  let n = 0;
  const err = await overIpv6(
    'outlook.office365.com',
    async () => {
      n += 1;
      throw Object.assign(new Error('refused'), { authenticationFailed: true });
    },
    { retryable: imapRetryable, resolve6 }
  ).catch((e) => e);
  assert.equal(n, 1);
  assert.equal(err.tries, 1);
});

test('a machine with no IPv6 goes by the name', async () => {
  const routes = [];
  const got = await overIpv6(
    'smtp.office365.com',
    async (r) => {
      routes.push(r);
      if (r.family) throw Object.assign(new Error('unreachable'), { code: 'ENETUNREACH' });
      return 'by name';
    },
    { retryable: smtpRetryable, resolve6 }
  );
  assert.equal(got, 'by name');
  assert.deepEqual(routes.at(-1), { host: 'smtp.office365.com' });

  const none = await overIpv6('smtp.office365.com', async (r) => r, { resolve6: async () => [] });
  assert.deepEqual(none, { host: 'smtp.office365.com' });
});

test('other hosts are untouched and never resolved', async () => {
  let asked = 0;
  const got = await overIpv6('smtp.gmail.com', async (r) => r, {
    resolve6: async () => {
      asked += 1;
      return DOC;
    },
  });
  assert.deepEqual(got, { host: 'smtp.gmail.com' });
  assert.equal(asked, 0);
});

test('SMTP: an answer or refused authentication is final, a timeout is not', () => {
  assert.equal(smtpRetryable(timeout()), true);
  assert.equal(smtpRetryable({ code: 'EAUTH', command: 'AUTH XOAUTH2' }), false);
  assert.equal(smtpRetryable({ code: 'EENVELOPE', responseCode: 550 }), false);
});

const M365 = {
  name: 'Test M365',
  host: 'outlook.office365.com',
  port: 993,
  authType: 'oauth2',
  user: 'nobody@example.invalid',
};
const ms365 = { getAccessToken: async () => 'placeholder' };
const vault = { get: () => 'placeholder' };
function manager() {
  const m = new ImapManager([M365], ms365, vault);
  m.resolve6 = resolve6;
  return m;
}

test('IMAP: the IPv6 pin reaches the socket connect, three tries, then the error', async () => {
  const seen = [];
  const real = tls.connect;
  tls.connect = (opts) => {
    seen.push({ ...opts });
    return net.connect({ host: '127.0.0.1', port: closedPort });
  };
  let err;
  try {
    err = await manager().withClient(M365, async () => 'never').catch((e) => e);
  } finally {
    tls.connect = real;
  }
  assert.equal(seen.length, 3);
  for (const o of seen) {
    assert.equal(o.family, 6);
    assert.equal(o.servername, 'outlook.office365.com');
    assert.ok(DOC.includes(o.host));
  }
  assert.equal(err.code, 'ECONNREFUSED');
  assert.equal(err.tries, 3);
});

// Stand-in transports: each records its options; verify fails as told, sendMail is counted.
function fakeTransports(verifyOutcomes) {
  const made = [];
  const sends = [];
  const real = nodemailer.createTransport;
  nodemailer.createTransport = (options) => {
    const t = {
      options,
      verify: async () => {
        const fail = verifyOutcomes.shift();
        if (fail) throw fail();
        return true;
      },
      sendMail: async (msg) => {
        sends.push({ options, msg });
        return { messageId: '<test@example.invalid>' };
      },
      close() {},
    };
    made.push(t);
    return t;
  };
  return { made, sends, restore: () => (nodemailer.createTransport = real) };
}

const MAIL = { to: ['nobody@example.invalid'], subject: 'test', body: 'test', save_to_sent: false };

test('SMTP: tries only verify, then the message goes once over the route that answered', async () => {
  const f = fakeTransports([timeout, null]);
  let out;
  try {
    out = await manager().sendEmail('Test M365', MAIL);
  } finally {
    f.restore();
  }
  assert.equal(out.ok, true);
  assert.equal(f.made.length, 3, 'two verify probes and one send');
  assert.equal(f.sends.length, 1, 'sent once');
  const sent = f.sends[0].options;
  assert.ok(DOC.includes(sent.host), `sent over IPv6, not ${sent.host}`);
  assert.equal(sent.host, f.made[1].options.host, 'over the address that verified');
  assert.equal(sent.servername, 'smtp.office365.com');
  assert.equal(sent.connectionTimeout, 20000);
});

test('SMTP: a refused authentication sends nothing and is not tried again', async () => {
  const f = fakeTransports([() => Object.assign(new Error('Invalid login'), { code: 'EAUTH', responseCode: 535 })]);
  let err;
  try {
    err = await manager().sendEmail('Test M365', MAIL).catch((e) => e);
  } finally {
    f.restore();
  }
  assert.equal(f.made.length, 1);
  assert.equal(f.sends.length, 0);
  assert.equal(err.code, 'EAUTH');
});

test('with the pin off, SMTP makes one transport, by name, and sends once', () =>
  withPinOff(async () => {
    const f = fakeTransports([]);
    let out;
    try {
      out = await manager().sendEmail('Test M365', MAIL);
    } finally {
      f.restore();
    }
    assert.equal(out.ok, true);
    assert.equal(f.made.length, 1, 'no verify probe');
    assert.equal(f.sends.length, 1);
    assert.equal(f.sends[0].options.host, 'smtp.office365.com');
    assert.equal(f.sends[0].options.servername, undefined);
  }));
