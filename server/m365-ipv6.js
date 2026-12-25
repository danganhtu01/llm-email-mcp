// m365-ipv6.js — reach Microsoft 365 over IPv6 while a host's IPv4 path to Exchange Online is dead.
//
// OFF. It was on from 2026-11-13: on OVH every IPv4 connect to Exchange Online's front ends timed out
// past OVH's edge while IPv6 answered (ovh's peer record 600f4a54), and Node's address walk ends on
// IPv4 when IPv6 is slow, so connects hung to their timeout (CA-A-0493, R-3862). The cause was
// Microsoft's worldwide Exchange Online outage, incident EX1550543 (R-3863), since resolved. With
// PIN false, every host is reached by its name, once, as before the pin. The route stays here,
// switched off, in case it is needed again: set PIN to true.
//
// Used by: imap-client.js (IMAP in withClient, SMTP's route in sendEmail) and mail-assistant's
// bin/lib/fetch.mjs (the mail archive's fetch).
//
// While on, each try takes a different IPv6 address of the host, capped at TIMEOUT_MS to connect. A
// try that never reached the server is tried again; a server's answer, a refused login among them, is
// final, so one bad credential is never sent three times. A machine with no IPv6 at all (this module
// also runs on Windows) goes by the name.
import dns from 'node:dns/promises';

export let PIN = false;
// The tests of the pinned route switch it on; nothing else calls this.
export const setPin = (on) => {
  PIN = on;
};
export const TRIES = 3;
export const TIMEOUT_MS = 20000;

// Exchange Online's IMAP and SMTP front ends: outlook.office365.com, smtp.office365.com.
export const isM365Host = (host) => /(^|\.)office365\.com$/i.test(String(host || ''));

// The socket never left this machine over IPv6: no route, no address, no family.
const NO_IPV6 = new Set(['ENETUNREACH', 'EHOSTUNREACH', 'EADDRNOTAVAIL', 'EAFNOSUPPORT']);

// IMAP: imapflow puts the server's own words on responseText, and flags a refused login.
export const imapRetryable = (e) =>
  !(e?.authenticationFailed || e?.responseText || e?.serverResponseCode);

// SMTP: the tries only verify the route (connect, STARTTLS, authenticate, quit), never send, since
// nodemailer labels a socket timeout during DATA 'CONN' too and a repeated send could deliver twice.
// A server's answer (a responseCode, a refused authentication) is final.
export const smtpRetryable = (e) => !(e?.responseCode || e?.code === 'EAUTH');

// The fields a route sets on an ImapFlow's options.
export const imapRouteOptions = (route) =>
  route.family
    ? {
        host: route.host,
        servername: route.servername,
        tls: { family: route.family },
        connectionTimeout: TIMEOUT_MS,
      }
    : { host: route.host };

// The fields a route sets on a nodemailer transport's options. An IPv6 literal pins the family,
// since nodemailer resolves a name IPv4 first.
export const smtpRouteOptions = (route) =>
  route.family
    ? { host: route.host, servername: route.servername, connectionTimeout: TIMEOUT_MS }
    : { host: route.host };

/**
 * Run attempt(route) until one resolves, and return what it returns.
 * For a Microsoft 365 host with the pin on, route is { host: <IPv6 address>, servername: host,
 * family: 6 }, a different address each try, at most `tries` tries; otherwise one try of { host }.
 * Throws the last try's error, with .tries set to the number of tries made.
 */
export async function overIpv6(host, attempt, { retryable, resolve6 = dns.resolve6, tries = TRIES } = {}) {
  if (!PIN || !isM365Host(host)) return attempt({ host });
  let addresses = [];
  try {
    addresses = await resolve6(host);
  } catch {
    addresses = [];
  }
  if (!addresses.length) return attempt({ host });
  const start = Math.floor(Math.random() * addresses.length);
  let last;
  let made = 0;
  while (made < tries) {
    const address = addresses[(start + made) % addresses.length];
    made += 1;
    try {
      return await attempt({ host: address, servername: host, family: 6 });
    } catch (e) {
      last = e;
      if (NO_IPV6.has(e?.code)) return attempt({ host });
      if (!retryable?.(e)) break;
    }
  }
  if (last && typeof last === 'object') last.tries = made;
  throw last;
}
