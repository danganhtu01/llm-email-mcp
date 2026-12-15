// reply-html.test.mjs — the HTML part of a reply (mail-assistant ML-041, R-5108; his Telegram 31751).
//
// A mail reader shows a message's HTML part when it has one. A reply sent with a plain body, no html_body and an HTML original
// got an HTML part that held only the quote, so the reader showed the reply blank above it while the plain-text part held the
// text. The HTML part must carry the reply too: derived from the plain body, escaped and pre-wrapped, then the quote.
//
// Run from server/: node --test reply-html.test.mjs
// Nothing here reaches a mail server, a token cache or a credential: the original message is a stand-in handed back by a fake
// IMAP client, and the message is only composed, never sent. The keyring is stood in for first (no-keyring.mjs).
import './no-keyring.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { simpleParser } from 'mailparser';
import { ImapManager } from './imap-client.js';

const account = { name: 'Test', user: 'box@example.invalid', authType: 'password', host: 'imap.example.invalid' };

const HTML_ORIGINAL = [
  'From: Sender <sender@example.invalid>',
  'To: box@example.invalid',
  'Subject: Question',
  'Message-ID: <orig@example.invalid>',
  'Date: Mon, 14 Dec 2026 04:44:01 +0000',
  'MIME-Version: 1.0',
  'Content-Type: text/html; charset=utf-8',
  '',
  '<p>The original <b>question</b></p>',
  '',
].join('\r\n');

const TEXT_ORIGINAL = HTML_ORIGINAL.replace('text/html', 'text/plain').replace('<p>The original <b>question</b></p>', 'The original question');

// An ImapManager whose IMAP session hands back `source` as the original message.
function managerWith(source) {
  const m = new ImapManager([account], {}, {});
  const client = {
    mailboxOpen: async () => {},
    fetchOne: async () => ({
      source: Buffer.from(source),
      envelope: { messageId: '<orig@example.invalid>', subject: 'Question', date: new Date('2026-12-14T04:44:01Z') },
    }),
  };
  m.withClient = async (_account, fn) => fn(client);
  return m;
}

async function compose(source, opts) {
  const m = managerWith(source);
  const { raw } = await m._composeMessage(account, { to: ['sender@example.invalid'], reply_to_uid: '1', ...opts });
  return simpleParser(raw);
}

// The text a mail reader shows from the pre-wrapped div: the div's content with its three entities put back.
const unwrap = (html) =>
  html
    .match(/^<div style="white-space:pre-wrap">([\s\S]*?)<\/div><br><br><blockquote>/)[1]
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');

const BODY = 'Kính gửi DHL,\n\nA & B <c> "d"\n1. một\n2. hai\n\nĐặng Anh Tú';

test('a reply with a plain body and an HTML original: the HTML part carries the body, then the quote', async () => {
  const p = await compose(HTML_ORIGINAL, { body: BODY });
  assert.ok(p.html, 'the reply has an HTML part');
  assert.equal(unwrap(p.html), BODY, 'the HTML part shows the body exactly, before the quote');
  assert.ok(p.html.includes('<blockquote><p>The original <b>question</b></p>'), 'the original is quoted below');
  assert.ok(p.text.startsWith(BODY + '\n\nOn '), 'the plain-text part is unchanged: the body, then the quote');
});

test('a reply with its own html_body keeps that HTML as written', async () => {
  const p = await compose(HTML_ORIGINAL, { body: BODY, html_body: '<p>mine</p>' });
  assert.ok(p.html.startsWith('<p>mine</p><br><br><blockquote>'));
  assert.ok(!p.html.includes('pre-wrap'), 'no second copy of the body is derived');
});

test('a reply to a plain-text original with a plain body stays plain text', async () => {
  const p = await compose(TEXT_ORIGINAL, { body: BODY });
  assert.equal(p.html, false, 'no HTML part is made where there was none');
  assert.ok(p.text.startsWith(BODY));
});

test('a reply with no body and an HTML original makes no empty wrapper div', async () => {
  const p = await compose(HTML_ORIGINAL, {});
  assert.ok(p.html.startsWith('<br><br><blockquote>'));
});
