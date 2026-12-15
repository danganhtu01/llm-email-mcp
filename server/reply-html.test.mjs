// reply-html.test.mjs — the HTML part of a reply (mail-assistant ML-041, R-5108; his Telegram 31751).
//
// A mail reader shows a message's HTML part when it has one. A reply sent with a plain body, no html_body and an HTML original
// got an HTML part that held only the quote, so the reader showed the reply blank above it while the plain-text part held the
// text. The HTML part must carry the reply too: derived from the plain body, escaped, with <br> for each line break (not
// white-space:pre-wrap, which Outlook's Word engine and some webmail sanitisers drop), then the quote. A plain-text original
// quoted below a reply is escaped the same way, so markup in a stranger's mail is never live in his reply.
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

const original = (type, text) =>
  [
    'From: Sender <sender@example.invalid>',
    'To: box@example.invalid',
    'Subject: Question',
    'Message-ID: <orig@example.invalid>',
    'Date: Mon, 14 Dec 2026 04:44:01 +0000',
    'MIME-Version: 1.0',
    `Content-Type: ${type}; charset=utf-8`,
    '',
    text,
    '',
  ].join('\r\n');

const HTML_ORIGINAL = original('text/html', '<p>The original <b>question</b></p>');
const TEXT_ORIGINAL = original('text/plain', 'The original question');
// A stranger's plain text with live markup in it, and a name with an address in angle brackets.
const HOSTILE_TEXT = 'Hi <b>x</b> & a<b\r\nName <a@b.com> wrote\r\n</blockquote><img src=x>';
const HOSTILE_ORIGINAL = original('text/plain', HOSTILE_TEXT);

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

// The text a mail reader shows from the derived body: the div's content, each <br> a line break, its three entities put back.
const unwrap = (html) =>
  html
    .match(/^<div>([\s\S]*?)<\/div><br><br><blockquote>/)[1]
    .replace(/<br>/g, '\n')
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
  assert.ok(!p.html.includes('pre-wrap'), 'line breaks are <br>, not white-space:pre-wrap');
});

test('a reply with a plain body and an HTML original: the body is escaped in the HTML part', async () => {
  const p = await compose(HTML_ORIGINAL, { body: BODY });
  assert.ok(p.html.includes('A &amp; B &lt;c&gt; "d"<br>1. một<br>2. hai'), 'the raw HTML carries the escaped body, a <br> per line break');
  assert.ok(!p.html.includes('<c>'), 'markup in the body is not live');
});

test('a reply with its own html_body keeps that HTML as written', async () => {
  const p = await compose(HTML_ORIGINAL, { body: BODY, html_body: '<p>mine</p>' });
  assert.ok(p.html.startsWith('<p>mine</p><br><br><blockquote>'));
  assert.ok(!p.html.includes('Kính gửi'), 'no second copy of the body is derived');
});

test('a reply with html_body to a plain-text original: the original text is escaped in the quote', async () => {
  const p = await compose(HOSTILE_ORIGINAL, { body: BODY, html_body: '<p>mine</p>' });
  assert.ok(
    p.html.includes('Hi &lt;b&gt;x&lt;/b&gt; &amp; a&lt;b<br>Name &lt;a@b.com&gt; wrote<br>&lt;/blockquote&gt;&lt;img src=x&gt;'),
    'the stranger\'s text is escaped, a <br> per line break'
  );
  assert.ok(!p.html.includes('<img'), 'no image tag from the original is live');
  assert.equal(p.html.split('</blockquote>').length, 2, 'the quote closes once, with our own tag');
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
