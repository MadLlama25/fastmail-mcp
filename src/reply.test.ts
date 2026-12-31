import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  buildForwardHtmlBody,
  buildForwardSubject,
  buildForwardTextBody,
  buildQuotedHtmlReply,
  buildQuotedTextReply,
  resolveReplyRecipients,
  shouldSendForward,
  shouldSendReply,
} from './reply.js';

describe('resolveReplyRecipients', () => {
  it('prefers explicit to over the original headers', () => {
    const original = { from: [{ email: 'sender@example.com' }], replyTo: [{ email: 'support@example.com' }] };
    assert.deepEqual(resolveReplyRecipients(['explicit@example.com'], original), ['explicit@example.com']);
  });

  it('prefers the original Reply-To over From', () => {
    const original = { from: [{ email: 'noreply@example.com' }], replyTo: [{ email: 'support@example.com' }] };
    assert.deepEqual(resolveReplyRecipients(undefined, original), ['support@example.com']);
  });

  it('keeps every Reply-To address', () => {
    const original = {
      from: [{ email: 'noreply@example.com' }],
      replyTo: [{ email: 'one@example.com' }, { email: 'two@example.com' }],
    };
    assert.deepEqual(resolveReplyRecipients([], original), ['one@example.com', 'two@example.com']);
  });

  it('falls back to From when Reply-To is missing or empty', () => {
    assert.deepEqual(resolveReplyRecipients(undefined, { from: [{ email: 'sender@example.com' }] }), ['sender@example.com']);
    assert.deepEqual(
      resolveReplyRecipients(undefined, { from: [{ email: 'sender@example.com' }], replyTo: [] }),
      ['sender@example.com'],
    );
  });

  it('returns an empty list when neither header has a usable address', () => {
    assert.deepEqual(resolveReplyRecipients(undefined, {}), []);
  });

  it('replyAll adds original To and Cc, removes own addresses, and dedupes', () => {
    const original = {
      from: [{ email: 'sender@example.com' }],
      to: [{ email: 'Alice@example.com' }, { email: 'me@example.com' }],
      cc: [{ email: 'bob@example.com' }, { email: 'alice@example.com' }, { email: 'ME@example.com' }],
    };
    assert.deepEqual(
      resolveReplyRecipients(undefined, original, { replyAll: true, ownAddresses: ['me@example.com'] }),
      ['sender@example.com', 'Alice@example.com', 'bob@example.com'],
    );
  });

  it('replyAll still honours Reply-To as the primary recipient', () => {
    const original = {
      from: [{ email: 'noreply@example.com' }],
      replyTo: [{ email: 'support@example.com' }],
      to: [{ email: 'team@example.com' }],
      cc: [{ email: 'cc@example.com' }],
    };
    assert.deepEqual(
      resolveReplyRecipients(undefined, original, { replyAll: true, ownAddresses: ['me@example.com'] }),
      ['support@example.com', 'team@example.com', 'cc@example.com'],
    );
  });

  it('explicit to still wins over replyAll auto-selection', () => {
    const original = { from: [{ email: 'sender@example.com' }], to: [{ email: 'team@example.com' }] };
    assert.deepEqual(
      resolveReplyRecipients(['explicit@example.com'], original, { replyAll: true, ownAddresses: ['me@example.com'] }),
      ['explicit@example.com'],
    );
  });

  it('replyAll returns an empty list when every candidate is one of our own addresses', () => {
    const original = { from: [{ email: 'me@example.com' }], to: [{ email: 'me@example.com' }] };
    assert.deepEqual(
      resolveReplyRecipients(undefined, original, { replyAll: true, ownAddresses: ['ME@example.com'] }),
      [],
    );
  });
});

describe('shouldSendReply', () => {
  it('defaults to sending when send is omitted', () => {
    assert.equal(shouldSendReply(undefined), true);
  });

  it('treats lenient false spellings as save-draft', () => {
    assert.equal(shouldSendReply(false), false);
    assert.equal(shouldSendReply('false'), false);
    assert.equal(shouldSendReply('False'), false);
    assert.equal(shouldSendReply(' false '), false);
  });

  it('rejects ambiguous values instead of sending', () => {
    for (const bad of ['0', 'yes', 0, 1]) {
      assert.throws(() => shouldSendReply(bad), (err: any) => err.code === -32602);
    }
  });
});

describe('shouldSendForward', () => {
  it('defaults to sending and accepts lenient false spellings', () => {
    assert.equal(shouldSendForward(undefined), true);
    assert.equal(shouldSendForward('false'), false);
    assert.throws(() => shouldSendForward('0'), (err: any) => err.code === -32602);
  });
});

const quotedEmail = {
  from: [{ name: 'Alice', email: 'alice@example.com' }],
  to: [{ name: 'Me', email: 'me@example.com' }],
  cc: [{ email: 'bob@example.com' }],
  subject: 'Quarterly plan',
  receivedAt: '2026-04-07T14:00:00Z',
  textBody: [{ partId: 't1' }],
  htmlBody: [{ partId: 'h1' }],
  bodyValues: {
    t1: { value: 'Line one\n\nLine three' },
    h1: { value: '<p>Hello <b>there</b></p>' },
  },
};

describe('reply quoting', () => {
  it('quotes the original text with an attribution line and > prefixes', () => {
    assert.equal(
      buildQuotedTextReply(quotedEmail, 'My reply'),
      'My reply\n\nOn Tue, 07 Apr 2026 14:00:00 GMT, Alice <alice@example.com> wrote:\n> Line one\n>\n> Line three',
    );
  });

  it('quotes the original HTML inside a blockquote', () => {
    const html = buildQuotedHtmlReply(quotedEmail, '<p>My reply</p>');
    assert.match(html, /^<p>My reply<\/p>\n\n<div>On Tue, 07 Apr 2026 14:00:00 GMT, Alice &lt;alice@example\.com&gt; wrote:<\/div>\n<blockquote>/);
    assert.ok(html.includes('<p>Hello <b>there</b></p>'));
    assert.ok(html.trimEnd().endsWith('</blockquote>'));
  });

  it('falls back to escaped text for HTML-only-less originals and leaves bodies untouched when there is no original', () => {
    const textOnly = { ...quotedEmail, htmlBody: undefined, bodyValues: { t1: { value: 'a < b & c\nnext' } } };
    const html = buildQuotedHtmlReply(textOnly, '<p>Reply</p>');
    assert.ok(html.includes('<p>a &lt; b &amp; c<br>\nnext</p>'));
    assert.equal(buildQuotedTextReply({}, 'Reply'), 'Reply');
    assert.equal(buildQuotedHtmlReply({}, '<p>Reply</p>'), '<p>Reply</p>');
  });
});

describe('forward helpers', () => {
  it('prefixes the subject only once', () => {
    assert.equal(buildForwardSubject('Quarterly plan'), 'Fwd: Quarterly plan');
    assert.equal(buildForwardSubject('Fwd: Quarterly plan'), 'Fwd: Quarterly plan');
    assert.equal(buildForwardSubject('FW: Quarterly plan'), 'FW: Quarterly plan');
    assert.equal(buildForwardSubject(undefined), 'Fwd:');
  });

  it('builds a text forward with comment, header block, and original body', () => {
    const text = buildForwardTextBody(quotedEmail, 'FYI');
    assert.ok(text.startsWith('FYI\n\n---------- Forwarded message ---------\n'));
    assert.ok(text.includes('From: Alice <alice@example.com>'));
    assert.ok(text.includes('Date: Tue, 07 Apr 2026 14:00:00 GMT'));
    assert.ok(text.includes('Subject: Quarterly plan'));
    assert.ok(text.includes('To: Me <me@example.com>'));
    assert.ok(text.includes('Cc: bob@example.com'));
    assert.ok(text.endsWith('Line one\n\nLine three'));
  });

  it('builds an HTML forward with escaped headers and original HTML', () => {
    const html = buildForwardHtmlBody(quotedEmail, '<p>FYI</p>');
    assert.ok(html.startsWith('<p>FYI</p>\n\n<div>\n<pre>'));
    assert.ok(html.includes('From: Alice &lt;alice@example.com&gt;'));
    assert.ok(html.includes('<p>Hello <b>there</b></p>'));
    const textOnly = buildForwardHtmlBody({ ...quotedEmail, htmlBody: undefined }, undefined);
    assert.ok(textOnly.includes('<p>Line one<br>\n<br>\nLine three</p>'));
  });
});
