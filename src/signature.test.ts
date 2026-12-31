import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  autoSignatureEnabled,
  hasTextSignature,
  hasHtmlSignature,
  appendTextSignature,
  appendHtmlSignature,
  applyIdentitySignature,
} from './signature.js';

// Real values from a Fastmail identity: the signature block and the "never
// configured" placeholder the server stores for identities with no signature.
const TEXT_SIG = 'Best Regards, \n\nThe Example Team.\n\n\n';
const HTML_SIG = '<div><div><span>Best Regards,&nbsp;</span></div><div><span>The Example Team.</span></div><div><img src="https://example.com/logo.png"><br></div></div><div><br></div>';
const EMPTY_HTML_SIG = '<div><br></div><div><br></div>';

describe('autoSignatureEnabled', () => {
  it('accepts only the opt-in values, ignoring case and surrounding whitespace', () => {
    for (const value of [' 1 ', 'True', '\tYES\n', 'oN']) {
      assert.equal(autoSignatureEnabled({ FASTMAIL_AUTO_SIGNATURE: value }), true, value);
    }
  });

  it('defaults to off for missing or unrecognized values', () => {
    assert.equal(autoSignatureEnabled({}), false);
    for (const value of ['', ' ', '0', 'false', 'no', 'off', '01', 'trueish']) {
      assert.equal(autoSignatureEnabled({ FASTMAIL_AUTO_SIGNATURE: value }), false, value);
    }
  });
});

describe('hasTextSignature', () => {
  it('accepts a signature with content', () => {
    assert.equal(hasTextSignature(TEXT_SIG), true);
  });

  it('rejects whitespace-only, the Fastmail empty-signature representation', () => {
    assert.equal(hasTextSignature('\n'), false);
    assert.equal(hasTextSignature('   \n\t '), false);
    assert.equal(hasTextSignature(''), false);
  });

  it('rejects absent values rather than throwing', () => {
    assert.equal(hasTextSignature(undefined), false);
    assert.equal(hasTextSignature(null), false);
  });
});

describe('hasHtmlSignature', () => {
  it('accepts markup with visible text', () => {
    assert.equal(hasHtmlSignature('<div>Best Regards</div>'), true);
  });

  it('rejects markup that renders as nothing', () => {
    assert.equal(hasHtmlSignature(EMPTY_HTML_SIG), false);
    assert.equal(hasHtmlSignature('<div><span></span></div>'), false);
    assert.equal(hasHtmlSignature('<div>&nbsp;&nbsp;</div>'), false);
  });

  it('accepts an image-only signature — a logo is content with no text', () => {
    assert.equal(hasHtmlSignature('<div><img src="https://example.com/logo.png"></div>'), true);
  });

  it('accepts a link-only signature', () => {
    assert.equal(hasHtmlSignature('<div><a href="https://example.com"></a></div>'), true);
  });

  it('treats unclosed tag markup as empty rather than visible text', () => {
    assert.equal(hasHtmlSignature('<div><span'), false);
    assert.equal(hasHtmlSignature('<div><span><b></b></span></div>'), false);
  });
});

describe('appendTextSignature', () => {
  it('signs the reply when quoted history ends with the same signature', () => {
    const quote = '> Original\n> Sam';
    const signed = `Reply\n\nSam\n\n${quote}`;
    assert.equal(appendTextSignature(`Reply\n\n${quote}`, 'Sam'), signed);
    assert.equal(appendTextSignature(signed, 'Sam'), signed);
  });

  it('preserves an existing single-line signature below the quote', () => {
    const signed = 'Reply\n\n> Original\n\nSam\n';
    assert.equal(appendTextSignature(signed, 'Sam'), signed);
  });

  it('signs above the first quoted line and preserves the entire quote', () => {
    const quote = '  > First line\r\n> Second line  \r\n';
    assert.equal(appendTextSignature(`Reply  \r\n\r\n${quote}`, 'Sam'), `Reply\n\nSam\n\n${quote}`);
  });

  it('signs above an attribution before any quoted lines', () => {
    const quote = 'On Mon, 1 Jan 2024 at 10:00 Alex wrote:\n> Original';
    assert.equal(appendTextSignature(`Reply\n${quote}`, 'Sam'), `Reply\n\nSam\n\n${quote}`);
  });

  it('signs above an attribution when unprefixed history ends with the same signature', () => {
    const quote = 'On Monday Alex wrote:\nOriginal\n\nSam';
    const signed = `Reply\n\nSam\n\n${quote}`;
    assert.equal(appendTextSignature(`Reply\n\n${quote}`, 'Sam'), signed);
    assert.equal(appendTextSignature(signed, 'Sam'), signed);
  });

  it('recognises an indented attribution without a colon', () => {
    const quote = '  On Monday Alex wrote  \nOriginal';
    assert.equal(appendTextSignature(`Reply\n${quote}`, 'Sam'), `Reply\n\nSam\n\n${quote}`);
  });

  it('appends at the end when quote markers only appear within a line', () => {
    const body = 'On Monday I wrote: 3 > 2.\nThanks.  ';
    assert.equal(appendTextSignature(body, 'Sam'), `${body.trimEnd()}\n\nSam`);
  });

  it('leaves a reply signed above the quote or at the end unchanged', () => {
    const above = `Edited reply\n\n${TEXT_SIG.trimEnd()}\n\n> Original\n`;
    const below = `Reply\n\n> Original\n\n${TEXT_SIG}`;
    assert.equal(appendTextSignature(above, TEXT_SIG), above);
    assert.equal(appendTextSignature(below, TEXT_SIG), below);
  });

  it('leaves empty and whitespace-only replies untouched', () => {
    for (const body of ['', ' \t\n']) assert.equal(appendTextSignature(body, TEXT_SIG), body);
  });

  it('separates body and signature by exactly one blank line', () => {
    assert.equal(appendTextSignature('Hello.', TEXT_SIG), `Hello.\n\n${TEXT_SIG}`);
  });

  it('collapses existing trailing whitespace instead of compounding it', () => {
    assert.equal(appendTextSignature('Hello.\n\n\n', TEXT_SIG), `Hello.\n\n${TEXT_SIG}`);
  });

  it('is idempotent — re-signing does not stack a second copy', () => {
    const once = appendTextSignature('Hello.', TEXT_SIG);
    assert.equal(appendTextSignature(once, TEXT_SIG), once);
  });

  it('preserves a multiline signature replayed with CRLF at the end or above a quote', () => {
    const signature = 'Sam\nSupport';
    for (const body of ['Reply', 'Reply\n\n> Original  \n']) {
      const signed = appendTextSignature(body, signature).replace(/\n/g, '\r\n');
      assert.equal(appendTextSignature(signed, signature), signed);
    }
  });

  it('treats a trailing-whitespace variant as already signed', () => {
    const signed = `Hello.\n\n${TEXT_SIG.trimEnd()}`;
    assert.equal(appendTextSignature(signed, TEXT_SIG), signed);
  });

  it('leaves the body untouched when the signature is blank', () => {
    assert.equal(appendTextSignature('Hello.', '\n'), 'Hello.');
    assert.equal(appendTextSignature('Hello.', undefined), 'Hello.');
  });

  it('never synthesises a body from an empty one', () => {
    assert.equal(appendTextSignature('', TEXT_SIG), '');
  });
});

describe('appendHtmlSignature', () => {
  it('leaves whitespace-only bodies untouched', () => {
    const body = ' \t\r\n ';
    assert.equal(appendHtmlSignature(body, HTML_SIG), body);
  });

  it('signs before the closing body tag regardless of case and preserves replay', () => {
    const reply = '<html><body><p>Reply</p>';
    for (const end of ['</body></html>', '</BoDy></html>']) {
      const signed = reply + HTML_SIG + end;
      assert.equal(appendHtmlSignature(reply + end, HTML_SIG), signed);
      assert.equal(appendHtmlSignature(signed, HTML_SIG), signed);
    }
  });

  it('signs before quoted history in a full document and preserves replay', () => {
    const reply = '<html><body><p>Reply</p>';
    const history = '<blockquote>Original</blockquote></body></html>';
    const signed = reply + HTML_SIG + history;
    assert.equal(appendHtmlSignature(reply + history, HTML_SIG), signed);
    assert.equal(appendHtmlSignature(signed, HTML_SIG), signed);
  });

  it('signs the reply even when the quoted original is already signed', () => {
    const reply = '<p>Reply</p>';
    const quote = `<blockquote><p>Original</p>${HTML_SIG}</blockquote>`;
    const signed = reply + HTML_SIG + quote;
    assert.equal(appendHtmlSignature(reply + quote, HTML_SIG), signed);
    assert.equal(appendHtmlSignature(signed, HTML_SIG), signed);
  });

  it('signs immediately before the first blockquote, preserving surrounding markup', () => {
    const reply = '<p>Reply</p>\n';
    const quote = '<BLOCKQUOTE type="cite">First</BLOCKQUOTE><blockquote>Second</blockquote>\n';
    assert.equal(appendHtmlSignature(reply + quote, HTML_SIG), reply + HTML_SIG + quote);
  });

  it('appends at the trimmed end without a blockquote', () => {
    assert.equal(appendHtmlSignature('<p>Reply</p>  \n', HTML_SIG), `<p>Reply</p>${HTML_SIG}`);
  });

  it('leaves a signature above a blockquote unchanged on replay', () => {
    const signed = `<p>Edited reply</p>${HTML_SIG}\n<blockquote>Original</blockquote>`;
    assert.equal(appendHtmlSignature(signed, HTML_SIG), signed);
  });

  it('appends without inserting a separator', () => {
    assert.equal(appendHtmlSignature('<div>Hi</div>', HTML_SIG), `<div>Hi</div>${HTML_SIG}`);
  });

  it('is idempotent', () => {
    const once = appendHtmlSignature('<div>Hi</div>', HTML_SIG);
    assert.equal(appendHtmlSignature(once, HTML_SIG), once);
  });

  it('skips the empty-signature placeholder', () => {
    assert.equal(appendHtmlSignature('<div>Hi</div>', EMPTY_HTML_SIG), '<div>Hi</div>');
  });

  it('never synthesises a body from an empty one', () => {
    assert.equal(appendHtmlSignature('', HTML_SIG), '');
  });
});

describe('applyIdentitySignature', () => {
  const identity = { textSignature: TEXT_SIG, htmlSignature: HTML_SIG };

  it('signs both parts when both are present', () => {
    const result = applyIdentitySignature({ textBody: 'Hi.', htmlBody: '<div>Hi.</div>' }, identity);
    assert.equal(result.textBody, `Hi.\n\n${TEXT_SIG}`);
    assert.equal(result.htmlBody, `<div>Hi.</div>${HTML_SIG}`);
  });

  it('keeps an absent part absent — a text-only message stays text-only', () => {
    const result = applyIdentitySignature({ textBody: 'Hi.' }, identity);
    assert.equal(result.textBody, `Hi.\n\n${TEXT_SIG}`);
    assert.equal(result.htmlBody, undefined);
  });

  it('keeps an absent text part absent for an html-only message', () => {
    const result = applyIdentitySignature({ htmlBody: '<div>Hi.</div>' }, identity);
    assert.equal(result.textBody, undefined);
    assert.equal(result.htmlBody, `<div>Hi.</div>${HTML_SIG}`);
  });

  it('passes bodies through when the identity has no signature fields', () => {
    const result = applyIdentitySignature({ textBody: 'Hi.', htmlBody: '<div>Hi.</div>' }, {});
    assert.equal(result.textBody, 'Hi.');
    assert.equal(result.htmlBody, '<div>Hi.</div>');
  });

  it('passes bodies through when there is no identity at all', () => {
    const result = applyIdentitySignature({ textBody: 'Hi.' }, undefined);
    assert.equal(result.textBody, 'Hi.');
  });

  it('signs only the configured half when the identity defines one signature', () => {
    const result = applyIdentitySignature(
      { textBody: 'Hi.', htmlBody: '<div>Hi.</div>' },
      { textSignature: TEXT_SIG, htmlSignature: EMPTY_HTML_SIG },
    );
    assert.equal(result.textBody, `Hi.\n\n${TEXT_SIG}`);
    assert.equal(result.htmlBody, '<div>Hi.</div>');
  });
});
