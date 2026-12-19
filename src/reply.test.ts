import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { resolveReplyRecipients, shouldSendReply } from './reply.js';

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
