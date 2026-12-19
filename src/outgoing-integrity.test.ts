import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { FastmailAuth } from './auth.js';
import { formatPostSendCleanupWarning } from './error-format.js';
import { registerSecret } from './coerce.js';

const ACCOUNT_ID = 'acct-123';
const IDENTITY = { id: 'id-1', name: 'Test User', email: 'me@example.com' };
const DRAFTS = { id: 'mb-drafts', name: 'Drafts', role: 'drafts' };
const SENT = { id: 'mb-sent', name: 'Sent', role: 'sent' };

function makeClient(): JmapClient {
  const client = new JmapClient(new FastmailAuth({ apiToken: 'fake-token' }));
  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: {},
  }));
  mock.method(client, 'getIdentities', async () => [IDENTITY]);
  mock.method(client, 'getMailboxes', async () => [DRAFTS, SENT]);
  return client;
}

describe('post-send cleanup verification', () => {
  let client: JmapClient;
  beforeEach(() => { client = makeClient(); });

  it('sendEmail retries a failed implicit Email/set once and succeeds', async () => {
    const req = mock.method(client, 'makeRequest', async (request: any) => {
      if (request.methodCalls[0][0] === 'Email/set' && request.methodCalls[0][2] === 'fixCleanup') {
        return { methodResponses: [['Email/set', { updated: { 'email-new': null } }, 'fixCleanup']] };
      }
      return {
        methodResponses: [
          ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
          ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
          ['Email/set', { notUpdated: { 'email-new': { type: 'forbidden', description: 'cannot move' } } }, 'submitEmail'],
        ],
      };
    });

    assert.equal(await client.sendEmail({ to: ['bob@example.com'], subject: 'Test', textBody: 'Hello' }), 'sub-1');
    assert.equal(req.mock.callCount(), 2);
    const fix = req.mock.calls[1].arguments[0];
    assert.equal(fix.methodCalls[0][0], 'Email/set');
    assert.equal(fix.methodCalls[0][2], 'fixCleanup');
    const patch = fix.methodCalls[0][1].update['email-new'];
    assert.deepEqual(patch.mailboxIds, { 'mb-sent': true });
    assert.deepEqual(patch.keywords, { $seen: true });
  });

  it('sendEmail reports sent-but-cleanup-failed without retrying submission', async () => {
    const req = mock.method(client, 'makeRequest', async (request: any) => {
      if (request.methodCalls[0][0] === 'Email/set' && request.methodCalls[0][2] === 'fixCleanup') {
        return { methodResponses: [['Email/set', { notUpdated: { 'email-new': { type: 'forbidden', description: 'still forbidden' } } }, 'fixCleanup']] };
      }
      return {
        methodResponses: [
          ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
          ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
          ['Email/set', { notUpdated: { 'email-new': { type: 'forbidden', description: 'cannot move' } } }, 'submitEmail'],
        ],
      };
    });

    await assert.rejects(
      () => client.sendEmail({ to: ['bob@example.com'], subject: 'Test', textBody: 'Hello' }),
      (err: Error) => {
        assert.match(err.message, /was sent/i);
        assert.match(err.message, /sub-1/);
        assert.match(err.message, /email-new/);
        assert.match(err.message, /do not resend/i);
        return true;
      },
    );
    assert.equal(req.mock.callCount(), 2, 'must never submit a second time');
    assert.equal(req.mock.calls.filter((c: any) => c.arguments[0].methodCalls.some((m: any) => m[0] === 'EmailSubmission/set')).length, 1);
  });

  it('sendEmail accepts a confirmed implicit cleanup response without follow-up', async () => {
    const req = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
        ['Email/set', { updated: { 'email-new': null } }, 'submitEmail'],
      ],
    }));

    assert.equal(await client.sendEmail({ to: ['bob@example.com'], subject: 'Test', textBody: 'Hello' }), 'sub-1');
    assert.equal(req.mock.callCount(), 1);
  });

  it('sendEmail falls back to Email/get readback when the implicit response is omitted', async () => {
    const req = mock.method(client, 'makeRequest', async (request: any) => {
      if (request.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [{ id: 'email-new', keywords: { $seen: true }, mailboxIds: { 'mb-sent': true } }] }, 'checkCleanup']] };
      }
      return {
        methodResponses: [
          ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
          ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
        ],
      };
    });

    assert.equal(await client.sendEmail({ to: ['bob@example.com'], subject: 'Test', textBody: 'Hello' }), 'sub-1');
    assert.equal(req.mock.callCount(), 2);
    const check = req.mock.calls[1].arguments[0];
    assert.equal(check.methodCalls[0][0], 'Email/get');
    assert.deepEqual(check.methodCalls[0][1].properties.includes('mailboxIds'), true);
  });

  it('sendDraft retries cleanup with $draft removed and reports persistent failure clearly', async () => {
    const draft = {
      id: 'draft-1',
      from: [{ email: 'me@example.com' }],
      to: [{ email: 'bob@example.com' }],
      cc: [], bcc: [],
      keywords: { $draft: true },
    };
    const req = mock.method(client, 'makeRequest', async (request: any) => {
      if (request.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [draft] }, 'getEmail']] };
      }
      if (request.methodCalls[0][2] === 'fixCleanup') {
        return { methodResponses: [['Email/set', { updated: { 'draft-1': null } }, 'fixCleanup']] };
      }
      return {
        methodResponses: [
          ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft'],
          ['Email/set', { notUpdated: { 'draft-1': { type: 'forbidden', description: 'cannot move' } } }, 'submitDraft'],
        ],
      };
    });

    assert.equal(await client.sendDraft('draft-1'), 'sub-1');
    const fix = req.mock.calls[2].arguments[0];
    assert.equal(fix.methodCalls[0][0], 'Email/set');
    const patch = fix.methodCalls[0][1].update['draft-1'];
    assert.deepEqual(patch.mailboxIds, { 'mb-sent': true });
    assert.equal(patch['keywords/$draft'], null);
    assert.equal(patch['keywords/$seen'], true);
  });
});

describe('post-send cleanup warning redaction', () => {
  it('redacts credentials before returning the cleanup warning to the MCP client', () => {
    registerSecret('plain-audit-secret');
    const out = formatPostSendCleanupWarning(
      'Email was sent (submission ID: sub-1), but post-send cleanup failed: Authorization: Bearer synthetic-token and plain-audit-secret',
    );
    assert.match(out, /^WARNING: /);
    assert.doesNotMatch(out, /synthetic-token/);
    assert.doesNotMatch(out, /plain-audit-secret/);
    assert.match(out, /Bearer \[REDACTED\]/);
  });
});

describe('updateDraft preservation', () => {
  let client: JmapClient;
  beforeEach(() => { client = makeClient(); });

  const multiPartDraft = {
    id: 'draft-1',
    subject: 'Old',
    from: [{ email: 'me@example.com' }],
    to: [{ email: 'bob@example.com' }],
    cc: [], bcc: [],
    replyTo: null,
    inReplyTo: ['<orig@example.com>'],
    references: ['<orig@example.com>'],
    mailboxIds: { 'mb-drafts': true },
    keywords: { $draft: true, $flagged: true, $seen: true, $custom: true },
    textBody: [
      { partId: 't1', type: 'text/plain', size: 5 },
      { partId: 't2', type: 'text/plain', size: 6 },
    ],
    htmlBody: [{ partId: 'h1', type: 'text/html', size: 20 }],
    bodyValues: {
      t1: { value: 'Hello' },
      t2: { value: 'World' },
      h1: { value: '<p>Hello</p>' },
    },
    attachments: [],
  };

  it('preserves all keywords and every body part/value on a subject-only edit', async () => {
    const req = mock.method(client, 'makeRequest', async (request: any) => {
      if (request.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [multiPartDraft], state: 's1' }, 'getEmail']] };
      }
      if (request.methodCalls[0][2] === 'updateDraft') {
        return { methodResponses: [['Email/set', { created: { draft: { id: 'new-1' } }, newState: 's2' }, 'updateDraft']] };
      }
      return { methodResponses: [['Email/set', { destroyed: ['draft-1'], newState: 's3' }, 'removeOriginalDraft']] };
    });

    assert.equal(await client.updateDraft('draft-1', { subject: 'New' }), 'new-1');
    const create = req.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(create.subject, 'New');
    assert.deepEqual(create.keywords, { $draft: true, $flagged: true, $seen: true, $custom: true });
    assert.deepEqual(create.textBody.map((p: any) => p.partId), ['t1', 't2']);
    assert.deepEqual(create.htmlBody.map((p: any) => p.partId), ['h1']);
    assert.equal(create.bodyValues.t1.value, 'Hello');
    assert.equal(create.bodyValues.t2.value, 'World');
    assert.equal(create.bodyValues.h1.value, '<p>Hello</p>');
  });

  it('replaces only the MIME type the caller provided', async () => {
    const req = mock.method(client, 'makeRequest', async (request: any) => {
      if (request.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [multiPartDraft], state: 's1' }, 'getEmail']] };
      }
      if (request.methodCalls[0][2] === 'updateDraft') {
        return { methodResponses: [['Email/set', { created: { draft: { id: 'new-1' } }, newState: 's2' }, 'updateDraft']] };
      }
      return { methodResponses: [['Email/set', { destroyed: ['draft-1'], newState: 's3' }, 'removeOriginalDraft']] };
    });

    await client.updateDraft('draft-1', { textBody: 'Fresh text' });
    const create = req.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(create.textBody.length, 1);
    assert.equal(create.bodyValues.text.value, 'Fresh text');
    assert.deepEqual(create.htmlBody.map((p: any) => p.partId), ['h1']);
    assert.equal(create.bodyValues.h1.value, '<p>Hello</p>');
  });

  it('fails before creating anything when an existing part has no body value to preserve', async () => {
    const broken = { ...multiPartDraft, bodyValues: { h1: { value: '<p>Hello</p>' } } };
    const req = mock.method(client, 'makeRequest', async (request: any) => {
      if (request.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [broken], state: 's1' }, 'getEmail']] };
      }
      throw new Error('should not write');
    });

    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'New' }),
      /original draft was not changed/i,
    );
    assert.equal(req.mock.callCount(), 1);
  });
});
