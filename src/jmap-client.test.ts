import { describe, it, beforeEach, afterEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { homedir } from 'os';
import { resolve, join, basename, sep } from 'path';
import { JmapClient, type JmapRequest } from './jmap-client.js';
import { FastmailAuth } from './auth.js';

// ---------- helpers ----------

const ACCOUNT_ID = 'acct-123';
const IDENTITY = { id: 'id-1', name: 'Test User', email: 'me@example.com', mayDelete: false };
const DRAFTS_MAILBOX = { id: 'mb-drafts', name: 'Drafts', role: 'drafts' };

function makeClient(): JmapClient {
  const auth = new FastmailAuth({ apiToken: 'fake-token' });
  const client = new JmapClient(auth);

  // Stub getSession so no network call is made
  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: {},
  }));

  // Default stubs — tests override as needed
  mock.method(client, 'getIdentities', async () => [IDENTITY]);
  mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX]);

  return client;
}

function stubMakeRequest(client: JmapClient, response: any) {
  mock.method(client, 'makeRequest', async () => response);
}

// ---------- tests ----------

describe('Masked Email capability availability', () => {
  for (const hasSessionCapability of [false, true]) {
    it(`rejects unavailable ownership on the selected mail account (session capability: ${hasSessionCapability})`, async () => {
      const client = makeClient();
      const capability = 'https://www.fastmail.com/dev/maskedemail';
      mock.method(client, 'getSession', async () => ({
        apiUrl: 'https://api.example.com/jmap/api/', accountId: ACCOUNT_ID,
        capabilities: hasSessionCapability ? { [capability]: {} } : {},
        accounts: { other: { accountCapabilities: { [capability]: {} } } },
        primaryAccounts: { [capability]: 'other' },
      }));
      const requests = mock.method(client, 'makeRequest', async () => { throw new Error('Unexpected write or ownership lookup'); });
      await assert.rejects(client.createDraft({ from: 'mask@example.com', subject: 'Draft' }), /ownership lookup is unavailable/);
      await assert.rejects(client.sendEmail({ from: 'mask@example.com', to: ['recipient@example.com'], subject: 'Message', textBody: 'Body' }), /ownership lookup is unavailable/);
      assert.equal(requests.mock.callCount(), 0);
    });
  }
});

describe('createDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  // 1. Happy path
  it('returns email ID on success', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-42' } } }, 'createDraft'],
      ],
    });

    const id = await client.createDraft({ subject: 'Hello' });
    assert.equal(id, 'email-42');
  });

  // 2. Correct JMAP request structure
  it('sends correct JMAP request structure', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-1' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Test', textBody: 'body' });

    assert.equal(makeReq.mock.calls.length, 1);
    const request = makeReq.mock.calls[0].arguments[0];

    // capabilities
    assert.deepEqual(request.using, [
      'urn:ietf:params:jmap:core',
      'urn:ietf:params:jmap:mail',
    ]);

    // method
    assert.equal(request.methodCalls[0][0], 'Email/set');

    // accountId
    assert.equal(request.methodCalls[0][1].accountId, ACCOUNT_ID);

    // email object shape
    const emailObj = request.methodCalls[0][1].create.draft;
    assert.equal(emailObj.subject, 'Test');
    assert.deepEqual(emailObj.from, [{ name: 'Test User', email: 'me@example.com' }]);
    assert.deepEqual(emailObj.keywords, { $draft: true });
    assert.equal(emailObj.mailboxIds[DRAFTS_MAILBOX.id], true);
  });

  // 3. Bug 1 regression — JMAP method-level error throws
  it('throws on JMAP method-level error', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['error', { type: 'unknownMethod', description: 'bad call' }, 'createDraft'],
      ],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /unknownMethod/);
        assert.match(err.message, /bad call/);
        return true;
      },
    );
  });

  // 4. Bug 2 regression — notCreated includes server type + description
  it('throws with server-provided error details from notCreated', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        [
          'Email/set',
          {
            notCreated: {
              draft: { type: 'invalidProperties', description: 'subject too long' },
            },
          },
          'createDraft',
        ],
      ],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /invalidProperties/);
        assert.match(err.message, /subject too long/);
        return true;
      },
    );
  });

  // 5. Bug 3 regression — missing created.draft.id throws
  it('throws when created.draft.id is missing', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { created: { draft: {} } }, 'createDraft'],
      ],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /no email ID/);
        return true;
      },
    );
  });

  // 6. Validation — empty input throws
  it('throws when no meaningful fields are provided', async () => {
    await assert.rejects(
      () => client.createDraft({}),
      (err: Error) => {
        assert.match(err.message, /at least one/i);
        return true;
      },
    );
  });

  // 7. Custom from address used correctly
  it('uses custom from address when provided', async () => {
    const altIdentity = { id: 'id-2', name: 'Alias User', email: 'alias@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [IDENTITY, altIdentity]);

    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-7' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Hi', from: 'alias@example.com' });

    const emailObj = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Alias User', email: 'alias@example.com' }]);
  });

  // 8. Invalid from address throws
  it('throws when from address is not a verified identity', async () => {
    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'nobody@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  // 8b. Wildcard identity matches concrete from address
  it('matches wildcard identity for from address', async () => {
    const wildcardIdentity = { id: 'id-wild', name: 'Wild User', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Hi', from: 'work@example.com' });

    const emailObj = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Wild User', email: 'work@example.com' }]);
  });

  // 8c. Bare @ rejected (no local part)
  it('rejects bare @ address against wildcard identity', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: '@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  // 8d. Wildcard identity does not match different domain
  it('rejects from address that does not match wildcard domain', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'work@other.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  // 8e. Composite/injection from-string rejected even though it ends in the wildcard domain
  it('rejects a composite from address against a wildcard identity', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'attacker@evil.com,me@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  it('rejects a from address with CR/LF against a wildcard identity', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'a@example.com\r\nBCC:x@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  // 9. Custom mailboxId used instead of auto-lookup
  it('uses provided mailboxId without looking up mailboxes', async () => {
    const getMailboxes = client.getMailboxes as ReturnType<typeof mock.method>;

    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-9' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Custom', mailboxId: 'mb-custom' });

    // getMailboxes should not have been called
    assert.equal(getMailboxes.mock.calls.length, 0);

    const emailObj = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(emailObj.mailboxIds['mb-custom'], true);
  });

  // 10. HTML body constructed correctly
  it('constructs HTML body parts correctly', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-10' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Rich', htmlBody: '<p>Hello</p>' });

    const emailObj = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.htmlBody, [{ partId: 'html', type: 'text/html' }]);
    assert.equal(emailObj.textBody, undefined);
    assert.deepEqual(emailObj.bodyValues, { html: { value: '<p>Hello</p>' } });
  });
});

// ---------- updateDraft ----------

const EXISTING_DRAFT = {
  id: 'draft-1',
  subject: 'Old Subject',
  from: [{ email: 'me@example.com' }],
  to: [{ email: 'bob@example.com' }],
  cc: [],
  bcc: [],
  textBody: [{ partId: 'text', type: 'text/plain' }],
  htmlBody: null,
  bodyValues: { text: { value: 'Old body' } },
  mailboxIds: { 'mb-drafts': true },
  keywords: { $draft: true },
};

describe('updateDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns new email ID on success', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      // First call: Email/get to fetch existing draft
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      // Second call: create the replacement without deleting the original
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });

    const newId = await client.updateDraft('draft-1', { subject: 'New Subject' });
    assert.equal(newId, 'draft-2');

    // Creation and cleanup must be separate, state-guarded requests
    const setCall = makeReq.mock.calls[1].arguments[0];
    assert.equal(setCall.methodCalls[0][0], 'Email/set');
    assert.equal(setCall.methodCalls[0][1].destroy, undefined);
    assert.equal(setCall.methodCalls[0][1].ifInState, 'state-before');
    const cleanup = makeReq.mock.calls[2].arguments[0].methodCalls[0][1];
    assert.deepEqual(cleanup.destroy, ['draft-1']);
    assert.equal(cleanup.ifInState, 'state-created');
    assert.equal(cleanup.create, undefined);
    assert.equal(makeReq.mock.calls.length, 3);
    assert.equal(setCall.methodCalls[0][1].create.draft.subject, 'New Subject');
  });

  it('merges fields — preserves existing values for unspecified fields', async () => {
    mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'Updated' });

    // The create call should keep existing to address
    const makeReq = client.makeRequest as ReturnType<typeof mock.method>;
    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.to, [{ email: 'bob@example.com' }]);
    assert.equal(emailObj.subject, 'Updated');
  });

  it('rejects non-draft email', async () => {
    const nonDraft = { ...EXISTING_DRAFT, keywords: { $seen: true } };
    mock.method(client, 'makeRequest', async () => ({
      methodResponses: [['Email/get', { state: 'state-before', list: [nonDraft] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.updateDraft('email-1', { subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /non-draft/i);
        return true;
      },
    );
  });

  it('throws when email not found', async () => {
    mock.method(client, 'makeRequest', async () => ({
      methodResponses: [['Email/get', { state: 'state-before', list: [] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.updateDraft('missing-id', { subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /not found/i);
        return true;
      },
    );
  });

  it('throws on JMAP error during replacement creation', async () => {
    mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['error', { type: 'serverFail', description: 'oops' }, 'updateDraft']] };
    });

    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /serverFail/);
        return true;
      },
    );
  });

  // Body-extraction correctness (the `|| true` bug). Fixtures mirror real server shapes:
  // a single-format draft aliases its one part into BOTH the textBody and htmlBody lists;
  // a dual-format draft has two distinct typed parts. Assertions are on the recreate
  // OUTPUT, whose bodyValues are re-keyed to 'text'/'html'.

  it('preserves a single text-only body without synthesising a phantom html part', async () => {
    const aliasedDraft = {
      ...EXISTING_DRAFT,
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '1', type: 'text/plain' }], // server aliases the one part into both lists
      bodyValues: { '1': { value: 'Plain only' } },
    };
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [aliasedDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'New subject' });

    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(emailObj.htmlBody, undefined);
    assert.deepEqual(emailObj.textBody.map((p: any) => p.partId), ['1']);
    assert.deepEqual(emailObj.bodyValues, { '1': { value: 'Plain only' } });
  });

  it('preserves both bodies from their own parts on a subject-only edit', async () => {
    const dualDraft = {
      ...EXISTING_DRAFT,
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '2', type: 'text/html' }],
      bodyValues: { '1': { value: 'The text' }, '2': { value: '<p>The html</p>' } },
    };
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [dualDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'New subject' });

    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.textBody.map((p: any) => p.partId), ['1']);
    assert.deepEqual(emailObj.htmlBody.map((p: any) => p.partId), ['2']);
    assert.deepEqual(emailObj.bodyValues, {
      '1': { value: 'The text' },
      '2': { value: '<p>The html</p>' },
    });
  });

  it('updates only textBody and preserves the existing htmlBody', async () => {
    const dualDraft = {
      ...EXISTING_DRAFT,
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '2', type: 'text/html' }],
      bodyValues: { '1': { value: 'The text' }, '2': { value: '<p>The html</p>' } },
    };
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [dualDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { textBody: 'NEW text' });

    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(emailObj.bodyValues.text.value, 'NEW text');
    assert.equal(emailObj.bodyValues['2'].value, '<p>The html</p>');
  });
});

describe('updateDraft failure safety', () => {
  // Model per-object JMAP semantics: a rejected create would NOT prevent an
  // accompanying destroy from succeeding. This catches the original data loss.
  function scenario(options: {
    createError?: string;
    createThrows?: boolean;
    missingId?: boolean;
    missingReadState?: boolean;
    missingNewState?: boolean;
    cleanupError?: string;
    cleanupMethodError?: string;
    cleanupThrows?: boolean;
    missingDestroyed?: boolean;
  } = {}) {
    const client = makeClient();
    const stored = new Set(['draft-1']);
    const requests: any[] = [];
    mock.method(client, 'makeRequest', async (req: any) => {
      requests.push(req);
      const [method, args, tag] = req.methodCalls[0];
      if (method === 'Email/get') {
        return { methodResponses: [[method, {
          list: [EXISTING_DRAFT],
          ...(!options.missingReadState && { state: 'state-before' }),
        }, tag]] };
      }
      const result: any = {};
      if (args.create) {
        if (options.createThrows) throw new Error('Creation connection lost');
        if (options.createError) result.notCreated = { draft: { type: options.createError } };
        else if (!options.missingId) {
          stored.add('draft-2');
          result.created = { draft: { id: 'draft-2' } };
        }
        if (!options.missingNewState) result.newState = 'state-created';
      }
      if (args.destroy) {
        if (options.cleanupThrows) throw new Error('Cleanup connection lost');
        if (options.cleanupMethodError) {
          return { methodResponses: [['error', { type: options.cleanupMethodError }, tag]] };
        }
        if (options.cleanupError) result.notDestroyed = { 'draft-1': { type: options.cleanupError } };
        else if (!options.missingDestroyed) {
          for (const id of args.destroy) stored.delete(id);
          result.destroyed = args.destroy;
        }
      }
      return { methodResponses: [[method, result, tag]] };
    });
    return { client, stored, requests };
  }

  for (const createError of ['overQuota', 'invalidProperties', 'blobNotFound']) {
    it(`keeps the original when creation fails with ${createError}`, async () => {
      const { client, stored, requests } = scenario({ createError });
      await assert.rejects(client.updateDraft('draft-1', { subject: 'Edited' }), new RegExp(createError));
      assert.deepEqual([...stored], ['draft-1']);
      assert.ok(requests.every(r => !r.methodCalls[0][1].destroy));
    });
  }

  for (const options of [{ createThrows: true }, { missingId: true }, { missingReadState: true }]) {
    it(`never deletes the original on an unconfirmed creation: ${JSON.stringify(options)}`, async () => {
      const { client, stored, requests } = scenario(options);
      await assert.rejects(client.updateDraft('draft-1', { subject: 'Edited' }));
      assert.deepEqual([...stored], ['draft-1']);
      assert.ok(requests.every(r => !r.methodCalls[0][1].destroy));
    });
  }

  for (const options of [
    { missingNewState: true },
    { cleanupError: 'forbidden' },
    { cleanupMethodError: 'stateMismatch' },
    { cleanupThrows: true },
    { missingDestroyed: true },
  ]) {
    it(`reports the saved replacement and does not retry unsafe cleanup: ${JSON.stringify(options)}`, async () => {
      const { client, stored, requests } = scenario(options);
      await assert.rejects(client.updateDraft('draft-1', { subject: 'Edited' }), (error: Error) => {
        assert.match(error.message, /Updated draft saved as 'draft-2'/);
        assert.match(error.message, /original draft 'draft-1'/);
        assert.match(error.message, /Do not repeat the edit automatically/);
        return true;
      });
      assert.deepEqual([...stored], ['draft-1', 'draft-2']);
      const cleanup = requests.filter(r => r.methodCalls[0][1].destroy);
      assert.equal(cleanup.length, options.missingNewState ? 0 : 1);
      if (cleanup.length) assert.equal(cleanup[0].methodCalls[0][1].ifInState, 'state-created');
    });
  }
});

// ---------- sendDraft ----------

const SENDABLE_DRAFT = {
  id: 'draft-1',
  from: [{ email: 'me@example.com' }],
  to: [{ email: 'bob@example.com' }],
  cc: [{ email: 'cc@example.com' }],
  bcc: [],
  keywords: { $draft: true },
};

const SENT_MAILBOX = { id: 'mb-sent', name: 'Sent', role: 'sent' };

describe('sendDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, SENT_MAILBOX]);
  });

  it('returns submission ID on success', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [SENDABLE_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft'],
        ['Email/set', { updated: { 'draft-1': null } }, 'submitDraft'],
      ] };
    });

    const subId = await client.sendDraft('draft-1');
    assert.equal(subId, 'sub-1');

    // Verify submission call structure
    const submitCall = makeReq.mock.calls[1].arguments[0];
    assert.equal(submitCall.methodCalls[0][0], 'EmailSubmission/set');
    assert.equal(submitCall.methodCalls[0][1].create.submission.emailId, 'draft-1');
    assert.equal(submitCall.methodCalls[0][1].create.submission.identityId, IDENTITY.id);

    // Verify envelope has all recipients (to + cc)
    const rcptTo = submitCall.methodCalls[0][1].create.submission.envelope.rcptTo;
    assert.equal(rcptTo.length, 2);
    assert.deepEqual(rcptTo[0], { email: 'bob@example.com' });
    assert.deepEqual(rcptTo[1], { email: 'cc@example.com' });
  });

  it('rejects non-draft email', async () => {
    const nonDraft = { ...SENDABLE_DRAFT, keywords: { $seen: true } };
    mock.method(client, 'makeRequest', async () => ({
      methodResponses: [['Email/get', { list: [nonDraft] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.sendDraft('email-1'),
      (err: Error) => {
        assert.match(err.message, /non-draft/i);
        return true;
      },
    );
  });

  it('rejects draft with no recipients', async () => {
    const noRecipients = { ...SENDABLE_DRAFT, to: [], cc: [], bcc: [] };
    mock.method(client, 'makeRequest', async () => ({
      methodResponses: [['Email/get', { list: [noRecipients] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.sendDraft('draft-1'),
      (err: Error) => {
        assert.match(err.message, /no recipients/i);
        return true;
      },
    );
  });

  it('throws when email not found', async () => {
    mock.method(client, 'makeRequest', async () => ({
      methodResponses: [['Email/get', { list: [] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.sendDraft('missing-id'),
      (err: Error) => {
        assert.match(err.message, /not found/i);
        return true;
      },
    );
  });

  it('throws on JMAP submission error', async () => {
    mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [SENDABLE_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['error', { type: 'forbidden', description: 'not allowed' }, 'submitDraft']] };
    });

    await assert.rejects(
      () => client.sendDraft('draft-1'),
      (err: Error) => {
        assert.match(err.message, /forbidden/);
        return true;
      },
    );
  });
});

// ---------- JMAP response validation ----------

describe('JMAP response validation', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('throws when methodResponses is missing', async () => {
    stubMakeRequest(client, { sessionState: 's1' });
    await assert.rejects(
      () => client.getEmailById('email-1'),
      (err: Error) => {
        assert.match(err.message, /missing expected method/i);
        return true;
      },
    );
  });

  it('throws when index exceeds methodResponses length', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['error', { type: 'serverFail', description: 'oops' }, 'query'],
      ],
    });
    // getEmails uses getQueryResult(response, 0, 1) and the error sits at index 0
    await assert.rejects(
      () => client.getEmails(undefined, 10),
      (err: Error) => {
        assert.ok(err.message.length > 0);
        return true;
      },
    );
  });

  it('throws on malformed methodResponses entry', async () => {
    stubMakeRequest(client, {
      methodResponses: ['not-a-tuple' as any],
    });
    await assert.rejects(
      () => client.getEmailById('email-1'),
      (err: Error) => {
        assert.match(err.message, /malformed/i);
        return true;
      },
    );
  });
});

// ---------- searchEmails ----------

describe('searchEmails', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns email list on success', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: ['e1'] }, 'query'],
        ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
      ],
    });
    const results = await client.searchEmails('test', 10);
    assert.equal(results.items.length, 1);
    assert.equal(results.items[0].subject, 'Test');
  });

  it('returns empty array when no results', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    });
    const results = await client.searchEmails('nonexistent');
    assert.deepEqual(results.items, []);
  });

  it('throws on JMAP error in query', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['error', { type: 'invalidArguments', description: 'bad filter' }, 'query'],
        ['error', { type: 'invalidArguments', description: 'bad filter' }, 'emails'],
      ],
    });
    await assert.rejects(
      () => client.searchEmails('test'),
      (err: Error) => {
        assert.match(err.message, /invalidArguments/);
        return true;
      },
    );
  });

  it('excludeDrafts adds notKeyword $draft to the server-side filter', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    await client.searchEmails('quarterly', 10, false, true);
    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.equal(filter.text, 'quarterly');
    assert.equal(filter.notKeyword, '$draft');
  });

  it('includes drafts by default (no notKeyword in the filter)', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    await client.searchEmails('quarterly', 10);
    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.equal(filter.text, 'quarterly');
    assert.equal(filter.notKeyword, undefined);
  });
});

// ---------- validateSavePath tests ----------

describe('validateSavePath', () => {
  const allowedDir = resolve(homedir(), 'Downloads', 'fastmail-mcp');

  it('accepts paths within the allowed directory', () => {
    const input = join(allowedDir, 'photo.jpg');
    const result = JmapClient.validateSavePath(input);
    assert.equal(result, input);
  });

  it('accepts paths in subdirectories', () => {
    const input = join(allowedDir, 'andrew', 'assets', 'logo.png');
    const result = JmapClient.validateSavePath(input);
    assert.equal(result, input);
  });

  it('rejects paths outside the allowed directory', () => {
    assert.throws(
      () => JmapClient.validateSavePath('/tmp/evil.sh'),
      (err: Error) => {
        assert.match(err.message, /must be within/);
        return true;
      },
    );
  });

  it('rejects path traversal attempts', () => {
    assert.throws(
      () => JmapClient.validateSavePath(`${allowedDir}/../../../.bashrc`),
      (err: Error) => {
        assert.match(err.message, /must be within/);
        return true;
      },
    );
  });

  it('rejects home directory writes', () => {
    assert.throws(
      () => JmapClient.validateSavePath(`${homedir()}/.ssh/authorized_keys`),
      (err: Error) => {
        assert.match(err.message, /must be within/);
        return true;
      },
    );
  });

  it('rejects null bytes', () => {
    assert.throws(
      () => JmapClient.validateSavePath(`${allowedDir}/file\0.txt`),
      (err: Error) => {
        assert.match(err.message, /null bytes/);
        return true;
      },
    );
  });

  it('accepts paths within a custom download directory', () => {
    const customDir = resolve('tmp', 'my-downloads');
    const input = join(customDir, 'photo.jpg');
    const result = JmapClient.validateSavePath(input, customDir);
    assert.equal(result, input);
  });

  it('rejects paths outside a custom download directory', () => {
    const customDir = resolve('tmp', 'my-downloads');
    assert.throws(
      () => JmapClient.validateSavePath('/etc/passwd', customDir),
      (err: Error) => {
        assert.match(err.message, /must be within/);
        return true;
      },
    );
  });

  it('rejects traversal out of a custom download directory', () => {
    const customDir = '/tmp/my-downloads';
    assert.throws(
      () => JmapClient.validateSavePath(`${customDir}/../../etc/shadow`, customDir),
      (err: Error) => {
        assert.match(err.message, /must be within/);
        return true;
      },
    );
  });

  it('resolves a relative savePath against the download directory', () => {
    const customDir = resolve('tmp', 'my-downloads');
    const result = JmapClient.validateSavePath('report.pdf', customDir);
    assert.equal(result, join(customDir, 'report.pdf'));
  });

  it('resolves a relative savePath with subdirectories against the download directory', () => {
    const customDir = resolve('tmp', 'my-downloads');
    const result = JmapClient.validateSavePath(join('thread', 'invoice.pdf'), customDir);
    assert.equal(result, join(customDir, 'thread', 'invoice.pdf'));
  });

  it('rejects a relative savePath that traverses out of the download directory', () => {
    const customDir = resolve('tmp', 'my-downloads');
    assert.throws(
      () => JmapClient.validateSavePath('../escape.pdf', customDir),
      (err: Error) => {
        assert.match(err.message, /must be within/);
        return true;
      },
    );
  });

  it('rejects a Windows drive-absolute path outside the download directory', function () {
    if (sep !== '\\') return; // drive-absolute semantics are win32-only
    const customDir = resolve('C:\\Users\\me\\Downloads', 'fastmail-mcp');
    assert.throws(
      () => JmapClient.validateSavePath('C:\\Windows\\evil.exe', customDir),
      (err: Error) => {
        assert.match(err.message, /must be within/);
        return true;
      },
    );
  });
});

// ---------- safeWritePath (symlink-safe canonicalization) ----------

import { mkdtemp, symlink, rm, mkdir as fsMkdir, writeFile as fsWriteFile } from 'fs/promises';
import { tmpdir } from 'os';

describe('safeWritePath (symlink escapes)', () => {
  it('accepts a normal path inside the allowed directory', async () => {
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-safe-'));
    try {
      const allowed = join(root, 'allowed');
      await fsMkdir(allowed, { recursive: true });
      const target = join(allowed, 'attachment.bin');
      const safe = await JmapClient.safeWritePath(target, allowed);
      // realpath on macOS may add /private prefix, so just check basename equality
      assert.equal(basename(safe), 'attachment.bin');
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('creates intermediate directories under the canonical allowed dir', async () => {
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-safe-'));
    try {
      const allowed = join(root, 'allowed');
      await fsMkdir(allowed, { recursive: true });
      const target = join(allowed, 'sub1', 'sub2', 'file.bin');
      const safe = await JmapClient.safeWritePath(target, allowed);
      assert.ok(safe.endsWith(join('sub1', 'sub2', 'file.bin')));
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('rejects writes via a symlink that escapes the allowed directory', async () => {
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-safe-'));
    try {
      const allowed = join(root, 'allowed');
      const outside = join(root, 'outside');
      await fsMkdir(allowed, { recursive: true });
      await fsMkdir(outside, { recursive: true });
      // Symlink inside allowed pointing to outside
      await symlink(outside, join(allowed, 'escape'));
      const target = join(allowed, 'escape', 'pwned.bin');
      await assert.rejects(
        () => JmapClient.safeWritePath(target, allowed),
        /outside the allowed directory|symlink escape/i,
      );
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('refuses to overwrite a pre-existing symlink at the target path', async () => {
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-safe-'));
    try {
      const allowed = join(root, 'allowed');
      const outside = join(root, 'outside.txt');
      await fsMkdir(allowed, { recursive: true });
      await fsWriteFile(outside, 'orig');
      const target = join(allowed, 'sneaky.bin');
      await symlink(outside, target);
      await assert.rejects(
        () => JmapClient.safeWritePath(target, allowed),
        /existing symlink/i,
      );
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('still rejects lexical traversal even when allowed dir exists', async () => {
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-safe-'));
    try {
      const allowed = join(root, 'allowed');
      await fsMkdir(allowed, { recursive: true });
      await assert.rejects(
        () => JmapClient.safeWritePath(`${allowed}/../escape.bin`, allowed),
        /must be within/,
      );
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });
});

// ---------- sendEmail replyTo ----------

describe('sendEmail replyTo', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { id: 'mb-sent', name: 'Sent', role: 'sent' },
    ]);
  });

  it('includes replyTo in JMAP emailObject when provided', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
      ],
    }));

    await client.sendEmail({
      to: ['bob@example.com'],
      subject: 'Test',
      textBody: 'Hello',
      replyTo: ['other@example.com'],
    });

    const emailObj = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.replyTo, [{ email: 'other@example.com' }]);
  });

  it('does NOT include replyTo when not provided', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
      ],
    }));

    await client.sendEmail({
      to: ['bob@example.com'],
      subject: 'Test',
      textBody: 'Hello',
    });

    const emailObj = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(emailObj.replyTo, undefined);
  });
});

// ---------- sendEmail envelope recipients ----------

describe('sendEmail envelope recipients', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { id: 'mb-sent', name: 'Sent', role: 'sent' },
    ]);
  });

  it('includes to, cc, and bcc in envelope rcptTo', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
      ],
    }));

    await client.sendEmail({
      to: ['alice@example.com'],
      cc: ['bob@example.com'],
      bcc: ['charlie@example.com'],
      subject: 'Test',
      textBody: 'Hello',
    });

    const req = makeReq.mock.calls[0].arguments[0];
    const rcptTo = req.methodCalls[1][1].create.submission.envelope.rcptTo;
    assert.equal(rcptTo.length, 3);
    assert.deepEqual(rcptTo[0], { email: 'alice@example.com' });
    assert.deepEqual(rcptTo[1], { email: 'bob@example.com' });
    assert.deepEqual(rcptTo[2], { email: 'charlie@example.com' });
  });

  it('works with only to recipients (no cc/bcc)', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
      ],
    }));

    await client.sendEmail({
      to: ['alice@example.com'],
      subject: 'Test',
      textBody: 'Hello',
    });

    const req = makeReq.mock.calls[0].arguments[0];
    const rcptTo = req.methodCalls[1][1].create.submission.envelope.rcptTo;
    assert.equal(rcptTo.length, 1);
    assert.deepEqual(rcptTo[0], { email: 'alice@example.com' });
  });
});

// ---------- createDraft replyTo ----------

describe('createDraft replyTo', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('includes replyTo in created email object when provided', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-draft' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({
      subject: 'Draft with replyTo',
      replyTo: ['noreply@example.com'],
    });

    const emailObj = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.replyTo, [{ email: 'noreply@example.com' }]);
  });
});

// ---------- updateDraft replyTo ----------

describe('updateDraft replyTo', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('overrides existing replyTo when provided in updates', async () => {
    const existingWithReplyTo = {
      ...EXISTING_DRAFT,
      replyTo: [{ email: 'old-reply@example.com' }],
    };

    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [existingWithReplyTo] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-new' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { replyTo: ['new-reply@example.com'] });

    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.replyTo, [{ email: 'new-reply@example.com' }]);
  });

  it('preserves existing replyTo when not provided in updates', async () => {
    const existingWithReplyTo = {
      ...EXISTING_DRAFT,
      replyTo: [{ email: 'keep-me@example.com' }],
    };

    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [existingWithReplyTo] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-new' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'Updated subject only' });

    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.replyTo, [{ email: 'keep-me@example.com' }]);
  });
});

// ---------- wildcard identity ----------

const WILDCARD_IDENTITY = { id: 'id-wild', name: 'Una Wilde', email: '*@example.com', mayDelete: true };

describe('sendEmail wildcard identity', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [WILDCARD_IDENTITY]);
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { id: 'mb-sent', name: 'Sent', role: 'sent' },
    ]);
  });

  it('uses concrete from address in email and envelope, not wildcard literal', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
      ],
    }));

    await client.sendEmail({
      to: ['bob@example.com'],
      subject: 'Test',
      textBody: 'Hello',
      from: 'work@example.com',
    });

    const req = makeReq.mock.calls[0].arguments[0];
    const emailObj = req.methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Una Wilde', email: 'work@example.com' }]);
    const envelope = req.methodCalls[1][1].create.submission.envelope;
    assert.deepEqual(envelope.mailFrom, { email: 'work@example.com' });
  });
});

const WORK_MESSAGE = {
  from: 'work@example.com',
  to: ['bob@example.com'],
  subject: 'Test',
  textBody: 'Hello',
  htmlBody: '<p>Hello</p>',
};

const EXACT_IDENTITY_CASES = [true, false].flatMap(signed => {
  const exact = {
    id: 'id-work',
    name: 'Work Sender',
    email: 'Work@example.com',
    mayDelete: true,
    textSignature: signed ? 'Work sign-off' : undefined,
    htmlSignature: signed ? '<div>Work sign-off</div>' : undefined,
  };
  const label = `${signed ? 'signed' : 'unsigned'} case-insensitive exact identity`;
  return [
    { label: `${label} after wildcard`, exact, identities: async () => [SIGNED_IDENTITY, exact] },
    { label: `${label} before wildcard`, exact, identities: async () => [exact, SIGNED_IDENTITY] },
  ];
});

function assertWorkSender(draft: any, exact: (typeof EXACT_IDENTITY_CASES)[number]['exact']) {
  assert.deepEqual(draft.from, [{ name: exact.name, email: WORK_MESSAGE.from }]);
  assert.equal(draft.bodyValues.text.value, exact.textSignature ? `Hello\n\n${exact.textSignature}` : WORK_MESSAGE.textBody);
  const html = draft.bodyValues.html.value;
  if (exact.htmlSignature) {
    assert.ok(html.startsWith(WORK_MESSAGE.htmlBody));
    assert.ok(html.endsWith(exact.htmlSignature));
    assert.ok(!html.includes(SIGNED_IDENTITY.htmlSignature));
  } else {
    assert.equal(html, WORK_MESSAGE.htmlBody);
  }
}

describe('sendDraft wildcard identity', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [WILDCARD_IDENTITY]);
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, SENT_MAILBOX]);
  });

  function stubWorkDraft() {
    const wildcardDraft = { ...SENDABLE_DRAFT, from: [{ email: 'work@example.com' }] };
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [wildcardDraft] }, 'getEmail']] };
      }
      return { methodResponses: [
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft'],
        ['Email/set', { updated: { 'draft-1': null } }, 'submitDraft'],
      ] };
    });

    return makeReq;
  }

  for (const { label, exact, identities } of EXACT_IDENTITY_CASES) {
    it(`submits with the ${label}`, async () => {
      mock.method(client, 'getIdentities', identities);
      const makeReq = stubWorkDraft();

      await client.sendDraft('draft-1');

      const submission = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.submission;
      assert.equal(submission.identityId, exact.id);
      assert.deepEqual(submission.envelope.mailFrom, { email: WORK_MESSAGE.from });
    });
  }

  it('matches wildcard identity when draft has concrete from address', async () => {
    const makeReq = stubWorkDraft();
    const subId = await client.sendDraft('draft-1');
    assert.equal(subId, 'sub-1');

    const submitCall = makeReq.mock.calls[1].arguments[0];
    assert.equal(submitCall.methodCalls[0][1].create.submission.identityId, WILDCARD_IDENTITY.id);
    assert.deepEqual(submitCall.methodCalls[0][1].create.submission.envelope.mailFrom, { email: 'work@example.com' });
  });
});

describe('updateDraft wildcard identity', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [WILDCARD_IDENTITY]);
  });

  it('uses concrete from address when updating with wildcard identity', async () => {
    const existingWild = { ...EXISTING_DRAFT, from: [{ email: 'old@example.com' }] };
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [existingWild] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { from: 'new@example.com', textBody: 'Updated body' });

    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Una Wilde', email: 'new@example.com' }]);
    assert.equal(emailObj.bodyValues[emailObj.textBody[0].partId].value, 'Updated body');
  });

  it('preserves concrete from when updating without changing from', async () => {
    const existingWild = { ...EXISTING_DRAFT, from: [{ email: 'work@example.com' }] };
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [existingWild] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'Changed subject only' });

    const emailObj = makeReq.mock.calls[1].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Una Wilde', email: 'work@example.com' }]);
  });
});

// ---------- identity signatures ----------

const SIGNED_IDENTITY = {
  id: 'id-signed',
  name: 'Team Example',
  email: '*@example.com',
  mayDelete: true,
  textSignature: 'Best Regards, \n\nThe Example Team.\n\n\n',
  htmlSignature: '<div><span>The Example Team.</span></div>',
};

// Fastmail stores these placeholders for an identity whose signature was never set.
const BLANK_SIGNATURE_IDENTITY = {
  ...SIGNED_IDENTITY,
  textSignature: '\n',
  htmlSignature: '<div><br></div><div><br></div>',
};

function enableAutoSignatureForTests() {
  let previous: string | undefined;

  beforeEach(() => {
    previous = process.env.FASTMAIL_AUTO_SIGNATURE;
    process.env.FASTMAIL_AUTO_SIGNATURE = '1';
  });

  afterEach(() => {
    if (previous === undefined) delete process.env.FASTMAIL_AUTO_SIGNATURE;
    else process.env.FASTMAIL_AUTO_SIGNATURE = previous;
  });
}

describe('sendEmail identity signature', () => {
  enableAutoSignatureForTests();
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [SIGNED_IDENTITY]);
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, SENT_MAILBOX]);
  });

  for (const { label, exact, identities } of EXACT_IDENTITY_CASES) {
    it(`sendEmail uses the ${label} for sender, submission and signatures`, async () => {
      mock.method(client, 'getIdentities', identities);
      const makeReq = stubSend(client);

      await client.sendEmail(WORK_MESSAGE);

      const [email, submit] = makeReq.mock.calls[0].arguments[0].methodCalls;
      assertWorkSender(email[1].create.draft, exact);
      assert.equal(submit[1].create.submission.identityId, exact.id);
    });

    it(`createDraft uses the ${label} for sender and signatures`, async () => {
      mock.method(client, 'getIdentities', identities);
      const makeReq = mock.method(client, 'makeRequest', async () => ({
        methodResponses: [['Email/set', { created: { draft: { id: 'draft-1' } } }, 'createDraft']],
      }));

      await client.createDraft(WORK_MESSAGE);

      assertWorkSender(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft, exact);
    });
  }

  function stubSend(c: JmapClient) {
    return mock.method(c, 'makeRequest', async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-new' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitEmail'],
      ],
    }));
  }

  for (const value of [undefined, '0', 'garbage']) {
    it(`leaves both bodies untouched when FASTMAIL_AUTO_SIGNATURE is ${value ?? 'unset'}`, async () => {
      if (value === undefined) delete process.env.FASTMAIL_AUTO_SIGNATURE;
      else process.env.FASTMAIL_AUTO_SIGNATURE = value;
      const makeReq = stubSend(client);
      const textBody = 'Hello  \n';
      const htmlBody = '<div>Hello</div>\n';

      await client.sendEmail({ to: ['bob@example.com'], subject: 'Test', textBody, htmlBody });

      const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
      assert.equal(draft.bodyValues.text.value, textBody);
      assert.equal(draft.bodyValues.html.value, htmlBody);
    });
  }

  it('appends the identity signature to both bodies when FASTMAIL_AUTO_SIGNATURE is 1', async () => {
    const makeReq = stubSend(client);

    await client.sendEmail({
      to: ['bob@example.com'],
      subject: 'Test',
      textBody: 'Hello',
      htmlBody: '<div>Hello</div>',
      from: 'hello@example.com',
    });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(draft.bodyValues.text.value, `Hello\n\n${SIGNED_IDENTITY.textSignature}`);
    assert.equal(draft.bodyValues.html.value, `<div>Hello</div>${SIGNED_IDENTITY.htmlSignature}`);
  });

  it('places the signature above the quoted original in the draft sent by sendEmail', async () => {
    const makeReq = stubSend(client);

    await client.sendEmail({
      to: ['bob@example.com'],
      subject: 'Re: Meeting',
      textBody: 'Yes.\n\n> Does Monday work?',
    });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(draft.bodyValues.text.value, `Yes.\n\n${SIGNED_IDENTITY.textSignature}\n\n> Does Monday work?`);
    assert.equal(draft.bodyValues.html, undefined);
  });

  it('keeps a text-only message text-only', async () => {
    const makeReq = stubSend(client);

    await client.sendEmail({ to: ['bob@example.com'], subject: 'Test', textBody: 'Hello' });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(draft.bodyValues.text.value, `Hello\n\n${SIGNED_IDENTITY.textSignature}`);
    assert.equal(draft.htmlBody, undefined);
    assert.equal(draft.bodyValues.html, undefined);
  });

  it('leaves bodies untouched for an identity with blank signatures', async () => {
    mock.method(client, 'getIdentities', async () => [BLANK_SIGNATURE_IDENTITY]);
    const makeReq = stubSend(client);

    await client.sendEmail({
      to: ['bob@example.com'],
      subject: 'Test',
      textBody: 'Hello',
      htmlBody: '<div>Hello</div>',
    });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(draft.bodyValues.text.value, 'Hello');
    assert.equal(draft.bodyValues.html.value, '<div>Hello</div>');
  });

  it('does not double-sign a body the caller already signed', async () => {
    const makeReq = stubSend(client);
    const alreadySigned = `Hello\n\n${SIGNED_IDENTITY.textSignature}`;

    await client.sendEmail({ to: ['bob@example.com'], subject: 'Test', textBody: alreadySigned });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(draft.bodyValues.text.value, alreadySigned);
  });
});

describe('createDraft identity signature', () => {
  enableAutoSignatureForTests();
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [SIGNED_IDENTITY]);
  });

  it('leaves the draft body untouched by default', async () => {
    delete process.env.FASTMAIL_AUTO_SIGNATURE;
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'draft-9' } } }, 'createDraft']],
    }));

    await client.createDraft({ textBody: 'Hello' });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(draft.bodyValues.text.value, 'Hello');
  });

  it('signs a draft, so reply_email with send=false is signed too', async () => {
    const makeReq = mock.method(client, 'makeRequest', async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'draft-9' } } }, 'createDraft']],
    }));

    await client.createDraft({ to: ['bob@example.com'], subject: 'Test', textBody: 'Hello' });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.equal(draft.bodyValues.text.value, `Hello\n\n${SIGNED_IDENTITY.textSignature}`);
  });
});

describe('updateDraft identity signature', () => {
  enableAutoSignatureForTests();
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [SIGNED_IDENTITY]);
  });

  const ownedMask = 'mask@example.com';
  const signedMultipart = {
    ...EXISTING_DRAFT,
    textBody: [{ partId: '1', type: 'text/plain' }],
    htmlBody: [{ partId: '2', type: 'text/html' }],
    bodyValues: {
      '1': { value: 'Old message\n\nRegards,\nAlice\nme@example.com' },
      '2': { value: '<p>Old message</p><div>Regards,<br>Alice<br>me@example.com</div>' },
    },
  };
  const replacements = { textBody: 'New message', htmlBody: '<p>New message</p>' };

  function stubEdit(c: JmapClient, existing: unknown) {
    return mock.method(c, 'makeRequest', async (req: JmapRequest) => {
      const [method, args] = req.methodCalls[0];
      if (method === 'MaskedEmail/get') {
        const list = [{ id: 'mask-1', email: ownedMask, state: 'enabled' }];
        return { methodResponses: [['MaskedEmail/get', { accountId: ACCOUNT_ID, list }, 'maskedEmails']] };
      }
      if (method === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [existing] }, 'getEmail']] };
      }
      if (args.destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'removeOriginalDraft']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'draft-2' } } }, 'updateDraft']] };
    });
  }

  function createdDraft(makeReq: ReturnType<typeof stubEdit>) {
    const createCall = makeReq.mock.calls
      .flatMap(call => call.arguments[0].methodCalls)
      .find(([method, args]) => method === 'Email/set' && args.create?.draft);
    assert.ok(createCall, 'Expected an Email/set call creating the replacement draft');
    return createCall[1].create.draft;
  }

  function requestedMethods(makeReq: ReturnType<typeof stubEdit>) {
    return makeReq.mock.calls.flatMap(call => call.arguments[0].methodCalls.map(([method]) => method));
  }

  function assertNoWrites(makeReq: ReturnType<typeof stubEdit>) {
    assert.deepEqual(requestedMethods(makeReq).filter(method => !method.endsWith('/get')), []);
  }

  async function expectReplacementRequired(
    existing: unknown,
    updates: Parameters<JmapClient['updateDraft']>[1],
    ...missing: string[]
  ) {
    const makeReq = stubEdit(client, existing);
    await assert.rejects(client.updateDraft('draft-1', updates), (error: Error) => {
      assert.match(error.message, /replac/i);
      for (const field of missing) assert.match(error.message, new RegExp(field, 'i'));
      return true;
    });
    assertNoWrites(makeReq);
  }

  it('requires both replacements when changing addresses under the same wildcard identity', async () => {
    await expectReplacementRequired(signedMultipart, { from: 'work@example.com' }, 'textBody', 'htmlBody');
  });

  for (const [field, type, key] of [['textBody', 'text/plain', 'text'], ['htmlBody', 'text/html', 'html']] as const) {
    const parts = [{ partId: '1', type }];
    const existing = {
      ...EXISTING_DRAFT,
      textBody: parts,
      htmlBody: parts,
      bodyValues: { '1': { value: 'Old message' } },
    };

    it(`requires ${field} even without a recognizable signature on the aliased part`, async () => {
      mock.method(client, 'getIdentities', async () => [BLANK_SIGNATURE_IDENTITY]);
      await expectReplacementRequired(existing, { from: 'work@example.com' }, field);
    });

    it(`accepts replacement of only the actual ${type} part when both lists alias it`, async () => {
      const makeReq = stubEdit(client, existing);
      await client.updateDraft('draft-1', { from: 'work@example.com', [field]: replacements[field] });
      const draft = createdDraft(makeReq);
      assert.deepEqual(Object.keys(draft.bodyValues), [key]);
      assert.ok(draft.bodyValues[key].value.includes(replacements[field]));
    });
  }

  it('preserves both signed bodies when only the sender address casing changes', async () => {
    const makeReq = stubEdit(client, signedMultipart);
    await client.updateDraft('draft-1', { from: 'ME@EXAMPLE.COM' });
    const draft = createdDraft(makeReq);
    assert.deepEqual(draft.textBody.map((p: any) => p.partId), ['1']);
    assert.deepEqual(draft.htmlBody.map((p: any) => p.partId), ['2']);
    assert.equal(draft.bodyValues['1'].value, signedMultipart.bodyValues['1'].value);
    assert.equal(draft.bodyValues['2'].value, signedMultipart.bodyValues['2'].value);
  });

  it('allows a sender change without replacing bodies by default', async () => {
    delete process.env.FASTMAIL_AUTO_SIGNATURE;
    const makeReq = stubEdit(client, signedMultipart);
    await client.updateDraft('draft-1', { from: 'work@example.com' });
    const draft = createdDraft(makeReq);
    assert.equal(draft.from[0].email, 'work@example.com');
    assert.equal(draft.bodyValues['1'].value, signedMultipart.bodyValues['1'].value);
    assert.equal(draft.bodyValues['2'].value, signedMultipart.bodyValues['2'].value);
  });

  describe('sender changes involving Masked Email', () => {
    beforeEach(() => {
      const capability = 'https://www.fastmail.com/dev/maskedemail';
      mock.method(client, 'getIdentities', async () => [{ ...SIGNED_IDENTITY, email: IDENTITY.email }]);
      mock.method(client, 'getSession', async () => ({
        apiUrl: 'https://api.example.com/jmap/api/',
        accountId: ACCOUNT_ID,
        capabilities: { [capability]: {} },
        accounts: { [ACCOUNT_ID]: { accountCapabilities: { [capability]: {} } } },
        primaryAccounts: { [capability]: ACCOUNT_ID },
      }));
    });

    for (const [previous, from] of [[IDENTITY.email, ownedMask], [ownedMask, IDENTITY.email]]) {
      const existing = { ...signedMultipart, from: [{ email: previous }] };

      for (const [updates, missing] of [
        [{}, ['textBody', 'htmlBody']],
        [{ textBody: replacements.textBody }, ['htmlBody']],
        [{ htmlBody: replacements.htmlBody }, ['textBody']],
      ] as const) {
        it(`requires ${missing.join(' and ')} before changing ${previous} to ${from}`, async () => {
          await expectReplacementRequired(existing, { from, ...updates }, ...missing);
        });
      }

      it(`allows changing ${previous} to ${from} when both bodies are replaced`, async () => {
        const makeReq = stubEdit(client, existing);
        await client.updateDraft('draft-1', { from, ...replacements });
        const draft = createdDraft(makeReq);
        assert.equal(draft.from[0].email, from);
        if (from === ownedMask) {
          assert.deepEqual(draft.from, [{ email: ownedMask }]);
          assert.equal(draft.bodyValues.text.value, replacements.textBody);
          assert.equal(draft.bodyValues.html.value, replacements.htmlBody);
        } else {
          assert.equal(draft.bodyValues.text.value, `${replacements.textBody}\n\n${SIGNED_IDENTITY.textSignature}`);
          assert.ok(draft.bodyValues.html.value.includes(replacements.htmlBody));
          assert.ok(draft.bodyValues.html.value.includes(SIGNED_IDENTITY.htmlSignature));
          assert.doesNotMatch(draft.bodyValues.html.value, /Alice/);
        }
      });
    }

    it('rejects an unowned mask before writing even when both bodies are replaced', async () => {
      const makeReq = stubEdit(client, signedMultipart);
      await assert.rejects(
        client.updateDraft('draft-1', { from: 'unowned@example.com', ...replacements }),
        /not verified for sending/,
      );
      assert.ok(requestedMethods(makeReq).includes('MaskedEmail/get'));
      assertNoWrites(makeReq);
    });
  });

  for (const { label, exact, identities } of EXACT_IDENTITY_CASES) {
    it(`uses the ${label} when replacing from and both bodies`, async () => {
      mock.method(client, 'getIdentities', identities);
      const makeReq = stubEdit(client, EXISTING_DRAFT);

      await client.updateDraft('draft-1', WORK_MESSAGE);

      assertWorkSender(createdDraft(makeReq), exact);
    });
  }

  it('leaves replaced bodies untouched by default', async () => {
    delete process.env.FASTMAIL_AUTO_SIGNATURE;
    const makeReq = stubEdit(client, { ...EXISTING_DRAFT, from: [{ email: 'hello@example.com' }] });

    await client.updateDraft('draft-1', { textBody: 'Rewritten', htmlBody: '<p>Rewritten</p>' });

    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.text.value, 'Rewritten');
    assert.equal(draft.bodyValues.html.value, '<p>Rewritten</p>');
  });

  it('re-signs a replaced body', async () => {
    const makeReq = stubEdit(client, { ...EXISTING_DRAFT, from: [{ email: 'hello@example.com' }] });

    await client.updateDraft('draft-1', { textBody: 'Rewritten' });

    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.text.value, `Rewritten\n\n${SIGNED_IDENTITY.textSignature}`);
  });

  it('carries an untouched body over verbatim on a subject-only edit', async () => {
    const signedBody = `Old body\n\n${SIGNED_IDENTITY.textSignature}`;
    const existing = {
      ...EXISTING_DRAFT,
      from: [{ email: 'hello@example.com' }],
      bodyValues: { text: { value: signedBody } },
    };
    const makeReq = stubEdit(client, existing);

    await client.updateDraft('draft-1', { subject: 'New subject' });

    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.text.value, signedBody);
  });
});

// ---------- version sync ----------

describe('version sync', () => {
  it('package.json, manifest.json, index.ts, and package-lock.json all have the same version', async () => {
    const { readFileSync } = await import('fs');
    const { resolve: r } = await import('path');
    const root = r(import.meta.dirname, '..');

    const pkg = JSON.parse(readFileSync(r(root, 'package.json'), 'utf8'));
    const manifest = JSON.parse(readFileSync(r(root, 'manifest.json'), 'utf8'));
    const indexSrc = readFileSync(r(root, 'src', 'index.ts'), 'utf8');
    const lock = JSON.parse(readFileSync(r(root, 'package-lock.json'), 'utf8'));

    const indexMatch = indexSrc.match(/export const SERVER_VERSION = '([^']+)'/);
    assert.ok(indexMatch, 'Could not find SERVER_VERSION string in index.ts');

    assert.equal(pkg.version, manifest.version, 'package.json and manifest.json versions must match');
    assert.equal(pkg.version, indexMatch[1], 'package.json and index.ts versions must match');
    // The lockfile carries the version in two places (root and the "" package
    // entry); a bump that misses either would ship a mismatched .mcpb.
    assert.equal(pkg.version, lock.version, 'package.json and package-lock.json versions must match');
    assert.equal(pkg.version, lock.packages['']?.version, 'package.json and package-lock.json root package versions must match');
  });
});
