import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient, buildEmailQueryFilter } from './jmap-client.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { FastmailAuth } from './auth.js';

// ---------- helpers ----------

const ACCOUNT_ID = 'acct-123';
const INBOX_MAILBOX = { id: 'mb-inbox', name: 'Inbox', role: 'inbox', totalEmails: 42, unreadEmails: 5 };
const DRAFTS_MAILBOX = { id: 'mb-drafts', name: 'Drafts', role: 'drafts' };
const TRASH_MAILBOX = { id: 'mb-trash', name: 'Trash', role: 'trash' };
const SENT_MAILBOX = { id: 'mb-sent', name: 'Sent', role: 'sent' };

function makeClient(): JmapClient {
  const auth = new FastmailAuth({ apiToken: 'fake-token' });
  const client = new JmapClient(auth);

  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: {},
  }));

  return client;
}

function stubMakeRequest(client: JmapClient, response: any) {
  mock.method(client, 'makeRequest', async (_req: any) => response);
}

function stubMailboxes(client: JmapClient, mailboxes: any[] = [INBOX_MAILBOX, DRAFTS_MAILBOX, TRASH_MAILBOX, SENT_MAILBOX]) {
  mock.method(client, 'getMailboxes', async () => mailboxes);
}

// ---------- getMailboxes ----------

describe('getMailboxes', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns list of mailboxes on valid response', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Mailbox/get', { list: [INBOX_MAILBOX, DRAFTS_MAILBOX] }, 'mailboxes'],
      ],
    });

    const mailboxes = await client.getMailboxes();
    assert.equal(mailboxes.length, 2);
    assert.equal(mailboxes[0].role, 'inbox');
    assert.equal(mailboxes[1].id, 'mb-drafts');
  });

  it('returns empty array when response list is missing', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Mailbox/get', {}, 'mailboxes'],
      ],
    });

    const mailboxes = await client.getMailboxes();
    assert.deepEqual(mailboxes, []);
  });
});

// ---------- getRecentEmails ----------

describe('getRecentEmails', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns recent emails on valid response', async () => {
    stubMailboxes(client);
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: ['e1', 'e2'] }, 'query'],
        ['Email/get', { list: [
          { id: 'e1', subject: 'First' },
          { id: 'e2', subject: 'Second' },
        ] }, 'emails'],
      ],
    });

    const result = await client.getRecentEmails(10, 'inbox');
    assert.equal(result.items.length, 2);
    assert.equal(result.items[0].subject, 'First');
  });

  it('throws when mailbox is not found', async () => {
    stubMailboxes(client, [INBOX_MAILBOX]);

    await assert.rejects(
      () => client.getRecentEmails(10, 'nonexistent'),
      (err: Error) => {
        assert.match(err.message, /Could not find mailbox/);
        return true;
      },
    );
  });

  it('matches mailbox by role', async () => {
    stubMailboxes(client, [{ id: 'mb-custom', name: 'My Inbox', role: 'inbox' }]);
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    });

    const result = await client.getRecentEmails(5, 'inbox');
    assert.deepEqual(result.items, []);
  });

  it('defaults to all mailboxes except Trash and Spam when no mailbox is given', async () => {
    stubMailboxes(client, [
      INBOX_MAILBOX,
      SENT_MAILBOX,
      TRASH_MAILBOX,
      { id: 'mb-junk', name: 'Spam', role: 'junk' },
    ]);
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));

    await client.getRecentEmails(10);

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, {
      operator: 'NOT',
      conditions: [{ operator: 'OR', conditions: [{ inMailbox: 'mb-trash' }, { inMailbox: 'mb-junk' }] }],
    });
  });

  it('uses an unfiltered query when no Trash/Spam mailboxes exist', async () => {
    stubMailboxes(client, [INBOX_MAILBOX, SENT_MAILBOX]);
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));

    await client.getRecentEmails(10);

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, {});
  });

  it('still scopes to a single mailbox when one is named', async () => {
    stubMailboxes(client);
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));

    await client.getRecentEmails(10, 'sent');

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, { inMailbox: 'mb-sent' });
  });
});

// ---------- getEmails ----------

describe('getEmails', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  it('returns emails with mailboxId filter', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: ['e1'] }, 'query'],
        ['Email/get', { list: [{ id: 'e1', subject: 'Filtered' }] }, 'emails'],
      ],
    }));

    const result = await client.getEmails('mb-inbox', 5);
    assert.equal(result.items.length, 1);

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.equal(filter.inMailbox, 'mb-inbox');
  });

  it('returns emails without mailboxId, excluding Trash and Spam by default', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: ['e1'] }, 'query'],
        ['Email/get', { list: [{ id: 'e1', subject: 'All' }] }, 'emails'],
      ],
    }));

    const result = await client.getEmails(undefined, 10);
    assert.equal(result.items.length, 1);

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, {
      operator: 'NOT',
      conditions: [{ inMailbox: 'mb-trash' }],
    });
  });

  it('includes Trash and Spam when includeTrashSpam is true', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));

    await client.getEmails(undefined, 10, false, true);
    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, {});
  });
});

// ---------- getEmailById ----------

describe('getEmailById', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns email on valid response', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', subject: 'Found' }] }, 'email'],
      ],
    });

    const email = await client.getEmailById('e1');
    assert.equal(email.id, 'e1');
    assert.equal(email.subject, 'Found');
  });

  it('throws when email is not found (empty list)', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [] }, 'email'],
      ],
    });

    await assert.rejects(
      () => client.getEmailById('missing'),
      (err: Error) => {
        assert.match(err.message, /not found/);
        return true;
      },
    );
  });

  it('throws when email is in notFound list', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [], notFound: ['gone'] }, 'email'],
      ],
    });

    await assert.rejects(
      () => client.getEmailById('gone'),
      (err: Error) => {
        assert.match(err.message, /not found/);
        return true;
      },
    );
  });
});

// ---------- moveEmail ----------

describe('moveEmail', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('moves email successfully', async () => {
    // First call: getEmail to read current mailboxIds
    // Second call: Email/set to move
    let callCount = 0;
    mock.method(client, 'makeRequest', async (_req: any) => {
      callCount++;
      if (callCount === 1) {
        return {
          methodResponses: [
            ['Email/get', { list: [{ id: 'e1', mailboxIds: { 'mb-inbox': true } }] }, 'getEmail'],
          ],
        };
      }
      return {
        methodResponses: [
          ['Email/set', { updated: { 'e1': null } }, 'moveEmail'],
        ],
      };
    });

    await client.moveEmail('e1', 'mb-archive');
    assert.equal(callCount, 2);
  });

  it('throws when update fails', async () => {
    let callCount = 0;
    mock.method(client, 'makeRequest', async (_req: any) => {
      callCount++;
      if (callCount === 1) {
        return {
          methodResponses: [
            ['Email/get', { list: [{ id: 'e1', mailboxIds: { 'mb-inbox': true } }] }, 'getEmail'],
          ],
        };
      }
      return {
        methodResponses: [
          ['Email/set', { notUpdated: { 'e1': { type: 'notFound' } } }, 'moveEmail'],
        ],
      };
    });

    await assert.rejects(
      () => client.moveEmail('e1', 'mb-archive'),
      (err: Error) => {
        assert.match(err.message, /Failed to move/);
        return true;
      },
    );
  });
});

// ---------- deleteEmail ----------

describe('deleteEmail', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('deletes email by moving to trash', async () => {
    stubMailboxes(client);
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { updated: { 'e1': null } }, 'moveToTrash'],
      ],
    });

    await client.deleteEmail('e1');
    // No error means success
  });

  it('throws when trash mailbox is not found', async () => {
    stubMailboxes(client, [INBOX_MAILBOX, DRAFTS_MAILBOX]);

    await assert.rejects(
      () => client.deleteEmail('e1'),
      (err: Error) => {
        assert.match(err.message, /Trash/);
        return true;
      },
    );
  });
});

// ---------- markEmailRead ----------

describe('markEmailRead', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('marks email as read', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null } }, 'updateEmail'],
      ],
    }));

    await client.markEmailRead('e1', true);

    const update = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': true });
  });

  it('marks email as unread', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null } }, 'updateEmail'],
      ],
    }));

    await client.markEmailRead('e1', false);

    const update = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': null });
  });

  it('throws when update fails', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { notUpdated: { 'e1': { type: 'notFound' } } }, 'updateEmail'],
      ],
    });

    await assert.rejects(
      () => client.markEmailRead('e1'),
      (err: Error) => {
        assert.match(err.message, /Failed to mark/);
        return true;
      },
    );
  });
});

// ---------- bulkMarkRead ----------

describe('bulkMarkRead', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('marks multiple emails as read in one request', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null, 'e2': null, 'e3': null } }, 'bulkUpdate'],
      ],
    }));

    await client.bulkMarkRead(['e1', 'e2', 'e3'], true);

    const update = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': true });
    assert.deepEqual(update['e2'], { 'keywords/$seen': true });
    assert.deepEqual(update['e3'], { 'keywords/$seen': true });
  });

  it('marks multiple emails as unread', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null, 'e2': null } }, 'bulkUpdate'],
      ],
    }));

    await client.bulkMarkRead(['e1', 'e2'], false);

    const update = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': null });
    assert.deepEqual(update['e2'], { 'keywords/$seen': null });
  });

  it('throws when some emails fail to update', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { notUpdated: { 'e2': { type: 'notFound' } } }, 'bulkUpdate'],
      ],
    });

    await assert.rejects(
      () => client.bulkMarkRead(['e1', 'e2']),
      (err: Error) => {
        assert.match(err.message, /Failed to update/);
        return true;
      },
    );
  });
});

// ---------- getMethodResult ----------

describe('getMethodResult', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('throws on JMAP error response', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['error', { type: 'serverFail', description: 'internal error' }, 'op'],
      ],
    });

    await assert.rejects(
      () => client.getEmailById('e1'),
      (err: Error) => {
        assert.match(err.message, /serverFail/);
        assert.match(err.message, /internal error/);
        return true;
      },
    );
  });

  it('throws when index exceeds response length', async () => {
    stubMakeRequest(client, {
      methodResponses: [],
    });

    await assert.rejects(
      () => client.getEmailById('e1'),
      (err: Error) => {
        assert.match(err.message, /missing expected method/i);
        return true;
      },
    );
  });

  it('throws on malformed entry (not an array)', async () => {
    stubMakeRequest(client, {
      methodResponses: ['not-a-tuple' as any],
    });

    await assert.rejects(
      () => client.getEmailById('e1'),
      (err: Error) => {
        assert.match(err.message, /malformed/i);
        return true;
      },
    );
  });

  it('throws on error without description', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['error', { type: 'unknownMethod' }, 'op'],
      ],
    });

    await assert.rejects(
      () => client.getEmailById('e1'),
      (err: Error) => {
        assert.match(err.message, /unknownMethod/);
        return true;
      },
    );
  });
});

// ---------- getListResult ----------

describe('getListResult', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('extracts list from valid response', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Mailbox/get', { list: [INBOX_MAILBOX, DRAFTS_MAILBOX] }, 'mailboxes'],
      ],
    });

    const mailboxes = await client.getMailboxes();
    assert.equal(mailboxes.length, 2);
  });

  it('returns empty array when list property is missing', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Mailbox/get', { notList: 'something' }, 'mailboxes'],
      ],
    });

    const mailboxes = await client.getMailboxes();
    assert.deepEqual(mailboxes, []);
  });

  it('returns empty array when result is null-ish', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Mailbox/get', null, 'mailboxes'],
      ],
    });

    const mailboxes = await client.getMailboxes();
    assert.deepEqual(mailboxes, []);
  });
});

// ---------- ascending sort parameter ----------

describe('ascending sort parameter', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  const QUERY_GET_RESPONSE = {
    methodResponses: [
      ['Email/query', { ids: ['e1'] }, 'query'],
      ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
    ],
  };

  describe('getEmails', () => {
    beforeEach(() => stubMailboxes(client));

    it('defaults to isAscending: false', async () => {
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.getEmails('mb-inbox', 5);

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: false }]);
    });

    it('passes ascending=true as isAscending: true', async () => {
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.getEmails('mb-inbox', 5, true);

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: true }]);
    });
  });

  describe('searchEmails', () => {
    beforeEach(() => stubMailboxes(client));

    it('defaults to isAscending: false', async () => {
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.searchEmails('test', 10);

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: false }]);
    });

    it('passes ascending=true as isAscending: true', async () => {
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.searchEmails('test', 10, true);

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: true }]);
    });
  });

  describe('getRecentEmails', () => {
    it('defaults to isAscending: false', async () => {
      stubMailboxes(client);
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.getRecentEmails(10, 'inbox');

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: false }]);
    });

    it('passes ascending=true as isAscending: true', async () => {
      stubMailboxes(client);
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.getRecentEmails(10, 'inbox', true);

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: true }]);
    });
  });

  describe('advancedSearch', () => {
    beforeEach(() => stubMailboxes(client));

    it('defaults to isAscending: false when ascending not specified', async () => {
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.advancedSearch({ query: 'test' });

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: false }]);
    });

    it('passes ascending: true as isAscending: true', async () => {
      const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

      await client.advancedSearch({ query: 'test', ascending: true });

      const sort = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: true }]);
    });
  });
});

// ---------- *_metadata variants: privacy invariant ----------
//
// These tests pin the load-bearing privacy invariant of the four metadata
// variants: their JMAP `Email/get` properties allowlist must never contain
// `preview` (or any body-derived field). A future refactor that accidentally
// re-introduces preview will fail here loudly, rather than silently leaking
// body excerpts to callers operating under least-privilege constraints.

describe('metadata variants — JMAP properties allowlist', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  const QUERY_GET_RESPONSE = {
    methodResponses: [
      ['Email/query', { ids: ['e1'] }, 'query'],
      ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
    ],
  };

  const FORBIDDEN_PROPERTIES = ['preview', 'textBody', 'htmlBody', 'bodyValues', 'body', 'bodyStructure'];

  function assertNoBodyProperties(props: any) {
    assert.ok(Array.isArray(props), 'properties must be an array');
    for (const forbidden of FORBIDDEN_PROPERTIES) {
      assert.ok(
        !props.includes(forbidden),
        `properties allowlist must not contain '${forbidden}' (got: ${JSON.stringify(props)})`,
      );
    }
  }

  it('getEmailsMetadata excludes preview and body fields from Email/get properties', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

    await client.getEmailsMetadata('mb-inbox', 5);

    const props = makeReq.mock.calls[0].arguments[0].methodCalls[1][1].properties;
    assertNoBodyProperties(props);
  });

  it('searchEmailsMetadata excludes preview and body fields from Email/get properties', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

    await client.searchEmailsMetadata('test', 10);

    const props = makeReq.mock.calls[0].arguments[0].methodCalls[1][1].properties;
    assertNoBodyProperties(props);
  });

  it('advancedSearchMetadata excludes preview and body fields from Email/get properties', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

    await client.advancedSearchMetadata({ query: 'test', mailboxId: 'mb-inbox' });

    const props = makeReq.mock.calls[0].arguments[0].methodCalls[1][1].properties;
    assertNoBodyProperties(props);
  });

  it('advancedSearchMetadata preserves the full filter logic of advancedSearch', async () => {
    // The metadata variant is structurally identical to advancedSearch except
    // for the property list — confirm filter handling is intact (mailbox,
    // recipient, attachment, isUnread/isPinned conjunction).
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

    await client.advancedSearchMetadata({
      mailboxId: 'mb-inbox',
      to: 'someone@example.com',
      hasAttachment: true,
      isUnread: true,
      isPinned: true,
    });

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    // When both isUnread and isPinned are set, advancedSearch wraps the
    // conditions in an AND operator — the metadata variant must do the same.
    assert.equal(filter.operator, 'AND');
    assert.ok(Array.isArray(filter.conditions));
  });

  it('getThreadMetadata excludes preview and body fields when fetching thread emails', async () => {
    // Two-step: the threadId-resolution probe also calls Email/get, but with
    // a `properties: ['threadId']` minimum payload — that's fine. The
    // privacy-critical call is the second `makeRequest` (the Thread/get +
    // Email/get composite). We only inspect that one's properties list.
    let callIndex = 0;
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => {
      callIndex += 1;
      if (callIndex === 1) {
        // First call: threadId resolution probe.
        return { methodResponses: [['Email/get', { list: [{ id: 'e1', threadId: 't1' }] }, 'checkEmail']] };
      }
      // Second call: Thread/get + Email/get composite — this is the one that
      // would leak preview if the allowlist were wrong.
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 't1', emailIds: ['e1'] }] }, 'getThread'],
          ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
        ],
      };
    });

    await client.getThreadMetadata('e1');

    // Inspect the second call's Email/get properties (the composite).
    const compositeProps = makeReq.mock.calls[1].arguments[0].methodCalls[1][1].properties;
    assertNoBodyProperties(compositeProps);
  });
});

// ---------- buildEmailQueryFilter ----------
//
// Direct unit tests for the JMAP filter assembler. These pin the wire-level
// shapes that advancedSearch / advancedSearchMetadata depend on. The helper is
// pure, so testing it directly is much cheaper than round-tripping through a
// mocked makeRequest for every shape.

describe('buildEmailQueryFilter', () => {
  it('returns an empty filter when no fields are set', () => {
    assert.deepEqual(buildEmailQueryFilter({}), {});
  });

  it('passes through standard FilterCondition fields on a flat condition', () => {
    const filter = buildEmailQueryFilter({
      query: 'invoice',
      from: 'a@example.com',
      to: 'b@example.com',
      subject: 'Q1 2025',
      hasAttachment: true,
      after: '2025-01-01T00:00:00Z',
      before: '2025-04-01T00:00:00Z',
    });
    assert.deepEqual(filter, {
      text: 'invoice',
      from: 'a@example.com',
      to: 'b@example.com',
      subject: 'Q1 2025',
      hasAttachment: true,
      after: '2025-01-01T00:00:00Z',
      before: '2025-04-01T00:00:00Z',
    });
  });

  it('flattens a single mailboxId into a flat FilterCondition', () => {
    assert.deepEqual(
      buildEmailQueryFilter({ mailboxId: 'mb-1' }),
      { inMailbox: 'mb-1' },
    );
  });

  it('flattens a single requiredMailboxIds entry to the same shape as mailboxId', () => {
    const viaArray = buildEmailQueryFilter({ requiredMailboxIds: ['mb-1'] });
    const viaScalar = buildEmailQueryFilter({ mailboxId: 'mb-1' });
    assert.deepEqual(viaArray, viaScalar);
  });

  it('builds FilterOperator AND when requiredMailboxIds has multiple entries', () => {
    const filter = buildEmailQueryFilter({ requiredMailboxIds: ['mb-1', 'mb-2'] });
    assert.equal(filter.operator, 'AND');
    assert.equal(filter.conditions.length, 2);
    assert.deepEqual(filter.conditions[0], { inMailbox: 'mb-1' });
    assert.deepEqual(filter.conditions[1], { inMailbox: 'mb-2' });
  });

  it('combines mailboxId with requiredMailboxIds and de-duplicates overlap', () => {
    const filter = buildEmailQueryFilter({
      mailboxId: 'mb-1',
      requiredMailboxIds: ['mb-1', 'mb-2'], // 'mb-1' duplicates the scalar; should drop
    });
    assert.equal(filter.operator, 'AND');
    assert.equal(filter.conditions.length, 2);
    assert.deepEqual(filter.conditions[0], { inMailbox: 'mb-1' });
    assert.deepEqual(filter.conditions[1], { inMailbox: 'mb-2' });
  });

  it('builds a negated mailbox filter so messages also in an excluded mailbox are dropped', () => {
    const filter = buildEmailQueryFilter({
      mailboxId: 'mb-parent',
      excludeMailboxIds: ['mb-archive'],
    });
    assert.deepEqual(filter, {
      operator: 'AND',
      conditions: [
        { inMailbox: 'mb-parent' },
        { operator: 'NOT', conditions: [{ inMailbox: 'mb-archive' }] },
      ],
    });
  });

  it('combines multiple excluded mailboxes under OR inside NOT', () => {
    const filter = buildEmailQueryFilter({ excludeMailboxIds: ['mb-trash', 'mb-spam'] });
    assert.deepEqual(filter, {
      operator: 'NOT',
      conditions: [{ operator: 'OR', conditions: [{ inMailbox: 'mb-trash' }, { inMailbox: 'mb-spam' }] }],
    });
  });

  it('appends the negated mailbox condition inside the AND operator when multi-required is needed', () => {
    const filter = buildEmailQueryFilter({
      requiredMailboxIds: ['mb-inbox', 'mb-label'],
      excludeMailboxIds: ['mb-archive'],
      isPinned: true,
    });
    assert.equal(filter.operator, 'AND');
    assert.deepEqual(filter.conditions[0], { hasKeyword: '$flagged' });
    assert.deepEqual(filter.conditions[1], { inMailbox: 'mb-inbox' });
    assert.deepEqual(filter.conditions[2], { inMailbox: 'mb-label' });
    assert.deepEqual(filter.conditions[3], { operator: 'NOT', conditions: [{ inMailbox: 'mb-archive' }] });
  });

  it('keeps a single keyword condition flat when only one of isUnread/isPinned is set', () => {
    assert.deepEqual(
      buildEmailQueryFilter({ mailboxId: 'mb-1', isPinned: true }),
      { inMailbox: 'mb-1', hasKeyword: '$flagged' },
    );
  });

  it('preserves the legacy isUnread+isPinned AND-split when both are set', () => {
    // Both keyword conditions must be split out of base to avoid
    // hasKeyword/notKeyword collisions on a single FilterCondition.
    const filter = buildEmailQueryFilter({
      mailboxId: 'mb-inbox',
      isUnread: true,
      isPinned: true,
    });
    assert.equal(filter.operator, 'AND');
    assert.equal(filter.conditions.length, 3);
    assert.deepEqual(filter.conditions[0], { inMailbox: 'mb-inbox' });
    assert.ok(filter.conditions.some((c: any) => c.notKeyword === '$seen'));
    assert.ok(filter.conditions.some((c: any) => c.hasKeyword === '$flagged'));
  });

  it('combines every primitive in one shot', () => {
    const filter = buildEmailQueryFilter({
      query: 'invoice',
      hasAttachment: true,
      requiredMailboxIds: ['mb-inbox', 'mb-receipts'],
      excludeMailboxIds: ['mb-archive'],
      isPinned: true,
      after: '2025-01-01T00:00:00Z',
    });
    assert.equal(filter.operator, 'AND');
    assert.deepEqual(filter.conditions[0], {
      text: 'invoice',
      hasAttachment: true,
      after: '2025-01-01T00:00:00Z',
      hasKeyword: '$flagged',
    });
    assert.deepEqual(filter.conditions[1], { inMailbox: 'mb-inbox' });
    assert.deepEqual(filter.conditions[2], { inMailbox: 'mb-receipts' });
    assert.deepEqual(filter.conditions[3], { operator: 'NOT', conditions: [{ inMailbox: 'mb-archive' }] });
  });

  it('treats empty requiredMailboxIds and empty excludeMailboxIds as absent', () => {
    assert.deepEqual(
      buildEmailQueryFilter({
        mailboxId: 'mb-1',
        requiredMailboxIds: [],
        excludeMailboxIds: [],
      }),
      { inMailbox: 'mb-1' },
    );
  });
});

// ---------- advancedSearch / advancedSearchMetadata wiring ----------

describe('advancedSearch and advancedSearchMetadata wire requiredMailboxIds correctly', () => {
  let client: JmapClient;
  const QUERY_GET_RESPONSE = {
    methodResponses: [
      ['Email/query', { ids: [] }, 'query'],
      ['Email/get', { list: [] }, 'emails'],
    ],
  };

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  it('advancedSearch sends a FilterOperator AND when requiredMailboxIds has 2 entries', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

    await client.advancedSearch({
      requiredMailboxIds: ['mb-inbox', 'mb-label'],
      isPinned: true,
    });

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.equal(filter.operator, 'AND');
    assert.equal(filter.conditions.length, 3);
    assert.ok(filter.conditions.some((c: any) => c.inMailbox === 'mb-inbox'));
    assert.ok(filter.conditions.some((c: any) => c.inMailbox === 'mb-label'));
    assert.ok(filter.conditions.some((c: any) => c.hasKeyword === '$flagged'));
  });

  it('advancedSearchMetadata sends a negated mailbox condition when excludeMailboxIds is set', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

    await client.advancedSearchMetadata({
      mailboxId: 'mb-parent',
      excludeMailboxIds: ['mb-child-archive'],
    });

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, {
      operator: 'AND',
      conditions: [
        { inMailbox: 'mb-parent' },
        { operator: 'NOT', conditions: [{ inMailbox: 'mb-child-archive' }] },
      ],
    });
  });

  it('advancedSearch backwards-compat: legacy single-mailbox calls still produce flat filter', async () => {
    // Pre-1.11 callers passing only mailboxId must continue to produce a flat
    // FilterCondition shape.
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => QUERY_GET_RESPONSE);

    await client.advancedSearch({ mailboxId: 'mb-only' });

    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, { inMailbox: 'mb-only' });
  });
});

describe('getThread draft handling', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  // A thread containing a normal email plus an in-progress draft reply.
  const stubThreadWithDraft = () => {
    let callCount = 0;
    return mock.method(client, 'makeRequest', async (_req: any) => {
      callCount++;
      if (callCount === 1) {
        return {
          methodResponses: [
            ['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail'],
          ],
        };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1', 'e2'] }] }, 'getThread'],
          ['Email/get', { list: [
            { id: 'e1', subject: 'Sent message', keywords: { $seen: true } },
            { id: 'e2', subject: 'Draft reply', keywords: { $draft: true } },
          ] }, 'emails'],
        ],
      };
    });
  };

  it('excludes draft messages by default', async () => {
    stubThreadWithDraft();
    const thread = await client.getThread('e1');
    assert.equal(thread.length, 1);
    assert.equal(thread[0].id, 'e1');
  });

  it('includes drafts when includeDrafts is true', async () => {
    stubThreadWithDraft();
    const thread = await client.getThread('e1', true);
    assert.equal(thread.length, 2);
    assert.deepEqual(thread.map((e: any) => e.id), ['e1', 'e2']);
  });
});

// ---------- total result count (calculateTotal / QueryResult) ----------

describe('query total result count', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  it('getEmails requests calculateTotal on Email/query', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: [] }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));

    await client.getEmails('mb-inbox', 5);

    assert.equal(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].calculateTotal, true);
  });

  it('surfaces the server-reported total alongside the items', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: ['e1'], total: 42 }, 'query'],
        ['Email/get', { list: [{ id: 'e1', subject: 'Only one fetched' }] }, 'emails'],
      ],
    });

    const result = await client.getEmails('mb-inbox', 1);
    assert.equal(result.total, 42);
    assert.equal(result.items.length, 1);
  });

  it('omits total when the server does not report one', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: ['e1'] }, 'query'],
        ['Email/get', { list: [{ id: 'e1' }] }, 'emails'],
      ],
    });

    const result = await client.getEmails('mb-inbox', 1);
    assert.equal('total' in result, false);
    assert.equal(result.items.length, 1);
  });

  it('metadata variants request and surface the total without widening the property allowlist', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: ['e1'], total: 7 }, 'query'],
        ['Email/get', { list: [{ id: 'e1', subject: 'Meta' }] }, 'emails'],
      ],
    }));

    const result = await client.getEmailsMetadata('mb-inbox', 1);

    assert.equal(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].calculateTotal, true);
    assert.equal(result.total, 7);
    const props = makeReq.mock.calls[0].arguments[0].methodCalls[1][1].properties;
    assert.equal(props.includes('preview'), false);
    assert.equal(props.some((p: string) => p.startsWith('body')), false);
  });

  it('searchEmails and advancedSearch surface the total', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: ['e1'], total: 99 }, 'query'],
        ['Email/get', { list: [{ id: 'e1' }] }, 'emails'],
      ],
    });

    const search = await client.searchEmails('test', 1);
    assert.equal(search.total, 99);

    const advanced = await client.advancedSearch({ query: 'test', limit: 1 });
    assert.equal(advanced.total, 99);
  });
});

describe('getContacts total result count', () => {
  function makeContactsClient(): ContactsCalendarClient {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    const client = new ContactsCalendarClient(auth);

    mock.method(client, 'getSession', async () => ({
      apiUrl: 'https://api.example.com/jmap/api/',
      accountId: ACCOUNT_ID,
      capabilities: { 'urn:ietf:params:jmap:contacts': {} },
    }));

    return client;
  }

  it('surfaces the total from ContactCard/query', async () => {
    const client = makeContactsClient();
    stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/query', { ids: ['c1'], total: 250 }, 'query'],
        ['ContactCard/get', { list: [{ id: 'c1', name: 'Test Person' }] }, 'contacts'],
      ],
    });

    const result = await client.getContacts(1);
    assert.equal(result.total, 250);
    assert.equal(result.items.length, 1);
  });

  it('AddressBook fallback returns items without a total', async () => {
    const client = makeContactsClient();
    let call = 0;
    mock.method(client, 'makeRequest', async (_req: any) => {
      call += 1;
      if (call === 1) {
        throw new Error('ContactCard/query not supported');
      }
      return {
        methodResponses: [
          ['AddressBook/get', { list: [{ id: 'ab1', name: 'Default' }] }, 'addressbooks'],
        ],
      };
    });

    const result = await client.getContacts(10);
    assert.equal('total' in result, false);
    assert.equal(result.items.length, 1);
  });
});

describe('getContactById not-found', () => {
  function makeContactsClient(): ContactsCalendarClient {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    const client = new ContactsCalendarClient(auth);

    mock.method(client, 'getSession', async () => ({
      apiUrl: 'https://api.example.com/jmap/api/',
      accountId: ACCOUNT_ID,
      capabilities: { 'urn:ietf:params:jmap:contacts': {} },
    }));

    return client;
  }

  it('returns the contact when it exists', async () => {
    const client = makeContactsClient();
    stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/get', { list: [{ id: 'c1', name: 'Real Person' }] }, 'contact'],
      ],
    });

    const contact = await client.getContactById('c1');
    assert.equal(contact.id, 'c1');
  });

  it('throws instead of returning undefined for an unknown id', async () => {
    const client = makeContactsClient();
    stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/get', { list: [], notFound: ['ghost'] }, 'contact'],
      ],
    });

    await assert.rejects(
      () => client.getContactById('ghost'),
      /Contact not found: ghost/
    );
  });
});

// ---------- attachments on send (uploadBlob / resolveAttachments / carry-over) ----------

describe('attachments on send', () => {
  const IDENTITY = { id: 'id-1', name: 'Test User', email: 'me@example.com', mayDelete: false };
  const SESSION_WITH_UPLOAD = {
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: { 'urn:ietf:params:jmap:core': { maxSizeUpload: 1024 } },
    uploadUrl: 'https://api.fastmail.com/jmap/upload/{accountId}/',
    downloadUrl: 'https://www.fastmailusercontent.com/jmap/download/{accountId}/{blobId}/{name}?type={type}',
  };

  function makeUploadClient(): JmapClient {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    const client = new JmapClient(auth);
    mock.method(client, 'getSession', async () => SESSION_WITH_UPLOAD);
    return client;
  }

  it('uploadBlob POSTs to the substituted uploadUrl with Content-Type and no redirects', async () => {
    const client = makeUploadClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      JSON.stringify({ blobId: 'B1', type: 'text/plain', size: 5 }), { status: 200 },
    ));
    try {
      const out = await client.uploadBlob(Buffer.from('hello'), 'text/plain');
      assert.equal(out.blobId, 'B1');
      const [url, opts] = fetchMock.mock.calls[0].arguments;
      assert.equal(url, `https://api.fastmail.com/jmap/upload/${ACCOUNT_ID}/`);
      assert.ok(opts);
      assert.equal(opts.method, 'POST');
      assert.equal((opts.headers as Record<string, string>)['Content-Type'], 'text/plain');
      assert.equal(opts.redirect, 'error');
    } finally { fetchMock.mock.restore(); }
  });

  it('uploadBlob rejects payloads above maxSizeUpload before any network call', async () => {
    const client = makeUploadClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('should not fetch'); });
    try {
      await assert.rejects(
        () => client.uploadBlob(Buffer.alloc(2048), 'application/octet-stream'),
        /upload limit/,
      );
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally { fetchMock.mock.restore(); }
  });

  it('resolveAttachments reuses an existing attachment blobId with zero byte transfer', async () => {
    const client = makeUploadClient();
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', attachments: [
          { partId: 'p2', blobId: 'BLOB-existing', type: 'application/pdf', name: 'report.pdf', size: 9 },
        ] }] }, 'getEmail'],
      ],
    });
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('no fetch expected'); });
    try {
      const parts = await client.resolveAttachments([{ emailId: 'e1', attachmentId: 'p2' }]);
      assert.deepEqual(parts, [{ blobId: 'BLOB-existing', type: 'application/pdf', name: 'report.pdf', disposition: 'attachment' }]);
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally { fetchMock.mock.restore(); }
  });

  it('resolveAttachments rejects entries with zero or multiple sources', async () => {
    const client = makeUploadClient();
    await assert.rejects(() => client.resolveAttachments([{ name: 'x.txt' }]), /exactly one source/);
    await assert.rejects(
      () => client.resolveAttachments([{ blobId: 'B', localPath: 'a.txt' }]),
      /exactly one source/,
    );
    await assert.rejects(
      () => client.resolveAttachments([{ blobId: 'B', content: 'aGk=', name: 'x.txt' }]),
      /exactly one source/,
    );
  });

  it('uploadAttachmentSource uploads base64 content and returns blob metadata', async () => {
    const client = makeUploadClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      JSON.stringify({ blobId: 'B-content', type: 'text/plain', size: 5 }), { status: 200 },
    ));
    try {
      const out = await client.uploadAttachmentSource({ content: 'aGVsbG8=', name: 'notes.txt' });
      assert.deepEqual(out, { blobId: 'B-content', name: 'notes.txt', type: 'text/plain', size: 5 });
      const [, opts] = fetchMock.mock.calls[0].arguments;
      assert.ok(opts);
      assert.equal((opts.headers as Record<string, string>)['Content-Type'], 'text/plain');
      assert.equal(Buffer.from(opts.body as Uint8Array).toString('utf8'), 'hello');
    } finally { fetchMock.mock.restore(); }
  });

  it('resolveAttachments accepts the base64 content source', async () => {
    const client = makeUploadClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      JSON.stringify({ blobId: 'B-c', type: 'application/pdf', size: 3 }), { status: 200 },
    ));
    try {
      const parts = await client.resolveAttachments([{ content: 'YWJj', name: 'doc.pdf', type: 'application/pdf' }]);
      assert.deepEqual(parts, [{ blobId: 'B-c', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment' }]);
    } finally { fetchMock.mock.restore(); }
  });

  it('uploadAttachmentSource validates content, name, and upload limits before uploading', async () => {
    const client = makeUploadClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('should not fetch'); });
    try {
      await assert.rejects(
        () => client.uploadAttachmentSource({ content: 'aGk=' }),
        /Attachment name is required/,
      );
      await assert.rejects(
        () => client.uploadAttachmentSource({ content: 'not base64!!', name: 'x.txt' }),
        /standard base64/,
      );
      await assert.rejects(
        () => client.uploadAttachmentSource({ content: 'aGk=', name: 'bad\r\nname.txt' }),
        /control characters/,
      );
      await assert.rejects(
        () => client.uploadAttachmentSource({ content: Buffer.alloc(2048).toString('base64'), name: 'big.bin' }),
        /upload limit/,
      );
      await assert.rejects(
        () => client.uploadAttachmentSource({}),
        /exactly one source/,
      );
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally { fetchMock.mock.restore(); }
  });

  it('sendEmail places attachments as the RFC 8621 convenience property, never bodyStructure', async () => {
    const client = makeUploadClient();
    mock.method(client, 'getIdentities', async () => [IDENTITY]);
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, SENT_MAILBOX]);
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'e9' } } }, 'createEmail'],
        ['EmailSubmission/set', { created: { submission: { id: 's9' } } }, 'submitEmail'],
      ],
    }));

    await client.sendEmail({
      to: ['me@example.com'], subject: 'With attachment', textBody: 'body',
      attachments: [{ blobId: 'B7', name: 'notes.txt', type: 'text/plain' }],
    });

    const draft = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(draft.attachments, [{ blobId: 'B7', type: 'text/plain', name: 'notes.txt', disposition: 'attachment' }]);
    assert.equal('bodyStructure' in draft, false);
    assert.ok(draft.textBody, 'convenience textBody must survive alongside attachments');
  });

  it('updateDraft carries existing attachments through the recreate (regression)', async () => {
    const client = makeUploadClient();
    mock.method(client, 'getIdentities', async () => [IDENTITY]);
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['d1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [{
          id: 'd1', subject: 'Draft', keywords: { $draft: true }, mailboxIds: { 'mb-drafts': true },
          from: [{ email: 'me@example.com' }],
          textBody: [{ partId: 't1', type: 'text/plain' }],
          bodyValues: { t1: { value: 'original body' } },
          attachments: [{ blobId: 'B-keep', type: 'image/png', name: 'pic.png', disposition: 'attachment' }],
        }] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'd2' } } }, 'updateDraft']] };
    });

    await client.updateDraft('d1', { subject: 'Edited subject only' });

    const setCall = makeReq.mock.calls.find((c: any) => c.arguments[0].methodCalls[0][0] === 'Email/set');
    assert.ok(setCall);
    const recreated = setCall.arguments[0].methodCalls[0][1].create.draft;
    assert.deepEqual(recreated.attachments, [{ blobId: 'B-keep', type: 'image/png', name: 'pic.png', disposition: 'attachment' }]);
  });

  it('updateDraft fetches the attachments property (the old request silently dropped them)', async () => {
    const client = makeUploadClient();
    mock.method(client, 'getIdentities', async () => [IDENTITY]);
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][1].destroy) {
        return { methodResponses: [['Email/set', { destroyed: ['d1'] }, 'removeOriginalDraft']] };
      }
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { state: 'state-before', list: [{
          id: 'd1', keywords: { $draft: true }, mailboxIds: { 'mb-drafts': true }, from: [{ email: 'me@example.com' }],
        }] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { newState: 'state-created', created: { draft: { id: 'd2' } } }, 'updateDraft']] };
    });
    await client.updateDraft('d1', { subject: 'x' });
    const props = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].properties;
    assert.ok(props.includes('attachments'), 'Email/get must request attachments');
  });
});

describe('validateReadPath', () => {
  it('rejects paths that lexically escape the download dir', async () => {
    await assert.rejects(
      () => JmapClient.validateReadPath('../outside.txt', '/tmp/fastmail-allowed'),
      /must be within/,
    );
  });

  it('reads a real file inside the dir and rejects a symlink escaping it', async () => {
    const { mkdtempSync, writeFileSync, symlinkSync } = await import('fs');
    const { tmpdir } = await import('os');
    const { join } = await import('path');
    const allowed = mkdtempSync(join(tmpdir(), 'fm-read-'));
    const outside = mkdtempSync(join(tmpdir(), 'fm-out-'));
    writeFileSync(join(allowed, 'ok.txt'), 'fine');
    writeFileSync(join(outside, 'secret.txt'), 'secret');
    symlinkSync(join(outside, 'secret.txt'), join(allowed, 'sneaky.txt'));

    const good = await JmapClient.validateReadPath('ok.txt', allowed);
    assert.ok(good.endsWith('ok.txt'));
    await assert.rejects(
      () => JmapClient.validateReadPath('sneaky.txt', allowed),
      /must resolve within/,
    );
  });
});

describe('readConfinedFile / writeNewConfinedFile (O_NOFOLLOW)', () => {
  it('reads a regular file inside the allowed directory', async () => {
    const { mkdtempSync, writeFileSync } = await import('fs');
    const { tmpdir } = await import('os');
    const { join } = await import('path');
    const allowed = mkdtempSync(join(tmpdir(), 'fm-readfd-'));
    writeFileSync(join(allowed, 'ok.txt'), 'fine');
    const canonical = await JmapClient.validateReadPath('ok.txt', allowed);
    assert.equal((await JmapClient.readConfinedFile(canonical, allowed)).toString(), 'fine');
  });

  it('refuses a symlink swapped in after validation (TOCTOU)', async () => {
    const { mkdtempSync, writeFileSync, symlinkSync, unlinkSync } = await import('fs');
    const { tmpdir } = await import('os');
    const { join } = await import('path');
    const allowed = mkdtempSync(join(tmpdir(), 'fm-readfd-'));
    const outside = mkdtempSync(join(tmpdir(), 'fm-out-'));
    const target = join(allowed, 'swap.txt');
    const secret = join(outside, 'secret.txt');
    writeFileSync(target, 'original');
    writeFileSync(secret, 'secret');
    const canonical = await JmapClient.validateReadPath('swap.txt', allowed);
    // Simulate the race: replace the validated target with a symlink to outside.
    unlinkSync(target);
    symlinkSync(secret, target);
    await assert.rejects(
      () => JmapClient.readConfinedFile(canonical, allowed),
      /must resolve within|symlink/i,
    );
  });

  it('creates a new file inside the allowed dir, refuses overwrite, and never follows a symlink', async () => {
    const { mkdtempSync, writeFileSync, symlinkSync, readFileSync } = await import('fs');
    const { tmpdir } = await import('os');
    const { join } = await import('path');
    const allowed = mkdtempSync(join(tmpdir(), 'fm-writefd-'));
    const outside = mkdtempSync(join(tmpdir(), 'fm-out-'));
    const created = join(allowed, 'new.bin');
    await JmapClient.writeNewConfinedFile(created, Buffer.from('data'), allowed);
    assert.equal(readFileSync(created, 'utf8'), 'data');

    await assert.rejects(
      () => JmapClient.writeNewConfinedFile(created, Buffer.from('overwrite'), allowed),
      (e: any) => e?.code === 'EEXIST',
    );
    assert.equal(readFileSync(created, 'utf8'), 'data');

    const outsideFile = join(outside, 'victim.txt');
    writeFileSync(outsideFile, 'untouched');
    const link = join(allowed, 'link.bin');
    symlinkSync(outsideFile, link);
    await assert.rejects(() => JmapClient.writeNewConfinedFile(link, Buffer.from('evil'), allowed));
    assert.equal(readFileSync(outsideFile, 'utf8'), 'untouched');
  });
});

// ---------- JMAP transport hardening (redirects, timeout, 429 retry) ----------

describe('JMAP transport hardening', () => {
  const SESSION_RESPONSE = {
    apiUrl: 'https://api.fastmail.com/jmap/api/',
    accounts: { acct: { accountCapabilities: {} } },
    primaryAccounts: { 'urn:ietf:params:jmap:mail': 'acct' },
    capabilities: {},
  };

  it('getSession uses no-redirect fetch with a bounded timeout signal', async () => {
    const client = new JmapClient(new FastmailAuth({ apiToken: 'fake-token' }));
    const fetchMock = mock.method(globalThis, 'fetch', async () => Response.json(SESSION_RESPONSE));
    try {
      await client.getSession();
      const [url, opts] = fetchMock.mock.calls[0].arguments as [string, RequestInit];
      assert.equal(url, 'https://api.fastmail.com/jmap/session');
      assert.equal(opts.redirect, 'error');
      assert.ok(opts.signal instanceof AbortSignal);
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('makeRequest uses no-redirect fetch with a bounded timeout signal', async () => {
    const client = makeClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => Response.json({
      methodResponses: [], sessionState: 's1',
    }));
    try {
      await client.makeRequest({ using: ['urn:ietf:params:jmap:core'], methodCalls: [] });
      const [url, opts] = fetchMock.mock.calls[0].arguments as [string, RequestInit];
      assert.equal(url, 'https://api.example.com/jmap/api/');
      assert.equal(opts.redirect, 'error');
      assert.ok(opts.signal instanceof AbortSignal);
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('makeRequest retries HTTP 429 honoring Retry-After then succeeds', async () => {
    const client = makeClient();
    let attempts = 0;
    const fetchMock = mock.method(globalThis, 'fetch', async () => {
      attempts += 1;
      if (attempts === 1) {
        return new Response(null, { status: 429, statusText: 'Too Many Requests', headers: { 'Retry-After': '0' } });
      }
      return Response.json({ methodResponses: [], sessionState: 's1' });
    });
    try {
      const result = await client.makeRequest({ using: ['urn:ietf:params:jmap:core'], methodCalls: [] });
      assert.equal(result.sessionState, 's1');
      assert.equal(attempts, 2);
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('makeRequest gives up after a bounded number of 429 retries', async () => {
    const client = makeClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () =>
      new Response(null, { status: 429, statusText: 'Too Many Requests', headers: { 'Retry-After': '0' } }));
    try {
      await assert.rejects(
        () => client.makeRequest({ using: ['urn:ietf:params:jmap:core'], methodCalls: [] }),
        /JMAP request failed: 429/,
      );
      assert.equal(fetchMock.mock.calls.length, 3);
    } finally {
      fetchMock.mock.restore();
    }
  });
});

// ---------- bounded attachment reads ----------

describe('bounded attachment downloads and local reads', () => {
  const SESSION = {
    apiUrl: 'https://api.fastmail.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: { 'urn:ietf:params:jmap:core': { maxSizeDownload: 10, maxSizeUpload: 4 } },
    uploadUrl: 'https://api.fastmail.com/jmap/upload/{accountId}/',
    downloadUrl: 'https://www.fastmailusercontent.com/jmap/download/{accountId}/{blobId}/{name}?type={type}',
  };

  function makeClientWithSession(session: any = SESSION): JmapClient {
    const client = new JmapClient(new FastmailAuth({ apiToken: 'fake-token' }));
    mock.method(client, 'getSession', async () => session);
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', attachments: [
          { partId: 'p1', blobId: 'B1', type: 'text/plain', name: 'a.txt', size: 20 },
        ] }] }, 'getEmail'],
      ],
    });
    return client;
  }

  it('rejects an attachment whose Content-Length exceeds maxSizeDownload before reading the body', async () => {
    const client = makeClientWithSession();
    let bodyRead = false;
    const headers = new Headers({ 'Content-Length': '20' });
    const fetchMock = mock.method(globalThis, 'fetch', async () => ({
      ok: true,
      status: 200,
      statusText: 'OK',
      headers,
      body: {
        getReader() {
          bodyRead = true;
          throw new Error('body should not be read');
        },
      },
    }) as any);
    try {
      await assert.rejects(
        () => client.fetchAttachmentBuffer('e1', 'p1'),
        /20 bytes.*limit is 10 bytes/,
      );
      assert.equal(bodyRead, false);
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('caps a streaming response without Content-Length at maxSizeDownload', async () => {
    const client = makeClientWithSession();
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      new ReadableStream({
        start(controller) {
          controller.enqueue(new TextEncoder().encode('x'.repeat(20)));
          controller.close();
        },
      }),
      { status: 200 },
    ));
    try {
      await assert.rejects(
        () => client.fetchAttachmentBuffer('e1', 'p1'),
        /exceeds the 10-byte limit/,
      );
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('rejects a local attachment above maxSizeUpload before reading it', async () => {
    const { mkdtempSync, writeFileSync, rmSync } = await import('fs');
    const { tmpdir } = await import('os');
    const { join } = await import('path');
    const allowed = mkdtempSync(join(tmpdir(), 'fm-uploadcap-'));
    writeFileSync(join(allowed, 'big.txt'), '1234567890');
    const client = makeClientWithSession();
    let readCalled = false;
    const readMock = mock.method(JmapClient, 'readConfinedFile', async () => {
      readCalled = true;
      return Buffer.from('should not be read');
    });
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('should not fetch'); });
    try {
      await assert.rejects(
        () => client.resolveAttachments([{ localPath: 'big.txt' }], allowed),
        /Attachment is 10 bytes; the server's upload limit is 4 bytes/,
      );
      assert.equal(readCalled, false);
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally {
      readMock.mock.restore();
      fetchMock.mock.restore();
      rmSync(allowed, { recursive: true, force: true });
    }
  });

  it('enforces the constant cap on local reads using stat before reading', async () => {
    const { mkdtempSync, writeFileSync, truncateSync, rmSync } = await import('fs');
    const { tmpdir } = await import('os');
    const { join } = await import('path');
    const allowed = mkdtempSync(join(tmpdir(), 'fm-localcap-'));
    const file = join(allowed, 'huge.bin');
    writeFileSync(file, 'x');
    truncateSync(file, 50 * 1024 * 1024 + 1);
    try {
      await assert.rejects(
        () => JmapClient.readConfinedFile(file, allowed),
        /local attachment reads are limited to/,
      );
    } finally {
      rmSync(allowed, { recursive: true, force: true });
    }
  });
});

// ---------- not-found and thread metadata ----------

describe('getMailboxStats and getEmailAttachments not-found errors', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('getMailboxStats throws a not-found error for an unknown mailboxId', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Mailbox/get', { list: [], notFound: ['ghost'] }, 'mailbox']],
    });
    await assert.rejects(() => client.getMailboxStats('ghost'), /Mailbox not found: ghost/);
  });

  it('getEmailAttachments throws a not-found error for a missing email', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/get', { list: [], notFound: ['ghost'] }, 'getAttachments']],
    });
    await assert.rejects(() => client.getEmailAttachments('ghost'), /Email with ID 'ghost' not found/);
  });
});

describe('getThreadMetadata draft handling', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  const stubMetadataThreadWithDraft = () => {
    let callCount = 0;
    return mock.method(client, 'makeRequest', async (_req: any) => {
      callCount++;
      if (callCount === 1) {
        return { methodResponses: [['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail']] };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1', 'e2'] }] }, 'getThread'],
          ['Email/get', { list: [
            { id: 'e1', subject: 'Sent message', keywords: { $seen: true } },
            { id: 'e2', subject: 'Draft reply', keywords: { $draft: true } },
          ] }, 'emails'],
        ],
      };
    });
  };

  it('excludes draft messages by default', async () => {
    stubMetadataThreadWithDraft();
    const thread = await client.getThreadMetadata('e1');
    assert.deepEqual(thread.map((e: any) => e.id), ['e1']);
  });

  it('includes drafts when includeDrafts is true', async () => {
    stubMetadataThreadWithDraft();
    const thread = await client.getThreadMetadata('e1', true);
    assert.deepEqual(thread.map((e: any) => e.id), ['e1', 'e2']);
  });
});

// ---------- context-friendly results ----------

describe('getEmailById text-first behavior', () => {
  let client: JmapClient;

  const MAILBOXES = [
    { id: 'mb-inbox', name: 'Inbox', parentId: null, role: 'inbox' },
    { id: 'mb-home', name: 'Gillhome.org', parentId: null },
    { id: 'mb-catch', name: 'Catch-All', parentId: 'mb-home' },
  ];

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client, MAILBOXES);
  });

  function emailWithBodies(overrides: Record<string, any> = {}) {
    return {
      id: 'e1',
      mailboxIds: { 'mb-catch': true },
      textBody: [{ partId: 't1', type: 'text/plain' }],
      htmlBody: [{ partId: 'h1', type: 'text/html' }],
      bodyValues: { t1: { value: 'Hello text' }, h1: { value: '<p>Hello HTML</p>' } },
      replyTo: null,
      keywords: { '$seen': true, '$x-me-annot-2': true },
      ...overrides,
    };
  }

  it('defaults to text only and does not fetch HTML body values', async () => {
    const requests: any[] = [];
    mock.method(client, 'makeRequest', async (req: any) => {
      requests.push(req);
      return { methodResponses: [['Email/get', { list: [emailWithBodies()] }, 'email']] };
    });

    const email = await client.getEmailById('e1');
    assert.equal(requests.length, 1);
    assert.equal(requests[0].methodCalls[0][1].fetchHTMLBodyValues, false);
    assert.equal(email.bodyValues.t1.value, 'Hello text');
    assert.equal(email.htmlBody, undefined);
    assert.equal(email.bodyValues.h1, undefined);
    assert.deepEqual(email.mailboxPaths, ['Gillhome.org/Catch-All']);
    assert.deepEqual(email.keywords, { '$seen': true });
    assert.equal('replyTo' in email, false);
  });

  it('returns HTML when includeHtml is true', async () => {
    const requests: any[] = [];
    mock.method(client, 'makeRequest', async (req: any) => {
      requests.push(req);
      return { methodResponses: [['Email/get', { list: [emailWithBodies()] }, 'email']] };
    });

    const email = await client.getEmailById('e1', { includeHtml: true });
    assert.equal(requests[0].methodCalls[0][1].fetchHTMLBodyValues, true);
    assert.equal(email.htmlBody[0].partId, 'h1');
    assert.equal(email.bodyValues.h1.value, '<p>Hello HTML</p>');
  });

  it('falls back to HTML when there is no usable text body', async () => {
    let calls = 0;
    mock.method(client, 'makeRequest', async (req: any) => {
      calls++;
      const fetchHtml = req.methodCalls[0][1].fetchHTMLBodyValues;
      if (!fetchHtml) {
        return { methodResponses: [['Email/get', { list: [emailWithBodies({
          textBody: [{ partId: 't1', type: 'text/plain' }],
          bodyValues: { t1: { value: '   ' } },
        })] }, 'email']] };
      }
      return { methodResponses: [['Email/get', { list: [emailWithBodies()] }, 'email']] };
    });

    const email = await client.getEmailById('e1');
    assert.equal(calls, 2);
    assert.equal(email.bodyValues.h1.value, '<p>Hello HTML</p>');
  });

  it('falls back to HTML when Fastmail exposes an HTML-only part through textBody', async () => {
    let calls = 0;
    mock.method(client, 'makeRequest', async (req: any) => {
      calls++;
      const fetchHtml = req.methodCalls[0][1].fetchHTMLBodyValues;
      if (!fetchHtml) {
        return { methodResponses: [['Email/get', { list: [{
          id: 'e1', mailboxIds: { 'mb-inbox': true },
          textBody: [{ partId: '1', type: 'text/html', blobId: 'B1', size: 40 }],
          htmlBody: null,
          bodyValues: {},
        }] }, 'email']] };
      }
      return { methodResponses: [['Email/get', { list: [{
        id: 'e1', mailboxIds: { 'mb-inbox': true },
        textBody: [{ partId: '1', type: 'text/html', blobId: 'B1', size: 40 }],
        htmlBody: [{ partId: '1', type: 'text/html', blobId: 'B1', size: 40 }],
        bodyValues: { 1: { value: '<p>Only HTML</p>' } },
      }] }, 'email']] };
    });

    const email = await client.getEmailById('e1');
    assert.equal(calls, 2);
    assert.equal(email.htmlBody[0].type, 'text/html');
    assert.equal(email.bodyValues['1'].value, '<p>Only HTML</p>');
  });
});

describe('Trash/Spam exclusion defaults and result sanitization', () => {
  let client: JmapClient;
  const MAILBOXES = [
    { id: 'mb-inbox', name: 'Inbox', role: 'inbox', parentId: null },
    { id: 'mb-trash', name: 'Trash', role: 'trash', parentId: null },
    { id: 'mb-junk', name: 'Spam', role: 'junk', parentId: null },
    { id: 'mb-home', name: 'Gillhome.org', parentId: null },
    { id: 'mb-catch', name: 'Catch-All', parentId: 'mb-home' },
  ];

  function queryResponse(items: any[] = []) {
    return {
      methodResponses: [
        ['Email/query', { ids: items.map(i => i.id) }, 'query'],
        ['Email/get', { list: items }, 'emails'],
      ],
    };
  }

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client, MAILBOXES);
  });

  it('searchEmails excludes Trash and Spam by default', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => queryResponse());
    await client.searchEmails('hello', 10);
    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.equal(filter.operator, 'AND');
    assert.deepEqual(filter.conditions[0], { text: 'hello' });
    assert.equal(filter.conditions[1].operator, 'NOT');
  });

  it('searchEmails includeTrashSpam=true uses the plain text filter', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => queryResponse());
    await client.searchEmails('hello', 10, false, false, true);
    const filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, { text: 'hello' });
  });

  it('searchEmailsMetadata excludes Trash and Spam by default and honors includeTrashSpam', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => queryResponse());
    await client.searchEmailsMetadata('hello', 10);
    assert.equal(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter.operator, 'AND');

    makeReq.mock.resetCalls();
    await client.searchEmailsMetadata('hello', 10, false, true);
    assert.deepEqual(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter, { text: 'hello' });
  });

  it('advancedSearch excludes Trash and Spam for unscoped searches but not scoped searches', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => queryResponse());
    await client.advancedSearch({ query: 'hello' });
    let filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.equal(filter.operator, 'AND');
    assert.ok(filter.conditions.some((c: any) => c.operator === 'NOT'));

    makeReq.mock.resetCalls();
    await client.advancedSearch({ query: 'hello', mailboxId: 'mb-trash' });
    filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, { text: 'hello', inMailbox: 'mb-trash' });

    makeReq.mock.resetCalls();
    await client.advancedSearch({ query: 'hello', includeTrashSpam: true });
    filter = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, { text: 'hello' });
  });

  it('search results include mailboxPaths, stripped preview padding, meaningful keywords, and no null fields', async () => {
    mock.method(client, 'makeRequest', async (_req: any) => queryResponse([{
      id: 'e1',
      mailboxIds: { 'mb-catch': true, 'mb-inbox': true },
      subject: 'Hello',
      preview: 'Hi\u034F\u200C there\uFEFF',
      replyTo: null,
      keywords: { '$seen': true, '$draft': true, '$x-me-annot-2': true },
    }]));
    const result = await client.searchEmails('hello', 10, false, false, true);
    assert.deepEqual(result.items[0], {
      id: 'e1',
      mailboxIds: { 'mb-catch': true, 'mb-inbox': true },
      subject: 'Hello',
      preview: 'Hi there',
      keywords: { '$seen': true, '$draft': true },
      mailboxPaths: ['Gillhome.org/Catch-All', 'Inbox'],
    });
  });

  it('getEmailMetadata adds mailboxPaths and removes internal keywords/nulls', async () => {
    mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [['Email/get', { list: [{
        id: 'e1', mailboxIds: { 'mb-catch': true }, keywords: { '$seen': true, '$x-internal': true }, replyTo: null, subject: 'Hi',
      }] }, 'emailMetadata']],
    }));
    const meta = await client.getEmailMetadata('e1');
    assert.deepEqual(meta, {
      id: 'e1', mailboxIds: { 'mb-catch': true }, keywords: { '$seen': true }, subject: 'Hi',
      mailboxPaths: ['Gillhome.org/Catch-All'],
    });
  });

  it('reports hidden Trash/Spam matches in notes when an unscoped search is empty', async () => {
    const requests: any[] = [];
    mock.method(client, 'makeRequest', async (req: any) => {
      requests.push(req);
      if (req.methodCalls[0][2] === 'hiddenTrashSpamCheck') {
        return { methodResponses: [['Email/query', { ids: ['t1'], total: 2 }, 'hiddenTrashSpamCheck']] };
      }
      return queryResponse([]);
    });

    const result = await client.searchEmails('FMCP153', 10);
    assert.deepEqual(result.items, []);
    assert.deepEqual(result.notes, ['2 matching messages in Trash/Spam are excluded by default. Pass includeTrashSpam: true to include them.']);
    assert.equal(requests.length, 2);
    assert.equal(requests[1].methodCalls[0][2], 'hiddenTrashSpamCheck');

    // Unscoped advanced search gets the same note.
    requests.length = 0;
    const advanced = await client.advancedSearch({ query: 'FMCP153' });
    assert.deepEqual(advanced.notes, ['2 matching messages in Trash/Spam are excluded by default. Pass includeTrashSpam: true to include them.']);
  });

  it('get_recent_emails requests and returns threadId', async () => {
    stubMailboxes(client);
    const makeReq = mock.method(client, 'makeRequest', async (_req: any) => ({
      methodResponses: [
        ['Email/query', { ids: ['e1'], total: 1 }, 'query'],
        ['Email/get', { list: [{ id: 'e1', threadId: 'thread-1', subject: 'Recent' }] }, 'emails'],
      ],
    }));
    const result = await client.getRecentEmails(5, 'inbox');
    assert.equal(result.items[0].threadId, 'thread-1');
    const props = makeReq.mock.calls[0].arguments[0].methodCalls[1][1].properties;
    assert.ok(props.includes('threadId'));
  });
});
