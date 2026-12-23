import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { FastmailAuth } from './auth.js';

// ---------- helpers ----------

const MAIL_ACCOUNT = 'acct-mail';
const CONTACTS_ACCOUNT = 'acct-contacts';

function makeClient(opts: { contactsPrimary?: boolean } = { contactsPrimary: true }): ContactsCalendarClient {
  const auth = new FastmailAuth({ apiToken: 'fake-token' });
  const client = new ContactsCalendarClient(auth);

  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: MAIL_ACCOUNT,
    capabilities: { 'urn:ietf:params:jmap:contacts': {} },
    primaryAccounts: opts.contactsPrimary
      ? { 'urn:ietf:params:jmap:contacts': CONTACTS_ACCOUNT, 'urn:ietf:params:jmap:mail': MAIL_ACCOUNT }
      : { 'urn:ietf:params:jmap:mail': MAIL_ACCOUNT },
  }));

  return client;
}

function stubMakeRequest(client: ContactsCalendarClient, response: any) {
  return mock.method(client, 'makeRequest', async (_req: any) => response);
}

// ---------- createContact ----------

describe('createContact', () => {
  let client: ContactsCalendarClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('builds an RFC 9610 Card and returns the created id', async () => {
    const makeReq = stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { created: { newContact: { id: 'C1', uid: 'u-1' } } }, 'createContact'],
      ],
    });

    const id = await client.createContact({
      name: { given: 'Ada', surname: 'Lovelace', full: 'Ada Lovelace' },
      emails: [{ address: 'ada@example.com', label: 'work' }],
      phones: [{ number: '+1 555 0100' }],
      notes: 'test note',
    });

    assert.equal(id, 'C1');
    const [method, params] = makeReq.mock.calls[0].arguments[0].methodCalls[0];
    assert.equal(method, 'ContactCard/set');
    assert.equal(params.accountId, CONTACTS_ACCOUNT);
    const card = params.create.newContact;
    assert.equal(card['@type'], 'Card');
    assert.equal(card.name.full, 'Ada Lovelace');
    assert.deepEqual(card.name.components, [
      { kind: 'given', value: 'Ada' },
      { kind: 'surname', value: 'Lovelace' },
    ]);
    assert.deepEqual(card.emails, { e0: { address: 'ada@example.com', label: 'work' } });
    assert.deepEqual(card.phones, { p0: { number: '+1 555 0100' } });
    assert.deepEqual(card.notes, { n0: { note: 'test note' } });
  });

  it('falls back to the mail account when no contacts primary exists', async () => {
    client = makeClient({ contactsPrimary: false });
    const makeReq = stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { created: { newContact: { id: 'C2' } } }, 'createContact'],
      ],
    });
    await client.createContact({ name: { full: 'Solo Mail' } });
    assert.equal(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].accountId, MAIL_ACCOUNT);
  });

  it('passes addressBookIds when addressBookId is supplied', async () => {
    const makeReq = stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { created: { newContact: { id: 'C3' } } }, 'createContact'],
      ],
    });
    await client.createContact({ name: { full: 'Booked' }, addressBookId: 'ab-1' });
    const card = makeReq.mock.calls[0].arguments[0].methodCalls[0][1].create.newContact;
    assert.deepEqual(card.addressBookIds, { 'ab-1': true });
  });

  it('rejects empty input client-side', async () => {
    await assert.rejects(
      () => client.createContact({}),
      /name or at least one email/,
    );
  });

  it('surfaces notCreated errors with type and description', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { notCreated: { newContact: { type: 'invalidProperties', description: 'bad email' } } }, 'createContact'],
      ],
    });
    await assert.rejects(
      () => client.createContact({ name: { full: 'X' } }),
      /invalidProperties.*bad email/s,
    );
  });
});

// ---------- updateContact ----------

describe('updateContact', () => {
  let client: ContactsCalendarClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('checks existence then sends a top-level patch', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'ContactCard/get') {
        return { methodResponses: [['ContactCard/get', { list: [{ id: 'C1' }] }, 'g']] };
      }
      return { methodResponses: [['ContactCard/set', { updated: { C1: null } }, 'u']] };
    });

    await client.updateContact('C1', { emails: [{ address: 'new@example.com' }] });

    const setCall = makeReq.mock.calls.find((c: any) => c.arguments[0].methodCalls[0][0] === 'ContactCard/set');
    assert.ok(setCall);
    const update = setCall.arguments[0].methodCalls[0][1].update.C1;
    assert.deepEqual(update, { emails: { e0: { address: 'new@example.com' } } });
  });

  it('passes expectState through as ifInState', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'ContactCard/get') {
        return { methodResponses: [['ContactCard/get', { list: [{ id: 'C1' }] }, 'g']] };
      }
      return { methodResponses: [['ContactCard/set', { updated: { C1: null } }, 'u']] };
    });
    await client.updateContact('C1', { notes: 'x', expectState: 'state-42' });
    const setCall = makeReq.mock.calls.find((c: any) => c.arguments[0].methodCalls[0][0] === 'ContactCard/set');
    assert.ok(setCall);
    assert.equal(setCall.arguments[0].methodCalls[0][1].ifInState, 'state-42');
  });

  it('throws not-found before attempting the update', async () => {
    const makeReq = stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/get', { list: [], notFound: ['ghost'] }, 'g'],
      ],
    });
    await assert.rejects(() => client.updateContact('ghost', { notes: 'x' }), /Contact not found: ghost/);
    assert.equal(makeReq.mock.calls.length, 1);
  });

  it('surfaces notUpdated errors', async () => {
    mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'ContactCard/get') {
        return { methodResponses: [['ContactCard/get', { list: [{ id: 'C1' }] }, 'g']] };
      }
      return { methodResponses: [['ContactCard/set', { notUpdated: { C1: { type: 'stateMismatch' } } }, 'u']] };
    });
    await assert.rejects(() => client.updateContact('C1', { notes: 'x' }), /stateMismatch/);
  });

  it('rejects an empty patch client-side', async () => {
    await assert.rejects(() => client.updateContact('C1', {}), /at least one field/i);
  });

  it('clears emails, phones, addresses, and notes via RFC 9610 PatchObject nulls', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'ContactCard/get') {
        return { methodResponses: [['ContactCard/get', { list: [{ id: 'C1' }] }, 'g']] };
      }
      return { methodResponses: [['ContactCard/set', { updated: { C1: null } }, 'u']] };
    });

    await client.updateContact('C1', { emails: [], phones: [], addresses: [], notes: '' });

    const setCall = makeReq.mock.calls.find((c: any) => c.arguments[0].methodCalls[0][0] === 'ContactCard/set');
    assert.ok(setCall);
    const update = setCall.arguments[0].methodCalls[0][1].update.C1;
    assert.deepEqual(update, { emails: null, phones: null, addresses: null, notes: null });
  });

  it('leaves unspecified fields out of the patch when undefined', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'ContactCard/get') {
        return { methodResponses: [['ContactCard/get', { list: [{ id: 'C1' }] }, 'g']] };
      }
      return { methodResponses: [['ContactCard/set', { updated: { C1: null } }, 'u']] };
    });

    await client.updateContact('C1', { notes: 'kept', emails: undefined, phones: undefined });

    const setCall = makeReq.mock.calls.find((c: any) => c.arguments[0].methodCalls[0][0] === 'ContactCard/set');
    assert.ok(setCall);
    const update = setCall.arguments[0].methodCalls[0][1].update.C1;
    assert.deepEqual(update, { notes: { n0: { note: 'kept' } } });
  });
});

// ---------- contacts reads ----------

describe('contacts reads use the contacts primary account', () => {
  let client: ContactsCalendarClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('getContacts uses contactsAccountId for query and get (and AddressBook fallback)', async () => {
    const makeReq = mock.method(client, 'makeRequest', async (req: any) => {
      if (req.methodCalls[0][0] === 'ContactCard/query') {
        return {
          methodResponses: [
            ['ContactCard/query', { ids: ['c1'], total: 1 }, 'query'],
            ['ContactCard/get', { list: [{ id: 'c1' }] }, 'contacts'],
          ],
        };
      }
      return { methodResponses: [['AddressBook/get', { list: [] }, 'addressbooks']] };
    });

    await client.getContacts(10);
    for (const [method, params] of makeReq.mock.calls[0].arguments[0].methodCalls as any[]) {
      assert.equal(params.accountId, CONTACTS_ACCOUNT, method);
    }

    let call = 0;
    const fallbackReq = mock.method(client, 'makeRequest', async (_req: any) => {
      call += 1;
      if (call === 1) throw new Error('JMAP error: unknownMethod');
      return { methodResponses: [['AddressBook/get', { list: [] }, 'addressbooks']] };
    });
    await client.getContacts(10);
    const fallbackCall = fallbackReq.mock.calls[1].arguments[0].methodCalls[0];
    assert.equal(fallbackCall[0], 'AddressBook/get');
    assert.equal(fallbackCall[1].accountId, CONTACTS_ACCOUNT);
  });

  it('getContactById uses contactsAccountId', async () => {
    const makeReq = stubMakeRequest(client, {
      methodResponses: [['ContactCard/get', { list: [{ id: 'C1' }] }, 'contact']],
    });
    await client.getContactById('C1');
    assert.equal(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].accountId, CONTACTS_ACCOUNT);
  });

  it('searchContacts uses contactsAccountId for query and get', async () => {
    const makeReq = stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/query', { ids: ['c1'], total: 1 }, 'query'],
        ['ContactCard/get', { list: [{ id: 'c1' }] }, 'contacts'],
      ],
    });
    await client.searchContacts('Ada');
    for (const [method, params] of makeReq.mock.calls[0].arguments[0].methodCalls as any[]) {
      assert.equal(params.accountId, CONTACTS_ACCOUNT, method);
    }
  });
});

describe('getContacts unsupported-only fallback', () => {
  let client: ContactsCalendarClient;

  beforeEach(() => {
    client = makeClient();
  });

  for (const message of ['JMAP request failed: 500 Internal Server Error', 'JMAP error: forbidden - no contacts scope', 'The operation was aborted due to timeout']) {
    it(`rethrows non-unsupported errors without falling back: ${message}`, async () => {
      const makeReq = mock.method(client, 'makeRequest', async () => { throw new Error(message); });
      await assert.rejects(() => client.getContacts(10), (err: Error) => {
        assert.equal(err.message, message);
        return true;
      });
      assert.equal(makeReq.mock.calls.length, 1);
    });
  }

  it('preserves both errors when the unsupported fallback also fails', async () => {
    let call = 0;
    mock.method(client, 'makeRequest', async () => {
      call += 1;
      if (call === 1) throw new Error('JMAP error: unknownMethod - ContactCard/query unsupported');
      throw new Error('AddressBook/get rejected: 403 Forbidden');
    });
    await assert.rejects(
      () => client.getContacts(10),
      (err: Error) => {
        assert.match(err.message, /unknownMethod/);
        assert.match(err.message, /AddressBook fallback failed: AddressBook\/get rejected: 403 Forbidden/);
        return true;
      },
    );
  });
});

// ---------- deleteContact ----------

describe('deleteContact', () => {
  let client: ContactsCalendarClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('destroys by id', async () => {
    const makeReq = stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { destroyed: ['C1'] }, 'd'],
      ],
    });
    await client.deleteContact('C1');
    assert.deepEqual(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].destroy, ['C1']);
  });

  it('maps notFound destroy errors to the not-found convention', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { notDestroyed: { ghost: { type: 'notFound' } } }, 'd'],
      ],
    });
    await assert.rejects(() => client.deleteContact('ghost'), /Contact not found: ghost/);
  });

  it('surfaces other notDestroyed errors with their type', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { notDestroyed: { C1: { type: 'forbidden', description: 'read-only scope' } } }, 'd'],
      ],
    });
    await assert.rejects(() => client.deleteContact('C1'), /forbidden.*read-only scope/s);
  });

  it('passes expectState through as ifInState', async () => {
    const makeReq = stubMakeRequest(client, {
      methodResponses: [
        ['ContactCard/set', { destroyed: ['C1'] }, 'd'],
      ],
    });
    await client.deleteContact('C1', 'state-7');
    assert.equal(makeReq.mock.calls[0].arguments[0].methodCalls[0][1].ifInState, 'state-7');
  });
});
