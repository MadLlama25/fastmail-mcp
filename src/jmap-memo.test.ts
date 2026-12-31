import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { setMemo, type JmapMemoHost } from './jmap-memo.js';

interface MockOptions {
  target?: any;
  notFound?: string[];
  mailboxes?: any[];
  identities?: any[];
  existingMemoIds?: string[];
  createResult?: any;
  destroyResult?: any;
}

function makeHost(options: MockOptions = {}) {
  const requests: any[] = [];
  const target = options.target ?? { id: 'email-1', subject: 'Quarterly plan', messageId: ['<msg-1@example.com>'] };
  const mailboxes = options.mailboxes ?? [
    { id: 'inbox', name: 'Inbox', role: 'inbox' },
    { id: 'memos-id', name: 'Memos', role: 'memos' },
  ];
  const identities = options.identities ?? [{ id: 'id1', name: 'Me', email: 'me@example.com', mayDelete: false }];
  const host: JmapMemoHost = {
    getSession: async () => ({ accountId: 'account' } as any),
    getIdentities: async () => identities,
    getMailboxes: async () => mailboxes,
    findMailboxByRoleOrName: (list, role) => list.find((mailbox) => mailbox.role === role),
    makeRequest: async (request) => {
      requests.push(request);
      const [method, args] = request.methodCalls[0] as any[];
      if (method === 'Email/get') {
        return {
          methodResponses: [['Email/get', options.notFound ? { notFound: options.notFound } : { list: [target] }, 'target']],
        } as any;
      }
      if (method === 'Email/query') {
        return {
          methodResponses: [['Email/query', { ids: options.existingMemoIds ?? [] }, 'memoQuery']],
        } as any;
      }
      if (method === 'Email/set') {
        if (args.destroy) {
          return {
            methodResponses: [['Email/set', options.destroyResult ?? { destroyed: args.destroy }, 'destroyMemos']],
          } as any;
        }
        return {
          methodResponses: [['Email/set', options.createResult ?? { created: { memo: { id: 'memo-new' } } }, 'createMemo']],
        } as any;
      }
      throw new Error(`unexpected method ${method}`);
    },
    getMethodResult: (response, index) => response.methodResponses[index][1],
  };
  return { host, requests };
}

describe('setMemo', () => {
  it('creates a memo email in the memos mailbox linked to the target', async () => {
    const { host, requests } = makeHost();
    const result = await setMemo(host, 'email-1', 'Call back Friday');
    assert.deepEqual(result, { action: 'created', memoId: 'memo-new' });

    const query = requests.find((r) => r.methodCalls[0][0] === 'Email/query').methodCalls[0][1];
    assert.deepEqual(query.filter, { inMailbox: 'memos-id', header: ['In-Reply-To', '<msg-1@example.com>'] });

    const create = requests.find((r) => r.methodCalls[0][0] === 'Email/set' && r.methodCalls[0][1].create).methodCalls[0][1];
    assert.deepEqual(create.create.memo, {
      mailboxIds: { 'memos-id': true },
      keywords: { $seen: true, $memo: true },
      from: [{ name: 'Me', email: 'me@example.com' }],
      subject: 'Quarterly plan',
      inReplyTo: ['<msg-1@example.com>'],
      textBody: [{ partId: 'text', type: 'text/plain' }],
      bodyValues: { text: { value: 'Call back Friday' } },
    });
    assert.equal(requests.filter((r) => r.methodCalls[0][0] === 'Email/set').length, 1);
  });

  it('replaces an existing memo after saving the replacement', async () => {
    const { host, requests } = makeHost({ existingMemoIds: ['old-memo'] });
    const result = await setMemo(host, 'email-1', 'Updated note');
    assert.deepEqual(result, { action: 'replaced', memoId: 'memo-new', previousMemoId: 'old-memo' });
    const sets = requests.filter((r) => r.methodCalls[0][0] === 'Email/set').map((r) => r.methodCalls[0][1]);
    assert.equal(sets.length, 2);
    assert.ok(sets[0].create);
    assert.deepEqual(sets[1], { accountId: 'account', destroy: ['old-memo'] });
  });

  it('clears the existing memo for empty or whitespace input', async () => {
    const { host, requests } = makeHost({ existingMemoIds: ['old-memo'] });
    const result = await setMemo(host, 'email-1', '   ');
    assert.deepEqual(result, { action: 'cleared', previousMemoId: 'old-memo' });
    assert.equal(requests.some((r) => r.methodCalls[0][1].create), false);
    const destroy = requests.find((r) => r.methodCalls[0][0] === 'Email/set').methodCalls[0][1];
    assert.deepEqual(destroy, { accountId: 'account', destroy: ['old-memo'] });
  });

  it('reports unchanged when clearing with no existing memo', async () => {
    const { host, requests } = makeHost();
    const result = await setMemo(host, 'email-1', '');
    assert.deepEqual(result, { action: 'unchanged' });
    assert.equal(requests.some((r) => r.methodCalls[0][0] === 'Email/set'), false);
  });

  it('throws a setup hint when the memos mailbox does not exist', async () => {
    const { host } = makeHost({ mailboxes: [{ id: 'inbox', name: 'Inbox', role: 'inbox' }] });
    await assert.rejects(() => setMemo(host, 'email-1', 'Note'), /Memos mailbox not found/);
  });

  it('rejects a target without a Message-ID or not found', async () => {
    const noMessageId = makeHost({ target: { id: 'email-1', subject: 'No id', messageId: [] } });
    await assert.rejects(() => setMemo(noMessageId.host, 'email-1', 'Note'), /no Message-ID/);
    const missing = makeHost({ notFound: ['email-1'] });
    await assert.rejects(() => setMemo(missing.host, 'email-1', 'Note'), /not found/);
  });

  it('surfaces server errors on create', async () => {
    const { host } = makeHost({ createResult: { notCreated: { memo: { type: 'invalidProperties', description: 'bad keyword' } } } });
    await assert.rejects(() => setMemo(host, 'email-1', 'Note'), /Failed to save memo: invalidProperties - bad keyword/);
  });

  it('returns a warning when the new memo saved but the previous memo could not be removed', async () => {
    const { host } = makeHost({
      existingMemoIds: ['old-memo'],
      destroyResult: { notDestroyed: { 'old-memo': { type: 'forbidden' } } },
    });
    const result = await setMemo(host, 'email-1', 'Note');
    assert.equal(result.action, 'created');
    assert.equal(result.memoId, 'memo-new');
    assert.equal(result.previousMemoId, 'old-memo');
    assert.match(result.warning ?? '', /previous memo could not be removed/);
  });
});
