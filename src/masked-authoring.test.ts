import { after, before, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { Client, InMemoryTransport } from '@modelcontextprotocol/client';
import { server } from './index.js';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const MASKED_CAPABILITY = 'https://www.fastmail.com/dev/maskedemail';
const MASK = 'masked.sender@example.com';
const IDENTITY = { id: 'identity', email: 'owner@example.com', name: 'Account Owner', mayDelete: false };
const original = {
  id: 'original', subject: 'Request', from: [{ email: 'recipient@example.com' }],
  messageId: ['original@example.com'], references: ['ancestor@example.com'],
};

describe('masked authoring through MCP tools', () => {
  const client = new Client({ name: 'authoring-test', version: '1.0' });
  let emails: Map<string, any>;
  let calls: any[];
  let masks: any;
  let maskError: boolean;
  let maskAccountId: string;
  let maskMethod: string;
  let identities: any[];
  let identityError: 'denied' | 'missingId' | undefined;
  let nextId: number;
  let hasSentMailbox: boolean;
  let attachmentDir: string;
  let fetchMock: ReturnType<typeof mock.method>;
  const envKeys = ['FASTMAIL_API_TOKEN', 'FASTMAIL_BASE_URL', 'FASTMAIL_ALLOW_UNSAFE_BASE_URL', 'FASTMAIL_DOWNLOAD_DIR'];
  const savedEnv = envKeys.map(key => process.env[key]);

  before(async () => {
    process.env.FASTMAIL_API_TOKEN = 'synthetic-test-value';
    process.env.FASTMAIL_BASE_URL = 'https://jmap.example.com';
    process.env.FASTMAIL_ALLOW_UNSAFE_BASE_URL = 'true';
    attachmentDir = await mkdtemp(join(tmpdir(), 'fastmail-authoring-test-'));
    process.env.FASTMAIL_DOWNLOAD_DIR = attachmentDir;
    // No test request can leave this synthetic transport, even if configuration changes.
    fetchMock = mock.method(globalThis, 'fetch', async (input: any, init?: RequestInit) => {
      const url = String(input);
      assert.ok(url === 'https://jmap.example.com/jmap/session' || url === 'https://jmap.example.com/jmap/api/');
      if (url.endsWith('/session')) {
        return Response.json({
          apiUrl: 'https://jmap.example.com/jmap/api/',
          accounts: { account: { accountCapabilities: { [MASKED_CAPABILITY]: {} } } },
          primaryAccounts: { 'urn:ietf:params:jmap:mail': 'account' },
          capabilities: { [MASKED_CAPABILITY]: {} },
        });
      }
      const request = JSON.parse(init!.body as string);
      const methodResponses: any[] = [];
      let lastCreatedEmailId: string | undefined;
      const applyPatch = (emailId: string, patch: Record<string, any>) => {
        const stored = emails.get(emailId);
        if (!stored) return;
        for (const [key, value] of Object.entries(patch)) {
          if (key.startsWith('keywords/')) {
            const keyword = key.slice('keywords/'.length);
            stored.keywords ||= {};
            if (value === null) delete stored.keywords[keyword];
            else stored.keywords[keyword] = value;
          } else if (key === 'keywords') {
            stored.keywords = { ...value };
          } else {
            stored[key] = value;
          }
        }
      };
      for (const [method, args, id] of request.methodCalls as any[]) {
        calls.push({ method, args, using: request.using });
        switch (method) {
          case 'Identity/get': methodResponses.push([method, { list: identities }, id]); break;
          case 'Identity/set': {
            if (identityError === 'denied') { methodResponses.push([method, { notCreated: { maskedSender: { type: 'forbiddenFrom', description: 'Mask cannot send' } } }, id]); break; }
            if (identityError === 'missingId') { methodResponses.push([method, { created: { maskedSender: {} } }, id]); break; }
            const identity = { ...args.create.maskedSender, id: 'masked-identity' };
            identities.push(identity);
            methodResponses.push([method, { created: { maskedSender: identity } }, id]);
            break;
          }
          case 'Mailbox/get': methodResponses.push([method, { list: [
            { id: 'drafts', role: 'drafts', name: 'Drafts' },
            ...(hasSentMailbox ? [{ id: 'sent', role: 'sent', name: 'Sent' }] : []),
          ] }, id]); break;
          case 'MaskedEmail/get': methodResponses.push(maskError
            ? ['error', { type: 'forbidden' }, id]
            : [maskMethod, { accountId: maskAccountId, list: masks }, id]); break;
          case 'Email/get': methodResponses.push([method, {
            state: 'fixture-state',
            list: args.ids.filter((emailId: string) => emails.has(emailId)).map((emailId: string) => {
              const stored = emails.get(emailId);
              return Object.fromEntries(args.properties.filter((key: string) => key in stored).map((key: string) => [key, stored[key]]));
            }),
          }, id]); break;
          case 'Email/set': {
            if (args.destroy) {
              for (const oldId of args.destroy) emails.delete(oldId);
              methodResponses.push([method, { destroyed: args.destroy, oldState: 'fixture-state', newState: 'fixture-state' }, id]);
              break;
            }
            if (args.update) {
              const updated: Record<string, null> = {};
              for (const [emailId, patch] of Object.entries(args.update as Record<string, any>)) {
                if (!emails.has(emailId)) continue;
                applyPatch(emailId, patch);
                updated[emailId] = null;
              }
              methodResponses.push([method, { updated, oldState: 'fixture-state', newState: 'fixture-state' }, id]);
              break;
            }
            const emailId = `draft-${++nextId}`;
            emails.set(emailId, { ...args.create.draft, id: emailId });
            lastCreatedEmailId = emailId;
            methodResponses.push([method, { created: { draft: { id: emailId } }, oldState: 'fixture-state', newState: 'fixture-state' }, id]);
            break;
          }
          case 'EmailSubmission/set': {
            methodResponses.push([method, { created: { submission: { id: 'submission' } } }, id]);
            // RFC 8621 §7.5: onSuccessUpdateEmail triggers an implicit Email/set
            // whose response follows the EmailSubmission/set response.
            if (args.onSuccessUpdateEmail) {
              const submittedId = args.create.submission.emailId;
              const targetId = submittedId.startsWith('#') ? lastCreatedEmailId : submittedId;
              const patch = args.onSuccessUpdateEmail['#submission'];
              const updated: Record<string, null> = {};
              if (targetId && emails.has(targetId) && patch) {
                applyPatch(targetId, patch);
                updated[targetId] = null;
              }
              methodResponses.push(['Email/set', { updated, oldState: 'fixture-state', newState: 'fixture-state' }, id]);
            }
            break;
          }
          default: throw new Error(`Unexpected method: ${method}`);
        }
      }
      return Response.json({ methodResponses, sessionState: 'fixture' });
    });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await server.connect(serverTransport);
    await client.connect(clientTransport);
  });

  beforeEach(() => {
    emails = new Map([['original', original]]);
    calls = [];
    masks = [{ id: 'mask', email: MASK, state: 'enabled' }];
    maskError = false;
    maskAccountId = 'account';
    maskMethod = 'MaskedEmail/get';
    identities = [IDENTITY];
    identityError = undefined;
    nextId = 0;
    hasSentMailbox = true;
  });

  after(async () => {
    await client.close();
    await server.close();
    fetchMock.mock.restore();
    await rm(attachmentDir, { recursive: true });
    envKeys.forEach((key, i) => {
      if (savedEnv[i] === undefined) delete process.env[key];
      else process.env[key] = savedEnv[i];
    });
  });

  it('allows creating an attachment-only draft with no recipients or body', async () => {
    await client.callTool({ name: 'create_draft', arguments: {
      attachments: [{ blobId: 'B1', name: 'report.pdf', type: 'application/pdf' }],
    } });
    const draft = emails.get('draft-1');
    assert.ok(draft, 'draft should be created');
    assert.deepEqual(draft.attachments, [
      { blobId: 'B1', type: 'application/pdf', name: 'report.pdf', disposition: 'attachment' },
    ]);
  });

  it('reports the current automatic signature setting on all composing tools', async () => {
    const saved = process.env.FASTMAIL_AUTO_SIGNATURE;
    try {
      for (const enabled of [false, true, false]) {
        process.env.FASTMAIL_AUTO_SIGNATURE = String(enabled);
        const { tools } = await client.listTools();
        for (const name of ['send_email', 'reply_email', 'create_draft', 'edit_draft']) {
          const description = tools.find(tool => tool.name === name)?.description ?? '';
          const context = `${name} with FASTMAIL_AUTO_SIGNATURE=${enabled}`;
          assert.match(description, /signature/i, context);
          assert.match(description, enabled ? /\benabled\b/i : /\bdisabled\b/i, context);
          assert.doesNotMatch(description, enabled ? /\bdisabled\b/i : /\benabled\b/i, context);
          assert.doesNotMatch(description, /\b(?:if|when)\b[^.,]*signature[^.,]*\b(?:enabled|disabled)\b/i, context);
          if (enabled) assert.match(description, /\bconfigured\b|\bhas a signature\b/i, context);
        }
      }
    } finally {
      if (saved === undefined) delete process.env.FASTMAIL_AUTO_SIGNATURE;
      else process.env.FASTMAIL_AUTO_SIGNATURE = saved;
    }
  });

  it('creates and edits a draft from an owned mask without using the primary identity name', async () => {
    await client.callTool({ name: 'create_draft', arguments: {
      from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Draft body',
    } });
    await client.callTool({ name: 'edit_draft', arguments: { emailId: 'draft-1', subject: 'Updated request' } });
    assert.equal(emails.has('draft-1'), false);
    const draft = emails.get('draft-2');
    assert.deepEqual(draft.from, [{ email: MASK }]);
    assert.equal(draft.subject, 'Updated request');
    assert.equal(draft.bodyValues.text.value, 'Draft body');
    assert.deepEqual(draft.to, [{ email: 'recipient@example.com' }]);
    const ownershipRead = calls.find(call => call.method === 'MaskedEmail/get');
    assert.equal(ownershipRead.args.accountId, 'account');
    assert.ok(ownershipRead.using.some((capability: string) => capability === MASKED_CAPABILITY));
    assert.equal(calls.some(call => call.method === 'Identity/set'), false);
  });

  it('keeps masked reply headers and both bodies when removing Re: from its subject', async () => {
    await client.callTool({ name: 'reply_email', arguments: {
      originalEmailId: 'original', from: MASK, send: false, textBody: 'Reply', htmlBody: '<p>Reply</p>',
    } });
    await client.callTool({ name: 'edit_draft', arguments: { emailId: 'draft-1', subject: 'Request' } });
    const draft = emails.get('draft-2');
    assert.deepEqual(draft.from, [{ email: MASK }]);
    assert.equal(draft.subject, 'Request');
    assert.deepEqual(draft.inReplyTo, ['original@example.com']);
    assert.deepEqual(draft.references, ['ancestor@example.com', 'original@example.com']);
    assert.equal(draft.bodyValues.text.value, 'Reply');
    assert.equal(draft.bodyValues.html.value, '<p>Reply</p>');
  });

  it('preserves ordinary reply threading during a subject-only edit', async () => {
    await client.callTool({ name: 'reply_email', arguments: {
      originalEmailId: 'original', from: IDENTITY.email, send: false, textBody: 'Reply',
    } });
    await client.callTool({ name: 'edit_draft', arguments: { emailId: 'draft-1', subject: 'Request' } });
    assert.deepEqual(emails.get('draft-2').inReplyTo, ['original@example.com']);
    assert.deepEqual(emails.get('draft-2').references, ['ancestor@example.com', 'original@example.com']);
    // The account advertises Masked Email, so matched identities are rechecked
    // and then accepted as ordinary identities when they are not in the mask list.
    assert.equal(calls.filter(call => call.method === 'MaskedEmail/get').length, 2);
    assert.equal(calls.some(call => call.method === 'Identity/set'), false);
  });

  it('allows an owned disabled mask and an explicit switch to it when editing', async () => {
    masks[0].state = 'disabled';
    await client.callTool({ name: 'create_draft', arguments: { subject: 'Draft', textBody: 'Body' } });
    await client.callTool({ name: 'edit_draft', arguments: { emailId: 'draft-1', from: MASK, textBody: 'Updated body' } });
    const draft = emails.get('draft-2');
    assert.deepEqual(draft.from, [{ email: MASK }]);
    assert.equal(draft.bodyValues[draft.textBody[0].partId].value, 'Updated body');
  });

  it('revalidates and allows a saved sending identity for a disabled mask', async () => {
    masks[0].state = 'disabled';
    identities.push({ id: 'masked-identity', email: MASK, name: 'Masked Sender' });
    await client.callTool({ name: 'send_email', arguments: {
      from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message',
    } });
    assert.equal(calls.filter(call => call.method === 'MaskedEmail/get').length, 1);
    assert.equal(calls.some(call => call.method === 'Identity/set'), false);
    const submission = calls.find(call => call.method === 'EmailSubmission/set');
    assert.equal(submission.args.create.submission.identityId, 'masked-identity');
  });

  it('allows an ordinary identity absent from the mask list to send', async () => {
    await client.callTool({ name: 'send_email', arguments: {
      from: IDENTITY.email, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message',
    } });
    assert.equal(calls.filter(call => call.method === 'MaskedEmail/get').length, 1);
    assert.equal(calls.some(call => call.method === 'Identity/set'), false);
    const submission = calls.find(call => call.method === 'EmailSubmission/set');
    assert.equal(submission.args.create.submission.identityId, 'identity');
  });

  it('allows a matched identity when the Masked Email lookup fails', async () => {
    maskError = true;
    identities.push({ id: 'masked-identity', email: MASK, name: 'Masked Sender' });
    await client.callTool({ name: 'send_email', arguments: {
      from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message',
    } });
    assert.equal(calls.some(call => call.method === 'MaskedEmail/get'), true);
    assert.equal(calls.some(call => call.method === 'Identity/set'), false);
    const submission = calls.find(call => call.method === 'EmailSubmission/set');
    assert.equal(submission.args.create.submission.identityId, 'masked-identity');
  });

  for (const [state, pattern] of [
    ['deleted', /deleted/i],
    ['pending', /pending/i],
    ['quarantined', /unsupported state/i],
  ] as const) {
    it(`rejects a saved sending identity when the mask becomes ${state}`, async () => {
      masks[0].state = state;
      identities.push({ id: 'masked-identity', email: MASK, name: 'Masked Sender' });
      emails.set('existing', {
        id: 'existing', keywords: { $draft: true }, from: [{ email: MASK }],
        to: [{ email: 'recipient@example.com' }], subject: 'Keep',
        mailboxIds: { drafts: true }, textBody: [{ partId: 'text', type: 'text/plain' }],
        bodyValues: { text: { value: 'Keep' } },
      });
      const attempts = [
        () => client.callTool({ name: 'send_email', arguments: {
          from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message',
        } }),
        () => client.callTool({ name: 'reply_email', arguments: {
          from: MASK, originalEmailId: 'original', textBody: 'Message', send: true,
        } }),
        () => client.callTool({ name: 'send_draft', arguments: { emailId: 'existing' } }),
        () => client.callTool({ name: 'create_draft', arguments: { from: MASK, subject: 'Draft' } }),
        () => client.callTool({ name: 'edit_draft', arguments: { emailId: 'existing', subject: 'Changed' } }),
      ];
      for (const attempt of attempts) {
        await assert.rejects(attempt(), pattern);
      }
      assert.equal(calls.some(call => call.method === 'MaskedEmail/get'), true);
      assert.equal(calls.some(call => ['Email/set', 'EmailSubmission/set', 'Identity/set'].includes(call.method)), false);
      assert.equal(emails.get('existing').subject, 'Keep');
    });
  }

  it('rejects a wildcard identity when its effective address is a deleted mask', async () => {
    masks[0].state = 'deleted';
    identities.push({ id: 'wildcard', email: '*@example.com', name: 'Wildcard' });
    await assert.rejects(client.callTool({ name: 'send_email', arguments: {
      from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message',
    } }), /deleted/i);
    assert.equal(calls.some(call => ['Email/set', 'EmailSubmission/set', 'Identity/set'].includes(call.method)), false);
  });

  it('rejects a default identity when it is a deleted mask', async () => {
    masks[0].state = 'deleted';
    identities = [{ id: 'masked-identity', email: MASK, name: 'Masked Sender', mayDelete: false }];
    await assert.rejects(client.callTool({ name: 'send_email', arguments: {
      to: ['recipient@example.com'], subject: 'Request', textBody: 'Message',
    } }), /deleted/i);
    assert.equal(calls.some(call => ['Email/set', 'EmailSubmission/set', 'Identity/set'].includes(call.method)), false);
  });

  for (const [label, configure] of [
    ['accountId', () => { maskAccountId = 'other-account'; }],
    ['method tag', () => { maskMethod = 'MaskedEmail/other'; }],
  ] as const) {
    it(`rejects a MaskedEmail/get response with the wrong ${label} even for a saved identity`, async () => {
      configure();
      identities.push({ id: 'masked-identity', email: MASK, name: 'Masked Sender' });
      await assert.rejects(client.callTool({ name: 'send_email', arguments: {
        from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message',
      } }), /invalid MaskedEmail\/get response/);
      assert.equal(calls.some(call => ['Email/set', 'EmailSubmission/set', 'Identity/set'].includes(call.method)), false);
    });
  }

  for (const failure of ['unowned', 'deleted', 'pending', 'unavailable', 'malformed']) {
    it(`rejects ${failure} mask ownership before creating or replacing mail`, async () => {
      if (failure === 'unowned') masks = [];
      if (failure === 'deleted' || failure === 'pending') masks[0].state = failure;
      if (failure === 'unavailable') maskError = true;
      if (failure === 'malformed') masks = { email: MASK, state: 'enabled' };
      await assert.rejects(client.callTool({ name: 'create_draft', arguments: { from: MASK, subject: 'Draft' } }));
      emails.set('existing', {
        id: 'existing', keywords: { $draft: true }, from: [{ email: MASK }],
        to: [{ email: 'recipient@example.com' }], subject: 'Keep',
      });
      await assert.rejects(client.callTool({ name: 'edit_draft', arguments: { emailId: 'existing', subject: 'Changed' } }));
      await assert.rejects(client.callTool({ name: 'send_draft', arguments: { emailId: 'existing' } }));
      assert.equal(calls.some(call => call.method === 'Email/set'), false);
      assert.equal(calls.some(call => call.method === 'Identity/set' || call.method === 'EmailSubmission/set'), false);
      assert.equal(emails.get('existing').subject, 'Keep');
    });
  }

  for (const tool of ['send_email', 'reply_email', 'send_draft']) {
    it(`uses a real mask sending identity for ${tool} and reuses it on the next send`, async () => {
      const args = tool === 'send_email'
        ? { from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message' }
        : tool === 'reply_email'
          ? { from: MASK, originalEmailId: 'original', textBody: 'Message', send: true }
          : { emailId: 'existing' };
      emails.set('existing', { id: 'existing', from: [{ email: MASK }], to: [{ email: 'recipient@example.com' }], keywords: { $draft: true } });
      await client.callTool({ name: tool, arguments: args });
      // Sending a draft moves it out of Drafts; create a fresh draft so the
      // second call exercises identity reuse rather than resending sent mail.
      if (tool === 'send_draft') {
        emails.set('existing', { id: 'existing', from: [{ email: MASK }], to: [{ email: 'recipient@example.com' }], keywords: { $draft: true } });
      }
      await client.callTool({ name: tool, arguments: args });
      const creation = calls.filter(call => call.method === 'Identity/set');
      assert.equal(creation.length, 1);
      assert.equal(creation[0].args.accountId, 'account');
      assert.deepEqual(creation[0].args.create.maskedSender, { email: MASK, name: '' });
      // The second send revalidates the saved identity against the mask list.
      assert.equal(calls.filter(call => call.method === 'MaskedEmail/get').length, 2);
      for (const call of calls.filter(call => call.method === 'EmailSubmission/set')) {
        assert.equal(call.args.create.submission.identityId, 'masked-identity');
        assert.equal(call.args.create.submission.envelope.mailFrom.email, MASK);
        assert.deepEqual(call.args.create.submission.envelope.rcptTo, [{ email: 'recipient@example.com' }]);
      }
      if (tool !== 'send_draft') assert.equal(emails.get('draft-1').from[0].email, MASK);
    });

    it(`does not mutate mail if sending identity creation is denied for ${tool}`, async () => {
      identityError = 'denied';
      const args = tool === 'send_email'
        ? { from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Message' }
        : tool === 'reply_email'
          ? { from: MASK, originalEmailId: 'original', textBody: 'Message', send: true }
          : { emailId: 'existing' };
      emails.set('existing', { id: 'existing', from: [{ email: MASK }], to: [{ email: 'recipient@example.com' }], keywords: { $draft: true } });
      await assert.rejects(client.callTool({ name: tool, arguments: args }), /forbiddenFrom/);
      assert.equal(calls.some(call => call.method === 'Email/set' || call.method === 'EmailSubmission/set'), false);
      assert.ok(emails.has('existing'));
    });
  }

  it('does not write mail when sending identity creation returns no real ID', async () => {
    identityError = 'missingId';
    await assert.rejects(client.callTool({ name: 'send_email', arguments: {
      from: MASK, to: ['recipient@example.com'], subject: 'Request', textBody: 'Body',
    } }), /no identity ID/);
    assert.equal(calls.some(call => call.method === 'Email/set' || call.method === 'EmailSubmission/set'), false);
  });

  for (const failure of ['missingBody', 'missingAttachment', 'missingSentMailbox']) {
    it(`does not create a sending identity for an invalid send: ${failure}`, async () => {
      hasSentMailbox = failure !== 'missingSentMailbox';
      const call = client.callTool({ name: 'send_email', arguments: {
        from: MASK, to: ['recipient@example.com'], subject: 'Request',
        ...(failure !== 'missingBody' && { textBody: 'Body' }),
        ...(failure === 'missingAttachment' && { attachments: [{ localPath: 'missing-synthetic-attachment.txt' }] }),
      } });
      if (failure === 'missingAttachment') {
        await assert.rejects(call, /Attachment file not found/);
      } else {
        await assert.rejects(call);
      }
      assert.equal(calls.some(call => ['Identity/set', 'Email/set', 'EmailSubmission/set'].includes(call.method)), false);
    });
  }

  it('does not create a sending identity for a draft without a Sent mailbox', async () => {
    hasSentMailbox = false;
    emails.set('existing', { id: 'existing', from: [{ email: MASK }], to: [{ email: 'recipient@example.com' }], keywords: { $draft: true } });
    await assert.rejects(client.callTool({ name: 'send_draft', arguments: { emailId: 'existing' } }), /Sent mailbox/);
    assert.equal(calls.some(call => ['Identity/set', 'Email/set', 'EmailSubmission/set'].includes(call.method)), false);
  });
});
