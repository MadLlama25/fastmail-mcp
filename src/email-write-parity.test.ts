import { afterEach, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { getEmailWriteToolDefinitions, handleEmailWriteTool } from './tools/email-write.js';
import { getCalendarToolDefinitions, handleCalendarTool } from './tools/calendar.js';
import type { ToolContext } from './tools/context.js';

function makeContext(client: Record<string, any>, davClient: Record<string, any> | null = null): ToolContext {
  return {
    serverVersion: 'test',
    getJmapClient: () => client as any,
    getContactsClient: () => ({}) as any,
    getCalDAVClient: () => davClient as any,
    getWebDAVClient: () => null,
  };
}

const originalEmail = {
  id: 'orig',
  subject: 'Quarterly plan',
  messageId: ['<orig@example.com>'],
  references: ['<root@example.com>'],
  from: [{ name: 'Alice', email: 'alice@example.com' }],
  to: [{ email: 'me@example.com' }, { name: 'Bob', email: 'bob@example.com' }],
  cc: [{ email: 'carol@example.com' }],
  replyTo: [],
  receivedAt: '2026-04-07T14:00:00Z',
  textBody: [{ partId: 't1', type: 'text/plain' }],
  htmlBody: [{ partId: 'h1', type: 'text/html' }],
  bodyValues: {
    t1: { value: 'Original line 1\nOriginal line 2' },
    h1: { value: '<p>Original <b>HTML</b></p>' },
  },
  attachments: [{ partId: 'p1', blobId: 'B1', type: 'application/pdf', size: 100 }],
};

describe('new tool definitions', () => {
  const emailTools = getEmailWriteToolDefinitions();
  const calendarTools = getCalendarToolDefinitions();
  const emailByName = (name: string) => emailTools.find((tool) => tool.name === name);
  const calendarByName = (name: string) => calendarTools.find((tool) => tool.name === name);

  it('advertises the new email/calendar tools', () => {
    for (const name of ['forward_email', 'upload_attachment', 'set_memo']) {
      assert.ok(emailByName(name), `missing ${name}`);
    }
    assert.ok(calendarByName('rsvp_event'));
  });

  it('exposes body/format and reply options on the composing tools', () => {
    for (const name of ['send_email', 'reply_email', 'create_draft', 'edit_draft', 'forward_email']) {
      const props = emailByName(name)?.inputSchema.properties ?? {};
      assert.ok(props.body, `${name}.body`);
      assert.equal(props.format?.enum?.join(','), 'markdown,text', `${name}.format`);
    }
    const replyProps = emailByName('reply_email')?.inputSchema.properties ?? {};
    assert.ok(replyProps.replyAll);
    assert.ok(replyProps.quoteOriginal);
    const forwardProps = emailByName('forward_email')?.inputSchema.properties ?? {};
    assert.ok(forwardProps.includeAttachments);
    assert.deepEqual(emailByName('forward_email')?.inputSchema.required, ['originalEmailId', 'to']);
  });

  it('describes upload_attachment and set_memo inputs', () => {
    const uploadProps = emailByName('upload_attachment')?.inputSchema.properties ?? {};
    assert.deepEqual(Object.keys(uploadProps).sort(), ['content', 'localPath', 'name', 'type']);
    assert.deepEqual(emailByName('set_memo')?.inputSchema.required, ['emailId', 'memo']);
    const rsvp = calendarByName('rsvp_event');
    assert.deepEqual(rsvp?.inputSchema.required, ['eventId', 'response']);
    assert.deepEqual(rsvp?.inputSchema.properties.response.enum, ['accepted', 'declined', 'tentative']);
  });
});

describe('Markdown body handling through email write tools', () => {
  let sent: any[];
  let drafts: any[];
  let updates: any[];
  let client: Record<string, any>;
  let ctx: ToolContext;

  beforeEach(() => {
    sent = [];
    drafts = [];
    updates = [];
    client = {
      sendEmail: mock.fn(async (params: any) => { sent.push(params); return 'sub-1'; }),
      createDraft: mock.fn(async (params: any) => { drafts.push(params); return 'draft-1'; }),
      updateDraft: mock.fn(async (id: string, params: any) => { updates.push({ id, params }); return 'draft-2'; }),
    };
    ctx = makeContext(client);
  });

  it('send_email converts body Markdown to HTML and keeps Markdown as plain text', async () => {
    const result = await handleEmailWriteTool('send_email', {
      to: ['to@example.com'], subject: 'Hello', body: 'Hi **there**',
    }, ctx);
    assert.equal(sent.length, 1);
    assert.equal(sent[0].textBody, 'Hi **there**');
    assert.match(sent[0].htmlBody, /<strong>there<\/strong>/);
    assert.match(result!.content[0].text, /Email sent successfully/);
  });

  it('create_draft format: text produces plain text only; edit_draft accepts Markdown body', async () => {
    await handleEmailWriteTool('create_draft', {
      to: ['to@example.com'], subject: 'Plain', body: '# Not a heading', format: 'text',
    }, ctx);
    assert.equal(drafts[0].textBody, '# Not a heading');
    assert.equal(drafts[0].htmlBody, undefined);

    await handleEmailWriteTool('edit_draft', { emailId: 'draft-1', body: 'Updated **body**' }, ctx);
    assert.equal(updates[0].id, 'draft-1');
    assert.equal(updates[0].params.textBody, 'Updated **body**');
    assert.match(updates[0].params.htmlBody, /<strong>body<\/strong>/);
  });

  it('rejects mixing body with textBody/htmlBody and preserves explicit body rejection code', async () => {
    await assert.rejects(
      () => handleEmailWriteTool('send_email', {
        to: ['to@example.com'], subject: 'Hello', body: 'Hi', textBody: 'plain',
      }, ctx),
      (err: any) => err.code === -32602 && /not both/.test(err.message),
    );
    assert.equal(sent.length, 0);
  });
});

describe('reply_email replyAll and quoting', () => {
  let sent: any[];
  let client: Record<string, any>;
  let ctx: ToolContext;

  beforeEach(() => {
    sent = [];
    client = {
      getEmailById: mock.fn(async () => originalEmail),
      getIdentities: mock.fn(async () => [
        { email: 'me@example.com', mayDelete: false },
        { email: 'alias@example.com' },
      ]),
      sendEmail: mock.fn(async (params: any) => { sent.push(params); return 'sub-2'; }),
      createDraft: mock.fn(async () => 'draft-reply'),
    };
    ctx = makeContext(client);
  });

  it('replyAll expands recipients and excludes own identities, with quoted original', async () => {
    await handleEmailWriteTool('reply_email', {
      originalEmailId: 'orig', body: 'My reply', replyAll: true, quoteOriginal: true,
    }, ctx);

    assert.equal(sent.length, 1);
    assert.deepEqual(sent[0].to, ['alice@example.com', 'bob@example.com', 'carol@example.com']);
    assert.equal(sent[0].subject, 'Re: Quarterly plan');
    assert.deepEqual(sent[0].inReplyTo, ['<orig@example.com>']);
    assert.deepEqual(sent[0].references, ['<root@example.com>', '<orig@example.com>']);
    assert.ok(sent[0].textBody.startsWith('My reply\n\nOn Tue, 07 Apr 2026 14:00:00 GMT, Alice <alice@example.com> wrote:\n> Original line 1\n> Original line 2'));
    assert.ok(sent[0].htmlBody.includes('<blockquote>'));
    assert.ok(sent[0].htmlBody.includes('Original <b>HTML</b>'));
    assert.equal(client.getEmailById.mock.calls[0].arguments[1].includeHtml, true);
  });

  it('replyAll is off by default and explicit to still wins', async () => {
    await handleEmailWriteTool('reply_email', {
      originalEmailId: 'orig', textBody: 'Plain reply',
    }, ctx);
    assert.deepEqual(sent[0].to, ['alice@example.com']);
    assert.equal(sent[0].textBody, 'Plain reply');
    assert.equal(client.getIdentities.mock.calls.length, 0);

    await handleEmailWriteTool('reply_email', {
      originalEmailId: 'orig', textBody: 'Direct', to: ['only@example.com'], replyAll: true,
    }, ctx);
    assert.deepEqual(sent[1].to, ['only@example.com']);
  });

  it('saves a reply draft when send=false', async () => {
    const result = await handleEmailWriteTool('reply_email', {
      originalEmailId: 'orig', body: 'Draft reply', send: false,
    }, ctx);
    assert.equal(sent.length, 0);
    assert.match(result!.content[0].text, /Reply draft saved/);
  });
});

describe('forward_email', () => {
  let sent: any[];
  let drafts: any[];
  let client: Record<string, any>;
  let ctx: ToolContext;

  beforeEach(() => {
    sent = [];
    drafts = [];
    client = {
      getEmailById: mock.fn(async () => originalEmail),
      sendEmail: mock.fn(async (params: any) => { sent.push(params); return 'sub-3'; }),
      createDraft: mock.fn(async (params: any) => { drafts.push(params); return 'draft-fwd'; }),
    };
    ctx = makeContext(client);
  });

  it('forwards with comment, forwarded block, Fwd subject, and zero-copy attachments', async () => {
    const result = await handleEmailWriteTool('forward_email', {
      originalEmailId: 'orig', to: 'to@example.com', body: 'FYI **all**',
    }, ctx);
    assert.equal(sent.length, 1);
    assert.deepEqual(sent[0].to, ['to@example.com']);
    assert.equal(sent[0].subject, 'Fwd: Quarterly plan');
    assert.ok(sent[0].textBody.startsWith('FYI **all**\n\n---------- Forwarded message ---------\n'));
    assert.ok(sent[0].textBody.includes('Original line 1'));
    assert.ok(sent[0].htmlBody.startsWith('<p>FYI <strong>all</strong></p>'));
    assert.ok(sent[0].htmlBody.includes('<p>Original <b>HTML</b></p>'));
    assert.deepEqual(sent[0].attachments, [{ emailId: 'orig', attachmentId: 'p1' }]);
    assert.match(result!.content[0].text, /Email forwarded successfully/);
  });

  it('includeAttachments: false omits attachments; send: false saves a draft', async () => {
    await handleEmailWriteTool('forward_email', {
      originalEmailId: 'orig', to: ['to@example.com'], includeAttachments: false, send: false,
    }, ctx);
    assert.equal(sent.length, 0);
    assert.equal(drafts.length, 1);
    assert.equal(drafts[0].attachments, undefined);
    assert.ok(drafts[0].textBody.startsWith('---------- Forwarded message ---------'));
    assert.ok(drafts[0].htmlBody.includes('<p>Original <b>HTML</b></p>'));
  });

  it('send=false uses plain text only when format: text is requested', async () => {
    await handleEmailWriteTool('forward_email', {
      originalEmailId: 'orig', to: ['to@example.com'], body: 'plain comment', format: 'text', send: false,
    }, ctx);
    assert.equal(drafts[0].textBody.startsWith('plain comment\n\n'), true);
    assert.equal(drafts[0].htmlBody, undefined);
  });
});

describe('FORWARD confirmation gating', () => {
  const saved = process.env.FASTMAIL_REQUIRE_CONFIRM;
  afterEach(() => {
    if (saved === undefined) delete process.env.FASTMAIL_REQUIRE_CONFIRM;
    else process.env.FASTMAIL_REQUIRE_CONFIRM = saved;
  });

  it('requires confirm: true when FASTMAIL_REQUIRE_CONFIRM is enabled', async () => {
    process.env.FASTMAIL_REQUIRE_CONFIRM = 'true';
    const client = {
      getEmailById: mock.fn(async () => originalEmail),
      sendEmail: mock.fn(async () => 'sub-4'),
      createDraft: mock.fn(async () => 'draft-4'),
    };
    await assert.rejects(
      () => handleEmailWriteTool('forward_email', { originalEmailId: 'orig', to: ['to@example.com'] }, makeContext(client)),
      /Confirmation required to send this forwarded email/,
    );
    assert.equal(client.sendEmail.mock.calls.length, 0);
    await handleEmailWriteTool('forward_email', { originalEmailId: 'orig', to: ['to@example.com'], confirm: true }, makeContext(client));
    assert.equal(client.sendEmail.mock.calls.length, 1);
  });
});

describe('upload_attachment and set_memo handlers', () => {
  it('upload_attachment validates the source and returns the upload result JSON', async () => {
    const uploaded = { blobId: 'B9', name: 'notes.txt', type: 'text/plain', size: 5 };
    const client = { uploadAttachmentSource: mock.fn(async (_input: any) => uploaded) };
    const ctx = makeContext(client);
    const result = await handleEmailWriteTool('upload_attachment', { content: 'aGVsbG8=', name: 'notes.txt' }, ctx);
    assert.deepEqual(JSON.parse(result!.content[0].text), uploaded);
    assert.deepEqual(client.uploadAttachmentSource.mock.calls[0].arguments[0], {
      localPath: undefined, content: 'aGVsbG8=', name: 'notes.txt', type: undefined,
    });

    await assert.rejects(
      () => handleEmailWriteTool('upload_attachment', {}, ctx),
      (err: any) => err.code === -32602 && /exactly one/.test(err.message),
    );
    await assert.rejects(
      () => handleEmailWriteTool('upload_attachment', { content: 'aGk=', localPath: 'x' }, ctx),
      (err: any) => err.code === -32602 && /exactly one/.test(err.message),
    );
    await assert.rejects(
      () => handleEmailWriteTool('upload_attachment', { content: 'aGk=' }, ctx),
      (err: any) => err.code === -32602 && /name is required/.test(err.message),
    );
  });

  it('set_memo reports created/replaced/cleared/unchanged and validates inputs', async () => {
    let response: any = { action: 'created', memoId: 'memo-1' };
    const client = { setMemo: mock.fn(async () => response) };
    const ctx = makeContext(client);
    assert.match((await handleEmailWriteTool('set_memo', { emailId: 'e1', memo: 'Call back' }, ctx))!.content[0].text, /Memo created for email e1/);
    response = { action: 'replaced', memoId: 'memo-2', previousMemoId: 'memo-1' };
    assert.match((await handleEmailWriteTool('set_memo', { emailId: 'e1', memo: 'Updated' }, ctx))!.content[0].text, /Memo replaced for email e1/);
    response = { action: 'cleared', previousMemoId: 'memo-2' };
    assert.match((await handleEmailWriteTool('set_memo', { emailId: 'e1', memo: '' }, ctx))!.content[0].text, /Memo cleared for email e1/);
    response = { action: 'unchanged' };
    assert.match((await handleEmailWriteTool('set_memo', { emailId: 'e1', memo: '' }, ctx))!.content[0].text, /nothing to clear/);
    response = { action: 'created', memoId: 'memo-3', previousMemoId: 'memo-2', warning: 'old one stayed' };
    assert.match((await handleEmailWriteTool('set_memo', { emailId: 'e1', memo: 'New' }, ctx))!.content[0].text, /Warning: old one stayed/);

    await assert.rejects(
      () => handleEmailWriteTool('set_memo', { emailId: 'e1' }, ctx),
      (err: any) => err.code === -32602 && /memo is required/.test(err.message),
    );
  });
});

describe('calendar tool handlers', () => {
  it('rsvp_event calls the CalDAV client and validates required fields', async () => {
    const dav = { rsvpEvent: mock.fn(async () => ({ eventId: 'e1', attendee: 'me@example.com', response: 'ACCEPTED' })) };
    const ctx = makeContext({}, dav);
    const result = await handleCalendarTool('rsvp_event', { eventId: 'e1', response: 'accepted' }, ctx);
    assert.match(result!.content[0].text, /RSVP recorded: ACCEPTED for me@example\.com on event e1/);
    assert.deepEqual(dav.rsvpEvent.mock.calls[0].arguments, ['e1', 'accepted', undefined]);

    await assert.rejects(
      () => handleCalendarTool('rsvp_event', { eventId: 'e1' }, ctx),
      (err: any) => err.code === -32602 && /response is required/.test(err.message),
    );
    await assert.rejects(
      () => handleCalendarTool('rsvp_event', { eventId: 'e1', response: 'accepted' }, makeContext({}, null)),
      (err: any) => err.code === -32603 || err.code === -32600 || /CalDAV not configured/.test(err.message),
    );
  });

  it('list_calendar_events passes the query filter through', async () => {
    const dav = { getCalendarEvents: mock.fn(async () => []) };
    const ctx = makeContext({}, dav);
    await handleCalendarTool('list_calendar_events', { query: 'budget', limit: 10 }, ctx);
    assert.deepEqual(dav.getCalendarEvents.mock.calls[0].arguments, [undefined, 10, undefined, undefined, 'budget']);
  });
});
