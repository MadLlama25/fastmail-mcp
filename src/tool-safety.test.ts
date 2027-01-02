import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { confirmationRequired, requireConfirmation } from './confirm.js';
import { TOOL_ANNOTATIONS, CONFIRM_GATED_TOOLS, applyToolPolicy, annotationsFor } from './tool-policy.js';
import { SERVER_VERSION, server } from './index.js';
import { ProtocolErrorCode } from '@modelcontextprotocol/server';

describe('confirmationRequired', () => {
  it('accepts truthy spellings and explicit false-looking spellings with case/whitespace handling', () => {
    for (const value of ['1', 'true', 'TRUE', 'yes', ' on ', ' Yes ', 'ON']) {
      assert.equal(confirmationRequired({ FASTMAIL_REQUIRE_CONFIRM: value }), true, value);
    }
    for (const value of [undefined, '', '   ', 'false', '0', 'no', 'off', ' FALSE ', 'Off']) {
      assert.equal(confirmationRequired({ FASTMAIL_REQUIRE_CONFIRM: value } as any), false, String(value));
    }
    assert.equal(confirmationRequired({}), false);
  });

  it('ignores unresolved placeholders and continues to fallback keys', () => {
    assert.equal(confirmationRequired({ FASTMAIL_REQUIRE_CONFIRM: '${user_config.fastmail_require_confirm}' } as any), false);
    assert.equal(confirmationRequired({
      FASTMAIL_REQUIRE_CONFIRM: '${user_config.fastmail_require_confirm}',
      USER_CONFIG_FASTMAIL_REQUIRE_CONFIRM: 'yes',
    } as any), true);
    assert.equal(confirmationRequired({
      FASTMAIL_REQUIRE_CONFIRM: '   ',
      USER_CONFIG_fastmail_require_confirm: 'true',
    } as any), true);
  });

  it('fails closed on unrecognized non-empty values', () => {
    for (const value of ['maybe', 'treu', 'enabled']) {
      assert.equal(confirmationRequired({ FASTMAIL_REQUIRE_CONFIRM: value } as any), true, value);
    }
  });

  it('honors MCPB user-config fallback keys', () => {
    assert.equal(confirmationRequired({ USER_CONFIG_FASTMAIL_REQUIRE_CONFIRM: 'true' } as any), true);
    assert.equal(confirmationRequired({ USER_CONFIG_fastmail_require_confirm: 'yes' } as any), true);
  });
});

describe('requireConfirmation', () => {
  it('is a no-op when the gate is disabled', () => {
    assert.equal(requireConfirmation(undefined, 'delete this email', {}), undefined);
    assert.equal(requireConfirmation('true', 'delete this email', {}), true);
    assert.equal(requireConfirmation(false, 'delete this email', {}), false);
  });

  it('requires exactly true when the gate is enabled', () => {
    const env = { FASTMAIL_REQUIRE_CONFIRM: 'true' };
    assert.equal(requireConfirmation(true, 'delete this email', env), true);
    assert.equal(requireConfirmation(' TRUE ', 'delete this email', env), true);
    for (const bad of [undefined, null, false, 'false']) {
      assert.throws(
        () => requireConfirmation(bad, 'delete this email', env),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && /Confirmation required to delete this email/.test(e.message),
        String(bad),
      );
    }
    // Non-boolean strings fail closed at coercion with InvalidParams too.
    for (const bad of ['0', '', 'maybe']) {
      assert.throws(
        () => requireConfirmation(bad, 'delete this email', env),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && /expected true or false/.test(e.message),
        String(bad),
      );
    }
  });

  it('fails closed on ambiguous values even when the gate is disabled', () => {
    assert.throws(
      () => requireConfirmation('maybe', 'delete this email', {}),
      (e: any) => e.code === ProtocolErrorCode.InvalidParams && /expected true or false/.test(e.message),
    );
  });
});

describe('tool annotations', () => {
  it('covers every advertised tool with explicit annotations', async () => {
    const handler = (server as any)._requestHandlers.get('tools/list');
    const result = await handler({ method: 'tools/list' }, {});
    const tools: any[] = result.tools;
    assert.ok(tools.length > 40, 'expected the full tool list');
    for (const tool of tools) {
      assert.ok(Object.prototype.hasOwnProperty.call(TOOL_ANNOTATIONS, tool.name), `missing annotation entry for ${tool.name}`);
      assert.deepEqual(tool.annotations, annotationsFor(tool.name), `bad annotations for ${tool.name}`);
      for (const key of ['readOnlyHint', 'destructiveHint', 'idempotentHint', 'openWorldHint']) {
        assert.equal(typeof tool.annotations[key], 'boolean', `${tool.name}.annotations.${key}`);
      }
    }
  });

  it('gates every destructive-annotated tool behind the confirmation gate', async () => {
    for (const [name, ann] of Object.entries(TOOL_ANNOTATIONS)) {
      if (ann.destructiveHint) {
        assert.ok(CONFIRM_GATED_TOOLS.has(name), `${name} is destructiveHint but not in CONFIRM_GATED_TOOLS`);
      }
    }
    const handler = (server as any)._requestHandlers.get('tools/list');
    const tools = (await handler({ method: 'tools/list' }, {})).tools as any[];
    for (const tool of tools) {
      if (tool.annotations?.destructiveHint) {
        assert.ok(CONFIRM_GATED_TOOLS.has(tool.name), `advertised destructive tool ${tool.name} is not confirm-gated`);
      }
    }
    // rsvp_event notifies other people, so it must not be advertised as non-destructive.
    assert.equal(annotationsFor('rsvp_event').destructiveHint, true);
  });

  it('classifies read-only, additive, and destructive tools correctly', () => {
    const byName = (name: string) => annotationsFor(name);
    assert.equal(byName('list_emails').readOnlyHint, true);
    assert.equal(byName('get_email').readOnlyHint, true);
    assert.equal(byName('get_account_summary').readOnlyHint, true);
    assert.equal(byName('create_draft').readOnlyHint, false);
    assert.equal(byName('create_draft').destructiveHint, false);
    assert.equal(byName('add_labels').idempotentHint, true);
    assert.equal(byName('send_email').destructiveHint, true);
    assert.equal(byName('delete_email').destructiveHint, true);
    assert.equal(byName('download_attachment').destructiveHint, true);
    assert.equal(byName('save_attachment_to_webdav').destructiveHint, true);
    assert.equal(byName('some_future_unclassified_tool').destructiveHint, true);
    assert.equal(byName('some_future_unclassified_tool').readOnlyHint, false);
  });

  it('advertises confirm only on gated tools and reflects the current policy', async () => {
    const handler = (server as any)._requestHandlers.get('tools/list');
    const original = process.env.FASTMAIL_REQUIRE_CONFIRM;
    try {
      delete process.env.FASTMAIL_REQUIRE_CONFIRM;
      const disabled = (await handler({ method: 'tools/list' }, {})).tools as any[];
      for (const tool of disabled) {
        const hasConfirm = Object.prototype.hasOwnProperty.call(tool.inputSchema?.properties ?? {}, 'confirm');
        assert.equal(hasConfirm, CONFIRM_GATED_TOOLS.has(tool.name), `confirm property mismatch for ${tool.name}`);
        if (CONFIRM_GATED_TOOLS.has(tool.name)) {
          assert.doesNotMatch(tool.description, /Confirmation is required/);
        }
      }

      process.env.FASTMAIL_REQUIRE_CONFIRM = 'true';
      const enabled = (await handler({ method: 'tools/list' }, {})).tools as any[];
      for (const tool of enabled.filter((t) => CONFIRM_GATED_TOOLS.has(t.name))) {
        assert.match(tool.description, /Confirmation is required/);
        assert.match(tool.inputSchema.properties.confirm.description, /Required: pass true/);
      }
    } finally {
      if (original === undefined) delete process.env.FASTMAIL_REQUIRE_CONFIRM;
      else process.env.FASTMAIL_REQUIRE_CONFIRM = original;
    }
  });

  it('advertises includeDrafts on get_thread_metadata', async () => {
    const handler = (server as any)._requestHandlers.get('tools/list');
    const tools = (await handler({ method: 'tools/list' }, {})).tools as any[];
    const tool = tools.find(t => t.name === 'get_thread_metadata');
    assert.equal(tool.inputSchema.properties.includeDrafts.type, 'boolean');
  });

  it('hides test_bulk_operations unless FASTMAIL_ENABLE_TEST_TOOLS is enabled', async () => {
    const handler = (server as any)._requestHandlers.get('tools/list');
    const saved = process.env.FASTMAIL_ENABLE_TEST_TOOLS;
    try {
      delete process.env.FASTMAIL_ENABLE_TEST_TOOLS;
      const disabled = (await handler({ method: 'tools/list' }, {})).tools as any[];
      assert.equal(disabled.some(t => t.name === 'test_bulk_operations'), false);
      process.env.FASTMAIL_ENABLE_TEST_TOOLS = 'true';
      const enabled = (await handler({ method: 'tools/list' }, {})).tools as any[];
      assert.equal(enabled.some(t => t.name === 'test_bulk_operations'), true);
    } finally {
      if (saved === undefined) delete process.env.FASTMAIL_ENABLE_TEST_TOOLS;
      else process.env.FASTMAIL_ENABLE_TEST_TOOLS = saved;
    }
  });

  it('advertises text-first get_email and includeTrashSpam options', async () => {
    const handler = (server as any)._requestHandlers.get('tools/list');
    const tools = (await handler({ method: 'tools/list' }, {})).tools as any[];
    const getEmail = tools.find(t => t.name === 'get_email');
    assert.equal(getEmail.inputSchema.properties.includeHtml.type, 'boolean');
    for (const name of ['list_emails', 'list_emails_metadata', 'search_emails', 'search_emails_metadata', 'get_recent_emails', 'advanced_search', 'advanced_search_metadata']) {
      const tool = tools.find(t => t.name === name);
      assert.equal(tool.inputSchema.properties.includeTrashSpam.type, 'boolean', `${name} includeTrashSpam`);
    }
  });

  it('applyToolPolicy leaves non-gated tools untouched apart from annotations', () => {
    const tool = { name: 'list_emails', description: 'List emails', inputSchema: { type: 'object', properties: { limit: { type: 'number' } } } };
    const out = applyToolPolicy(tool, true);
    assert.equal(out.description, 'List emails');
    assert.deepEqual(Object.keys(out.inputSchema.properties), ['limit']);
    assert.equal(out.annotations.readOnlyHint, true);
  });
});

describe('tools/call confirmation gate', () => {
  const originalToken = process.env.FASTMAIL_API_TOKEN;
  const originalConfirm = process.env.FASTMAIL_REQUIRE_CONFIRM;
  const originalDownloadDir = process.env.FASTMAIL_DOWNLOAD_DIR;

  // v2's low-level tools/call wrapper expects a request context with mcpReq.
  const handlerContext = { mcpReq: { requestState: () => undefined } } as any;

  async function call(name: string, args: Record<string, unknown>) {
    const handler = (server as any)._requestHandlers.get('tools/call');
    return handler({ method: 'tools/call', params: { name, arguments: args } }, handlerContext);
  }

  const originalTestTools = process.env.FASTMAIL_ENABLE_TEST_TOOLS;
  const setEnv = (confirm: string | undefined, downloadDir?: string) => {
    process.env.FASTMAIL_API_TOKEN = 'dummy';
    process.env.FASTMAIL_ENABLE_TEST_TOOLS = 'true';
    if (confirm === undefined) delete process.env.FASTMAIL_REQUIRE_CONFIRM;
    else process.env.FASTMAIL_REQUIRE_CONFIRM = confirm;
    if (downloadDir) process.env.FASTMAIL_DOWNLOAD_DIR = downloadDir;
  };

  const restore = () => {
    if (originalToken === undefined) delete process.env.FASTMAIL_API_TOKEN;
    else process.env.FASTMAIL_API_TOKEN = originalToken;
    if (originalConfirm === undefined) delete process.env.FASTMAIL_REQUIRE_CONFIRM;
    else process.env.FASTMAIL_REQUIRE_CONFIRM = originalConfirm;
    if (originalDownloadDir === undefined) delete process.env.FASTMAIL_DOWNLOAD_DIR;
    else process.env.FASTMAIL_DOWNLOAD_DIR = originalDownloadDir;
    if (originalTestTools === undefined) delete process.env.FASTMAIL_ENABLE_TEST_TOOLS;
    else process.env.FASTMAIL_ENABLE_TEST_TOOLS = originalTestTools;
  };

  it('rejects gated tools without confirm when enabled, before any action', async () => {
    const cases: Array<[string, Record<string, unknown>, RegExp]> = [
      ['send_email', {}, /Confirmation required to send this email/],
      ['reply_email', {}, /Confirmation required to send this reply/],
      ['send_draft', {}, /Confirmation required to send this draft/],
      ['delete_email', {}, /Confirmation required to delete this email/],
      ['bulk_delete', {}, /Confirmation required to delete these emails/],
      ['delete_contact', {}, /Confirmation required to delete this contact/],
      ['delete_calendar_event', {}, /Confirmation required to delete this calendar event/],
      ['test_bulk_operations', { dryRun: false }, /Confirmation required to execute bulk operations/],
      ['save_attachment_to_webdav', { emailId: 'e1', attachmentId: 'a1', remotePath: 'x.txt', overwrite: true }, /Confirmation required to overwrite the remote WebDAV file/],
      ['edit_draft', {}, /Confirmation required to edit this draft/],
      ['update_contact', {}, /Confirmation required to overwrite this contact/],
      ['update_calendar_event', {}, /Confirmation required to update this calendar event/],
      ['move_email', {}, /Confirmation required to move this email/],
      ['archive_email', {}, /Confirmation required to archive this email/],
      ['remove_labels', {}, /Confirmation required to remove labels from this email/],
      ['bulk_move', {}, /Confirmation required to move these emails/],
      ['bulk_remove_labels', {}, /Confirmation required to remove labels from these emails/],
      ['rsvp_event', {}, /Confirmation required to send this RSVP/],
    ];
    setEnv('true');
    try {
      for (const [name, args, pattern] of cases) {
        await assert.rejects(
          () => call(name, args),
          (e: any) => e.code === ProtocolErrorCode.InvalidParams && pattern.test(e.message),
          name,
        );
      }
    } finally {
      restore();
    }
  });

  it('requires confirm for download_attachment only when saving over an existing file', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'fm-confirm-'));
    writeFileSync(join(dir, 'exists.txt'), 'old');
    setEnv('true', dir);
    try {
      await assert.rejects(
        () => call('download_attachment', { emailId: 'e1', attachmentId: 'a1', savePath: 'exists.txt' }),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && /Confirmation required to overwrite an existing local file/.test(e.message),
      );
    } finally {
      restore();
    }
  });

  it('does not require confirm for reply_email draft saves or when the gate is disabled', async () => {
    setEnv('true');
    try {
      await assert.rejects(
        () => call('reply_email', { send: false }),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && /originalEmailId is required/.test(e.message),
      );
    } finally {
      restore();
    }
    setEnv(undefined);
    try {
      await assert.rejects(
        () => call('delete_email', {}),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && /emailId is required/.test(e.message),
      );
    } finally {
      restore();
    }
  });

  it('rejects unknown parameters instead of silently ignoring them', async () => {
    setEnv('true');
    try {
      await assert.rejects(
        () => call('get_recent_emails', { notARealParam: true }),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams
          && /Unknown parameter 'notARealParam' for tool 'get_recent_emails'/.test(e.message),
      );
    } finally {
      restore();
    }
  });

  it('accepts confirm: true (and the string "true") through the gate', async () => {
    setEnv('true');
    try {
      // With confirm satisfied, validation proceeds past the gate to the
      // ordinary parameter error (no network call is attempted).
      await assert.rejects(
        () => call('delete_email', { confirm: true }),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && /emailId is required/.test(e.message),
      );
      await assert.rejects(
        () => call('delete_email', { confirm: 'true' }),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && /emailId is required/.test(e.message),
      );
    } finally {
      restore();
    }
  });

  it('accepts confirm: true on the newly gated update/move/relabel/RSVP tools', async () => {
    setEnv('true');
    try {
      const cases: Array<[string, RegExp]> = [
        ['edit_draft', /emailId is required/],
        ['update_contact', /contactId is required/],
        ['update_calendar_event', /eventId is required/],
        ['move_email', /emailId and targetMailboxId are required/],
        ['archive_email', /emailId and targetMailboxId are required/],
        ['remove_labels', /emailId is required/],
        ['bulk_move', /emailIds array is required/],
        ['bulk_remove_labels', /emailIds array is required/],
        ['rsvp_event', /eventId is required/],
      ];
      for (const [name, pattern] of cases) {
        // Confirm satisfied: validation proceeds past the gate to the ordinary
        // parameter error (no network call is attempted).
        await assert.rejects(
          () => call(name, { confirm: true }),
          (e: any) => e.code === ProtocolErrorCode.InvalidParams && pattern.test(e.message),
          name,
        );
      }
    } finally {
      restore();
    }
  });
});


describe('check_function_availability', () => {
  const envKeys = [
    'FASTMAIL_API_TOKEN',
    'FASTMAIL_CALDAV_USERNAME',
    'FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_fastmail_caldav_username',
    'USER_CONFIG_fastmail_caldav_password',
    'fastmail_caldav_username',
    'fastmail_caldav_password',
  ];
  const saved = new Map(envKeys.map(key => [key, process.env[key]]));

  async function callAvailability() {
    const handler = (server as any)._requestHandlers.get('tools/call');
    const result = await handler(
      { method: 'tools/call', params: { name: 'check_function_availability', arguments: {} } },
      { mcpReq: { requestState: () => undefined } },
    );
    return JSON.parse(result.content[0].text);
  }

  it('reports calendar unavailable from CalDAV config even when JMAP calendar capability exists, and lists all email tools', async () => {
    process.env.FASTMAIL_API_TOKEN = 'dummy';
    for (const key of envKeys.slice(1)) delete process.env[key];
    const fetchMock = mock.method(globalThis, 'fetch', async () => Response.json({
      apiUrl: 'https://api.fastmail.com/jmap/api/',
      accounts: { acct: { accountCapabilities: {} } },
      primaryAccounts: { 'urn:ietf:params:jmap:mail': 'acct' },
      capabilities: { 'urn:ietf:params:jmap:calendars': {} },
    }));
    try {
      const availability = await callAvailability();
      assert.equal(availability.version, SERVER_VERSION);
      assert.equal(availability.calendar.available, false);
      assert.doesNotMatch(availability.calendar.note, /JMAP/i);
      assert.ok(availability.email.functions.includes('reply_email'));
      assert.ok(!availability.email.functions.includes('test_bulk_operations'), 'test tool hidden by default');
    } finally {
      fetchMock.mock.restore();
      for (const [key, value] of saved) {
        if (value === undefined) delete process.env[key];
        else process.env[key] = value;
      }
    }
  });
});
