import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { coerceStrictBool, redactBearerTokens } from '../coerce.js';
import { requireConfirmation } from '../confirm.js';
import { filesAvailabilitySection } from '../webdav-files-client.js';
import { type ToolContext, type ToolResult, jsonResult, testToolsEnabled, textResult } from './context.js';

export function getSystemToolDefinitions(): any[] {
  return [
    {
      name: 'check_function_availability',
      description: 'Check which MCP functions are available based on account permissions (includes the server version). Calendar tools run over CalDAV, so calendar is reported available when CalDAV credentials are configured, regardless of the JMAP calendar capability.',
      inputSchema: {
        type: 'object',
        properties: {},
      },
    },
    {
      name: 'test_bulk_operations',
      description: 'Opt-in developer/testing tool (hidden unless FASTMAIL_ENABLE_TEST_TOOLS=1). Tests bulk operations by finding recent emails and performing safe operations (mark read/unread).',
      inputSchema: {
        type: 'object',
        properties: {
          dryRun: {
            type: 'boolean',
            description: 'If true, only shows what would be done without making changes (default: true)',
            default: true,
          },
          limit: {
            type: 'number',
            description: 'Number of emails to test with (default: 3, max: 10)',
            default: 3,
          },
        },
      },
    },
  ];
}

export async function handleSystemTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  switch (name) {
    case 'check_function_availability': {
      const client = ctx.getJmapClient();
      const session = await client.getSession();

      // Calendar tools run on CalDAV, not JMAP; the JMAP calendar capability
      // alone does not make any handler available.
      const caldavConfigured = ctx.getCalDAVClient() !== null;
      const calendarAvailable = caldavConfigured;
      const calendarNote = caldavConfigured
        ? 'Calendar is available via CalDAV'
        : 'Calendar access not available - set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD';

      const availability = {
        version: ctx.serverVersion,
        email: {
          available: true,
          functions: [
            'list_mailboxes', 'get_mailbox_by_name', 'create_mailbox', 'list_emails', 'list_emails_metadata', 'get_email', 'get_email_metadata', 'send_email', 'reply_email', 'forward_email',
            'create_draft', 'edit_draft', 'send_draft', 'upload_attachment', 'set_memo', 'search_emails', 'search_emails_metadata',
            'get_recent_emails', 'mark_email_read', 'pin_email', 'delete_email', 'move_email', 'archive_email',
            'get_email_attachments', 'download_attachment', 'advanced_search', 'advanced_search_metadata', 'get_thread', 'get_thread_metadata',
            'get_mailbox_stats', 'get_account_summary', 'bulk_mark_read', 'bulk_pin', 'bulk_move', 'bulk_delete',
            'add_labels', 'remove_labels', 'bulk_add_labels', 'bulk_remove_labels',
            ...(testToolsEnabled() ? ['test_bulk_operations'] : []),
          ],
        },
        identity: {
          available: true,
          functions: ['list_identities'],
        },
        contacts: {
          available: !!session.capabilities['urn:ietf:params:jmap:contacts'],
          functions: ['list_contacts', 'get_contact', 'search_contacts', 'create_contact', 'update_contact', 'delete_contact'],
          note: session.capabilities['urn:ietf:params:jmap:contacts']
            ? 'Contacts are available. Write tools (create/update/delete) additionally require the API token to have read-write contacts scope.'
            : 'Contacts access not available - may require enabling in Fastmail account settings',
          enablementGuide: session.capabilities['urn:ietf:params:jmap:contacts'] ? null : {
            steps: [
              '1. Log into Fastmail web interface',
              '2. Go to Settings → Privacy & Security → Connected Apps & API tokens',
              '3. Check if contacts scope is enabled for your API token',
              '4. If not available, you may need to upgrade your Fastmail plan or contact support',
            ],
            documentation: 'https://www.fastmail.com/help/technical/jmap-api.html',
          },
        },
        calendar: {
          available: calendarAvailable,
          functions: ['list_calendars', 'list_calendar_events', 'get_calendar_event', 'create_calendar_event', 'update_calendar_event', 'rsvp_event', 'delete_calendar_event'],
          note: calendarNote,
          enablementGuide: calendarAvailable ? null : {
            steps: [
              '1. Create a Fastmail app password with calendar access (Settings → Privacy & Security → App passwords)',
              '2. Set FASTMAIL_CALDAV_USERNAME (your account email) and FASTMAIL_CALDAV_PASSWORD (the app password) — calendar tools run over CalDAV',
            ],
            documentation: 'https://www.fastmail.com/help/calendar/caldav.html',
          },
        },
        files: (() => {
          // A malformed configured URL makes getWebDAVClient throw —
          // availability must report that, not fail the whole call.
          try {
            return filesAvailabilitySection(ctx.getWebDAVClient() !== null);
          } catch (e) {
            return filesAvailabilitySection(true, e instanceof Error ? redactBearerTokens(e.message) : String(e));
          }
        })(),
        capabilities: Object.keys(session.capabilities),
      };

      return jsonResult(availability);
    }

    case 'test_bulk_operations': {
      if (!testToolsEnabled()) {
        throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
      }
      const { limit = 3 } = args as any;
      const dryRun = coerceStrictBool(args?.dryRun, 'dryRun') ?? true;
      if (!dryRun) requireConfirmation(args?.confirm, 'execute bulk operations');
      const client = ctx.getJmapClient();

      // Get some recent emails to test with
      const testLimit = Math.min(Math.max(limit, 1), 10);
      const { items: emails } = await client.getRecentEmails(testLimit, 'inbox');

      if (emails.length === 0) {
        return textResult('No emails found for bulk operation testing. Try sending yourself a test email first.');
      }

      const emailIds = emails.slice(0, testLimit).map(email => email.id);
      const operations = [
        {
          name: 'bulk_mark_read',
          description: `Mark ${emailIds.length} emails as read`,
          parameters: { emailIds, read: true },
        },
        {
          name: 'bulk_mark_read (undo)',
          description: `Mark ${emailIds.length} emails as unread (undo previous)`,
          parameters: { emailIds, read: false },
        },
      ];

      const results = {
        testEmails: emails.map(email => ({
          id: email.id,
          subject: email.subject,
          from: email.from?.[0]?.email || 'unknown',
          receivedAt: email.receivedAt,
        })),
        operations: [] as any[],
      };

      if (dryRun) {
        results.operations = operations.map(op => ({
          ...op,
          status: 'DRY RUN - Would execute but not actually performed',
          executed: false,
        }));

        return textResult(`BULK OPERATIONS TEST (DRY RUN)\n\n${JSON.stringify(results, null, 2)}\n\nTo actually execute the test, set dryRun: false`);
      }

      // Execute the test operations
      for (const operation of operations) {
        try {
          await client.bulkMarkRead(operation.parameters.emailIds, operation.parameters.read);
          results.operations.push({
            ...operation,
            status: 'SUCCESS',
            executed: true,
            timestamp: new Date().toISOString(),
          });

          // Small delay between operations
          await new Promise(resolve => setTimeout(resolve, 500));
        } catch (error) {
          results.operations.push({
            ...operation,
            status: 'FAILED',
            executed: false,
            error: redactBearerTokens(error instanceof Error ? error.message : String(error)),
            timestamp: new Date().toISOString(),
          });
        }
      }

      return textResult(`BULK OPERATIONS TEST (EXECUTED)\n\n${JSON.stringify(results, null, 2)}`);
    }

    default:
      return null;
  }
}
