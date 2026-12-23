import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { coerceStrictBool, coerceStringArray, redactBearerTokens } from '../coerce.js';
import { requireConfirmation } from '../confirm.js';
import { buildMailboxPathMap } from '../email-format.js';
import {
  type ToolContext,
  type ToolResult,
  clampLimit,
  formatQueryResult,
  getDownloadDir,
  jsonResult,
  savePathExists,
  textResult,
} from './context.js';

export function getEmailReadToolDefinitions(): any[] {
  return [
    {
      name: 'list_mailboxes',
      description: 'List mailboxes in the Fastmail account. Every mailbox includes a `path` (e.g. "Gillhome.org/Catch-All") to disambiguate duplicate leaf names. Default output omits the bulky `myRights` field (pass it in `properties` if needed); on accounts with hundreds of mailboxes the full result can exceed the MCP tool result window. Use `properties: ["id","name","parentId"]` for a slim view, and/or `parentId` to filter to one level of children.',
      inputSchema: {
        type: 'object',
        properties: {
          properties: {
            type: 'array',
            items: { type: 'string' },
            description: 'JMAP Mailbox properties to return (e.g. ["id","name","parentId"]). Default: all properties. The slim form roughly halves payload size on large accounts.',
          },
          parentId: {
            type: ['string', 'null'],
            description: 'Filter to direct children of this mailbox ID. Pass null for top-level mailboxes. Filter is applied client-side after Mailbox/get.',
          },
        },
      },
    },
    {
      name: 'get_mailbox_by_name',
      description: 'Look up a single mailbox by its full path from root (e.g. "Folder/Subfolder/Leaf"). Returns the mailbox ID and minimal metadata, or throws "Mailbox not found" if no exact match. The path separator is "/"; folder names containing a literal "/" are not supported.',
      inputSchema: {
        type: 'object',
        properties: {
          path: {
            type: 'string',
            description: 'Full path from root, separated by "/" (e.g. "Inbox" or "Archive/2026/Suppliers/ExampleCo").',
          },
        },
        required: ['path'],
      },
    },
    {
      name: 'create_mailbox',
      description: 'Create a new mailbox (folder). Returns the new mailbox ID. The caller is responsible for validating the name is appropriate (length, character set, parent-folder allow-list) before calling — JMAP itself only enforces uniqueness within a parent.',
      inputSchema: {
        type: 'object',
        properties: {
          name: {
            type: 'string',
            description: 'Leaf name of the new mailbox (not a full path). Must not contain "/".',
          },
          parentId: {
            type: ['string', 'null'],
            description: 'Parent mailbox ID. Pass null (or omit) to create at top level.',
          },
        },
        required: ['name'],
      },
    },
    {
      name: 'list_emails',
      description: 'List emails from a mailbox. Without mailboxId, searches all folders except Trash and Spam (set includeTrashSpam=true to include them). Each result includes mailboxIds/mailboxPaths, cleaned previews, and only meaningful keywords. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          mailboxId: {
            type: 'string',
            description: 'ID of the mailbox to list emails from (optional, defaults to all except Trash and Spam)',
          },
          limit: {
            type: ['number', 'string'],
            description: 'Maximum number of emails to return (default: 20)',
            default: 20,
          },
          ascending: {
            type: 'boolean',
            description: 'Sort oldest first instead of newest first (default: false)',
          },
          includeTrashSpam: {
            type: 'boolean',
            description: 'Include Trash and Spam when mailboxId is omitted (default: false; Trash and Spam are excluded)',
          },
        },
      },
    },
    {
      name: 'list_emails_metadata',
      description: 'Same as list_emails (lists emails from a mailbox, optionally filtered by mailboxId, with paging and sort; Trash and Spam excluded by default when mailboxId is omitted) but returns ONLY metadata fields on each result — id, threadId, mailboxIds, mailboxPaths, subject, from, to, replyTo, receivedAt, hasAttachment, keywords (internal $x-* keywords removed). Does NOT return preview or any body-derived content. Use in privacy-sensitive flows where the workflow needs only the envelope (e.g. customer-mail least-privilege scans, or any caller forbidden from ingesting message bodies). Pair with get_email_metadata for follow-up lookups that should also stay header-only. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          mailboxId: {
            type: 'string',
            description: 'ID of the mailbox to list emails from (optional, defaults to all except Trash and Spam)',
          },
          limit: {
            type: ['number', 'string'],
            description: 'Maximum number of emails to return (default: 20)',
            default: 20,
          },
          ascending: {
            type: 'boolean',
            description: 'Sort oldest first instead of newest first (default: false)',
          },
          includeTrashSpam: {
            type: 'boolean',
            description: 'Include Trash and Spam when mailboxId is omitted (default: false; Trash and Spam are excluded)',
          },
        },
      },
    },
    {
      name: 'get_email',
      description: 'Get a specific email by ID. Returns the text body by default and omits htmlBody/HTML body values when a usable text body exists; pass includeHtml=true to also receive HTML. HTML is returned automatically when the email has no usable text body. Includes mailboxIds/mailboxPaths (folder locations), cleaned previews, and meaningful keywords only.',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to retrieve',
          },
          includeHtml: {
            type: 'boolean',
            description: 'Include htmlBody and HTML body values (default: false; HTML is still returned automatically when there is no usable text body)',
          },
        },
        required: ['emailId'],
      },
      _meta: {
        // Raise the per-tool result size limit honoured by Claude Code
        // (v2.1.91+) and other MCP clients that respect this annotation.
        // get_email returns the full Email object including textBody/
        // bodyValues/attachments (and htmlBody when requested or text is
        // absent) — promotional newsletters and policy-update emails
        // routinely exceed the default ~25KB inline budget and get spilled
        // to a temp file by the harness, which then forces the caller to do
        // its own file-read recovery.
        // 500000 chars (~500KB) covers virtually all real-world email
        // payloads while remaining well under the MCP hard ceiling.
        'anthropic/maxResultSizeChars': 500000,
      },
    },
    {
      name: 'get_email_metadata',
      description: 'Get headers/metadata for an email — sender, recipients, subject, date, threading, mailbox membership (mailboxIds and resolved mailboxPaths), keywords (read/flagged/etc.; internal $x-* keywords removed), size, and whether an attachment is present — but NOT the body, preview, or any rendered text. Useful when a workflow needs to classify or route an email without ingesting its content (e.g. customer-mail least-privilege flows where reading bodies are forbidden, or skills that only need to verify post-archive folder placement). The return shape is the standard JMAP Email object restricted to a strict header-only allowlist.',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to retrieve metadata for',
          },
        },
        required: ['emailId'],
      },
    },
    {
      name: 'search_emails',
      description:
        'Full-text search of email body and subject. Does not filter by sender, recipient, or date — use advanced_search for field-specific filtering. Drafts are included by default; set excludeDrafts=true to omit draft messages from results. Trash and Spam are excluded by default; set includeTrashSpam=true to include them. Results include mailboxIds/mailboxPaths, cleaned previews, and meaningful keywords only. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'Text to search for in email body and subject lines',
          },
          limit: {
            type: ['number', 'string'],
            description: 'Maximum number of results (default: 20)',
            default: 20,
          },
          ascending: {
            type: 'boolean',
            description: 'Sort oldest first instead of newest first (default: false)',
          },
          excludeDrafts: {
            type: 'boolean',
            description: 'Omit draft messages from results (default: false, drafts included). Filtered server-side via the $draft keyword.',
          },
          includeTrashSpam: {
            type: 'boolean',
            description: 'Include messages in Trash and Spam (default: false; Trash and Spam are excluded)',
          },
        },
        required: ['query'],
      },
    },
    {
      name: 'search_emails_metadata',
      description: 'Same as search_emails (free-text search across subject and body; Trash and Spam excluded by default) but returns ONLY metadata on each match — id, threadId, mailboxIds, mailboxPaths, subject, from, to, replyTo, receivedAt, hasAttachment, keywords (internal $x-* keywords removed). The query still searches body text on the server side; only the result envelopes come back, never preview or body excerpts. Use when a content match is required (e.g. "find all messages mentioning X") but the matches must not surface body fragments to the caller. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'Search query string',
          },
          limit: {
            type: ['number', 'string'],
            description: 'Maximum number of results (default: 20)',
            default: 20,
          },
          ascending: {
            type: 'boolean',
            description: 'Sort oldest first instead of newest first (default: false)',
          },
          includeTrashSpam: {
            type: 'boolean',
            description: 'Include messages in Trash and Spam (default: false; Trash and Spam are excluded)',
          },
        },
        required: ['query'],
      },
    },
    {
      name: 'get_recent_emails',
      description: 'Get the most recent emails across all mailboxes except Trash and Spam (pass mailboxName to scope to one folder, e.g. "inbox", or includeTrashSpam=true to include Trash/Spam when no mailboxName is given). Results include threadId and mailboxPaths. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope (plus an optional notes field when matching messages were hidden in Trash/Spam); otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          limit: {
            type: ['number', 'string'],
            description: 'Number of recent emails to retrieve (default: 10, max: 50)',
            default: 10,
          },
          mailboxName: {
            type: 'string',
            description: 'Mailbox to search (optional; when omitted, all mailboxes except Trash and Spam are searched)',
          },
          ascending: {
            type: 'boolean',
            description: 'Sort oldest first instead of newest first (default: false)',
          },
          includeTrashSpam: {
            type: 'boolean',
            description: 'Include Trash and Spam when mailboxName is omitted (default: false; Trash and Spam are excluded)',
          },
        },
      },
    },
    {
      name: 'get_email_attachments',
      description: 'Get list of attachments for an email',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email',
          },
        },
        required: ['emailId'],
      },
    },
    {
      name: 'download_attachment',
      description: 'Download an email attachment. If savePath is provided, saves the file to disk and returns the file path and size. Otherwise returns a download URL.',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email',
          },
          attachmentId: {
            type: 'string',
            description: 'ID of the attachment',
          },
          savePath: {
            type: 'string',
            description: `File path to save the attachment to. May be absolute or relative; relative paths resolve against ${getDownloadDir() || '~/Downloads/fastmail-mcp/'} (configurable via FASTMAIL_DOWNLOAD_DIR), so a bare filename lands there in one step. Absolute paths must fall within that directory; traversal or symlink escape outside it is rejected for security. To save directly into your own location, set FASTMAIL_DOWNLOAD_DIR to that root. Parent directories will be created automatically.`,
          },
        },
        required: ['emailId', 'attachmentId'],
      },
    },
    {
      name: 'save_attachment_to_webdav',
      description: 'Save an email attachment directly to WebDAV cloud storage (e.g. Fastmail Files or Nextcloud) without touching local disk. The storage server and credentials come from server configuration (FASTMAIL_WEBDAV_URL / _USERNAME / _PASSWORD); this tool only chooses the relative path beneath that base. Fails if the remote file exists unless overwrite is set.',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email',
          },
          attachmentId: {
            type: 'string',
            description: 'Attachment partId, blobId, or zero-based index',
          },
          remotePath: {
            type: 'string',
            description: 'Relative path under the configured WebDAV base (e.g. "invoices/2026/receipt.pdf"). No leading slash, no "..", forward slashes only. Missing parent folders are created unless createParents is false.',
          },
          overwrite: {
            type: 'boolean',
            description: 'Replace an existing remote file (default false: fail if it exists)',
          },
          createParents: {
            type: 'boolean',
            description: 'Create missing parent collections via MKCOL (default true)',
          },
        },
        required: ['emailId', 'attachmentId', 'remotePath'],
      },
    },
    {
      name: 'advanced_search',
      description: 'Advanced email search with multiple criteria. Mailbox scoping supports a single mailbox (mailboxId), an intersection of multiple mailboxes (requiredMailboxIds — must be a member of ALL listed mailboxes), and exclusion (excludeMailboxIds — member of NONE of the listed mailboxes), alongside the standard sender / recipient / subject / free-text / date / attachment / unread / pinned filters. Unscoped searches exclude Trash and Spam by default; set includeTrashSpam=true to include them. Results include mailboxIds/mailboxPaths, cleaned previews, and meaningful keywords only. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'Text to search for in subject/body',
          },
          from: {
            type: 'string',
            description: 'Filter by sender email',
          },
          to: {
            type: 'string',
            description: 'Filter by recipient email',
          },
          subject: {
            type: 'string',
            description: 'Filter by subject',
          },
          hasAttachment: {
            type: 'boolean',
            description: 'Filter emails with attachments',
          },
          isUnread: {
            type: 'boolean',
            description: 'Filter unread emails',
          },
          isPinned: {
            type: 'boolean',
            description: 'Filter pinned emails',
          },
          mailboxId: {
            type: 'string',
            description: 'Search within a single mailbox. For an intersection across multiple mailboxes (e.g. Inbox AND a label folder), use requiredMailboxIds instead.',
          },
          requiredMailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Require membership in ALL of these mailbox IDs (intersection / AND semantic). Use this for queries like "in Inbox AND a label folder" — pass both mailbox IDs in the array. If mailboxId is also passed, it is folded into the intersection (de-duplicated). JMAP cannot express multi-mailbox membership in a single FilterCondition, so this builds a FilterOperator AND over multiple inMailbox conditions on the server.',
          },
          excludeMailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Exclude emails that are members of ANY of these mailbox IDs (a negated JMAP mailbox filter, so an email also present in an excluded mailbox is dropped). Useful for queries like "in a parent label but not its archive sub-folder". Combines cleanly with mailboxId / requiredMailboxIds.',
          },
          after: {
            type: 'string',
            description: 'Emails after this date (ISO 8601)',
          },
          before: {
            type: 'string',
            description: 'Emails before this date (ISO 8601)',
          },
          limit: {
            type: ['number', 'string'],
            description: 'Maximum results (default: 50)',
            default: 50,
          },
          ascending: {
            type: 'boolean',
            description: 'Sort oldest first instead of newest first (default: false)',
          },
          includeTrashSpam: {
            type: 'boolean',
            description: 'Include Trash and Spam when no mailbox scope is given (default: false; Trash and Spam are excluded)',
          },
        },
      },
    },
    {
      name: 'advanced_search_metadata',
      description: 'Same filter capabilities as advanced_search (single-mailbox scoping via mailboxId, multi-mailbox intersection via requiredMailboxIds, exclusion via excludeMailboxIds, plus sender / recipient / subject / free text / date / attachment / unread / pinned; Trash and Spam excluded by default for unscoped searches) but returns ONLY metadata on each match — id, threadId, mailboxIds, mailboxPaths, subject, from, to, cc, replyTo, receivedAt, hasAttachment, keywords (internal $x-* keywords removed). Does NOT return preview or any body-derived content. Use in privacy-sensitive flows where the routing decision is made from headers alone — for example, when classifying customer mail by sender / recipient / subject / thread state without ingesting body content. The free-text query still searches body content on the server side; only the result envelope comes back without body excerpts. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'Text to search for in subject/body',
          },
          from: {
            type: 'string',
            description: 'Filter by sender email',
          },
          to: {
            type: 'string',
            description: 'Filter by recipient email',
          },
          subject: {
            type: 'string',
            description: 'Filter by subject',
          },
          hasAttachment: {
            type: 'boolean',
            description: 'Filter emails with attachments',
          },
          isUnread: {
            type: 'boolean',
            description: 'Filter unread emails',
          },
          isPinned: {
            type: 'boolean',
            description: 'Filter pinned emails',
          },
          mailboxId: {
            type: 'string',
            description: 'Search within a single mailbox. For an intersection across multiple mailboxes (e.g. Inbox AND a label folder), use requiredMailboxIds instead.',
          },
          requiredMailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Require membership in ALL of these mailbox IDs (intersection / AND semantic). Use this for queries like "in Inbox AND a label folder" — pass both mailbox IDs in the array. If mailboxId is also passed, it is folded into the intersection (de-duplicated). JMAP cannot express multi-mailbox membership in a single FilterCondition, so this builds a FilterOperator AND over multiple inMailbox conditions on the server.',
          },
          excludeMailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Exclude emails that are members of ANY of these mailbox IDs (a negated JMAP mailbox filter, so an email also present in an excluded mailbox is dropped). Useful for queries like "in a parent label but not its archive sub-folder". Combines cleanly with mailboxId / requiredMailboxIds.',
          },
          after: {
            type: 'string',
            description: 'Emails after this date (ISO 8601)',
          },
          before: {
            type: 'string',
            description: 'Emails before this date (ISO 8601)',
          },
          limit: {
            type: ['number', 'string'],
            description: 'Maximum results (default: 50)',
            default: 50,
          },
          ascending: {
            type: 'boolean',
            description: 'Sort oldest first instead of newest first (default: false)',
          },
          includeTrashSpam: {
            type: 'boolean',
            description: 'Include Trash and Spam when no mailbox scope is given (default: false; Trash and Spam are excluded)',
          },
        },
      },
    },
    {
      name: 'get_thread',
      description: 'Get all emails in a conversation thread. Draft messages are excluded by default; set includeDrafts=true to include in-progress drafts in the thread.',
      inputSchema: {
        type: 'object',
        properties: {
          threadId: {
            type: 'string',
            description: 'ID of the thread/conversation',
          },
          includeDrafts: {
            type: 'boolean',
            description: 'Include draft messages in the thread (default: false, drafts excluded).',
          },
        },
        required: ['threadId'],
      },
    },
    {
      name: 'get_thread_metadata',
      description: 'Same as get_thread (enumerate every message in a conversation thread) but returns ONLY metadata on each thread message — id, threadId, subject, from, to, cc, replyTo, receivedAt, hasAttachment, keywords. Does NOT return preview or any body-derived content. Use for thread-state checks (reply-presence detection, sender enumeration, date comparison, read/flagged status) without ingesting message bodies — particularly in customer-mail least-privilege flows where the skill needs to know "did we reply, when, and from which alias" but is forbidden from reading what was said. Accepts either a thread ID or an email ID and resolves to the parent thread, mirroring get_thread.',
      inputSchema: {
        type: 'object',
        properties: {
          threadId: {
            type: 'string',
            description: 'ID of the thread/conversation (an email ID is also accepted and will be resolved to its parent thread)',
          },
          includeDrafts: {
            type: 'boolean',
            description: 'Include draft messages in the thread (default: false, drafts excluded).',
          },
        },
        required: ['threadId'],
      },
    },
    {
      name: 'get_mailbox_stats',
      description: 'Get statistics for a mailbox (unread count, total emails, etc.)',
      inputSchema: {
        type: 'object',
        properties: {
          mailboxId: {
            type: 'string',
            description: 'ID of the mailbox (optional, defaults to all mailboxes)',
          },
        },
      },
    },
    {
      name: 'get_account_summary',
      description: 'Get overall account summary with statistics',
      inputSchema: {
        type: 'object',
        properties: {},
      },
    },
  ];
}

export async function handleEmailReadTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  const client = ctx.getJmapClient();

  switch (name) {
    case 'list_mailboxes': {
      const { properties, parentId } = (args ?? {}) as any;
      const options: { properties?: string[]; parentId?: string | null } = {};
      if (Array.isArray(properties) && properties.length > 0) {
        options.properties = properties;
      }
      if (args && Object.prototype.hasOwnProperty.call(args, 'parentId')) {
        options.parentId = parentId ?? null;
      }
      const mailboxes = await client.getMailboxes(options);
      const returnedIds = new Set(mailboxes.map((mb: any) => mb.id));
      const needLayout = mailboxes.some((mb: any) =>
        !('name' in mb) || !('parentId' in mb) || (mb.parentId != null && !returnedIds.has(mb.parentId)),
      );
      const pathById = buildMailboxPathMap(needLayout ? await client.getMailboxes({ properties: ['id', 'name', 'parentId'] }) : mailboxes);
      const explicitProperties = Array.isArray(properties) && properties.length > 0;
      const withPaths = mailboxes.map((mb: any) => {
        const withPath = { ...mb, path: pathById.get(mb.id) ?? mb.name };
        if (explicitProperties) return withPath;
        const { myRights: _myRights, ...slim } = withPath;
        return slim;
      });
      return jsonResult(withPaths);
    }

    case 'get_mailbox_by_name': {
      const { path } = (args ?? {}) as any;
      if (!path || typeof path !== 'string') {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'path is required and must be a non-empty string');
      }
      const mailbox = await client.getMailboxByName(path);
      return jsonResult(mailbox);
    }

    case 'create_mailbox': {
      const { name: mailboxName, parentId } = (args ?? {}) as any;
      if (!mailboxName || typeof mailboxName !== 'string') {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'name is required and must be a non-empty string');
      }
      if (mailboxName.includes('/')) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'name must not contain "/" — pass a leaf name and use parentId to nest');
      }
      const newId = await client.createMailbox(mailboxName, parentId ?? null);
      return jsonResult({ id: newId, name: mailboxName, parentId: parentId ?? null });
    }

    case 'list_emails': {
      const { mailboxId, limit, ascending, includeTrashSpam } = args as any;
      const validLimit = Math.min(Math.max(Number(limit) || 20, 1), 100);
      const result = await client.getEmails(
        mailboxId,
        validLimit,
        coerceStrictBool(ascending, 'ascending') ?? false,
        coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
      );
      return textResult(formatQueryResult(result));
    }

    case 'list_emails_metadata': {
      const { mailboxId, limit, ascending, includeTrashSpam } = (args ?? {}) as any;
      const validLimit = Math.min(Math.max(Number(limit) || 20, 1), 100);
      const result = await client.getEmailsMetadata(
        mailboxId,
        validLimit,
        coerceStrictBool(ascending, 'ascending') ?? false,
        coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
      );
      return textResult(formatQueryResult(result));
    }

    case 'get_email': {
      const { emailId, includeHtml } = args as any;
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      const email = await client.getEmailById(emailId, {
        includeHtml: coerceStrictBool(includeHtml, 'includeHtml') ?? false,
      });
      return jsonResult(email);
    }

    case 'get_email_metadata': {
      const { emailId } = (args ?? {}) as any;
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      const email = await client.getEmailMetadata(emailId);
      return jsonResult(email);
    }

    case 'search_emails': {
      const { query, limit, ascending, excludeDrafts, includeTrashSpam } = args as any;
      if (!query) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'query is required');
      }
      const validLimit = Math.min(Math.max(Number(limit) || 20, 1), 100);
      const result = await client.searchEmails(
        query,
        validLimit,
        coerceStrictBool(ascending, 'ascending') ?? false,
        coerceStrictBool(excludeDrafts, 'excludeDrafts') ?? false,
        coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
      );
      return textResult(formatQueryResult(result));
    }

    case 'search_emails_metadata': {
      const { query, limit, ascending, includeTrashSpam } = (args ?? {}) as any;
      if (!query) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'query is required');
      }
      const validLimit = Math.min(Math.max(Number(limit) || 20, 1), 100);
      const result = await client.searchEmailsMetadata(
        query,
        validLimit,
        coerceStrictBool(ascending, 'ascending') ?? false,
        coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
      );
      return textResult(formatQueryResult(result));
    }

    case 'get_recent_emails': {
      const { limit, mailboxName = null, ascending, includeTrashSpam } = args as any;
      const result = await client.getRecentEmails(
        clampLimit(limit, 10, 50),
        mailboxName,
        coerceStrictBool(ascending, 'ascending') ?? false,
        coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
      );
      return textResult(formatQueryResult(result));
    }

    case 'get_email_attachments': {
      const { emailId } = args as any;
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      const attachments = await client.getEmailAttachments(emailId);
      return jsonResult(attachments);
    }

    case 'download_attachment': {
      const { emailId, attachmentId, savePath } = args as any;
      if (!emailId || !attachmentId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId and attachmentId are required');
      }
      if (savePath && savePathExists(savePath)) {
        requireConfirmation(args?.confirm, 'overwrite an existing local file');
      }
      try {
        if (savePath) {
          const result = await client.downloadAttachmentToFile(emailId, attachmentId, savePath, getDownloadDir());
          return textResult(`Saved to: ${result.savedPath} (${result.bytesWritten} bytes)`);
        }
        const downloadUrl = await client.downloadAttachment(emailId, attachmentId);
        return textResult(`Download URL: ${downloadUrl}`);
      } catch (error) {
        // Let path validation errors through so users see why their savePath was rejected.
        // Redact defensively — the message echoes a caller-influenced path, and a future
        // upstream error merely containing "Save path" would otherwise pass through raw.
        if (error instanceof Error && (error.message.includes('Save path') || error.message.includes('null bytes'))) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, redactBearerTokens(error.message));
        }
        // Sanitize other errors to avoid leaking attachment metadata
        throw new ProtocolError(
          ProtocolErrorCode.InternalError,
          'Attachment download failed. Verify emailId and attachmentId and try again.'
        );
      }
    }

    case 'save_attachment_to_webdav': {
      const { emailId, attachmentId, remotePath, overwrite, createParents } = args as any;
      if (!emailId || !attachmentId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId and attachmentId are required');
      }
      if (!remotePath) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'remotePath is required');
      }
      const overwriteFlag = coerceStrictBool(overwrite, 'overwrite') ?? false;
      if (overwriteFlag) {
        requireConfirmation(args?.confirm, 'overwrite the remote WebDAV file');
      }
      const dav = ctx.getWebDAVClient();
      if (!dav) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'WebDAV storage not configured. Set FASTMAIL_WEBDAV_URL, FASTMAIL_WEBDAV_USERNAME, and FASTMAIL_WEBDAV_PASSWORD (for Fastmail Files use https://myfiles.fastmail.com/ with a Files-scoped app password).');
      }
      const { buffer, type, name: attachmentName } = await client.fetchAttachmentBuffer(emailId, attachmentId);
      const result = await dav.uploadBuffer(buffer, remotePath, {
        contentType: type,
        overwrite: overwriteFlag,
        createParents: coerceStrictBool(createParents, 'createParents') ?? true,
      });
      return textResult(redactBearerTokens(JSON.stringify({ ...result, attachmentName }, null, 2)));
    }

    case 'advanced_search': {
      const { query, from, to, subject, hasAttachment, isUnread, isPinned, mailboxId, requiredMailboxIds, excludeMailboxIds, after, before, limit, ascending, includeTrashSpam } = args as any;
      const validLimit = Math.min(Math.max(Number(limit) || 50, 1), 100);
      const result = await client.advancedSearch({
        query, from, to, subject,
        hasAttachment: coerceStrictBool(hasAttachment, 'hasAttachment'),
        isUnread: coerceStrictBool(isUnread, 'isUnread'),
        isPinned: coerceStrictBool(isPinned, 'isPinned'),
        mailboxId,
        requiredMailboxIds: coerceStringArray(requiredMailboxIds),
        excludeMailboxIds: coerceStringArray(excludeMailboxIds),
        after, before, limit: validLimit,
        ascending: coerceStrictBool(ascending, 'ascending') ?? false,
        includeTrashSpam: coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
      });
      return textResult(formatQueryResult(result));
    }

    case 'advanced_search_metadata': {
      const { query, from, to, subject, hasAttachment, isUnread, isPinned, mailboxId, requiredMailboxIds, excludeMailboxIds, after, before, limit, ascending, includeTrashSpam } = (args ?? {}) as any;
      const validLimit = Math.min(Math.max(Number(limit) || 50, 1), 100);
      const result = await client.advancedSearchMetadata({
        query, from, to, subject,
        hasAttachment: coerceStrictBool(hasAttachment, 'hasAttachment'),
        isUnread: coerceStrictBool(isUnread, 'isUnread'),
        isPinned: coerceStrictBool(isPinned, 'isPinned'),
        mailboxId,
        requiredMailboxIds: coerceStringArray(requiredMailboxIds),
        excludeMailboxIds: coerceStringArray(excludeMailboxIds),
        after, before, limit: validLimit,
        ascending: coerceStrictBool(ascending, 'ascending') ?? false,
        includeTrashSpam: coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
      });
      return textResult(formatQueryResult(result));
    }

    case 'get_thread': {
      const { threadId, includeDrafts } = args as any;
      if (!threadId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'threadId is required');
      }
      try {
        const thread = await client.getThread(threadId, coerceStrictBool(includeDrafts, 'includeDrafts') ?? false);
        return jsonResult(thread);
      } catch (error) {
        // Provide helpful error information
        throw new ProtocolError(ProtocolErrorCode.InternalError, `Thread access failed: ${redactBearerTokens(error instanceof Error ? error.message : String(error))}`);
      }
    }

    case 'get_thread_metadata': {
      const { threadId, includeDrafts } = (args ?? {}) as any;
      if (!threadId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'threadId is required');
      }
      try {
        const thread = await client.getThreadMetadata(threadId, coerceStrictBool(includeDrafts, 'includeDrafts') ?? false);
        return jsonResult(thread);
      } catch (error) {
        throw new ProtocolError(ProtocolErrorCode.InternalError, `Thread access failed: ${redactBearerTokens(error instanceof Error ? error.message : String(error))}`);
      }
    }

    case 'get_mailbox_stats': {
      const { mailboxId } = args as any;
      const stats = await client.getMailboxStats(mailboxId);
      return jsonResult(stats);
    }

    case 'get_account_summary': {
      const summary = await client.getAccountSummary();
      return jsonResult(summary);
    }

    default:
      return null;
  }
}
