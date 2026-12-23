#!/usr/bin/env node
import { StdioServerTransport } from '@modelcontextprotocol/server/stdio';
import { Server, ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { FastmailAuth, FastmailConfig } from './auth.js';
import { JmapClient, QueryResult, PostSendCleanupError } from './jmap-client.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { CalDAVCalendarClient } from './caldav-client.js';
import { WebDAVFilesClient, filesAvailabilitySection } from './webdav-files-client.js';
import { validateHttpsUrl } from './url-validation.js';
import { autoSignatureEnabled } from './signature.js';
import { coerceRecipients, coerceStringArray, coerceStrictBool, redactBearerTokens, registerSecret } from './coerce.js';
import { resolveReplyRecipients, shouldSendReply } from './reply.js';
import { formatPostSendCleanupWarning } from './error-format.js';
import { confirmationRequired, requireConfirmation } from './confirm.js';
import { applyToolPolicy } from './tool-policy.js';
import { buildMailboxPathMap } from './email-format.js';
import { pathToFileURL } from 'node:url';
import { lstatSync, realpathSync } from 'node:fs';

export const SERVER_VERSION = '1.17.2';

export const server = new Server(
  {
    name: 'fastmail-mcp',
    version: SERVER_VERSION,
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

let jmapClient: JmapClient | null = null;
let contactsCalendarClient: ContactsCalendarClient | null = null;
let caldavClient: CalDAVCalendarClient | null = null;

function findEnvValue(keys: string[]): { value?: string; key?: string; wasPlaceholder: boolean } {
  const isPlaceholder = (val: string) => /\$\{[^}]+\}/.test(val.trim());
  for (const key of keys) {
    const raw = process.env[key];
    if (typeof raw === 'string' && raw.trim().length > 0) {
      if (isPlaceholder(raw)) {
        return { value: undefined, key, wasPlaceholder: true };
      }
      return { value: raw.trim(), key, wasPlaceholder: false };
    }
  }
  return { value: undefined, key: undefined, wasPlaceholder: false };
}


function getAuthConfig(): FastmailConfig {
  const tokenInfo = findEnvValue([
    'FASTMAIL_API_TOKEN',
    'USER_CONFIG_FASTMAIL_API_TOKEN',
    'USER_CONFIG_fastmail_api_token',
    'fastmail_api_token',
  ]);
  const apiToken = tokenInfo.value;
  if (!apiToken) {
    throw new ProtocolError(
      ProtocolErrorCode.InvalidRequest,
      'FASTMAIL_API_TOKEN environment variable is required'
    );
  }
  // Register for value-based redaction so an exact token occurrence in any
  // error string is scrubbed even if it doesn't match the token-shape pattern.
  registerSecret(apiToken);

  const baseInfo = findEnvValue([
    'FASTMAIL_BASE_URL',
    'USER_CONFIG_FASTMAIL_BASE_URL',
    'USER_CONFIG_fastmail_base_url',
    'fastmail_base_url',
  ]);

  // Opt-in for self-hosted JMAP servers. Required to use any base URL outside
  // the api.fastmail.com / www.fastmailusercontent.com allowlist (which already
  // covers Fastmail's regional hosts, e.g. phl.api.fastmail.com).
  const unsafeInfo = findEnvValue([
    'FASTMAIL_ALLOW_UNSAFE_BASE_URL',
  ]);
  const allowUnsafeBaseUrl = unsafeInfo.value === 'true' || unsafeInfo.value === '1';

  return { apiToken, baseUrl: baseInfo.value, allowUnsafeBaseUrl };
}

function initializeClient(): JmapClient {
  if (jmapClient) {
    return jmapClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  jmapClient = new JmapClient(auth);
  return jmapClient;
}

function initializeContactsCalendarClient(): ContactsCalendarClient {
  if (contactsCalendarClient) {
    return contactsCalendarClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  contactsCalendarClient = new ContactsCalendarClient(auth);
  return contactsCalendarClient;
}

function initializeCalDAVClient(): CalDAVCalendarClient | null {
  if (caldavClient) return caldavClient;

  const username = findEnvValue([
    'FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_fastmail_caldav_username',
    'fastmail_caldav_username',
  ]).value;
  const password = findEnvValue([
    'FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_fastmail_caldav_password',
    'fastmail_caldav_password',
  ]).value;

  if (!username || !password) return null;

  // Register the CalDAV password (and username) for value-based redaction —
  // Basic-auth credentials aren't covered by the token-shape patterns.
  registerSecret(password);
  registerSecret(username);

  caldavClient = new CalDAVCalendarClient({ username, password });
  return caldavClient;
}

let webdavClient: WebDAVFilesClient | null = null;

function initializeWebDAVClient(): WebDAVFilesClient | null {
  if (webdavClient) return webdavClient;

  const baseUrl = findEnvValue([
    'FASTMAIL_WEBDAV_URL',
    'USER_CONFIG_FASTMAIL_WEBDAV_URL',
    'USER_CONFIG_fastmail_webdav_url',
    'fastmail_webdav_url',
  ]).value;
  const username = findEnvValue([
    'FASTMAIL_WEBDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_WEBDAV_USERNAME',
    'USER_CONFIG_fastmail_webdav_username',
    'fastmail_webdav_username',
  ]).value;
  const password = findEnvValue([
    'FASTMAIL_WEBDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_WEBDAV_PASSWORD',
    'USER_CONFIG_fastmail_webdav_password',
    'fastmail_webdav_password',
  ]).value;

  if (!baseUrl || !username || !password) return null;

  // The base URL is server config, never a tool argument — tools may only
  // supply relative paths beneath it. HTTPS-only, no embedded credentials.
  validateHttpsUrl(baseUrl, 'FASTMAIL_WEBDAV_URL');
  registerSecret(password);
  registerSecret(username);

  webdavClient = new WebDAVFilesClient({ baseUrl, username, password });
  return webdavClient;
}

// Development/testing-only tools (currently test_bulk_operations) are hidden
// from tools/list and availability unless explicitly enabled.
function testToolsEnabled(): boolean {
  const raw = process.env.FASTMAIL_ENABLE_TEST_TOOLS;
  if (typeof raw !== 'string') return false;
  return ['1', 'true', 'yes', 'on'].includes(raw.trim().toLowerCase());
}

function getDownloadDir(): string | undefined {
  return findEnvValue([
    'FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_fastmail_download_dir',
    'fastmail_download_dir',
  ]).value;
}

// Best-effort preflight for the confirmation gate: does savePath name an
// existing entry inside the download directory? Errors here (invalid path,
// missing file) are left for the real download path to report.
function savePathExists(savePath: unknown): boolean {
  if (typeof savePath !== 'string' || !savePath) return false;
  try {
    const target = JmapClient.validateSavePath(savePath, getDownloadDir());
    lstatSync(target);
    return true;
  } catch {
    return false;
  }
}

// Clamp a caller-supplied limit into [1, max], tolerating string and NaN input
// (a lenient client may send "20", and a bare Number("abc") would yield NaN →
// an unbounded/negative JMAP query).
function clampLimit(value: unknown, fallback: number, max: number): number {
  return Math.min(Math.max(Number(value) || fallback, 1), max);
}

// When the JMAP server reports a total match count (calculateTotal: true), wrap
// the items in a { total, items } envelope so callers can tell a truncated page
// from a complete result. Without a total the bare array is returned unchanged,
// keeping output byte-identical for paths that never had one (CalDAV, contacts
// fallback).
function formatQueryResult(result: QueryResult): string {
  const { items, total, notes } = result;
  if (total != null || (notes && notes.length > 0)) {
    return JSON.stringify({ ...(total != null && { total }), items, ...(notes?.length && { notes }) }, null, 2);
  }
  return JSON.stringify(items, null, 2);
}

function buildToolDefinitions(): any[] {
  const signaturesEnabled = autoSignatureEnabled();
  const signatureNote = signaturesEnabled
    ? ' Automatic signatures are enabled (FASTMAIL_AUTO_SIGNATURE). The sending identity\'s configured signature is appended only if nonblank for the body part\'s format. Avoid duplicate sign-offs in signed parts.'
    : ' Automatic signatures are disabled (FASTMAIL_AUTO_SIGNATURE).';
  const editSignatureNote = signaturesEnabled
    ? ' Only replaced body parts are signed. When changing the sender, replace every existing body part to avoid retaining old signatures.'
    : '';
  const confirmRequired = confirmationRequired();
  const tools = [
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
        name: 'send_email',
        description: 'Send an email. An owned Masked Email from address (not pending or deleted) without a matching sending identity creates a persistent sending identity before submission; existing identities are rechecked against the mask state.' + signatureNote,
        inputSchema: {
          type: 'object',
          properties: {
            to: {
              oneOf: [
                { type: 'array', items: { type: 'string' } },
                { type: 'string' },
              ],
              description: 'Recipient email addresses (array of strings, or a comma-separated string)',
            },
            cc: {
              type: 'array',
              items: { type: 'string' },
              description: 'CC email addresses (optional)',
            },
            bcc: {
              type: 'array',
              items: { type: 'string' },
              description: 'BCC email addresses (optional)',
            },
            from: {
              type: 'string',
              description: 'Verified identity or owned Masked Email address that is not pending or deleted (optional, defaults to account primary email)',
            },
            mailboxId: {
              type: 'string',
              description: 'Mailbox ID to save the email to (optional, defaults to Drafts folder)',
            },
            subject: {
              type: 'string',
              description: 'Email subject',
            },
            textBody: {
              type: 'string',
              description: 'Plain text body (optional)',
            },
            htmlBody: {
              type: 'string',
              description: 'HTML body (optional)',
            },
            inReplyTo: {
              type: 'array',
              items: { type: 'string' },
              description: 'Message-ID(s) of the email being replied to (optional, for threading)',
            },
            references: {
              type: 'array',
              items: { type: 'string' },
              description: 'Full reference chain of Message-IDs (optional, for threading)',
            },
            replyTo: {
              type: 'array',
              items: { type: 'string' },
              description: 'Reply-To email addresses (replies go here instead of to the sender)',
            },
            attachments: {
              type: 'array',
              description: 'Files to attach. Each entry must use EXACTLY ONE source: localPath (a file inside the configured download directory), emailId + attachmentId (re-attach an attachment from an existing email — no bytes are copied), or blobId (an already-uploaded JMAP blob). Optional name/type override the inferred filename and MIME type.',
              items: {
                type: 'object',
                properties: {
                  localPath: { type: 'string', description: 'Path to a file within FASTMAIL_DOWNLOAD_DIR (relative paths resolve against it)' },
                  emailId: { type: 'string', description: 'Source email ID (use with attachmentId)' },
                  attachmentId: { type: 'string', description: 'Attachment partId, blobId, or zero-based index within the source email' },
                  blobId: { type: 'string', description: 'An existing blob ID in this account' },
                  name: { type: 'string', description: 'Override the attachment filename' },
                  type: { type: 'string', description: 'Override the MIME type' },
                },
              },
            },
          },
          required: ['to', 'subject'],
        },
      },
      {
        name: 'reply_email',
        description: 'Reply to an existing email with proper threading headers (In-Reply-To, References). Automatically fetches the original email to build the reply chain. By default sends immediately; set send=false to save as a draft instead. Sending from an owned Masked Email (not pending or deleted) may create a persistent sending identity; saving a draft does not.' + signatureNote,
        inputSchema: {
          type: 'object',
          properties: {
            originalEmailId: {
              type: 'string',
              description: 'ID of the email to reply to',
            },
            to: {
              type: 'array',
              items: { type: 'string' },
              description: 'Recipient email addresses (optional, defaults to the original Reply-To, then sender)',
            },
            cc: {
              type: 'array',
              items: { type: 'string' },
              description: 'CC email addresses (optional)',
            },
            bcc: {
              type: 'array',
              items: { type: 'string' },
              description: 'BCC email addresses (optional)',
            },
            from: {
              type: 'string',
              description: 'Verified identity or owned Masked Email address that is not pending or deleted (optional, defaults to account primary email)',
            },
            textBody: {
              type: 'string',
              description: 'Plain text body (optional)',
            },
            htmlBody: {
              type: 'string',
              description: 'HTML body (optional)',
            },
            send: {
              type: ['boolean', 'string'],
              description: 'Whether to send the reply immediately (default: true). Set to false to save as draft instead.',
            },
            replyTo: {
              type: 'array',
              items: { type: 'string' },
              description: 'Reply-To email addresses (replies go here instead of to the sender)',
            },
            attachments: {
              type: 'array',
              description: 'Files to attach. Each entry must use EXACTLY ONE source: localPath (a file inside the configured download directory), emailId + attachmentId (re-attach an attachment from an existing email — no bytes are copied), or blobId (an already-uploaded JMAP blob). Optional name/type override the inferred filename and MIME type.',
              items: {
                type: 'object',
                properties: {
                  localPath: { type: 'string', description: 'Path to a file within FASTMAIL_DOWNLOAD_DIR (relative paths resolve against it)' },
                  emailId: { type: 'string', description: 'Source email ID (use with attachmentId)' },
                  attachmentId: { type: 'string', description: 'Attachment partId, blobId, or zero-based index within the source email' },
                  blobId: { type: 'string', description: 'An existing blob ID in this account' },
                  name: { type: 'string', description: 'Override the attachment filename' },
                  type: { type: 'string', description: 'Override the MIME type' },
                },
              },
            },
          },
          required: ['originalEmailId'],
        },
      },
      {
        name: 'create_draft',
        description: 'Create an email draft without sending it. Supports threading headers for replies. IMPORTANT: each call creates a new draft — do not call twice for the same message.' + signatureNote,
        inputSchema: {
          type: 'object',
          properties: {
            to: {
              type: 'array',
              items: { type: 'string' },
              description: 'Recipient email addresses (optional)',
            },
            cc: {
              type: 'array',
              items: { type: 'string' },
              description: 'CC email addresses (optional)',
            },
            bcc: {
              type: 'array',
              items: { type: 'string' },
              description: 'BCC email addresses (optional)',
            },
            from: {
              type: 'string',
              description: 'Verified identity or owned Masked Email address that is not pending or deleted (optional, defaults to account primary email)',
            },
            mailboxId: {
              type: 'string',
              description: 'Mailbox ID to save the draft to (optional, defaults to Drafts folder)',
            },
            subject: {
              type: 'string',
              description: 'Email subject (optional)',
            },
            textBody: {
              type: 'string',
              description: 'Plain text body (optional)',
            },
            htmlBody: {
              type: 'string',
              description: 'HTML body (optional)',
            },
            inReplyTo: {
              type: 'array',
              items: { type: 'string' },
              description: 'Message-IDs to reply to (optional, for threading)',
            },
            references: {
              type: 'array',
              items: { type: 'string' },
              description: 'Message-IDs for References header (optional, for threading)',
            },
            replyTo: {
              type: 'array',
              items: { type: 'string' },
              description: 'Reply-To email addresses (replies go here instead of to the sender)',
            },
            attachments: {
              type: 'array',
              description: 'Files to attach. Each entry must use EXACTLY ONE source: localPath (a file inside the configured download directory), emailId + attachmentId (re-attach an attachment from an existing email — no bytes are copied), or blobId (an already-uploaded JMAP blob). Optional name/type override the inferred filename and MIME type.',
              items: {
                type: 'object',
                properties: {
                  localPath: { type: 'string', description: 'Path to a file within FASTMAIL_DOWNLOAD_DIR (relative paths resolve against it)' },
                  emailId: { type: 'string', description: 'Source email ID (use with attachmentId)' },
                  attachmentId: { type: 'string', description: 'Attachment partId, blobId, or zero-based index within the source email' },
                  blobId: { type: 'string', description: 'An existing blob ID in this account' },
                  name: { type: 'string', description: 'Override the attachment filename' },
                  type: { type: 'string', description: 'Override the MIME type' },
                },
              },
            },
          },
        },
      },
      {
        name: 'edit_draft',
        description: 'Edit an existing draft email by saving a replacement before deleting the original. Only fields you provide will be changed; existing keywords, attachments, and untouched multi-part bodies are preserved (edits that cannot faithfully rebuild a body are rejected before writing). Concurrent changes can leave both drafts. If cleanup fails, the error includes the saved replacement ID: inspect both drafts instead of automatically repeating the edit.' + signatureNote + editSignatureNote,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'The ID of the draft email to edit',
            },
            to: {
              type: 'array',
              items: { type: 'string' },
              description: 'Updated recipient email addresses (optional, keeps existing if omitted)',
            },
            cc: {
              type: 'array',
              items: { type: 'string' },
              description: 'Updated CC email addresses (optional)',
            },
            bcc: {
              type: 'array',
              items: { type: 'string' },
              description: 'Updated BCC email addresses (optional)',
            },
            from: {
              type: 'string',
              description: 'Updated verified identity or owned Masked Email address that is not pending or deleted (optional)',
            },
            subject: {
              type: 'string',
              description: 'Updated email subject (optional)',
            },
            textBody: {
              type: 'string',
              description: 'Updated plain text body (optional)',
            },
            htmlBody: {
              type: 'string',
              description: 'Updated HTML body (optional)',
            },
            replyTo: {
              type: 'array',
              items: { type: 'string' },
              description: 'Reply-To email addresses (replies go here instead of to the sender)',
            },
            attachments: {
              type: 'array',
              description: 'Files to attach. Each entry must use EXACTLY ONE source: localPath (a file inside the configured download directory), emailId + attachmentId (re-attach an attachment from an existing email — no bytes are copied), or blobId (an already-uploaded JMAP blob). Optional name/type override the inferred filename and MIME type.',
              items: {
                type: 'object',
                properties: {
                  localPath: { type: 'string', description: 'Path to a file within FASTMAIL_DOWNLOAD_DIR (relative paths resolve against it)' },
                  emailId: { type: 'string', description: 'Source email ID (use with attachmentId)' },
                  attachmentId: { type: 'string', description: 'Attachment partId, blobId, or zero-based index within the source email' },
                  blobId: { type: 'string', description: 'An existing blob ID in this account' },
                  name: { type: 'string', description: 'Override the attachment filename' },
                  type: { type: 'string', description: 'Override the MIME type' },
                },
              },
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'send_draft',
        description: 'Send an existing draft email. The draft must have recipients (to/cc/bcc) and a from address. An owned Masked Email from address (not pending or deleted) without a matching sending identity creates a persistent sending identity before submission; existing identities are rechecked against the mask state. After sending, the email is moved to the Sent folder and the draft keyword is removed. If that cleanup cannot be confirmed, the tool returns a warning with the message ID — do not resend it.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'The ID of the draft email to send',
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
        name: 'list_contacts',
        description: 'List contacts from the address book. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
        inputSchema: {
          type: 'object',
          properties: {
            limit: {
              type: 'number',
              description: 'Maximum number of contacts to return (default: 50)',
              default: 50,
            },
          },
        },
      },
      {
        name: 'get_contact',
        description: 'Get a specific contact by ID',
        inputSchema: {
          type: 'object',
          properties: {
            contactId: {
              type: 'string',
              description: 'ID of the contact to retrieve',
            },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'search_contacts',
        description: 'Search contacts by name or email. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
        inputSchema: {
          type: 'object',
          properties: {
            query: {
              type: 'string',
              description: 'Search query string',
            },
            limit: {
              type: 'number',
              description: 'Maximum number of results (default: 20)',
              default: 20,
            },
          },
          required: ['query'],
        },
      },
      {
        name: 'create_contact',
        description: 'Create a new contact in the address book. Requires a name or at least one email address. Requires an API token with read-write contacts scope.',
        inputSchema: {
          type: 'object',
          properties: {
            name: {
              type: 'object',
              description: 'Structured name; provide full and/or given/surname',
              properties: {
                given: { type: 'string' },
                surname: { type: 'string' },
                full: { type: 'string', description: 'Full display name' },
              },
            },
            emails: {
              type: 'array',
              description: 'Email addresses (replaces ALL existing emails on update; [] clears)',
              items: {
                type: 'object',
                properties: {
                  address: { type: 'string' },
                  label: { type: 'string', description: 'Optional label, e.g. work / home' },
                },
                required: ['address'],
              },
            },
            phones: {
              type: 'array',
              description: 'Phone numbers (replaces ALL existing phones on update)',
              items: {
                type: 'object',
                properties: {
                  number: { type: 'string' },
                  label: { type: 'string' },
                },
                required: ['number'],
              },
            },
            addresses: {
              type: 'array',
              description: 'Postal addresses as free-form text (replaces ALL existing on update)',
              items: {
                type: 'object',
                properties: {
                  full: { type: 'string', description: 'Full address as one string' },
                  label: { type: 'string' },
                },
                required: ['full'],
              },
            },
            notes: { type: 'string', description: 'Free-form note (replaces the existing note on update)' },
            addressBookId: { type: 'string', description: 'Target address book id (default book when omitted)' },
          },
        },
      },
      {
        name: 'update_contact',
        description: 'Update an existing contact. Each provided field WHOLLY REPLACES the stored value (e.g. emails: [] removes all emails) — unspecified fields are left untouched. Requires read-write contacts scope.',
        inputSchema: {
          type: 'object',
          properties: {
            contactId: { type: 'string', description: 'ID of the contact to update' },
            name: {
              type: 'object',
              description: 'Structured name; provide full and/or given/surname',
              properties: {
                given: { type: 'string' },
                surname: { type: 'string' },
                full: { type: 'string', description: 'Full display name' },
              },
            },
            emails: {
              type: 'array',
              description: 'Email addresses (replaces ALL existing emails on update; [] clears)',
              items: {
                type: 'object',
                properties: {
                  address: { type: 'string' },
                  label: { type: 'string', description: 'Optional label, e.g. work / home' },
                },
                required: ['address'],
              },
            },
            phones: {
              type: 'array',
              description: 'Phone numbers (replaces ALL existing phones on update; [] clears)',
              items: {
                type: 'object',
                properties: {
                  number: { type: 'string' },
                  label: { type: 'string' },
                },
                required: ['number'],
              },
            },
            addresses: {
              type: 'array',
              description: 'Postal addresses as free-form text (replaces ALL existing on update; [] clears)',
              items: {
                type: 'object',
                properties: {
                  full: { type: 'string', description: 'Full address as one string' },
                  label: { type: 'string' },
                },
                required: ['full'],
              },
            },
            notes: { type: 'string', description: 'Free-form note (replaces the existing note on update; empty string clears)' },
            expectState: { type: 'string', description: 'Optional JMAP state precondition (ifInState); update fails with stateMismatch if contacts changed since this state' },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'delete_contact',
        description: 'Permanently delete a contact from the address book. This cannot be undone. Requires read-write contacts scope.',
        inputSchema: {
          type: 'object',
          properties: {
            contactId: { type: 'string', description: 'ID of the contact to delete' },
            expectState: { type: 'string', description: 'Optional JMAP state precondition (ifInState)' },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'list_calendars',
        description: 'List all calendars',
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'list_calendar_events',
        description: 'List events from a calendar. Supply both startDate and endDate to expand recurring series into dated occurrences (including exceptions). With either bound missing, results remain series-level. Occurrences share the series id/url; recurrenceId identifies the original occurrence time, not a separate editable event.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: 'ID of the calendar (optional, defaults to all calendars)',
            },
            startDate: {
              type: 'string',
              description: 'Filter events starting from this date (ISO 8601, e.g. 2026-03-23T00:00:00Z)',
            },
            endDate: {
              type: 'string',
              description: 'Filter events ending before this date (ISO 8601, e.g. 2026-03-30T00:00:00Z)',
            },
            limit: {
              type: 'number',
              description: 'Maximum number of events to return (default: 50)',
              default: 50,
            },
          },
        },
      },
      {
        name: 'get_calendar_event',
        description: 'Get a specific calendar event by ID. Returns organizer and participants when available.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to retrieve',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'create_calendar_event',
        description: 'Create a new calendar event. Supports date-only (e.g. 2026-04-01) for all-day events. DTEND is exclusive per RFC 5545 — a one-day event on April 1 needs end: 2026-04-02.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: 'ID of the calendar to create the event in',
            },
            title: {
              type: 'string',
              description: 'Event title',
            },
            description: {
              type: 'string',
              description: 'Event description (optional)',
            },
            start: {
              type: 'string',
              description: 'Start time in ISO 8601 format (e.g. 2026-04-07T14:00:00Z) or date-only for all-day events (e.g. 2026-04-07)',
            },
            end: {
              type: 'string',
              description: 'End time in ISO 8601 format. For all-day events, DTEND is exclusive — a one-day event on April 1 requires end: 2026-04-02',
            },
            location: {
              type: 'string',
              description: 'Event location (optional)',
            },
            transparency: {
              type: 'string',
              enum: ['OPAQUE', 'TRANSPARENT'],
              description: 'Busy-time transparency (TRANSP, optional). OPAQUE blocks free/busy time, TRANSPARENT does not. Omitted means server default (OPAQUE).',
            },
            timeZone: {
              type: 'string',
              description: 'IANA time zone for start/end (optional, e.g. Europe/London). start/end must then be local times without Z/offset (e.g. 2026-04-07T09:00:00); the event stays at that wall-clock time across DST. Ignored for date-only events.',
            },
            participants: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  email: { type: 'string', description: 'Participant email address' },
                  name: { type: 'string', description: 'Participant display name (optional)' }
                },
                required: ['email'],
              },
              description: 'Event participants (optional). Automatically adds ORGANIZER from CalDAV username.',
            },
          },
          required: ['calendarId', 'title', 'start', 'end'],
        },
      },
      {
        name: 'update_calendar_event',
        description: 'Update an existing calendar event. Preserves all existing data (attendees, reminders, recurrence rules, etc.) not being changed. Omit a field to leave it unchanged; passing an empty/whitespace string for title, description, or location is rejected (use clearFields to delete description/location). Floating times preserve the original timezone; explicit UTC/offset times convert to UTC. WARNING: providing participants replaces ALL existing attendee data (acceptance status, roles, etc.). participants: [] removes all attendees.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to update',
            },
            title: {
              type: 'string',
              description: 'New event title',
            },
            description: {
              type: 'string',
              description: 'New event description',
            },
            start: {
              type: 'string',
              description: 'New start time in ISO 8601 format. Floating times (no Z/offset) preserve original timezone',
            },
            end: {
              type: 'string',
              description: 'New end time in ISO 8601 format. DTEND is exclusive per RFC 5545',
            },
            location: {
              type: 'string',
              description: 'New event location',
            },
            transparency: {
              type: 'string',
              enum: ['OPAQUE', 'TRANSPARENT'],
              description: 'New busy-time transparency (TRANSP). OPAQUE blocks free/busy time, TRANSPARENT does not.',
            },
            timeZone: {
              type: 'string',
              description: 'IANA time zone (e.g. Europe/London) for the start/end given in this call; requires start and/or end as local times without Z/offset. Does not re-tag times you do not pass.',
            },
            participants: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  email: { type: 'string', description: 'Participant email address' },
                  name: { type: 'string', description: 'Participant display name (optional)' }
                },
                required: ['email'],
              },
              description: 'Replaces ALL existing attendees. Empty array removes all attendees. Omit to preserve existing attendees.',
            },
            clearFields: {
              type: 'array',
              items: { type: 'string', enum: ['description', 'location', 'transparency'] },
              description: 'Property names to delete from the event. Allowed: description, location, transparency. Cannot also pass the same field as a value.',
            },
            confirmRecurring: {
              type: 'boolean',
              description: 'Required when changing start/end on a recurring event with exceptions. Acknowledges that orphaned exception overrides will be removed.',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'delete_calendar_event',
        description: 'Delete a calendar event by UID or exact object URL. Ambiguous UIDs that exist in multiple calendars are rejected — pass the exact event URL to choose one. Deleting a recurring event removes the entire series and requires confirmRecurring: true.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'UID of the event, or its exact calendar object URL when the UID is ambiguous',
            },
            confirmRecurring: {
              type: 'boolean',
              description: 'Required to delete a recurring event; acknowledges that the entire series will be removed',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'list_identities',
        description: 'List sending identities (email addresses that can be used for sending)',
        inputSchema: {
          type: 'object',
          properties: {},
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
        name: 'mark_email_read',
        description: 'Mark an email as read or unread',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to mark',
            },
            read: {
              type: 'boolean',
              description: 'true to mark as read, false to mark as unread',
              default: true,
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'pin_email',
        description: 'Pin or unpin an email',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to pin/unpin',
            },
            pinned: {
              type: 'boolean',
              description: 'true to pin, false to unpin',
              default: true,
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'delete_email',
        description: 'Delete an email (move to trash)',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to delete',
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'move_email',
        description: 'Move an email to a different mailbox',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to move',
            },
            targetMailboxId: {
              type: 'string',
              description: 'ID of the target mailbox',
            },
          },
          required: ['emailId', 'targetMailboxId'],
        },
      },
      {
        name: 'archive_email',
        description: 'Archive an email — move it to the target mailbox AND mark it as read in a single atomic JMAP operation. Equivalent to calling move_email followed by mark_email_read, but in one MCP call and one Email/set patch (the move and the read flag land together or not at all). For trashing an email, use delete_email instead — that follows a different convention and does not auto-mark-read.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to archive',
            },
            targetMailboxId: {
              type: 'string',
              description: 'ID of the destination mailbox',
            },
          },
          required: ['emailId', 'targetMailboxId'],
        },
      },
      {
        name: 'add_labels',
        description: 'Add labels (mailboxes) to an email without removing existing ones',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to add labels to',
            },
            mailboxIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of mailbox IDs to add as labels',
            },
          },
          required: ['emailId', 'mailboxIds'],
        },
      },
      {
        name: 'remove_labels',
        description: 'Remove specific labels (mailboxes) from an email',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to remove labels from',
            },
            mailboxIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of mailbox IDs to remove as labels',
            },
          },
          required: ['emailId', 'mailboxIds'],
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
      {
        name: 'bulk_mark_read',
        description: 'Mark multiple emails as read/unread',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of email IDs to mark',
            },
            read: {
              type: 'boolean',
              description: 'true to mark as read, false as unread',
              default: true,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_pin',
        description: 'Pin or unpin multiple emails',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of email IDs to pin/unpin',
            },
            pinned: {
              type: 'boolean',
              description: 'true to pin, false to unpin',
              default: true,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_move',
        description: 'Move multiple emails to a mailbox',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of email IDs to move',
            },
            targetMailboxId: {
              type: 'string',
              description: 'ID of target mailbox',
            },
          },
          required: ['emailIds', 'targetMailboxId'],
        },
      },
      {
        name: 'bulk_delete',
        description: 'Delete multiple emails (move to trash)',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of email IDs to delete',
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_add_labels',
        description: 'Add labels to multiple emails simultaneously',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of email IDs to add labels to',
            },
            mailboxIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of mailbox IDs to add as labels',
            },
          },
          required: ['emailIds', 'mailboxIds'],
        },
      },
      {
        name: 'bulk_remove_labels',
        description: 'Remove labels from multiple emails simultaneously',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of email IDs to remove labels from',
            },
            mailboxIds: {
              type: 'array',
              items: { type: 'string' },
              description: 'Array of mailbox IDs to remove as labels',
            },
          },
          required: ['emailIds', 'mailboxIds'],
        },
      },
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
  const visibleTools = testToolsEnabled() ? tools : tools.filter((tool) => tool.name !== 'test_bulk_operations');
  return visibleTools.map((tool) => applyToolPolicy(tool as any, confirmRequired));
}

server.setRequestHandler('tools/list', async () => ({
  tools: buildToolDefinitions(),
}));

server.setRequestHandler('tools/call', async (request) => {
  const { name, arguments: args } = request.params;

  try {
    const toolDef = buildToolDefinitions().find((tool) => tool.name === name);
    if (!toolDef) {
      throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
    }
    if (args !== undefined && args !== null && (typeof args !== 'object' || Array.isArray(args))) {
      throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Arguments for tool '${name}' must be an object.`);
    }
    const allowedParams = new Set(Object.keys(toolDef.inputSchema?.properties ?? {}));
    for (const key of Object.keys((args ?? {}) as Record<string, unknown>)) {
      if (!allowedParams.has(key)) {
        throw new ProtocolError(
          ProtocolErrorCode.InvalidParams,
          `Unknown parameter '${key}' for tool '${name}'. Allowed parameters: ${[...allowedParams].join(', ') || '(none)'}.`,
        );
      }
    }

    const client = initializeClient();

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
        const needLayout = mailboxes.length > 0 && mailboxes.some((mb: any) =>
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
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(withPaths, null, 2),
            },
          ],
        };
      }

      case 'get_mailbox_by_name': {
        const { path } = (args ?? {}) as any;
        if (!path || typeof path !== 'string') {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'path is required and must be a non-empty string');
        }
        const mailbox = await client.getMailboxByName(path);
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(mailbox, null, 2),
            },
          ],
        };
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
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify({ id: newId, name: mailboxName, parentId: parentId ?? null }, null, 2),
            },
          ],
        };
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
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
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
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
      }

      case 'get_email': {
        const { emailId, includeHtml } = args as any;
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        const email = await client.getEmailById(emailId, {
          includeHtml: coerceStrictBool(includeHtml, 'includeHtml') ?? false,
        });
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(email, null, 2),
            },
          ],
        };
      }

      case 'get_email_metadata': {
        const { emailId } = (args ?? {}) as any;
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        const email = await client.getEmailMetadata(emailId);
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(email, null, 2),
            },
          ],
        };
      }

      case 'send_email': {
        const { from, mailboxId, subject, textBody, htmlBody, inReplyTo, references } = args as any;
        const { to: toArray, cc, bcc, replyTo } = coerceRecipients(args as any);
        requireConfirmation((args as any).confirm, 'send this email');
        if (!toArray || toArray.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'to field is required and must be a non-empty array');
        }
        if (!subject) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'subject is required');
        }
        if (!textBody && !htmlBody) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Either textBody or htmlBody is required');
        }

        const submissionId = await client.sendEmail({
          to: toArray,
          cc,
          bcc,
          from,
          mailboxId,
          subject,
          textBody,
          htmlBody,
          // Coerce so a lenient client's stringified array doesn't reach the JMAP
          // Email object as a bare string (consistent with the recipient fields).
          inReplyTo: coerceStringArray(inReplyTo),
          references: coerceStringArray(references),
          replyTo,
          attachments: (args as any).attachments,
          downloadDir: getDownloadDir(),
        });

        return {
          content: [
            {
              type: 'text',
              text: `Email sent successfully. Submission ID: ${submissionId}`,
            },
          ],
        };
      }

      case 'reply_email': {
        const { originalEmailId, from, textBody, htmlBody, send } = args as any;
        const { to: toArray, cc, bcc, replyTo } = coerceRecipients(args as any);
        const shouldSend = shouldSendReply(send);
        if (shouldSend) requireConfirmation((args as any).confirm, 'send this reply');
        if (!originalEmailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'originalEmailId is required');
        }
        if (shouldSend && !textBody && !htmlBody) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Either textBody or htmlBody is required');
        }

        // Fetch the original email to get threading headers
        const originalEmail = await client.getEmailById(originalEmailId);

        // Build threading headers
        const originalMessageId = originalEmail.messageId?.[0];
        if (!originalMessageId) {
          throw new ProtocolError(ProtocolErrorCode.InternalError, 'Original email does not have a Message-ID; cannot thread reply');
        }

        const inReplyToHeader = [originalMessageId];
        const referencesHeader = [
          ...(originalEmail.references || []),
          originalMessageId,
        ];

        // Build subject with Re: prefix
        let replySubject = originalEmail.subject || '';
        if (!/^Re:/i.test(replySubject)) {
          replySubject = `Re: ${replySubject}`;
        }

        // Explicit `to` wins; otherwise reply where the sender asked replies to go
        // (Reply-To), falling back to From only when Reply-To is absent.
        const replyRecipients = resolveReplyRecipients(toArray, originalEmail);

        if (replyRecipients.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Could not determine reply recipient. Please provide "to" explicitly.');
        }

        const replyParams = {
          to: replyRecipients,
          cc,
          bcc,
          from,
          subject: replySubject,
          textBody,
          htmlBody,
          inReplyTo: inReplyToHeader,
          references: referencesHeader,
          replyTo,
          attachments: (args as any).attachments,
          downloadDir: getDownloadDir(),
        };

        if (!shouldSend) {
          const emailId = await client.createDraft(replyParams);
          return {
            content: [
              {
                type: 'text',
                text: `Reply draft saved successfully (Email ID: ${emailId}). Subject: ${replySubject}`,
              },
            ],
          };
        }

        const submissionId = await client.sendEmail(replyParams);

        return {
          content: [
            {
              type: 'text',
              text: `Reply sent successfully. Submission ID: ${submissionId}`,
            },
          ],
        };
      }

      case 'create_draft': {
        const { from, mailboxId, subject, textBody, htmlBody, inReplyTo, references, attachments } = args as any;
        const { to, cc, bcc, replyTo } = coerceRecipients(args as any);

        if (!to?.length && !subject && !textBody && !htmlBody && !attachments?.length) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'At least one of to, subject, textBody, htmlBody, or attachments must be provided');
        }

        const emailId = await client.createDraft({
          to,
          cc,
          bcc,
          from,
          mailboxId,
          subject,
          textBody,
          htmlBody,
          inReplyTo: coerceStringArray(inReplyTo),
          references: coerceStringArray(references),
          replyTo,
          attachments,
          downloadDir: getDownloadDir(),
        });

        const summary = [
          `Draft created successfully (Email ID: ${emailId}).`,
          subject ? `Subject: ${subject}` : null,
          to?.length ? `To: ${to.join(', ')}` : null,
          cc?.length ? `CC: ${cc.join(', ')}` : null,
        ].filter(Boolean).join(' ');

        return {
          content: [
            {
              type: 'text',
              text: summary,
            },
          ],
        };
      }

      case 'edit_draft': {
        const { emailId, from, subject, textBody, htmlBody } = args as any;
        const { to, cc, bcc, replyTo } = coerceRecipients(args as any);
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }

        const newEmailId = await client.updateDraft(emailId, {
          to,
          cc,
          bcc,
          from,
          subject,
          textBody,
          htmlBody,
          replyTo,
          attachments: (args as any).attachments,
          downloadDir: getDownloadDir(),
        });

        return {
          content: [
            {
              type: 'text',
              text: `Draft updated successfully. New Email ID: ${newEmailId} (old draft ${emailId} was replaced)`,
            },
          ],
        };
      }

      case 'send_draft': {
        const { emailId } = args as any;
        requireConfirmation((args as any).confirm, 'send this draft');
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }

        const submissionId = await client.sendDraft(emailId);

        return {
          content: [
            {
              type: 'text',
              text: `Draft sent successfully. Submission ID: ${submissionId}`,
            },
          ],
        };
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
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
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
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
      }

      case 'list_contacts': {
        const { limit } = args as any;
        const contactsClient = initializeContactsCalendarClient();
        const result = await contactsClient.getContacts(clampLimit(limit, 50, 200));
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
      }

      case 'get_contact': {
        const { contactId } = args as any;
        if (!contactId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
        }
        const contactsClient = initializeContactsCalendarClient();
        const contact = await contactsClient.getContactById(contactId);
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(contact, null, 2),
            },
          ],
        };
      }

      case 'search_contacts': {
        const { query, limit } = args as any;
        if (!query) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'query is required');
        }
        const contactsClient = initializeContactsCalendarClient();
        const result = await contactsClient.searchContacts(query, clampLimit(limit, 20, 100));
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
      }

      // Calendar operations use CalDAV directly.
      // JMAP Calendars: spec not yet finalized, Fastmail has not enabled JMAP calendar support.
      // Existing JMAP calendar code in contacts-calendar.ts has known bugs and must not be used.
      // When Fastmail enables JMAP calendars: re-enable the path, fix to match finalized spec,
      // do a parity pass with CalDAV implementation, and test against live Fastmail.
      // CalDAV tests should be structured so they can serve as a basis for JMAP tests later.

      case 'create_contact': {
        const { name, emails, phones, addresses, notes, addressBookId } = args as any;
        const contactsClient = initializeContactsCalendarClient();
        const contactId = await contactsClient.createContact({ name, emails, phones, addresses, notes, addressBookId });
        return {
          content: [
            {
              type: 'text',
              text: `Contact created successfully. Contact ID: ${contactId}`,
            },
          ],
        };
      }

      case 'update_contact': {
        const { contactId, name, emails, phones, addresses, notes, expectState } = args as any;
        if (!contactId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
        }
        const contactsClient = initializeContactsCalendarClient();
        await contactsClient.updateContact(contactId, { name, emails, phones, addresses, notes, expectState });
        return {
          content: [
            {
              type: 'text',
              text: `Contact updated successfully. Contact ID: ${contactId}`,
            },
          ],
        };
      }

      case 'delete_contact': {
        const { contactId, expectState } = args as any;
        requireConfirmation((args as any).confirm, 'delete this contact');
        if (!contactId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
        }
        const contactsClient = initializeContactsCalendarClient();
        await contactsClient.deleteContact(contactId, expectState);
        return {
          content: [
            {
              type: 'text',
              text: `Contact deleted. Contact ID: ${contactId}`,
            },
          ],
        };
      }

      case 'list_calendars': {
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.');
        }
        const calendars = await davClient.getCalendars();
        return { content: [{ type: 'text', text: JSON.stringify(calendars, null, 2) }] };
      }

      case 'list_calendar_events': {
        const { calendarId, limit, startDate, endDate } = args as any;
        // JMAP Calendars: disabled — spec not yet finalized, Fastmail has not enabled support.
        // Existing JMAP calendar code in contacts-calendar.ts has known bugs.
        // When Fastmail enables JMAP calendars: re-enable, fix to match finalized spec,
        // do a parity pass with CalDAV implementation, and test against live Fastmail.
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.');
        }
        const events = await davClient.getCalendarEvents(calendarId, clampLimit(limit, 50, 500), startDate, endDate);
        return { content: [{ type: 'text', text: JSON.stringify(events, null, 2) }] };
      }

      case 'get_calendar_event': {
        const { eventId } = args as any;
        if (!eventId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.');
        }
        const event = await davClient.getCalendarEventById(eventId);
        return { content: [{ type: 'text', text: JSON.stringify(event, null, 2) }] };
      }

      case 'create_calendar_event': {
        const { calendarId, title, description, start, end, location, transparency, timeZone, participants } = args as any;
        if (!calendarId || !title || !start || !end) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'calendarId, title, start, and end are required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.');
        }
        const eventId = await davClient.createCalendarEvent({
          calendarId, title, description, start, end, location, transparency, timeZone, participants,
        });
        return { content: [{ type: 'text', text: `Calendar event created. Event ID: ${eventId}` }] };
      }

      case 'update_calendar_event': {
        const { eventId, title, description, start, end, location, transparency, timeZone, participants, clearFields, confirmRecurring } = args as any;
        if (!eventId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'eventId is required');
        }
        const hasClearFields = Array.isArray(clearFields) && clearFields.length > 0;
        if (title === undefined && description === undefined && start === undefined && end === undefined && location === undefined && transparency === undefined && participants === undefined && !hasClearFields) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'At least one field to update must be provided (title, description, start, end, location, transparency, participants, or clearFields)');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.');
        }
        // Coerce confirmRecurring — a lenient client sending the string "false"
        // would otherwise read as truthy and authorize destructive pruning of
        // recurrence exceptions the caller explicitly declined to remove.
        const fields = {
          title, description, start, end, location, transparency, timeZone, participants, clearFields,
          confirmRecurring: coerceStrictBool(confirmRecurring, 'confirmRecurring') ?? false,
        };
        await davClient.updateCalendarEvent(eventId, fields);
        return { content: [{ type: 'text', text: `Calendar event updated. Event ID: ${eventId}` }] };
      }

      case 'delete_calendar_event': {
        const { eventId, confirmRecurring } = args as any;
        requireConfirmation((args as any).confirm, 'delete this calendar event');
        if (!eventId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.');
        }
        await davClient.deleteCalendarEvent(eventId, coerceStrictBool(confirmRecurring, 'confirmRecurring') ?? false);
        return { content: [{ type: 'text', text: `Calendar event deleted. Event ID: ${eventId}` }] };
      }

      case 'list_identities': {
        const client = initializeClient();
        const identities = await client.getIdentities();
        
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(identities, null, 2),
            },
          ],
        };
      }

      case 'get_recent_emails': {
        const { limit, mailboxName = null, ascending, includeTrashSpam } = args as any;
        const client = initializeClient();
        const result = await client.getRecentEmails(
          clampLimit(limit, 10, 50),
          mailboxName,
          coerceStrictBool(ascending, 'ascending') ?? false,
          coerceStrictBool(includeTrashSpam, 'includeTrashSpam') ?? false,
        );
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
      }

      case 'mark_email_read': {
        const { emailId } = args as any;
        // Coerce so a stringified "false" from a lenient client doesn't read as truthy.
        const read = coerceStrictBool((args as any).read, 'read') ?? true;
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        const client = initializeClient();
        await client.markEmailRead(emailId, read);
        return {
          content: [
            {
              type: 'text',
              text: `Email ${read ? 'marked as read' : 'marked as unread'} successfully`,
            },
          ],
        };
      }

      case 'pin_email': {
        const { emailId } = args as any;
        const pinned = coerceStrictBool((args as any).pinned, 'pinned') ?? true;
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        const client = initializeClient();
        await client.pinEmail(emailId, pinned);
        return {
          content: [
            {
              type: 'text',
              text: `Email ${pinned ? 'pinned' : 'unpinned'} successfully`,
            },
          ],
        };
      }

      case 'delete_email': {
        const { emailId } = args as any;
        requireConfirmation((args as any).confirm, 'delete this email');
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        const client = initializeClient();
        await client.deleteEmail(emailId);
        return {
          content: [
            {
              type: 'text',
              text: 'Email deleted successfully (moved to trash)',
            },
          ],
        };
      }

      case 'move_email': {
        const { emailId, targetMailboxId } = args as any;
        if (!emailId || !targetMailboxId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId and targetMailboxId are required');
        }
        const client = initializeClient();
        await client.moveEmail(emailId, targetMailboxId);
        return {
          content: [
            {
              type: 'text',
              text: 'Email moved successfully',
            },
          ],
        };
      }

      case 'archive_email': {
        const { emailId, targetMailboxId } = (args ?? {}) as any;
        if (!emailId || !targetMailboxId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId and targetMailboxId are required');
        }
        const client = initializeClient();
        await client.archiveEmail(emailId, targetMailboxId);
        return {
          content: [
            {
              type: 'text',
              text: 'Email archived successfully (moved to target mailbox and marked as read)',
            },
          ],
        };
      }

      case 'add_labels': {
        const { emailId, mailboxIds } = args as any;
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
        }
        const client = initializeClient();
        await client.addLabels(emailId, mailboxIds);
        return {
          content: [
            {
              type: 'text',
              text: `Labels added successfully to email`,
            },
          ],
        };
      }

      case 'remove_labels': {
        const { emailId, mailboxIds } = args as any;
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
        }
        const client = initializeClient();
        await client.removeLabels(emailId, mailboxIds);
        return {
          content: [
            {
              type: 'text',
              text: `Labels removed successfully from email`,
            },
          ],
        };
      }

      case 'get_email_attachments': {
        const { emailId } = args as any;
        if (!emailId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
        }
        const client = initializeClient();
        const attachments = await client.getEmailAttachments(emailId);
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(attachments, null, 2),
            },
          ],
        };
      }

      case 'download_attachment': {
        const { emailId, attachmentId, savePath } = args as any;
        if (!emailId || !attachmentId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId and attachmentId are required');
        }
        if (savePath && savePathExists(savePath)) {
          requireConfirmation((args as any).confirm, 'overwrite an existing local file');
        }
        const client = initializeClient();
        try {
          if (savePath) {
            const result = await client.downloadAttachmentToFile(emailId, attachmentId, savePath, getDownloadDir());
            return {
              content: [
                {
                  type: 'text',
                  text: `Saved to: ${result.savedPath} (${result.bytesWritten} bytes)`,
                },
              ],
            };
          } else {
            const downloadUrl = await client.downloadAttachment(emailId, attachmentId);
            return {
              content: [
                {
                  type: 'text',
                  text: `Download URL: ${downloadUrl}`,
                },
              ],
            };
          }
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
          requireConfirmation((args as any).confirm, 'overwrite the remote WebDAV file');
        }
        const dav = initializeWebDAVClient();
        if (!dav) {
          throw new ProtocolError(ProtocolErrorCode.InvalidRequest, 'WebDAV storage not configured. Set FASTMAIL_WEBDAV_URL, FASTMAIL_WEBDAV_USERNAME, and FASTMAIL_WEBDAV_PASSWORD (for Fastmail Files use https://myfiles.fastmail.com/ with a Files-scoped app password).');
        }
        const client = initializeClient();
        const { buffer, type, name } = await client.fetchAttachmentBuffer(emailId, attachmentId);
        const result = await dav.uploadBuffer(buffer, remotePath, {
          contentType: type,
          overwrite: overwriteFlag,
          createParents: coerceStrictBool(createParents, 'createParents') ?? true,
        });
        return {
          content: [
            {
              type: 'text',
              text: redactBearerTokens(JSON.stringify({ ...result, attachmentName: name }, null, 2)),
            },
          ],
        };
      }

      case 'advanced_search': {
        const { query, from, to, subject, hasAttachment, isUnread, isPinned, mailboxId, requiredMailboxIds, excludeMailboxIds, after, before, limit, ascending, includeTrashSpam } = args as any;
        const client = initializeClient();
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
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
      }

      case 'advanced_search_metadata': {
        const { query, from, to, subject, hasAttachment, isUnread, isPinned, mailboxId, requiredMailboxIds, excludeMailboxIds, after, before, limit, ascending, includeTrashSpam } = (args ?? {}) as any;
        const client = initializeClient();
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
        return {
          content: [
            {
              type: 'text',
              text: formatQueryResult(result),
            },
          ],
        };
      }

      case 'get_thread': {
        const { threadId, includeDrafts } = args as any;
        if (!threadId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'threadId is required');
        }
        const client = initializeClient();
        try {
          const thread = await client.getThread(threadId, coerceStrictBool(includeDrafts, 'includeDrafts') ?? false);
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(thread, null, 2),
              },
            ],
          };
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
        const client = initializeClient();
        try {
          const thread = await client.getThreadMetadata(threadId, coerceStrictBool(includeDrafts, 'includeDrafts') ?? false);
          return {
            content: [
              {
                type: 'text',
                text: JSON.stringify(thread, null, 2),
              },
            ],
          };
        } catch (error) {
          throw new ProtocolError(ProtocolErrorCode.InternalError, `Thread access failed: ${redactBearerTokens(error instanceof Error ? error.message : String(error))}`);
        }
      }

      case 'get_mailbox_stats': {
        const { mailboxId } = args as any;
        const client = initializeClient();
        const stats = await client.getMailboxStats(mailboxId);
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(stats, null, 2),
            },
          ],
        };
      }

      case 'get_account_summary': {
        const client = initializeClient();
        const summary = await client.getAccountSummary();
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(summary, null, 2),
            },
          ],
        };
      }

      case 'bulk_mark_read': {
        const { emailIds } = args as any;
        const read = coerceStrictBool((args as any).read, 'read') ?? true;
        if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
        }
        const client = initializeClient();
        await client.bulkMarkRead(emailIds, read);
        return {
          content: [
            {
              type: 'text',
              text: `${emailIds.length} emails ${read ? 'marked as read' : 'marked as unread'} successfully`,
            },
          ],
        };
      }

      case 'bulk_pin': {
        const { emailIds } = args as any;
        const pinned = coerceStrictBool((args as any).pinned, 'pinned') ?? true;
        if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
        }
        const client = initializeClient();
        await client.bulkPinEmails(emailIds, pinned);
        return {
          content: [
            {
              type: 'text',
              text: `${emailIds.length} emails ${pinned ? 'pinned' : 'unpinned'} successfully`,
            },
          ],
        };
      }

      case 'bulk_move': {
        const { emailIds, targetMailboxId } = args as any;
        if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
        }
        if (!targetMailboxId) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'targetMailboxId is required');
        }
        const client = initializeClient();
        await client.bulkMove(emailIds, targetMailboxId);
        return {
          content: [
            {
              type: 'text',
              text: `${emailIds.length} emails moved successfully`,
            },
          ],
        };
      }

      case 'bulk_delete': {
        const { emailIds } = args as any;
        requireConfirmation((args as any).confirm, 'delete these emails');
        if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
        }
        const client = initializeClient();
        await client.bulkDelete(emailIds);
        return {
          content: [
            {
              type: 'text',
              text: `${emailIds.length} emails deleted successfully (moved to trash)`,
            },
          ],
        };
      }

      case 'bulk_add_labels': {
        const { emailIds, mailboxIds } = args as any;
        if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
        }
        if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
        }
        const client = initializeClient();
        await client.bulkAddLabels(emailIds, mailboxIds);
        return {
          content: [
            {
              type: 'text',
              text: `Labels added successfully to ${emailIds.length} emails`,
            },
          ],
        };
      }

      case 'bulk_remove_labels': {
        const { emailIds, mailboxIds } = args as any;
        if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
        }
        if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
          throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
        }
        const client = initializeClient();
        await client.bulkRemoveLabels(emailIds, mailboxIds);
        return {
          content: [
            {
              type: 'text',
              text: `Labels removed successfully from ${emailIds.length} emails`,
            },
          ],
        };
      }

      case 'check_function_availability': {
        const client = initializeClient();
        const session = await client.getSession();

        // Calendar tools run on CalDAV, not JMAP; the JMAP calendar capability
        // alone does not make any handler available.
        const caldavConfigured = initializeCalDAVClient() !== null;
        const calendarAvailable = caldavConfigured;
        const calendarNote = caldavConfigured
          ? 'Calendar is available via CalDAV'
          : 'Calendar access not available - set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD';

        const availability = {
          version: SERVER_VERSION,
          email: {
            available: true,
            functions: [
              'list_mailboxes', 'get_mailbox_by_name', 'create_mailbox', 'list_emails', 'list_emails_metadata', 'get_email', 'get_email_metadata', 'send_email', 'reply_email',
              'create_draft', 'edit_draft', 'send_draft', 'search_emails', 'search_emails_metadata',
              'get_recent_emails', 'mark_email_read', 'pin_email', 'delete_email', 'move_email', 'archive_email',
              'get_email_attachments', 'download_attachment', 'advanced_search', 'advanced_search_metadata', 'get_thread', 'get_thread_metadata',
              'get_mailbox_stats', 'get_account_summary', 'bulk_mark_read', 'bulk_pin', 'bulk_move', 'bulk_delete',
              'add_labels', 'remove_labels', 'bulk_add_labels', 'bulk_remove_labels',
              ...(testToolsEnabled() ? ['test_bulk_operations'] : []),
            ]
          },
          identity: {
            available: true,
            functions: ['list_identities']
          },
          contacts: {
            available: !!session.capabilities['urn:ietf:params:jmap:contacts'],
            functions: ['list_contacts', 'get_contact', 'search_contacts', 'create_contact', 'update_contact', 'delete_contact'],
            note: session.capabilities['urn:ietf:params:jmap:contacts'] ?
              'Contacts are available. Write tools (create/update/delete) additionally require the API token to have read-write contacts scope.' :
              'Contacts access not available - may require enabling in Fastmail account settings',
            enablementGuide: session.capabilities['urn:ietf:params:jmap:contacts'] ? null : {
              steps: [
                '1. Log into Fastmail web interface',
                '2. Go to Settings → Privacy & Security → Connected Apps & API tokens',
                '3. Check if contacts scope is enabled for your API token',
                '4. If not available, you may need to upgrade your Fastmail plan or contact support'
              ],
              documentation: 'https://www.fastmail.com/help/technical/jmap-api.html'
            }
          },
          calendar: {
            available: calendarAvailable,
            functions: ['list_calendars', 'list_calendar_events', 'get_calendar_event', 'create_calendar_event', 'update_calendar_event', 'delete_calendar_event'],
            note: calendarNote,
            enablementGuide: calendarAvailable ? null : {
              steps: [
                '1. Create a Fastmail app password with calendar access (Settings → Privacy & Security → App passwords)',
                '2. Set FASTMAIL_CALDAV_USERNAME (your account email) and FASTMAIL_CALDAV_PASSWORD (the app password) — calendar tools run over CalDAV'
              ],
              documentation: 'https://www.fastmail.com/help/calendar/caldav.html'
            }
          },
          files: (() => {
            // A malformed configured URL makes initializeWebDAVClient throw —
            // availability must report that, not fail the whole call.
            try {
              return filesAvailabilitySection(initializeWebDAVClient() !== null);
            } catch (e) {
              return filesAvailabilitySection(true, e instanceof Error ? redactBearerTokens(e.message) : String(e));
            }
          })(),
          capabilities: Object.keys(session.capabilities)
        };
        
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify(availability, null, 2),
            },
          ],
        };
      }

      case 'test_bulk_operations': {
        if (!testToolsEnabled()) {
          throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
        }
        const { limit = 3 } = args as any;
        const dryRun = coerceStrictBool((args as any).dryRun, 'dryRun') ?? true;
        if (!dryRun) requireConfirmation((args as any).confirm, 'execute bulk operations');
        const client = initializeClient();
        
        // Get some recent emails to test with
        const testLimit = Math.min(Math.max(limit, 1), 10);
        const { items: emails } = await client.getRecentEmails(testLimit, 'inbox');

        if (emails.length === 0) {
          return {
            content: [
              {
                type: 'text',
                text: 'No emails found for bulk operation testing. Try sending yourself a test email first.',
              },
            ],
          };
        }
        
        const emailIds = emails.slice(0, testLimit).map(email => email.id);
        const operations = [
          {
            name: 'bulk_mark_read',
            description: `Mark ${emailIds.length} emails as read`,
            parameters: { emailIds, read: true }
          },
          {
            name: 'bulk_mark_read (undo)',
            description: `Mark ${emailIds.length} emails as unread (undo previous)`,
            parameters: { emailIds, read: false }
          }
        ];
        
        const results = {
          testEmails: emails.map(email => ({
            id: email.id,
            subject: email.subject,
            from: email.from?.[0]?.email || 'unknown',
            receivedAt: email.receivedAt
          })),
          operations: [] as any[]
        };
        
        if (dryRun) {
          results.operations = operations.map(op => ({
            ...op,
            status: 'DRY RUN - Would execute but not actually performed',
            executed: false
          }));
          
          return {
            content: [
              {
                type: 'text',
                text: `BULK OPERATIONS TEST (DRY RUN)\n\n${JSON.stringify(results, null, 2)}\n\nTo actually execute the test, set dryRun: false`,
              },
            ],
          };
        } else {
          // Execute the test operations
          for (const operation of operations) {
            try {
              await client.bulkMarkRead(operation.parameters.emailIds, operation.parameters.read);
              results.operations.push({
                ...operation,
                status: 'SUCCESS',
                executed: true,
                timestamp: new Date().toISOString()
              });
              
              // Small delay between operations
              await new Promise(resolve => setTimeout(resolve, 500));
            } catch (error) {
              results.operations.push({
                ...operation,
                status: 'FAILED',
                executed: false,
                error: redactBearerTokens(error instanceof Error ? error.message : String(error)),
                timestamp: new Date().toISOString()
              });
            }
          }
          
          return {
            content: [
              {
                type: 'text',
                text: `BULK OPERATIONS TEST (EXECUTED)\n\n${JSON.stringify(results, null, 2)}`,
              },
            ],
          };
        }
      }

      default:
        throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
    }
  } catch (error) {
    if (error instanceof PostSendCleanupError) {
      // The message was already accepted for delivery. Surface this as a
      // tool-result warning (not a generic failure, which invites a resend).
      return {
        content: [{ type: 'text', text: formatPostSendCleanupWarning(error.message) }],
        isError: true,
      };
    }
    if (error instanceof ProtocolError) {
      // Redact defensively even on the ProtocolError path — in-file
      // ProtocolErrors are static today, but this makes redaction a single
      // choke point so a future error built from dynamic content can't slip a
      // secret through.
      const safe = redactBearerTokens(error.message);
      if (safe === error.message) throw error;
      throw new ProtocolError((error as any).code ?? ProtocolErrorCode.InternalError, safe);
    }
    const raw = error instanceof Error ? error.message : String(error);
    throw new ProtocolError(
      ProtocolErrorCode.InternalError,
      `Tool execution failed: ${redactBearerTokens(raw)}`
    );
  }
});

async function runServer() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error('Fastmail MCP server running on stdio');
}

if (process.argv[1] && import.meta.url === pathToFileURL(realpathSync(process.argv[1])).href) {
  runServer().catch(() => {
    // Avoid logging raw error objects to prevent accidental PII leakage
    console.error('Fastmail MCP server failed to start');
    process.exit(1);
  });
}
