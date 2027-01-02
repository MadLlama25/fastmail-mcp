// MCP tool annotations and confirmation-gated tool schema decoration.
// Kept in a pure module so tools/list output can be unit-tested without
// booting the server.

export interface ToolAnnotations {
  readOnlyHint: boolean;
  destructiveHint: boolean;
  idempotentHint: boolean;
  openWorldHint: boolean;
}

const READ_ONLY: ToolAnnotations = {
  readOnlyHint: true,
  destructiveHint: false,
  idempotentHint: true,
  openWorldHint: true,
};

const ADDITIVE: ToolAnnotations = {
  readOnlyHint: false,
  destructiveHint: false,
  idempotentHint: false,
  openWorldHint: true,
};

const ADDITIVE_IDEMPOTENT: ToolAnnotations = {
  readOnlyHint: false,
  destructiveHint: false,
  idempotentHint: true,
  openWorldHint: true,
};

const DESTRUCTIVE: ToolAnnotations = {
  readOnlyHint: false,
  destructiveHint: true,
  idempotentHint: false,
  openWorldHint: true,
};

const READ_ONLY_TOOLS = [
  'list_mailboxes',
  'get_mailbox_by_name',
  'list_emails',
  'list_emails_metadata',
  'get_email',
  'get_email_metadata',
  'search_emails',
  'search_emails_metadata',
  'list_contacts',
  'get_contact',
  'search_contacts',
  'list_calendars',
  'list_calendar_events',
  'get_calendar_event',
  'list_identities',
  'get_recent_emails',
  'get_email_attachments',
  'advanced_search',
  'advanced_search_metadata',
  'get_thread',
  'get_thread_metadata',
  'get_mailbox_stats',
  'get_account_summary',
  'check_function_availability',
];

const ADDITIVE_TOOLS = [
  'create_mailbox',
  'create_draft',
  'create_contact',
  'create_calendar_event',
  'upload_attachment',
];

const ADDITIVE_IDEMPOTENT_TOOLS = [
  'mark_email_read',
  'pin_email',
  'add_labels',
  'bulk_mark_read',
  'bulk_pin',
  'bulk_add_labels',
  'set_memo',
];

const DESTRUCTIVE_TOOLS = [
  'send_email',
  'reply_email',
  'forward_email',
  'rsvp_event',
  'edit_draft',
  'send_draft',
  'update_contact',
  'delete_contact',
  'update_calendar_event',
  'delete_calendar_event',
  'delete_email',
  'move_email',
  'archive_email',
  'remove_labels',
  'download_attachment',
  'save_attachment_to_webdav',
  'bulk_move',
  'bulk_delete',
  'bulk_remove_labels',
  'test_bulk_operations',
];

export const TOOL_ANNOTATIONS: Record<string, ToolAnnotations> = Object.fromEntries([
  ...READ_ONLY_TOOLS.map((name) => [name, READ_ONLY] as const),
  ...ADDITIVE_TOOLS.map((name) => [name, ADDITIVE] as const),
  ...ADDITIVE_IDEMPOTENT_TOOLS.map((name) => [name, ADDITIVE_IDEMPOTENT] as const),
  ...DESTRUCTIVE_TOOLS.map((name) => [name, DESTRUCTIVE] as const),
]);

/**
 * Tools whose schema advertises a `confirm` parameter and whose handlers
 * enforce requireConfirmation when FASTMAIL_REQUIRE_CONFIRM is enabled.
 */
export const CONFIRM_GATED_TOOLS: ReadonlySet<string> = new Set([
  'send_email',
  'reply_email',
  'forward_email',
  'rsvp_event',
  'edit_draft',
  'send_draft',
  'update_contact',
  'update_calendar_event',
  'delete_email',
  'move_email',
  'archive_email',
  'remove_labels',
  'bulk_move',
  'bulk_delete',
  'bulk_remove_labels',
  'delete_contact',
  'delete_calendar_event',
  'test_bulk_operations',
  'save_attachment_to_webdav',
  'download_attachment',
]);

/**
 * Annotations for a tool. Unknown names fail safe: advertised as destructive
 * and able to interact with external systems until classified explicitly.
 */
export function annotationsFor(name: string): ToolAnnotations {
  return TOOL_ANNOTATIONS[name] ?? {
    readOnlyHint: false,
    destructiveHint: true,
    idempotentHint: false,
    openWorldHint: true,
  };
}

interface ToolLike {
  name: string;
  description?: string;
  inputSchema?: {
    type?: string;
    properties?: Record<string, unknown>;
    [key: string]: unknown;
  };
  [key: string]: unknown;
}

/**
 * Return a copy of the tool with MCP annotations and, for gated tools, the
 * `confirm` input property and a description note reflecting the server's
 * current confirmation policy.
 */
export function applyToolPolicy<T extends ToolLike>(tool: T, confirmRequired: boolean): T & { annotations: ToolAnnotations } {
  const annotated = { ...tool, annotations: annotationsFor(tool.name) };
  if (!CONFIRM_GATED_TOOLS.has(tool.name)) {
    return annotated;
  }
  const note = confirmRequired
    ? ' Confirmation is required (FASTMAIL_REQUIRE_CONFIRM): pass confirm: true after verifying the target.'
    : ' Pass confirm: true if FASTMAIL_REQUIRE_CONFIRM is set.';
  const confirmProperty = {
    confirm: {
      type: 'boolean',
      description: confirmRequired
        ? 'Required: pass true to confirm this action.'
        : 'Optional; must be true when FASTMAIL_REQUIRE_CONFIRM is set.',
    },
  };
  return {
    ...annotated,
    description: `${annotated.description ?? ''}${note}`,
    inputSchema: {
      ...annotated.inputSchema,
      properties: {
        ...annotated.inputSchema?.properties,
        ...confirmProperty,
      },
    },
  } as T & { annotations: ToolAnnotations };
}
