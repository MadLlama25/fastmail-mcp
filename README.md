# Fastmail MCP Server (Unofficial)

An **unofficial** Model Context Protocol (MCP) server that provides access to the Fastmail API, enabling AI assistants to interact with email, contacts, and calendar data.

> **Disclaimer:** This is a community project. It is **not affiliated with, endorsed by, or supported by Fastmail**. "Fastmail" is a trademark of Fastmail Pty Ltd; it is used here only to describe compatibility with their public JMAP/CalDAV/WebDAV APIs. Use at your own risk under the terms of the project license.

## Features

### Core Email Operations
- List mailboxes and get mailbox statistics
- List, search, and filter emails with advanced criteria
- Get specific emails by ID with full content
- Send emails (text and HTML) with proper draft/sent handling
- Reply to emails with proper threading (In-Reply-To, References headers)
- Create, edit, and send email drafts (with or without threading)
- Email management: mark read/unread, delete, move between folders

### Advanced Email Features
- **Attachment Handling**: List, download, and send attachments; save attachments straight to WebDAV cloud storage
- **Privacy-lean metadata tools**: Metadata-only variants of list/search/thread tools (no body content)
- **Threading Support**: Get complete conversation threads
- **Advanced Search**: Multi-criteria filtering (sender, date range, attachments, read status)
- **Bulk Operations**: Process multiple emails simultaneously
- **Statistics & Analytics**: Account summaries and mailbox statistics

### Contacts Operations
- List all contacts with full contact information
- Get specific contacts by ID
- Search contacts by name or email
- Create, update, and delete contacts (JMAP ContactCard/set; requires an API token with read-write contacts scope)

### Calendar Operations
- List, get, create, update, and delete calendar events (via CalDAV)
- All-day and timed events, participants, recurrence-aware updates

### Label vs Move Operations
- **move_email/bulk_move**: Replaces ALL mailboxes for an email (folder behavior)
- **add_labels/remove_labels**: Adds/removes SPECIFIC mailboxes while preserving others (label behavior)

### Identity & Account Management
- List available sending identities
- Account summary with comprehensive statistics

## Setup

### Prerequisites
- Node.js 22 LTS or newer (22, 24, or 26)
- A Fastmail account with API access
- Fastmail API token

### Installation

1. Clone or download this repository
2. Install dependencies:
   ```bash
   npm install
   ```

3. Build the project:
   ```bash
   npm run build
   ```

### Configuration

1. Get your Fastmail API token:
   - Log in to Fastmail web interface
   - Go to Settings → Privacy & Security
   - Find "Connected apps & API tokens" section
   - Click "Manage API tokens"
   - Click "New API token"
   - Copy the generated token

2. Set environment variables:
   ```bash
   export FASTMAIL_API_TOKEN="your_api_token_here"
   # Optional: customize base URL (defaults to https://api.fastmail.com)
   # Only api.fastmail.com and www.fastmailusercontent.com are accepted by default,
   # each with an optional regional prefix (phl.api.fastmail.com,
   # phl-www.fastmailusercontent.com) as returned by JMAP session discovery.
   # For self-hosted JMAP servers, also set FASTMAIL_ALLOW_UNSAFE_BASE_URL=true.
   export FASTMAIL_BASE_URL="https://api.fastmail.com"
   # Optional: customize attachment download directory (defaults to ~/Downloads/fastmail-mcp/).
   # download_attachment savePaths are confined to this directory; set it to the root
   # you want attachments saved under to write there directly in one step.
   export FASTMAIL_DOWNLOAD_DIR="/path/to/your/downloads"
   # Require confirm: true on destructive tools (send, delete, overwrite,
   # move/archive, relabel, update, RSVP). Strongly recommended when the assistant
   # reads untrusted email. On by default for MCPB installs (toggle "Require
   # Confirmation" in settings); off when unset for direct/clone runs.
   export FASTMAIL_REQUIRE_CONFIRM="true"
   # Optional: expose the developer-only test_bulk_operations tool. Hidden by default.
   # export FASTMAIL_ENABLE_TEST_TOOLS="true"
   ```

### Running the Server

Start the MCP server:
```bash
npm start
```

For development with auto-reload:
```bash
npm run dev
```

### Run from a clone

```bash
git clone https://github.com/MadLlama25/fastmail-mcp && cd fastmail-mcp
npm install && npm run build
FASTMAIL_API_TOKEN="your_token" node dist/index.js
```

> Note: `npx github:MadLlama25/fastmail-mcp` does **not** work on npm 10 (a known npm
> `GitFetcher` bug). Use the clone above, or install the packaged
> [MCP Bundle](#install-as-a-claude-desktop-extension-mcpb).

## Install as a Claude Desktop Extension (MCPB)

You can install this server as an MCP Bundle (MCPB) for Claude Desktop using the packaged `.mcpb` file.

1. Build and pack:
   ```bash
   npm run build
   npm ci --prefix .github/mcpb-tool --ignore-scripts
   .github/mcpb-tool/node_modules/.bin/mcpb pack
   ```
   This produces `fastmail-mcp.mcpb` in the project root.

2. Install into Claude Desktop:
   - Open the `.mcpb` file, or drag it into Claude Desktop
   - When prompted:
     - Fastmail API Token: paste your token (stored encrypted by Claude) — required
     - Fastmail Base URL: leave blank to use `https://api.fastmail.com` (default)
     - Download Directory: leave blank for `~/Downloads/fastmail-mcp/`
     - CalDAV Username / Password / Display Name: optional — required for calendar tools (use an app-specific password; see [CalDAV Calendar Support](#caldav-calendar-support))
     - WebDAV URL / Username / Password: optional — required for `save_attachment_to_webdav` (see [WebDAV file storage](#webdav-file-storage-optional))
     - Require Confirmation: on by default — destructive tools then need `confirm: true`

3. Use any of the tools (e.g. `get_recent_emails`).

## Available Tools (55 Default; 56 with `FASTMAIL_ENABLE_TEST_TOOLS`)

**Response shape for list/search tools:** the query tools (`list_emails`, `list_emails_metadata`, `search_emails`, `search_emails_metadata`, `get_recent_emails`, `advanced_search`, `advanced_search_metadata`, `list_contacts`, `search_contacts`) return a `{"total", "items"}` JSON envelope — `total` is the server-reported match count, `items` the returned page. When the server reports no total, a bare array is returned. Email results include `mailboxIds` and resolved `mailboxPaths` (e.g. `["Gillhome.org/Catch-All"]`), strip invisible Fastmail padding characters from `preview` and collapse/trim whitespace, drop null/undefined fields, and omit internal `$x-*` keywords. When an unscoped search returns no results but matching messages exist in Trash/Spam, the envelope includes a `notes` array explaining how many were hidden and how to include them (`includeTrashSpam: true`).

Unknown tool parameters are rejected with `InvalidParams` rather than silently ignored.

**🎯 Most Popular Tools:**
- **check_function_availability**: Check what's available and get setup guidance  
- **send_email**: Full-featured email sending with proper draft/sent handling
- **advanced_search**: Powerful multi-criteria email filtering
- **get_recent_emails**: Quick access to recent emails from any mailbox

### Email Tools

- **list_mailboxes**: Get all mailboxes in your account. Every mailbox includes a `path` (e.g. `Gillhome.org/Catch-All`) to disambiguate duplicate leaf names. Default output omits the bulky `myRights` field (request it explicitly in `properties` if needed). On accounts with many mailboxes the full output can be large — pass `properties` for a slim view.
  - Parameters: `properties` (optional array of fields to return), `parentId` (optional; only children of this mailbox, `null` for top level)
- **get_mailbox_by_name**: Look up a mailbox by its full path from the root (e.g. `Inbox/Receipts`)
  - Parameters: `path` (required)
- **create_mailbox**: Create a new mailbox (folder/label)
  - Parameters: `name` (required), `parentId` (optional, omit or null for top level)
- **list_emails**: List emails from a specific mailbox or all mailboxes
  - Parameters: `mailboxId` (optional), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false; when `mailboxId` is omitted, Trash and Spam are excluded unless true)
- **list_emails_metadata**: List emails from a mailbox, metadata only (headers, no body content)
  - Parameters: `mailboxId` (optional), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
- **get_email**: Get a specific email by ID. Returns the text body by default (HTML body/HTML body values are omitted when a usable text body exists); HTML is returned automatically for HTML-only messages.
  - Parameters: `emailId` (required), `includeHtml` (optional, default false; include `htmlBody`/HTML `bodyValues`)
  - Results include `mailboxIds`/`mailboxPaths`, cleaned preview text, and meaningful keywords only.
- **get_email_metadata**: Get a specific email's metadata only (allowlisted headers, no body; includes `mailboxIds`/`mailboxPaths`)
  - Parameters: `emailId` (required)
- **send_email**: Send an email (supports threading via optional `inReplyTo` and `references` headers)
  - Parameters: `to` (required — array or comma-separated string), `cc` (optional array), `bcc` (optional array), `from` (optional), `mailboxId` (optional), `subject` (required), `textBody` (optional), `htmlBody` (optional), `body` (optional Markdown by default; see [Markdown and plain-text bodies](#markdown-and-plain-text-bodies)), `format` (optional `"markdown"` or `"text"`), `inReplyTo` (optional array), `references` (optional array), `replyTo` (optional array), `attachments` (optional array — see [Email attachments on send](#email-attachments-on-send))
- **reply_email**: Reply to an existing email with proper threading headers (automatically builds In-Reply-To and References). Set `send=false` to save as draft instead of sending.
  - Parameters: `originalEmailId` (required), `to` (optional array, defaults to the original message's Reply-To address, then its sender), `cc` (optional array), `bcc` (optional array), `from` (optional), `textBody` (optional), `htmlBody` (optional), `body` (optional Markdown by default), `format` (optional `"markdown"` or `"text"`), `replyAll` (optional boolean, default false; adds original To/Cc recipients, excluding your own identities and duplicates; ignored when an explicit `to` is supplied), `quoteOriginal` (optional boolean, default false; appends the original quoted below the reply — attribution line and `> ` prefixes in text, `<blockquote>` in HTML), `send` (optional boolean, default: true; ambiguous values such as `"0"` are rejected instead of sending), `replyTo` (optional array), `attachments` (optional array — see [Email attachments on send](#email-attachments-on-send))
- **forward_email**: Forward an existing email: prefixes `Fwd: ` on the subject, quotes the original below an optional comment, and re-attaches the original attachments zero-copy unless `includeAttachments: false`. Set `send=false` to save as a draft instead of sending.
  - Parameters: `originalEmailId` (required), `to` (required — array or comma-separated string), `cc` (optional array), `bcc` (optional array), `from` (optional), `body` (optional Markdown comment), `format` (optional `"markdown"` or `"text"`), `includeAttachments` (optional boolean, default true), `send` (optional boolean, default true), `replyTo` (optional array)
- **create_draft**: Create an email draft (at least one of to/subject/body/attachments required; supports threading headers for reply drafts)
  - Parameters: `to` (optional array), `cc` (optional array), `bcc` (optional array), `from` (optional), `mailboxId` (optional), `subject` (optional), `textBody` (optional), `htmlBody` (optional), `body` (optional Markdown by default), `format` (optional `"markdown"` or `"text"`), `replyTo` (optional array), `inReplyTo` (optional array), `references` (optional array), `attachments` (optional array — see [Email attachments on send](#email-attachments-on-send))
- **edit_draft**: Save an updated replacement before deleting the original draft — only provided fields change; existing keywords (flags/labels), attachments, and every body part of an untouched MIME type are preserved. If a body part cannot be retrieved for preservation, the edit is rejected before anything is written. Returns the replacement's new email ID. State checks reject concurrent changes; if saving succeeds but cleanup fails, the error includes the replacement ID. Inspect both drafts rather than automatically repeating the edit.
  - Parameters: `emailId` (required), `to`, `cc`, `bcc`, `from`, `subject`, `textBody`, `htmlBody`, `body` (optional Markdown by default), `format` (optional `"markdown"` or `"text"`), `replyTo`, `attachments` (all optional)
- **send_draft**: Send an existing draft. If the post-send move-to-Sent/draft-keyword cleanup cannot be confirmed, the tool returns a warning with the message ID; do not resend it.
  - Parameters: `emailId` (required)
- **search_emails**: Search emails by content
  - Parameters: `query` (required), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `excludeDrafts` (optional, omit draft messages), `includeTrashSpam` (optional, default false)
  - Drafts are **included by default**. Set `excludeDrafts: true` to filter them out server-side.
  - Searches all mailboxes **except Trash and Spam by default**. Set `includeTrashSpam: true` to include Trash and Spam (for cleanup/verification flows, pass this or use `advanced_search` with an explicit Trash `mailboxId`).
- **get_recent_emails**: Get the most recent emails (inspired by JMAP-Samples top-ten). Results include `threadId` and `mailboxPaths`.
  - Parameters: `limit` (default: 10, max: 50), `mailboxName` (optional), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
  - When `mailboxName` is omitted, all mailboxes are searched **except Trash and Spam** unless `includeTrashSpam: true`. Pass a mailbox name (e.g. `'inbox'`, `'sent'`) to scope to one folder.
  - If the result is empty but matching messages exist only in Trash/Spam, a `notes` entry says how many were hidden.
- **search_emails_metadata**: Search emails by content, returning metadata only (Trash and Spam excluded by default)
  - Parameters: `query` (required), `limit` (default: 20, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
- **mark_email_read**: Mark an email as read or unread
  - Parameters: `emailId` (required), `read` (default: true)
- **pin_email**: Pin or unpin an email
  - Parameters: `emailId` (required), `pinned` (default: true)
- **set_memo**: Set, replace, or clear the private memo attached to an email (Fastmail memos). Memos are stored as plain-text emails in the mailbox with role `memos`, linked by an `In-Reply-To` header to the target message ID with keywords `$memo` and `$seen`. Pass an empty or whitespace-only `memo` to clear. Requires the Memos mailbox to exist — open Memos in the Fastmail web app once if it has never been used.
  - Parameters: `emailId` (required), `memo` (required string; empty clears)
- **archive_email**: Archive an email — moves it and marks it read in one atomic step
  - Parameters: `emailId` (required), `targetMailboxId` (required)
- **delete_email**: Delete an email (move to trash)
  - Parameters: `emailId` (required)
- **move_email**: Move an email to a different mailbox (replaces all mailboxes)
  - Parameters: `emailId` (required), `targetMailboxId` (required)
- **add_labels**: Add labels (mailboxes) to an email without removing existing ones
  - Parameters: `emailId` (required), `mailboxIds` (required array)
- **remove_labels**: Remove specific labels (mailboxes) from an email
  - Parameters: `emailId` (required), `mailboxIds` (required array)

### Advanced Email Features

- **get_email_attachments**: Get list of attachments for an email
  - Parameters: `emailId` (required)
- **download_attachment**: Download an email attachment. If savePath is provided, saves the file to disk and returns the file path and size. Otherwise returns a download URL.
  - Parameters: `emailId` (required), `attachmentId` (required), `savePath` (optional)
  - `savePath` may be absolute or relative. Relative paths (including a bare filename) resolve against the download directory, so an attachment lands there in one step. Absolute paths must fall within that directory; traversal or symlink escape outside it is rejected. To save directly into your own location, set `FASTMAIL_DOWNLOAD_DIR` to that root — confinement stays on, scoped to the directory you choose.
- **save_attachment_to_webdav**: Save an attachment directly to WebDAV cloud storage (Fastmail Files, Nextcloud, ...) without touching local disk
  - Parameters: `emailId` (required), `attachmentId` (required), `remotePath` (required, relative), `overwrite` (default false), `createParents` (default true)
  - The storage server and credentials come from `FASTMAIL_WEBDAV_*` env config; the tool only chooses the relative path beneath that base. Existing files are never replaced unless `overwrite: true`.
- **upload_attachment**: Upload a local file or base64 content to Fastmail as a JMAP blob and return `{ blobId, name, type, size }`. Pass `{ blobId, name, type }` in the `attachments` array of any composing tool to reuse it (useful when the model client holds bytes but shares no local disk with the server).
  - Parameters: exactly one of `localPath` (a file inside `FASTMAIL_DOWNLOAD_DIR`, same confinement as downloads) or `content` (standard base64, with `name`); optional `name` (filename override), `type` (MIME override)
- **advanced_search**: Advanced email search with multiple criteria
  - Parameters: `query` (optional), `from` (optional), `to` (optional), `subject` (optional), `hasAttachment` (optional), `isUnread` (optional), `isPinned` (optional), `mailboxId` (optional), `requiredMailboxIds` (optional array — email must be in ALL of these), `excludeMailboxIds` (optional array — exclude emails in any of these), `after` (optional), `before` (optional), `limit` (default: 50, max: 100), `ascending` (optional, oldest first), `includeTrashSpam` (optional, default false)
  - Unscoped searches exclude **Trash and Spam** by default; set `includeTrashSpam: true` to include them. Explicit mailbox scopes (`mailboxId`/`requiredMailboxIds`) are honored as given.
- **advanced_search_metadata**: Same filters as `advanced_search`, metadata-only results (no body content; Trash/Spam excluded by default for unscoped searches)
- **get_thread**: Get all emails in a conversation thread
  - Parameters: `threadId` (required), `includeDrafts` (optional, include in-progress drafts)
  - Draft messages are **excluded by default** (an in-progress reply is noise when reading a conversation). Set `includeDrafts: true` to include them. Drafts are identified by the `$draft` keyword, so the asymmetry with `search_emails` (which includes drafts by default) is deliberate: a search should still find everything you've written.
- **get_thread_metadata**: Get all emails in a thread, metadata only. Also accepts an email ID and resolves its parent thread.
  - Parameters: `threadId` (required), `includeDrafts` (optional, include in-progress drafts; excluded by default)

### Email Statistics & Analytics

- **get_mailbox_stats**: Get statistics for a mailbox (unread count, total emails, etc.)
  - Parameters: `mailboxId` (optional, defaults to all mailboxes)
- **get_account_summary**: Get overall account summary with statistics

### Bulk Operations

- **bulk_mark_read**: Mark multiple emails as read/unread
  - Parameters: `emailIds` (required array), `read` (default: true)
- **bulk_pin**: Pin or unpin multiple emails
  - Parameters: `emailIds` (required array), `pinned` (default: true)
- **bulk_move**: Move multiple emails to a mailbox
  - Parameters: `emailIds` (required array), `targetMailboxId` (required)
- **bulk_delete**: Delete multiple emails (move to trash)
  - Parameters: `emailIds` (required array)
- **bulk_add_labels**: Add labels to multiple emails simultaneously
  - Parameters: `emailIds` (required array), `mailboxIds` (required array)
- **bulk_remove_labels**: Remove labels from multiple emails simultaneously
  - Parameters: `emailIds` (required array), `mailboxIds` (required array)

### Contact Tools

- **list_contacts**: List all contacts
  - Parameters: `limit` (default: 50, max: 200)
- **get_contact**: Get a specific contact by ID
  - Parameters: `contactId` (required)
- **search_contacts**: Search contacts by name or email
  - Parameters: `query` (required), `limit` (default: 20, max: 100)
- **create_contact**: Create a new contact (requires read-write contacts scope on the API token)
  - Parameters: `name` `{given, surname, full}`, `emails` `[{address, label}]`, `phones` `[{number, label}]`, `addresses` `[{full, label}]`, `notes`, `addressBookId` (all optional, but a name or one email is required)
- **update_contact**: Update an existing contact — each provided field **wholly replaces** the stored value (`emails: []` / `phones: []` / `addresses: []` removes them; `notes: ""` clears the note); unspecified fields are untouched
  - Parameters: `contactId` (required), same fields as create, `expectState` (optional JMAP state precondition)
- **delete_contact**: Permanently delete a contact (cannot be undone)
  - Parameters: `contactId` (required), `expectState` (optional)

### Calendar Tools

- **list_calendars**: List all calendars
- **list_calendar_events**: List calendar events (core fields only — no participants for token efficiency). Pass `query` to search by topic across title, description, location, organizer, and participant names/emails (case-insensitive); the limit applies after filtering.
  - Parameters: `calendarId` (optional), `startDate` (optional, ISO 8601), `endDate` (optional, ISO 8601), `query` (optional text filter), `limit` (default: 50, max: 500)
- **get_calendar_event**: Get a specific calendar event by ID. Returns organizer and participants when available.
  - Parameters: `eventId` (required)
- **create_calendar_event**: Create a new calendar event. Supports date-only (e.g. `2026-04-01`) for all-day events. DTEND is exclusive per RFC 5545 — a one-day event on April 1 needs `end: "2026-04-02"`. Optional `transparency` (`OPAQUE`/`TRANSPARENT`) sets the iCal TRANSP free/busy flag.
  - Parameters: `calendarId` (required), `title` (required), `description` (optional), `start` (required, ISO 8601 or date-only), `end` (required, ISO 8601 or date-only), `location` (optional), `transparency` (optional, `OPAQUE`/`TRANSPARENT`), `timeZone` (optional IANA name, e.g. `Europe/London`; tags local `start`/`end` with that TZID so the event keeps its wall-clock time across DST), `participants` (optional array of `{email, name?}`)
- **update_calendar_event**: Patch an existing calendar event. Preserves all existing data (attendees, reminders, recurrence rules, etc.) not being changed. Omit a field to leave it unchanged; passing an empty or whitespace-only string for `title`, `description`, or `location` is rejected (it won't silently blank the property). To delete `description`, `location`, or `transparency`, list them in `clearFields`. Floating times (no Z/offset) preserve the original timezone. WARNING: providing `participants` replaces ALL existing attendee data; `participants: []` removes all attendees (and the now-orphaned ORGANIZER).
  - Parameters: `eventId` (required), `title`, `description`, `start`, `end`, `location`, `transparency` (`OPAQUE`/`TRANSPARENT`), `timeZone` (IANA name; applies to `start`/`end` passed in the same call), `participants` (array of `{email, name?}`), `clearFields` (array of `"description"`/`"location"`/`"transparency"` to delete), `confirmRecurring` (boolean)
- **rsvp_event**: Respond to a calendar invitation by setting your attendee `PARTSTAT` (`accepted`, `declined`, or `tentative`) on the event. Your address defaults to the CalDAV username; pass `attendee` to override. Fails if you are only the organizer or no matching attendee exists. For recurring events this updates the series (master VEVENT), matching `update_calendar_event`.
  - Parameters: `eventId` (required — UID or exact object URL), `response` (required — `accepted`, `declined`, or `tentative`), `attendee` (optional email override)
- **delete_calendar_event**: Delete a calendar event by UID or exact object URL. If a UID matches events in multiple calendars the call is rejected as ambiguous; pass the exact URL to pick one. Deleting a recurring event removes the entire series and requires `confirmRecurring: true`.
  - Parameters: `eventId` (required)

#### Calendar known limitations

- **Recurring events**: Only "all events" modification is supported (master VEVENT). "This event only" or "this and future events" are not supported. Changing start/end on recurring events with exception overrides requires `confirmRecurring: true` — orphaned exceptions are pruned to prevent server errors. Deleting a recurring event also requires `confirmRecurring: true` because it removes the entire series. `rsvp_event` likewise updates the series attendee status.
- **Attendee parameters**: RSVP, ROLE, CUTYPE and other attendee parameters are parsed on read. `rsvp_event` sets `PARTSTAT` on an existing ATTENDEE line (preserving its other parameters and unknown properties); create/update still accept only `email` and `name`.

### Identity & Testing Tools

- **list_identities**: List sending identities (email addresses that can be used for sending)
- **check_function_availability**: Check which functions are available based on account permissions (includes the server `version` and setup guidance). Calendar tools run over CalDAV, so calendar is reported available when CalDAV credentials are configured, regardless of the JMAP calendar capability.
- **test_bulk_operations**: Opt-in developer/testing tool, hidden from `tools/list` and availability unless `FASTMAIL_ENABLE_TEST_TOOLS=1` (or `true`/`yes`/`on`). Safely tests bulk operations with dry-run mode.
  - Parameters: `dryRun` (default: true), `limit` (default: 3)

## API Information

This server uses the JMAP (JSON Meta Application Protocol) API provided by Fastmail. JMAP is a modern, efficient alternative to IMAP for email access.

### Inspired by Fastmail JMAP-Samples

Many features in this MCP server are inspired by the official [Fastmail JMAP-Samples](https://github.com/fastmail/JMAP-Samples) repository, including:
- Recent emails retrieval (based on top-ten example)
- Email management operations
- Efficient chained JMAP method calls

### Authentication
The server uses bearer token authentication with Fastmail's API. API tokens provide secure access without exposing your main account password.

### Rate Limits
Fastmail applies rate limits to API requests. JMAP requests use a bounded timeout and retry HTTP 429 responses with a capped `Retry-After` delay; excessive requests may still be throttled.

## CalDAV Calendar Support

Fastmail does not currently expose calendar access via JMAP API tokens — the `urn:ietf:params:jmap:calendars` scope is not available because the JMAP Calendars specification is still an IETF Internet-Draft ([draft-ietf-jmap-calendars](https://datatracker.ietf.org/doc/draft-ietf-jmap-calendars/)). Fastmail has stated they will add JMAP calendar support once the spec becomes an RFC, but there is no public timeline.

However, Fastmail fully supports **CalDAV** for calendar access via `caldav.fastmail.com`. All calendar tools use CalDAV directly.

### Setup

1. Create an app-specific password on Fastmail:
   - Go to **Settings → Privacy & Security → Manage app passwords**
   - Create a new app password (you can name it "CalDAV MCP" or similar)

2. Set the following environment variables:
   ```bash
   export FASTMAIL_CALDAV_USERNAME="your-email@fastmail.com"
   export FASTMAIL_CALDAV_PASSWORD="your-app-specific-password"
   # Optional: display name for ORGANIZER when creating events with participants
   export FASTMAIL_CALDAV_DISPLAY_NAME="Your Name"
   ```

When these variables are set, all calendar tools are available. When they are not set, calendar tools will return an error with setup instructions.

### WebDAV file storage (optional)

`save_attachment_to_webdav` saves attachments straight to cloud storage. Configure the target (never supplied by tools at runtime — this is deliberate, so a misbehaving caller cannot redirect uploads):

```bash
# Fastmail Files:
export FASTMAIL_WEBDAV_URL="https://myfiles.fastmail.com/"
export FASTMAIL_WEBDAV_USERNAME="your-email@fastmail.com"
export FASTMAIL_WEBDAV_PASSWORD="app-password-with-files-scope"

# ...or any WebDAV server, e.g. Nextcloud:
# export FASTMAIL_WEBDAV_URL="https://cloud.example.com/remote.php/dav/files/USERNAME/"
```

The URL must be HTTPS. Note: Fastmail Files ignores the WebDAV `If-None-Match` precondition, so the tool performs an explicit existence check before non-overwrite uploads.

### Masked email authoring and sending

Draft authoring and sending accept an explicit `from` address that matches a
sending identity (including wildcard identities), or an owned Fastmail Masked
Email address in the `enabled` or `disabled` state. `enabled` masks receive mail
normally; `disabled` masks still allow outgoing mail while incoming mail is
routed to Trash. `pending` and `deleted` masks are rejected. Mask ownership and
state are verified with [Fastmail's Masked Email API](https://www.fastmail.com/dev/#masked-email-api)
on the mail account for every authoring or send operation, even when a matching
or wildcard sending identity already exists; received-message headers alone are
not proof of ownership. If this API is unavailable, errors, or the token lacks
the Masked Email scope, an existing matching sending identity is still accepted;
a sender that is not a verified identity is rejected. Malformed ownership
responses fail closed.

`create_draft`, `edit_draft`, and `reply_email` with `send=false` do not create
sending identities. Editing a reply draft preserves its `In-Reply-To` and
`References` headers, including when the subject changes.

On an explicit send (`send_email`, `send_draft`, or `reply_email` with `send=true`,
which is the default), an owned mask without a matching identity first gets a
persistent sending identity through standard JMAP `Identity/set`. This identity
uses the masked address and an empty display name; it does not copy the primary
identity's name, reply-to address, Bcc, or signatures. Later sends reuse it
through `Identity/get` after rechecking the current mask state, so a mask that
has since become `deleted` or `pending` is rejected before writing mail. The
server must permit identity creation: a denial or missing returned identity ID
stops before mail creation or submission. If a later send step fails, the newly
created identity may remain for reuse. No mask is created, enabled, disabled, or
deleted by these tools.

### Markdown and plain-text bodies

Composing tools (`send_email`, `reply_email`, `forward_email`, `create_draft`, `edit_draft`) accept an optional `body` string plus `format`:

- `format: "markdown"` (the default when `format` is omitted): `body` is converted with GFM Markdown into an HTML alternative, while the original Markdown text is kept as the plain-text alternative. Raw HTML in the Markdown is escaped (not emitted), and unsafe link/image schemes (`javascript:`, `data:`, ...) are dropped.
- `format: "text"`: `body` is sent as plain text only.
- `body` cannot be combined with `textBody`/`htmlBody`; omit `body` to use the explicit body fields as before.

`reply_email` also accepts `replyAll` (adds original To/Cc recipients, excluding your own identities and duplicates) and `quoteOriginal` (appends the original quoted below your reply: an attribution line with `> ` prefixes in text, a `<blockquote>` in HTML). `forward_email` quotes the original below an optional comment, sets a `Fwd:` subject, and re-attaches original attachments by blob reference unless `includeAttachments: false`.

### Email attachments on send

`send_email`, `create_draft`, `edit_draft`, `reply_email`, and `forward_email` accept an `attachments` array. Each entry uses exactly one source:

- `{ "localPath": "report.pdf" }` — a file inside `FASTMAIL_DOWNLOAD_DIR` (same confinement as downloads)
- `{ "content": "<standard base64>", "name": "report.pdf" }` — inline bytes uploaded to a JMAP blob (use when the file is not on this server's disk)
- `{ "emailId": "...", "attachmentId": "..." }` — re-attach from an existing email (zero-copy: no bytes are transferred)
- `{ "blobId": "...", "name": "...", "type": "..." }` — an already-uploaded JMAP blob

`upload_attachment` uploads a local file or base64 content separately and returns `{ blobId, name, type, size }` for reuse as a `blobId` source. Uploads respect the server's `maxSizeUpload` (~50 MB on Fastmail). Editing a draft preserves its existing attachments.

### Identity signatures

Automatic signatures are disabled by default. To enable them, set `FASTMAIL_AUTO_SIGNATURE`
to `1`, `true`, `yes`, or `on` in the server's environment (Claude Desktop extension users
can toggle **Automatic Email Signatures** in the extension settings).

The descriptions of `send_email`, `reply_email`, `forward_email`, `create_draft`, and `edit_draft` explicitly
state whether automatic signatures are enabled or disabled. When enabled, the server adds a
signature only if the resolved sending JMAP identity (RFC 8621 §6.1) has a nonblank signature
configured for that body part's format.

An exact identity match for `from` takes priority over a wildcard such as `*@example.com`,
even when the exact identity has no signature.

- Each body part is signed with its matching signature: `textBody` gets `textSignature`,
  `htmlBody` gets `htmlSignature`. A part you did not supply is never created, so a plain-text
  message stays plain text. Blank or whitespace-only `htmlBody` values are preserved.
- In a full HTML document, the signature goes before the closing `</body>` tag, or before
  `</html>` if there is no closing `</body>`.
- For common quoted replies (lines starting with `>`, an `On ... wrote:`
  attribution, or an HTML `<blockquote>`), the server tries to place the signature above
  the quote. Other quote formats may go unrecognized.
- Identities with no signature configured are left alone. Fastmail stores placeholders (`"\n"`,
  `<div><br></div>`) for these, and appending them would add nothing but whitespace.
- Replaying a simple body with the same signature at the insertion point avoids a duplicate.
  Edited signatures or complex formatting may still result in duplicates.
- With automatic signatures enabled, changing the `from` address in `edit_draft` (including
  switching to a Masked Email address) requires explicitly replacing every existing body
  format. If any is omitted, the edit fails before any writes. Remove the old signature from
  both `textBody` and `htmlBody` when supplying them. The server does not strip it.
- If the address stays the same, `edit_draft` signs only the parts you replace and preserves
  omitted parts. With automatic signatures disabled, omitted parts are preserved even when
  the address changes.
- `send_draft` does not sign — it submits an already-composed draft as-is.

To change what is appended, edit the signature on the identity in Fastmail
(Settings → Identities); this server does not define signatures of its own.

### Contacts write scope

`create_contact` / `update_contact` / `delete_contact` need the API token to have **read-write** contacts scope (Settings → Privacy & Security → API tokens). Read-only tokens keep the three read tools working and fail writes with a `forbidden` error.

## Development

### Project Structure
```
src/
├── index.ts               # Main MCP server implementation
├── auth.ts                # Authentication handling
├── jmap-client.ts         # JMAP client wrapper
├── contacts-calendar.ts   # Contacts extensions (JMAP)
├── caldav-client.ts       # CalDAV calendar client (the calendar path — JMAP calendars are not available)
├── webdav-files-client.ts # WebDAV file storage client (save_attachment_to_webdav)
├── url-validation.ts      # Base-URL allowlist / HTTPS validation
├── coerce.ts              # Input coercion helpers
├── markdown.ts            # Markdown body conversion (marked) for composing tools
├── jmap-memo.ts           # Email memos (set_memo) via JMAP
├── signature.ts           # Identity signature application (textSignature / htmlSignature)
└── *.test.ts              # Unit tests (colocated)
```

### Building
```bash
npm run build
```

### Development Mode
```bash
npm run dev
```

## License

MIT

## Contributing

Contributions are welcome! Please ensure that:
1. Code follows the existing style
2. All functions are properly typed
3. Error handling is implemented
4. Documentation is updated for new features

## Troubleshooting

### Common Issues

1. **Authentication Errors**: Ensure your API token is valid and has the necessary permissions
2. **Missing Dependencies**: Run `npm install` to ensure all dependencies are installed  
3. **Build Errors**: Check that TypeScript compilation completes without errors using `npm run build`
4. **Calendar/Contacts "Forbidden" Errors**: Use `check_function_availability` to see setup guidance

### Email Tools Failing with Serialization Errors?

If `get_email`, `list_emails`, `search_emails`, or `advanced_search` fail with "content serialization" or "Cannot read properties of undefined" errors, upgrade to v1.7.1 or later (any current release includes the fix). This was caused by incomplete JMAP response validation that surfaced after the MCP SDK v1.x upgrade added stricter result checking.

### Calendar Not Working?

Calendar tools run over CalDAV, not JMAP. If they return "CalDAV not configured", set `FASTMAIL_CALDAV_USERNAME` and `FASTMAIL_CALDAV_PASSWORD` (see [CalDAV Calendar Support](#caldav-calendar-support)).

### Contacts Not Working?

If contacts functions return "Forbidden" errors:

1. **API Token Scope**: writes (`create_contact`/`update_contact`/`delete_contact`) need read-write contacts scope (see [Contacts write scope](#contacts-write-scope))
2. **Account Plan**: the contacts API may require certain Fastmail plans

`Contact not found` / `Calendar event not found` errors mean the ID is stale — re-list and retry.

**Solution**: Run `check_function_availability` for step-by-step setup guidance.

### Testing Your Setup

Use the built-in testing tools:
- **check_function_availability**: See what's available and get setup help
- **test_bulk_operations**: Opt-in (`FASTMAIL_ENABLE_TEST_TOOLS=1`) safe dry-run bulk operation test

For more detailed error information, check the console output when running the server.

## Privacy & Security

- API tokens are stored encrypted by Claude Desktop when installed via the MCPB and are never logged by this server.
- Error messages are scrubbed of credentials before they reach the MCP client: `Bearer`/`Basic` auth headers, Fastmail `fmu…` token shapes, and the exact configured secrets (API token, CalDAV/WebDAV passwords and usernames) are replaced with `[REDACTED]`. Server-provided error descriptions are passed through so failures stay diagnosable and may echo values from the request or response.
- Tool responses may include your email metadata/content by design (e.g., listing emails) but internal identifiers and credentials are not disclosed beyond what Fastmail returns for the requested data.
- The server's own log output is limited to static startup messages.

### Prompt-injection safety

Email, calendar, and contact content returned by this server is untrusted input. An
assistant that reads a malicious message could be induced to call tools that send mail,
delete or overwrite data, move or relabel mail, or change contacts and calendar events.
Defenses in this server:

- **Tool annotations**: every tool declares MCP `annotations` (`readOnlyHint`,
  `destructiveHint`, `idempotentHint`, `openWorldHint`) so clients that honor them can
  gate or confirm risky calls.
- **Confirmation gate**: enabled by setting `FASTMAIL_REQUIRE_CONFIRM` to `1`, `true`,
  `yes`, or `on` (MCPB users: **Require Confirmation**, on by default; unset means off
  for direct/clone runs). When enabled, the following tools
  require `confirm: true`; missing, false, or ambiguous values are rejected with
  `InvalidParams` before any network call:
  - `send_email`, `send_draft`, `forward_email`, `reply_email` when it sends (`send: false` draft
    saves do not require it), and `rsvp_event`
  - `edit_draft`
  - `delete_email`, `bulk_delete`, `delete_contact`, `delete_calendar_event`
  - `move_email`, `archive_email`, `remove_labels`, `bulk_move`, `bulk_remove_labels`
  - `update_contact`, `update_calendar_event`
  - `test_bulk_operations` when `dryRun: false`
  - `save_attachment_to_webdav` when `overwrite: true`
  - `download_attachment` when `savePath` names an existing entry in the download directory
  - Deleting a recurring calendar event still also requires `confirmRecurring: true`.
  - Every tool advertised with `destructiveHint: true` is gated (enforced by a test).
- **Metadata-only reads**: `list_emails_metadata`, `get_email_metadata`,
  `search_emails_metadata`, `advanced_search_metadata`, and `get_thread_metadata` return
  headers without bodies/previews when the workflow does not need content.
- **Leaner email responses**: `get_email` returns text by default (HTML only with
  `includeHtml: true` or when no usable text body exists); search/list tools exclude
  Trash and Spam by default (`includeTrashSpam: true` to opt in) and report hidden
  Trash/Spam matches in `notes` when an unscoped search would otherwise be empty;
  previews strip invisible Fastmail padding characters and collapse/trim whitespace;
  null fields and internal `$x-*` keywords are omitted; results include
  `mailboxIds`/`mailboxPaths`. Unknown tool parameters are rejected.
- **Confinement**: local attachment reads/writes stay inside `FASTMAIL_DOWNLOAD_DIR`;
  WebDAV paths are relative under the configured base URL; credentials never travel to
  unconfigured hosts or through redirects.
- **Recommendation**: use a least-privilege Fastmail API token, enable
  `FASTMAIL_REQUIRE_CONFIRM`, and keep your MCP client's approval prompts enabled for
  destructive tools.
