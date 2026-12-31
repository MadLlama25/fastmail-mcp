import { coerceStrictBool } from './coerce.js';
import { escapeHtml } from './markdown.js';

// Pure decisions behind the reply_email / forward_email tool handlers, kept
// outside index.ts so they can be unit-tested without booting the stdio server.

function extractAddresses(value: unknown): string[] {
  if (!Array.isArray(value)) return [];
  return value
    .map((entry: any) => (typeof entry === 'string' ? entry : entry?.email))
    .filter((email: unknown): email is string => typeof email === 'string' && email.trim().length > 0);
}

function dedupeAddresses(addresses: string[], exclude: string[] = []): string[] {
  const seen = new Set(exclude.map((address) => address.trim().toLowerCase()));
  const result: string[] = [];
  for (const address of addresses) {
    const trimmed = address.trim();
    const key = trimmed.toLowerCase();
    if (!key || seen.has(key)) continue;
    seen.add(key);
    result.push(trimmed);
  }
  return result;
}

export interface ReplyOriginal {
  from?: unknown;
  replyTo?: unknown;
  to?: unknown;
  cc?: unknown;
}

export interface ReplyRecipientOptions {
  replyAll?: boolean;
  ownAddresses?: string[];
}

/**
 * Recipients for a reply: an explicit `to` always wins; otherwise prefer the
 * original message's Reply-To addresses (where the sender asked replies to go)
 * and fall back to From only when Reply-To is absent/empty.
 *
 * With `replyAll`, the original To/Cc are added as well, minus the user's own
 * addresses and any duplicate (case-insensitive) recipient.
 */
export function resolveReplyRecipients(
  explicitTo: string[] | undefined,
  original: ReplyOriginal,
  options: ReplyRecipientOptions = {},
): string[] {
  if (explicitTo && explicitTo.length > 0) return explicitTo;
  const replyTo = extractAddresses(original.replyTo);
  const primary = replyTo.length > 0 ? replyTo : extractAddresses(original.from);
  if (!options.replyAll) return primary;
  return dedupeAddresses(
    [...primary, ...extractAddresses(original.to), ...extractAddresses(original.cc)],
    options.ownAddresses ?? [],
  );
}

/**
 * Whether reply_email should submit immediately. Omitted `send` keeps the
 * documented default (true); ambiguous values throw instead of sending.
 */
export function shouldSendReply(send: unknown): boolean {
  return coerceStrictBool(send, 'send') ?? true;
}

/** Same send/draft coercion for forward_email. */
export function shouldSendForward(send: unknown): boolean {
  return coerceStrictBool(send, 'send') ?? true;
}

export interface QuotableEmail {
  from?: unknown;
  to?: unknown;
  cc?: unknown;
  subject?: string;
  receivedAt?: string;
  sentAt?: string;
  textBody?: unknown;
  htmlBody?: unknown;
  bodyValues?: Record<string, { value?: unknown }>;
}

function emailBody(email: QuotableEmail, kind: 'textBody' | 'htmlBody'): string | undefined {
  const parts = Array.isArray(email[kind]) ? (email[kind] as any[]) : [];
  const values = email.bodyValues && typeof email.bodyValues === 'object' ? email.bodyValues : {};
  for (const part of parts) {
    const partId = part?.partId;
    const value = partId ? values[partId]?.value : undefined;
    if (typeof value === 'string') return value;
  }
  return undefined;
}

function formatAddress(entry: any): string {
  if (typeof entry === 'string') return entry;
  if (!entry || typeof entry !== 'object') return '';
  const email = typeof entry.email === 'string' ? entry.email : '';
  const name = typeof entry.name === 'string' ? entry.name.trim() : '';
  if (name && email) return `${name} <${email}>`;
  return name || email;
}

function formatAddressList(value: unknown): string {
  if (!Array.isArray(value)) return typeof value === 'string' ? value : '';
  return value.map(formatAddress).filter(Boolean).join(', ');
}

function senderLabel(email: QuotableEmail): string {
  const from = Array.isArray(email.from) ? email.from.map(formatAddress).filter(Boolean).join(', ') : '';
  return from || 'someone';
}

function formatDate(email: QuotableEmail): string | undefined {
  const raw = email.receivedAt || email.sentAt;
  if (typeof raw !== 'string' || !raw.trim()) return undefined;
  const date = new Date(raw);
  return Number.isNaN(date.getTime()) ? raw : date.toUTCString();
}

/** Attribution line, e.g. "On Tue, 07 Apr 2026 14:00:00 GMT, Alice <alice@example.com> wrote:". */
export function replyAttribution(email: QuotableEmail): string {
  const date = formatDate(email);
  const sender = senderLabel(email);
  return date ? `On ${date}, ${sender} wrote:` : `On ${sender} wrote:`;
}

/**
 * Plain-text reply with the original quoted below the new body using `> `
 * prefixes. Returns the new body unchanged when the original has no text body.
 */
export function buildQuotedTextReply(email: QuotableEmail, body?: string): string {
  const original = emailBody(email, 'textBody');
  if (!original) return body ?? '';
  const quoted = original
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((line) => (line.length > 0 ? `> ${line}` : '>'))
    .join('\n');
  const attribution = replyAttribution(email);
  return [body, `${attribution}\n${quoted}`].filter((part) => part !== undefined && part !== '').join('\n\n');
}

/**
 * HTML reply with the original wrapped in a blockquote. Falls back to an
 * escaped plain-text original when the message has no HTML part.
 */
export function buildQuotedHtmlReply(email: QuotableEmail, bodyHtml?: string): string {
  const originalHtml = emailBody(email, 'htmlBody');
  const originalText = emailBody(email, 'textBody');
  if (!originalHtml && !originalText) return bodyHtml ?? '';
  const attribution = `<div>${escapeHtml(replyAttribution(email))}</div>`;
  const quoted = originalHtml
    ? `<blockquote>\n${originalHtml}\n</blockquote>`
    : `<blockquote>\n<p>${escapeHtml(originalText ?? '').replace(/\r?\n/g, '<br>\n')}</p>\n</blockquote>`;
  return [bodyHtml, `${attribution}\n${quoted}`].filter((part) => part !== undefined && part !== '').join('\n\n');
}

export function buildForwardSubject(subject?: string): string {
  const trimmed = (subject ?? '').trim();
  if (/^Fwd?:/i.test(trimmed)) return trimmed;
  return trimmed ? `Fwd: ${trimmed}` : 'Fwd:';
}

function forwardHeaderLines(email: QuotableEmail): string[] {
  const lines: string[] = [];
  const from = formatAddressList(email.from);
  const date = formatDate(email);
  const to = formatAddressList(email.to);
  const cc = formatAddressList(email.cc);
  if (from) lines.push(`From: ${from}`);
  if (date) lines.push(`Date: ${date}`);
  if (email.subject) lines.push(`Subject: ${email.subject}`);
  if (to) lines.push(`To: ${to}`);
  if (cc) lines.push(`Cc: ${cc}`);
  return lines;
}

/** Plain-text forward: optional comment, header block, then the original text. */
export function buildForwardTextBody(email: QuotableEmail, comment?: string): string {
  const header = ['---------- Forwarded message ---------', ...forwardHeaderLines(email)].join('\n');
  const original = emailBody(email, 'textBody') ?? '';
  return [comment, `${header}\n\n${original}`.trimEnd()].filter((part) => part !== undefined && part !== '').join('\n\n');
}

/** HTML forward: optional comment HTML, escaped header block, then the original HTML. */
export function buildForwardHtmlBody(email: QuotableEmail, commentHtml?: string): string {
  const header = ['---------- Forwarded message ---------', ...forwardHeaderLines(email)].join('\n');
  const originalHtml = emailBody(email, 'htmlBody');
  const originalText = emailBody(email, 'textBody') ?? '';
  const forwardedBody = originalHtml
    ? originalHtml
    : `<p>${escapeHtml(originalText).replace(/\r?\n/g, '<br>\n')}</p>`;
  return [
    commentHtml,
    `<div>\n<pre>${escapeHtml(header)}</pre>\n${forwardedBody}\n</div>`,
  ].filter((part) => part !== undefined && part !== '').join('\n\n');
}
