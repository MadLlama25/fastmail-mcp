import { coerceStrictBool } from './coerce.js';

// Pure decisions behind the reply_email tool handler, kept outside index.ts so
// they can be unit-tested without booting the stdio server.

function extractAddresses(value: unknown): string[] {
  if (!Array.isArray(value)) return [];
  return value
    .map((entry: any) => (typeof entry === 'string' ? entry : entry?.email))
    .filter((email: unknown): email is string => typeof email === 'string' && email.trim().length > 0);
}

/**
 * Recipients for a reply: an explicit `to` always wins; otherwise prefer the
 * original message's Reply-To addresses (where the sender asked replies to go)
 * and fall back to From only when Reply-To is absent/empty.
 */
export function resolveReplyRecipients(
  explicitTo: string[] | undefined,
  original: { from?: unknown; replyTo?: unknown },
): string[] {
  if (explicitTo && explicitTo.length > 0) return explicitTo;
  const replyTo = extractAddresses(original.replyTo);
  return replyTo.length > 0 ? replyTo : extractAddresses(original.from);
}

/**
 * Whether reply_email should submit immediately. Omitted `send` keeps the
 * documented default (true); ambiguous values throw instead of sending.
 */
export function shouldSendReply(send: unknown): boolean {
  return coerceStrictBool(send, 'send') ?? true;
}
