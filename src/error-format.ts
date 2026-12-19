import { redactBearerTokens } from './coerce.js';

// PostSendCleanupError means the message was already accepted for delivery.
// Surface it as a warning (not a generic failure, which invites a resend), but
// still scrub any credential-shaped detail embedded in the message.
export function formatPostSendCleanupWarning(message: string): string {
  return `WARNING: ${redactBearerTokens(message)}`;
}
