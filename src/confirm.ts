import { ErrorCode, McpError } from '@modelcontextprotocol/sdk/types.js';
import { coerceStrictBool } from './coerce.js';

/**
 * Opt-in confirmation gate for high-impact tools. When the operator sets
 * FASTMAIL_REQUIRE_CONFIRM (1/true/yes/on), callers must pass confirm: true
 * after verifying the target — a prompt-injected email cannot trigger a send,
 * delete, or overwrite with a forgotten flag. Off by default so existing
 * callers keep working unchanged.
 */
export function confirmationRequired(env: NodeJS.ProcessEnv = process.env): boolean {
  const raw = env.FASTMAIL_REQUIRE_CONFIRM
    ?? env.USER_CONFIG_FASTMAIL_REQUIRE_CONFIRM
    ?? env.USER_CONFIG_fastmail_require_confirm
    ?? env.fastmail_require_confirm;
  if (typeof raw !== 'string') return false;
  const trimmed = raw.trim();
  // Ignore unresolved DXT config placeholders like "${user_config...}".
  if (!trimmed || /\$\{[^}]+\}/.test(trimmed)) return false;
  return ['1', 'true', 'yes', 'on'].includes(trimmed.toLowerCase());
}

/**
 * Validate the caller's `confirm` value and, when confirmation is required,
 * require it to be exactly true. Ambiguous values fail closed via
 * coerceStrictBool. Returns the coerced boolean when confirmation is not
 * required (or undefined when omitted).
 */
export function requireConfirmation(
  confirm: unknown,
  action: string,
  env: NodeJS.ProcessEnv = process.env,
): boolean | undefined {
  const value = coerceStrictBool(confirm, 'confirm');
  if (confirmationRequired(env) && value !== true) {
    throw new McpError(
      ErrorCode.InvalidParams,
      `Confirmation required to ${action}. Re-run with confirm: true after verifying the target.`,
    );
  }
  return value;
}
