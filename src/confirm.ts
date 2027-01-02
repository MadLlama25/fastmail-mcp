import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { coerceStrictBool } from './coerce.js';

/**
 * Opt-in confirmation gate for high-impact tools. When the operator sets
 * FASTMAIL_REQUIRE_CONFIRM (1/true/yes/on), callers must pass confirm: true
 * after verifying the target — a prompt-injected email cannot trigger a send,
 * delete, or overwrite with a forgotten flag. Off when the variable is unset
 * (direct/clone runs); the MCPB bundle ships the user-config default on.
 */
export function confirmationRequired(env: NodeJS.ProcessEnv = process.env): boolean {
  const keys = [
    'FASTMAIL_REQUIRE_CONFIRM',
    'USER_CONFIG_FASTMAIL_REQUIRE_CONFIRM',
    'USER_CONFIG_fastmail_require_confirm',
    'fastmail_require_confirm',
  ];
  for (const key of keys) {
    const raw = env[key];
    if (typeof raw !== 'string') continue;
    const trimmed = raw.trim();
    // Skip unset/blank values and unresolved MCPB config placeholders like
    // "${user_config...}" so a later fallback key can still take effect.
    if (!trimmed || /\$\{[^}]+\}/.test(trimmed)) continue;
    const normalized = trimmed.toLowerCase();
    if (['1', 'true', 'yes', 'on'].includes(normalized)) return true;
    if (['0', 'false', 'no', 'off'].includes(normalized)) return false;
    // Fail closed on unrecognized non-empty values: a typo such as "treu"
    // must not silently disable the confirmation gate.
    return true;
  }
  return false;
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
    throw new ProtocolError(
      ProtocolErrorCode.InvalidParams,
      `Confirmation required to ${action}. Re-run with confirm: true after verifying the target.`,
    );
  }
  return value;
}
