/**
 * Identity signature handling.
 *
 * JMAP identities carry `textSignature` and `htmlSignature` (RFC 8621 §6.1). The
 * Fastmail web client appends them to every message it composes, so a signature
 * configured in Settings is part of what "sending as this identity" means.
 *
 * The send paths already resolve an identity in order to pick `identityId`; these
 * helpers let them apply that identity's signature to the body as well, instead of
 * discarding the fields and emitting unsigned mail.
 *
 * Replaying a draft preserves an existing signature at the end of the body or
 * immediately above the quoted original, ignoring trailing whitespace.
 */

export function autoSignatureEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  const value = env.FASTMAIL_AUTO_SIGNATURE?.trim().toLowerCase();
  return value === '1' || value === 'true' || value === 'yes' || value === 'on';
}

/**
 * Tags that carry visible content even with no accompanying text — a logo-only
 * signature is a real signature, so a naive "strip tags, is it blank?" test would
 * wrongly discard it.
 */
const CONTENTFUL_HTML_TAG = /<(?:img|a|table|hr|video|audio|object|iframe|svg|embed|picture|source)\b/i;

/** Entities that render as whitespace and so must not count as signature content. */
const HTML_SPACE_ENTITY = /&(?:nbsp|#160|#xa0|ensp|emsp|thinsp|#8194|#8195|#8201);/gi;

/** A text signature of only whitespace (a stray newline, say) is nothing to append. */
export function hasTextSignature(signature?: string | null): boolean {
  return typeof signature === 'string' && signature.trim() !== '';
}

/**
 * Collect the text outside HTML tags with a single forward pass. This is only
 * used to decide whether a signature renders any visible content, never to
 * sanitize output, so it deliberately avoids regex tag-stripping.
 */
function textOutsideTags(html: string): string {
  let text = '';
  let inTag = false;
  for (const ch of html) {
    if (ch === '<') {
      inTag = true;
    } else if (ch === '>' && inTag) {
      inTag = false;
    } else if (!inTag) {
      text += ch;
    }
  }
  return text;
}

/**
 * An HTML signature is empty when it renders as nothing. Fastmail stores
 * `<div><br></div><div><br></div>` for identities whose signature was never set,
 * and appending that to every message would be pure noise.
 */
export function hasHtmlSignature(signature?: string | null): boolean {
  if (typeof signature !== 'string' || signature.trim() === '') return false;
  if (CONTENTFUL_HTML_TAG.test(signature)) return true;
  return textOutsideTags(signature).replace(HTML_SPACE_ENTITY, ' ').trim() !== '';
}

// Keep whitespace matching on one line so blank lines before a quote stay out of it.
const TEXT_QUOTE_START = /^[^\S\r\n]*(?:>|On\b.*\bwrote:?[^\S\r\n]*$)/m;
const HTML_SIGNATURE_BOUNDARY = /<blockquote(?=[\s/>])|<\/(?:body|html)\s*>/i;

function endsWithTextSignature(text: string, signature: string): boolean {
  const normalizedText = text.replace(/\r\n?/g, '\n');
  const sig = signature.trimEnd().replace(/\r\n?/g, '\n');
  return normalizedText === sig || normalizedText.endsWith(`\n${sig}`);
}

/**
 * Sign before the first quote or at the end, with a blank line between sections.
 *
 * An empty body is returned untouched: the callers treat "" as "no such part", and
 * signing it would synthesise a body part the message never had.
 */
export function appendTextSignature(body: string, signature?: string | null): string {
  const trimmed = body.trimEnd();
  if (!trimmed || !hasTextSignature(signature)) return body;
  const sig = signature as string;
  const quote = body.search(TEXT_QUOTE_START);
  const reply = quote === -1 ? trimmed : body.slice(0, quote).trimEnd();
  if (endsWithTextSignature(reply, sig)) return body;
  if (quote === -1) return `${trimmed}\n\n${sig}`;

  if (/^[^\S\r\n]*>/m.test(body) && endsWithTextSignature(trimmed, sig)) return body;
  return `${reply}\n\n${sig}\n\n${body.slice(quote)}`;
}

/**
 * Sign before the first blockquote, closing body or html tag, or at the end.
 * Fastmail stores signatures as leading block elements, which already break the line.
 */
export function appendHtmlSignature(body: string, signature?: string | null): string {
  const trimmed = body.trimEnd();
  if (!trimmed || !hasHtmlSignature(signature)) return body;
  const sig = signature as string;
  if (trimmed.endsWith(sig.trimEnd())) return body;

  const boundary = body.search(HTML_SIGNATURE_BOUNDARY);
  if (boundary === -1) return `${trimmed}${sig}`;

  const reply = body.slice(0, boundary);
  if (reply.trimEnd().endsWith(sig.trimEnd())) return body;
  return `${reply}${sig}${body.slice(boundary)}`;
}

/** The subset of a JMAP Identity this module reads. */
export interface IdentitySignature {
  textSignature?: string | null;
  htmlSignature?: string | null;
}

export interface SignedBodies {
  textBody?: string;
  htmlBody?: string;
}

/**
 * Apply an identity's signature to whichever bodies are present.
 *
 * A part that is absent stays absent: a plain-text message is never promoted to
 * multipart just because the identity happens to define an HTML signature.
 */
export function applyIdentitySignature(
  bodies: SignedBodies,
  identity?: IdentitySignature | null,
): SignedBodies {
  if (!identity) return bodies;
  return {
    textBody: bodies.textBody === undefined
      ? undefined
      : appendTextSignature(bodies.textBody, identity.textSignature),
    htmlBody: bodies.htmlBody === undefined
      ? undefined
      : appendHtmlSignature(bodies.htmlBody, identity.htmlSignature),
  };
}
