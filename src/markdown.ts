import { Marked, type Tokens } from 'marked';
import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';

export type BodyFormat = 'markdown' | 'text';

export interface BodyInput {
  body?: unknown;
  format?: unknown;
  textBody?: unknown;
  htmlBody?: unknown;
}

export interface ResolvedBody {
  textBody?: string;
  htmlBody?: string;
}

export function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Allow ordinary link/image schemes and relative references. Anything else
 * (javascript:, data:, vbscript:, file:, ...) is rendered as plain text/label.
 */
function safeHref(href: string): string | null {
  const trimmed = href.trim();
  if (/^(?:https?:|mailto:|tel:)/i.test(trimmed)) return trimmed;
  if (!/^[a-z][a-z0-9+.-]*:/i.test(trimmed)) return trimmed;
  return null;
}

const markdown = new Marked({ gfm: true, breaks: false });
markdown.use({
  renderer: {
    // Raw HTML in the Markdown source is shown literally instead of being
    // emitted into the email body.
    html({ text }: Tokens.HTML | Tokens.Tag): string {
      return escapeHtml(text);
    },
    link({ href, title, tokens }: Tokens.Link): string {
      const label = this.parser.parseInline(tokens);
      const safe = safeHref(href);
      if (safe === null) return label;
      const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
      return `<a href="${escapeHtml(safe)}"${titleAttr}>${label}</a>`;
    },
    image({ href, title, text }: Tokens.Image): string {
      const safe = safeHref(href);
      if (safe === null) return escapeHtml(text);
      const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
      return `<img src="${escapeHtml(safe)}" alt="${escapeHtml(text)}"${titleAttr}>`;
    },
  },
});

/**
 * Convert Markdown to HTML for the HTML alternative of an email. GFM
 * constructs are supported; raw HTML and unsafe link schemes are escaped or
 * dropped rather than passed through.
 */
export function markdownToHtml(md: string): string {
  return markdown.parse(md, { async: false });
}

function normalizeFormat(format: unknown): BodyFormat {
  if (format === undefined || format === null) return 'markdown';
  if (typeof format !== 'string') {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'format must be "markdown" or "text"');
  }
  const normalized = format.trim().toLowerCase();
  if (normalized === 'markdown' || normalized === 'text') return normalized;
  throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'format must be "markdown" or "text"');
}

/**
 * Resolve the tool-facing `body`/`format` shorthand into text/HTML bodies.
 *
 * `body` with format "markdown" (the default) produces an HTML alternative and
 * keeps the original Markdown as the plain-text alternative, matching the
 * official Fastmail MCP's draft_email behaviour. `format: "text"` produces a
 * plain-text-only body. `body` cannot be combined with textBody/htmlBody.
 */
export function resolveBodyInput(input: BodyInput): ResolvedBody {
  const { body, format, textBody, htmlBody } = input;
  if (body === undefined || body === null) {
    if (format !== undefined && format !== null) {
      throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'format requires body');
    }
    if (textBody !== undefined && textBody !== null && typeof textBody !== 'string') {
      throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'textBody must be a string');
    }
    if (htmlBody !== undefined && htmlBody !== null && typeof htmlBody !== 'string') {
      throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'htmlBody must be a string');
    }
    return {
      ...(typeof textBody === 'string' ? { textBody } : {}),
      ...(typeof htmlBody === 'string' ? { htmlBody } : {}),
    };
  }
  if (typeof body !== 'string') {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'body must be a string');
  }
  if ((textBody !== undefined && textBody !== null) || (htmlBody !== undefined && htmlBody !== null)) {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Use either body with format, or textBody/htmlBody — not both');
  }
  const resolvedFormat = normalizeFormat(format);
  if (resolvedFormat === 'text') {
    return { textBody: body };
  }
  return { textBody: body, htmlBody: markdownToHtml(body) };
}
