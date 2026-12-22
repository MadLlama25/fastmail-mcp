// Presentation helpers for tool-facing email and mailbox data.
// Kept pure so the trimming/sanitizing rules can be unit-tested directly.

const PREVIEW_PADDING_RE = /[\u034F\u200C\uFEFF]/g;
const INTERNAL_KEYWORD_PREFIX = '$x-';

/**
 * Fastmail pads some previews with invisible characters (combining grapheme
 * joiner, zero-width non-joiner, BOM/zero-width no-break space). Strip those
 * from previews only; body values are never rewritten.
 */
export function stripPreviewPadding(preview: unknown): unknown {
  if (typeof preview !== 'string') return preview;
  return preview
    .replace(PREVIEW_PADDING_RE, '')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Remove null/undefined object properties recursively. Arrays keep their
 * order and element count; elements are sanitized in place-by-copy.
 */
export function stripNullish<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((entry) => stripNullish(entry)) as unknown as T;
  }
  if (value && typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [key, entry] of Object.entries(value as Record<string, unknown>)) {
      if (entry === null || entry === undefined) continue;
      out[key] = stripNullish(entry);
    }
    return out as T;
  }
  return value;
}

/** Drop Fastmail-internal `$x-*` keywords, keeping standard/meaningful flags. */
export function stripInternalKeywords(keywords: unknown): Record<string, unknown> | undefined {
  if (!keywords || typeof keywords !== 'object' || Array.isArray(keywords)) return undefined;
  const filtered: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(keywords as Record<string, unknown>)) {
    if (value === null || value === undefined) continue;
    if (key.startsWith(INTERNAL_KEYWORD_PREFIX)) continue;
    filtered[key] = value;
  }
  return Object.keys(filtered).length > 0 ? filtered : undefined;
}

/** Build id -> full mailbox path (e.g. "Gillhome.org/Catch-All"). */
export function buildMailboxPathMap(mailboxes: any[]): Map<string, string> {
  const byId = new Map<string, any>();
  for (const mb of mailboxes || []) {
    if (mb && typeof mb.id === 'string') byId.set(mb.id, mb);
  }
  const pathMap = new Map<string, string>();
  for (const mb of byId.values()) {
    const segments: string[] = [];
    let cursor: any = mb;
    const seen = new Set<string>();
    let depth = 0;
    while (cursor && depth < 100 && !seen.has(cursor.id)) {
      seen.add(cursor.id);
      segments.unshift(String(cursor.name ?? ''));
      cursor = cursor.parentId ? byId.get(cursor.parentId) : null;
      depth++;
    }
    pathMap.set(mb.id, segments.join('/'));
  }
  return pathMap;
}

export function mailboxPathsFor(email: any, pathMap?: Map<string, string>): string[] | undefined {
  if (!email || !email.mailboxIds || typeof email.mailboxIds !== 'object' || !pathMap) return undefined;
  const paths = Object.keys(email.mailboxIds)
    .map((id) => pathMap.get(id))
    .filter((path): path is string => typeof path === 'string' && path.length > 0);
  return [...new Set(paths)].sort();
}

/**
 * Prepare one email object for tool output: remove null fields, strip
 * internal keywords and preview padding, and add resolved mailboxPaths from
 * mailboxIds. Optional fields are omitted when absent.
 */
export function sanitizeEmailOutput(email: any, pathMap?: Map<string, string>): any {
  if (!email || typeof email !== 'object' || Array.isArray(email)) return email;
  const out = stripNullish(email);
  if ('preview' in out) out.preview = stripPreviewPadding(out.preview);
  if ('keywords' in out) {
    const keywords = stripInternalKeywords(out.keywords);
    if (keywords === undefined) delete out.keywords;
    else out.keywords = keywords;
  }
  const paths = mailboxPathsFor(out, pathMap);
  if (paths && paths.length > 0) out.mailboxPaths = paths;
  return out;
}
