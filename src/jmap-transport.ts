import { noRedirectFetch } from './safe-fetch.js';

export const MASKED_EMAIL_CAPABILITY = 'https://www.fastmail.com/dev/maskedemail';

export const JMAP_REQUEST_TIMEOUT_MS = 30_000;
export const JMAP_MAX_429_RETRIES = 2;
export const JMAP_MAX_RETRY_DELAY_MS = 5_000;
export const DEFAULT_MAX_ATTACHMENT_BYTES = 50 * 1024 * 1024;

function cancelResponseBody(response: Response): void {
  try {
    const result = response.body?.cancel?.();
    if (result && typeof result.catch === 'function') result.catch(() => {});
  } catch { /* body already locked/consumed */ }
}

function retryDelayMs(response: Response, attempt: number): number {
  const header = response.headers.get('retry-after')?.trim();
  let delay = 250 * (attempt + 1);
  if (header) {
    if (/^\d+(?:\.\d+)?$/.test(header)) {
      delay = Number(header) * 1000;
    } else {
      const timestamp = Date.parse(header);
      if (!Number.isNaN(timestamp)) delay = Math.max(0, timestamp - Date.now());
    }
  }
  return Math.min(Math.max(0, delay), JMAP_MAX_RETRY_DELAY_MS);
}

export async function jmapFetch(url: string, init: RequestInit): Promise<Response> {
  for (let attempt = 0; ; attempt++) {
    const response = await noRedirectFetch(url, {
      ...init,
      signal: AbortSignal.timeout(JMAP_REQUEST_TIMEOUT_MS),
    });
    if (response.status === 429 && attempt < JMAP_MAX_429_RETRIES) {
      const delay = retryDelayMs(response, attempt);
      cancelResponseBody(response);
      await new Promise(resolve => setTimeout(resolve, delay));
      continue;
    }
    return response;
  }
}

export async function readResponseBodyWithLimit(response: Response, maxBytes: number, label: string): Promise<Buffer> {
  const declared = response.headers.get('content-length');
  if (declared !== null && declared.trim() !== '') {
    const length = Number(declared);
    if (Number.isFinite(length) && length > maxBytes) {
      cancelResponseBody(response);
      throw new Error(`${label} is ${length} bytes; the limit is ${maxBytes} bytes`);
    }
  }
  if (!response.body) {
    const buffer = Buffer.from(await response.arrayBuffer());
    if (buffer.length > maxBytes) {
      throw new Error(`${label} is ${buffer.length} bytes; the limit is ${maxBytes} bytes`);
    }
    return buffer;
  }
  const reader = response.body.getReader();
  const chunks: Buffer[] = [];
  let total = 0;
  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      if (!value) continue;
      total += value.byteLength;
      if (total > maxBytes) {
        await reader.cancel().catch(() => {});
        throw new Error(`${label} exceeds the ${maxBytes}-byte limit`);
      }
      chunks.push(Buffer.from(value));
    }
  } finally {
    reader.releaseLock();
  }
  return Buffer.concat(chunks, total);
}

export interface JmapSession {
  apiUrl: string;
  accountId: string;
  capabilities: Record<string, any>;
  downloadUrl?: string;
  uploadUrl?: string;
  /** Per-capability primary account ids (e.g. contacts may differ from mail). */
  primaryAccounts?: Record<string, string>;
  accounts?: Record<string, { accountCapabilities: Record<string, any> }>;
}

export interface JmapRequest {
  using: string[];
  methodCalls: [string, any, string][];
}

export interface JmapResponse {
  methodResponses: Array<[string, any, string]>;
  sessionState: string;
}

/** Match an email address against an identity, supporting wildcard identities (e.g. *@example.com). */
export function matchesIdentity(identityEmail: string, address: string): boolean {
  const identity = identityEmail.toLowerCase();
  const addr = address.toLowerCase();
  if (identity === addr) return true;
  if (identity.startsWith('*@')) {
    const domain = identity.slice(1); // "@example.com"
    // Require a single well-formed addr-spec before accepting the wildcard —
    // otherwise a composite/spoofed value like "a@evil.com,b@example.com" or one
    // carrying CR/LF would pass the client-side "verified identity" guard.
    if (!/^[^\s@,;"]+@[^\s@,;"]+$/.test(addr)) return false;
    return addr.endsWith(domain);
  }
  return false;
}

export interface QueryResult<T = any> {
  items: T[];
  total?: number;
  /** Optional human/model-readable notices, e.g. matches hidden in Trash/Spam. */
  notes?: string[];
}

/**
 * Tool-facing attachment source. Exactly one of localPath, content (standard
 * base64, requires name), emailId(+attachmentId), or blobId must be set;
 * name/type optionally override the inferred values.
 */
export interface AttachmentInput {
  localPath?: string;
  content?: string;
  emailId?: string;
  attachmentId?: string;
  blobId?: string;
  name?: string;
  type?: string;
}

export class PostSendCleanupError extends Error {
  constructor(
    message: string,
    public readonly submissionId: string,
    public readonly emailId: string,
  ) {
    super(message);
    this.name = 'PostSendCleanupError';
  }
}
