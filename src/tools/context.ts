import { lstatSync } from 'node:fs';
import { JmapClient, type QueryResult } from '../jmap-client.js';
import type { ContactsCalendarClient } from '../contacts-calendar.js';
import type { CalDAVCalendarClient } from '../caldav-client.js';
import type { WebDAVFilesClient } from '../webdav-files-client.js';

export type ToolResult = {
  content: Array<{ type: 'text'; text: string }>;
  isError?: boolean;
};

export interface ToolContext {
  serverVersion: string;
  getJmapClient(): JmapClient;
  getContactsClient(): ContactsCalendarClient;
  getCalDAVClient(): CalDAVCalendarClient | null;
  getWebDAVClient(): WebDAVFilesClient | null;
}

export function textResult(text: string): ToolResult {
  return { content: [{ type: 'text', text }] };
}

export function jsonResult(value: unknown): ToolResult {
  return textResult(JSON.stringify(value, null, 2));
}

export function findEnvValue(keys: string[]): { value?: string; key?: string; wasPlaceholder: boolean } {
  const isPlaceholder = (val: string) => /\$\{[^}]+\}/.test(val.trim());
  for (const key of keys) {
    const raw = process.env[key];
    if (typeof raw === 'string' && raw.trim().length > 0) {
      if (isPlaceholder(raw)) {
        return { value: undefined, key, wasPlaceholder: true };
      }
      return { value: raw.trim(), key, wasPlaceholder: false };
    }
  }
  return { value: undefined, key: undefined, wasPlaceholder: false };
}

// Development/testing-only tools (currently test_bulk_operations) are hidden
// from tools/list and availability unless explicitly enabled.
export function testToolsEnabled(): boolean {
  const raw = process.env.FASTMAIL_ENABLE_TEST_TOOLS;
  if (typeof raw !== 'string') return false;
  return ['1', 'true', 'yes', 'on'].includes(raw.trim().toLowerCase());
}

export function getDownloadDir(): string | undefined {
  return findEnvValue([
    'FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_fastmail_download_dir',
    'fastmail_download_dir',
  ]).value;
}

// Best-effort preflight for the confirmation gate: does savePath name an
// existing entry inside the download directory? Errors here (invalid path,
// missing file) are left for the real download path to report.
export function savePathExists(savePath: unknown): boolean {
  if (typeof savePath !== 'string' || !savePath) return false;
  try {
    const target = JmapClient.validateSavePath(savePath, getDownloadDir());
    lstatSync(target);
    return true;
  } catch {
    return false;
  }
}

// Clamp a caller-supplied limit into [1, max], tolerating string and NaN input
// (a lenient client may send "20", and a bare Number("abc") would yield NaN →
// an unbounded/negative JMAP query).
export function clampLimit(value: unknown, fallback: number, max: number): number {
  return Math.min(Math.max(Number(value) || fallback, 1), max);
}

// When the JMAP server reports a total match count (calculateTotal: true), wrap
// the items in a { total, items } envelope so callers can tell a truncated page
// from a complete result. Without a total the bare array is returned unchanged,
// keeping output byte-identical for paths that never had one (CalDAV, contacts
// fallback).
export function formatQueryResult(result: QueryResult): string {
  const { items, total, notes } = result;
  if (total != null || (notes && notes.length > 0)) {
    return JSON.stringify({ ...(total != null && { total }), items, ...(notes?.length && { notes }) }, null, 2);
  }
  return JSON.stringify(items, null, 2);
}

export const ATTACHMENTS_INPUT_SCHEMA = {
  type: 'array',
  description: 'Files to attach. Each entry must use EXACTLY ONE source: localPath (a file inside the configured download directory), content (standard base64 of the file, with name), emailId + attachmentId (re-attach an attachment from an existing email — no bytes are copied), or blobId (an already-uploaded JMAP blob, e.g. from upload_attachment). Optional name/type override the inferred filename and MIME type.',
  items: {
    type: 'object',
    properties: {
      localPath: { type: 'string', description: 'Path to a file within FASTMAIL_DOWNLOAD_DIR (relative paths resolve against it)' },
      content: { type: 'string', description: 'Standard base64 of the file (requires name). Only use when the file is not on the disk of this server' },
      emailId: { type: 'string', description: 'Source email ID (use with attachmentId)' },
      attachmentId: { type: 'string', description: 'Attachment partId, blobId, or zero-based index within the source email' },
      blobId: { type: 'string', description: 'An existing blob ID in this account' },
      name: { type: 'string', description: 'Override the attachment filename (required with content)' },
      type: { type: 'string', description: 'Override the MIME type' },
    },
  },
};
