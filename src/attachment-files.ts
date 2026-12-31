import { mkdir, realpath, stat, lstat, unlink, open, readlink } from 'fs/promises';
import { constants } from 'fs';
import { dirname, resolve, normalize, sep, basename, join } from 'path';
import { homedir } from 'os';
import { DEFAULT_MAX_ATTACHMENT_BYTES } from './jmap-transport.js';

export const DEFAULT_DOWNLOADS_DIR = resolve(homedir(), 'Downloads', 'fastmail-mcp');

// Minimal extension → MIME map for local attachment sources. Anything
// unknown ships as application/octet-stream; callers can override per-file.
export const MIME_BY_EXT: Record<string, string> = {
  pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
  gif: 'image/gif', webp: 'image/webp', svg: 'image/svg+xml', txt: 'text/plain',
  md: 'text/markdown', csv: 'text/csv', json: 'application/json', html: 'text/html',
  ics: 'text/calendar', eml: 'message/rfc822', zip: 'application/zip',
  doc: 'application/msword', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: 'application/vnd.ms-powerpoint', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

function allowedDirFor(downloadDir?: string): string {
  return downloadDir ? resolve(normalize(downloadDir)) : DEFAULT_DOWNLOADS_DIR;
}

/**
 * Decode a standard-base64 attachment payload. Buffer.from is lenient and
 * silently skips invalid characters, so validate the shape first and reject
 * malformed or non-base64 input outright.
 */
export function decodeBase64Content(content: string): Buffer {
  if (typeof content !== 'string') throw new Error('Attachment content must be a base64 string');
  const normalized = content.replace(/\s+/g, '');
  if (!/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(normalized)) {
    throw new Error('Attachment content must be standard base64');
  }
  return Buffer.from(normalized, 'base64');
}

/** Reject empty or header-unsafe attachment names. */
export function validateAttachmentName(name: string): string {
  const trimmed = name.trim();
  if (!trimmed) throw new Error('Attachment name is required');
  if (/[\r\n\0]/.test(trimmed)) throw new Error('Attachment name contains control characters');
  return trimmed;
}

/**
 * On Linux, resolve the opened descriptor's real path via /proc/self/fd and
 * require it to stay under the canonical allowed directory. Catches an
 * intermediate directory swapped for a symlink between the path-based check
 * and open(). Returns inside=true when /proc is unavailable (best effort).
 */
async function inspectFd(fd: number, canonicalAllowed: string): Promise<{ inside: boolean; openedPath?: string }> {
  if (process.platform !== 'linux') return { inside: true };
  try {
    const openedPath = await readlink(`/proc/self/fd/${fd}`);
    return {
      inside: openedPath === canonicalAllowed || openedPath.startsWith(canonicalAllowed + sep),
      openedPath,
    };
  } catch {
    return { inside: true };
  }
}

export function validateSavePath(savePath: string, downloadDir?: string): string {
  const allowedDir = allowedDirFor(downloadDir);
  // Resolve relative paths against the allowed download directory rather than
  // the process cwd (which is unpredictable for an MCP server launched by a
  // client). Absolute paths are taken as-is; either way the containment check
  // below is the security boundary. So a bare filename lands safely in the
  // configured dir in one step, and an absolute path inside that dir writes
  // exactly there.
  const resolved = resolve(allowedDir, normalize(savePath));

  if (resolved.includes('\0')) {
    throw new Error('Save path contains null bytes');
  }

  if (!resolved.startsWith(allowedDir + sep) && resolved !== allowedDir) {
    throw new Error(
      `Save path must be within ${allowedDir}. ` +
      `Received: ${savePath}`
    );
  }

  return resolved;
}

/**
 * Symlink-safe canonicalization of a save path. Walks up to the longest
 * existing ancestor, realpaths it, and verifies it lives under the canonical
 * allowed directory. Refuses to overwrite an existing symlink at the target.
 *
 * Returns the canonical path that is safe to write to. Throws on escape.
 */
export async function safeWritePath(savePath: string, downloadDir?: string): Promise<string> {
  // Lexical pre-check first (cheap and gives nice errors)
  const lexical = validateSavePath(savePath, downloadDir);
  const allowedDir = allowedDirFor(downloadDir);

  // Ensure allowed dir exists so realpath can resolve it.
  await mkdir(allowedDir, { recursive: true });
  const canonicalAllowed = await realpath(allowedDir);

  // Walk up from the target until we find an existing ancestor.
  let ancestor = dirname(lexical);
  const missingSegments: string[] = [];
  while (true) {
    try {
      await stat(ancestor);
      break;
    } catch (e: any) {
      if (e.code !== 'ENOENT') throw e;
      missingSegments.unshift(basename(ancestor));
      const parent = dirname(ancestor);
      if (parent === ancestor) {
        throw new Error(`Could not find existing ancestor for save path: ${lexical}`);
      }
      ancestor = parent;
    }
  }

  // Canonicalize the existing ancestor — this is what catches symlink escapes.
  const canonicalAncestor = await realpath(ancestor);
  if (canonicalAncestor !== canonicalAllowed && !canonicalAncestor.startsWith(canonicalAllowed + sep)) {
    throw new Error(
      `Save path resolves to '${canonicalAncestor}' which is outside the allowed directory '${canonicalAllowed}'. ` +
      `Refusing to follow symlink escape.`,
    );
  }

  // Reconstruct the safe canonical path under the canonical ancestor.
  const safePath = join(canonicalAncestor, ...missingSegments, basename(lexical));

  // If a symlink already exists at the target, refuse — writing through it
  // would still escape the allowed directory.
  try {
    const lst = await lstat(safePath);
    if (lst.isSymbolicLink()) {
      throw new Error(`Refusing to overwrite an existing symlink at the target: ${safePath}`);
    }
  } catch (e: any) {
    if (e.code !== 'ENOENT') throw e;
  }

  return safePath;
}

/**
 * Read a file that validateReadPath has already canonicalized, using
 * O_NOFOLLOW so a symlink planted at the target between validation and open
 * is refused instead of followed. On Linux the opened descriptor's real path
 * is re-checked to catch an intermediate directory swapped for a symlink in
 * the same window.
 */
export async function readConfinedFile(canonicalPath: string, downloadDir?: string): Promise<Buffer> {
  const allowedDir = allowedDirFor(downloadDir);
  const canonicalAllowed = await realpath(allowedDir);
  const handle = await open(canonicalPath, constants.O_RDONLY | constants.O_NOFOLLOW).catch((e: any) => {
    if (e?.code === 'ELOOP') {
      throw new Error(`Attachment path must resolve within ${allowedDir}. Received a symlink.`);
    }
    throw e;
  });
  try {
    const st = await handle.stat();
    if (!st.isFile()) {
      throw new Error(`Attachment path must resolve to a regular file within ${allowedDir}.`);
    }
    if (st.size > DEFAULT_MAX_ATTACHMENT_BYTES) {
      throw new Error(`Attachment file is ${st.size} bytes; local attachment reads are limited to ${DEFAULT_MAX_ATTACHMENT_BYTES} bytes`);
    }
    const check = await inspectFd(handle.fd, canonicalAllowed);
    if (!check.inside) {
      throw new Error(`Attachment path must resolve within ${allowedDir}.`);
    }
    return await handle.readFile();
  } finally {
    await handle.close().catch(() => {});
  }
}

/**
 * Create a brand-new file (O_CREAT|O_EXCL|O_NOFOLLOW), verify the opened
 * descriptor is inside the allowed directory, and only then write. Never
 * overwrites an existing path and never follows a symlink at the target.
 */
export async function writeNewConfinedFile(targetPath: string, buffer: Buffer, downloadDir?: string): Promise<void> {
  const allowedDir = allowedDirFor(downloadDir);
  const canonicalAllowed = await realpath(allowedDir);
  const handle = await open(
    targetPath,
    constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL | constants.O_NOFOLLOW,
    0o600,
  );
  try {
    const check = await inspectFd(handle.fd, canonicalAllowed);
    if (!check.inside) {
      // The file was created through a raced symlink; remove the empty file
      // before failing (no content has been written yet).
      if (check.openedPath) await unlink(check.openedPath).catch(() => {});
      throw new Error(
        `Save path resolves to a location outside the allowed directory '${allowedDir}'. Refusing symlink escape.`,
      );
    }
    await handle.writeFile(buffer);
  } finally {
    await handle.close().catch(() => {});
  }
}

/**
 * Read-side counterpart of validateSavePath/safeWritePath: confine local
 * attachment sources to the download directory. Lexical containment first,
 * then realpath the EXISTING file and require the canonical location to stay
 * under the canonical allowed dir — a symlink inside the dir pointing out
 * (e.g. ~/Downloads/fastmail-mcp/link -> /etc/passwd) must not be readable.
 */
export async function validateReadPath(readPath: string, downloadDir?: string): Promise<string> {
  const lexical = validateSavePath(readPath, downloadDir);
  const allowedDir = allowedDirFor(downloadDir);
  let canonicalAllowed: string;
  let canonicalFile: string;
  try {
    canonicalAllowed = await realpath(allowedDir);
    canonicalFile = await realpath(lexical);
  } catch {
    throw new Error(`Attachment file not found: ${readPath}`);
  }
  if (!canonicalFile.startsWith(canonicalAllowed + sep) && canonicalFile !== canonicalAllowed) {
    throw new Error(`Attachment path must resolve within ${allowedDir}. Received: ${readPath}`);
  }
  return canonicalFile;
}
