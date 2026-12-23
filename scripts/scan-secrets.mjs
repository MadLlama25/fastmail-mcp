#!/usr/bin/env node
// Secret & PII scanner — blocks credentials and personal information from being
// committed or published. Runs in CI (all tracked files) and as a pre-commit
// hook (staged files). Self-contained: no third-party dependencies, and it
// embeds NO personal data — personal domains live only in a gitignored local
// denylist (see .secret-scan-local.txt.example).
//
// Usage:
//   node scripts/scan-secrets.mjs --all         scan all git-tracked files
//   node scripts/scan-secrets.mjs --staged      scan staged (pre-commit) content
//   node scripts/scan-secrets.mjs --history     scan every blob in all git refs
//   node scripts/scan-secrets.mjs file1 file2   scan specific files
//
// Suppress a known-safe match by putting the marker  allowlist-secret  on the
// line (e.g. a synthetic test fixture). Historical blobs that cannot carry the
// marker (already-committed synthetic fixtures or a revoked credential) can be
// allowlisted by blob SHA + rule in .secret-scan-history-allowlist.json.
// Exit code 1 on any finding.

import { execSync, spawnSync } from 'node:child_process';
import { readFileSync, existsSync } from 'node:fs';

const PRAGMA = 'allowlist-secret';
const HISTORY_ALLOWLIST_PATH = '.secret-scan-history-allowlist.json';

// Paths never scanned (vendored code, build output, binaries, the lockfile, and
// this scanner's own pattern definitions).
const IGNORE = [
  /^node_modules\//,
  /^dist\//,
  /(^|\/)package-lock\.json$/,
  /\.(dxt|mcpb)$/,
  /(^|\/)scan-secrets\.mjs$/,
  /\.(png|jpg|jpeg|gif|ico|pdf|zip|gz|lock)$/i,
];

// Domains considered non-personal placeholders/services. An email on any other
// domain is flagged as possible real PII. This list is intentionally generic —
// it names no personal domains.
const SAFE_EMAIL_DOMAINS = new Set([
  'example.com', 'example.org', 'example.net', 'test.com', 'localhost',
  'fastmail.com', 'api.fastmail.com', 'caldav.fastmail.com',
  'www.fastmailusercontent.com', 'fastmailusercontent.com',
  'anthropic.com',
  // short placeholder domains used in coerce comma-split tests
  'b.com', 'd.com', 'f.com', 'h.com', 'j.com', 'l.com',
  // adversary/other placeholders that are semantically meaningful in tests
  'evil.com', 'other.com',
]);

const RULES = [
  { name: 'Fastmail API token', re: /fmu\d+-[A-Za-z0-9_-]{20,}/g },
  { name: 'Bearer credential', re: /Bearer\s+[A-Za-z0-9._~+/=-]{16,}/g },
  { name: 'Basic auth credential', re: /Basic\s+[A-Za-z0-9+/=]{16,}/g },
  {
    name: 'hardcoded secret assignment',
    re: /\b(?:api[_-]?key|secret|password|passwd|token)\b\s*[:=]\s*["'`][A-Za-z0-9_-]{16,}["'`]/gi,
    // skip env refs / obvious placeholders
    skip: (m) => /\$\{|process\.env|your-|REDACTED|example|placeholder|x{6,}|0{6,}|changeme|<[^>]+>/i.test(m),
  },
];

const EMAIL_RE = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g;

// RFC 2606 reserves .test, .example, and .invalid for documentation/fixtures;
// an address on those TLDs is never real PII.
function isSafeEmailDomain(domain) {
  return SAFE_EMAIL_DOMAINS.has(domain)
    || domain === 'example'
    || domain.endsWith('.example')
    || domain.endsWith('.test')
    || domain.endsWith('.invalid');
}

// Optional local denylist (gitignored): one literal string or domain per line.
// Lets a developer catch their own personal domains without publishing them.
function loadLocalDenylist() {
  const path = '.secret-scan-local.txt';
  if (!existsSync(path)) return [];
  return readFileSync(path, 'utf8')
    .split('\n')
    .map((l) => l.trim())
    .filter((l) => l && !l.startsWith('#'));
}

function loadHistoryAllowlist() {
  if (!existsSync(HISTORY_ALLOWLIST_PATH)) return [];
  try {
    const parsed = JSON.parse(readFileSync(HISTORY_ALLOWLIST_PATH, 'utf8'));
    return Array.isArray(parsed.entries) ? parsed.entries : [];
  } catch (e) {
    console.error(`✗ could not parse ${HISTORY_ALLOWLIST_PATH}: ${e.message}`);
    process.exit(1);
  }
}

function scanText(text, file, findings, options = {}) {
  text.split('\n').forEach((line, i) => {
    if (line.includes(PRAGMA)) return;
    const lineNo = i + 1;
    const record = (rule, snippet) => {
      if (options.allow && options.allow(rule)) return;
      findings.push({ file, lineNo, rule, snippet });
    };

    for (const rule of RULES) {
      const matches = line.match(rule.re);
      if (!matches) continue;
      for (const m of matches) {
        if (rule.skip && rule.skip(m)) continue;
        record(rule.name, m.slice(0, 40));
      }
    }

    const emails = line.match(EMAIL_RE) || [];
    for (const e of emails) {
      const domain = e.split('@')[1].toLowerCase();
      if (!isSafeEmailDomain(domain)) {
        record('possible personal email', e);
      }
    }

    for (const bad of denylist) {
      if (line.toLowerCase().includes(bad.toLowerCase())) {
        record('local denylist match', bad);
      }
    }
  });
}

function scanHistory() {
  const allowlist = loadHistoryAllowlist();
  const allowed = new Set(allowlist.map((e) => `${e.blob}|${e.rule}`));
  const gitMax = 512 * 1024 * 1024;

  const objects = execSync('git rev-list --objects --all', {
    encoding: 'utf8',
    maxBuffer: gitMax,
  }).split('\n').filter(Boolean);

  const pathsBySha = new Map();
  for (const line of objects) {
    const space = line.indexOf(' ');
    if (space === -1) continue;
    const sha = line.slice(0, space);
    if (!/^[0-9a-f]{40}$/.test(sha)) continue;
    const path = line.slice(space + 1);
    if (!pathsBySha.has(sha)) pathsBySha.set(sha, []);
    pathsBySha.get(sha).push(path);
  }

  const shas = [...pathsBySha.keys()];
  const check = spawnSync('git', ['cat-file', '--batch-check=%(objectname) %(objecttype)'], {
    input: `${shas.join('\n')}\n`,
    encoding: 'utf8',
    maxBuffer: gitMax,
  });
  if (check.status !== 0) {
    console.error(`✗ git cat-file --batch-check failed: ${check.stderr}`);
    process.exit(1);
  }
  const blobShas = check.stdout
    .split('\n')
    .filter(Boolean)
    .map((line) => line.split(' '))
    .filter((parts) => parts[1] === 'blob')
    .map((parts) => parts[0]);

  const batch = spawnSync('git', ['cat-file', '--batch'], {
    input: `${blobShas.join('\n')}\n`,
    maxBuffer: gitMax,
  });
  if (batch.status !== 0) {
    console.error(`✗ git cat-file --batch failed: ${batch.stderr?.toString('utf8') ?? ''}`);
    process.exit(1);
  }

  const out = batch.stdout;
  let cursor = 0;
  const rawFindings = [];
  for (const sha of blobShas) {
    const nl = out.indexOf(0x0a, cursor);
    if (nl === -1) break;
    const header = out.subarray(cursor, nl).toString('utf8');
    cursor = nl + 1;
    const parts = header.split(' ');
    if (parts.length < 3) continue;
    const size = Number(parts[2]);
    if (!Number.isFinite(size)) continue;
    const content = out.subarray(cursor, cursor + size);
    cursor += size + 1; // trailing LF after body
    if (content.includes(0)) continue; // binary blob

    const text = content.toString('utf8');
    for (const path of pathsBySha.get(sha)) {
      if (!path || IGNORE.some((re) => re.test(path))) continue;
      scanText(text, `${path} [${sha.slice(0, 10)}]`, rawFindings, {
        allow: (rule) => allowed.has(`${sha}|${rule}`),
      });
    }
  }

  const seen = new Set();
  return rawFindings.filter((f) => {
    const key = `${f.file}|${f.lineNo}|${f.rule}|${f.snippet}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function targetFiles() {
  const mode = process.argv[2];
  if (mode === '--all') {
    return execSync('git ls-files', { encoding: 'utf8' }).split('\n').filter(Boolean);
  }
  if (mode === '--staged') {
    return execSync('git diff --cached --name-only --diff-filter=ACM', { encoding: 'utf8' })
      .split('\n').filter(Boolean);
  }
  return process.argv.slice(2);
}

const denylist = loadLocalDenylist();
const historyMode = process.argv[2] === '--history';
const findings = historyMode ? scanHistory() : [];

if (!historyMode) {
  for (const file of targetFiles()) {
    if (IGNORE.some((re) => re.test(file))) continue;
    let text;
    try { text = readFileSync(file, 'utf8'); } catch { continue; }
    // eslint-disable-next-line no-control-regex
    if (/\x00/.test(text)) continue; // skip binary files
    scanText(text, file, findings);
  }
}

if (findings.length === 0) {
  console.log(`✓ secret/PII scan clean${historyMode ? ' (full git history)' : ''}`);
  process.exit(0);
}

console.error(`\n✗ secret/PII scan found ${findings.length} issue(s)${historyMode ? ' in git history' : ''}:\n`);
for (const f of findings) {
  console.error(`  ${f.file}:${f.lineNo}  [${f.rule}]  ${f.snippet}`);
}
console.error(`
If a match is a deliberate synthetic fixture (not a real secret), append the
marker "${PRAGMA}" to that line. If it is a real credential or personal
datum, remove it — and if it was ever committed, rotate/revoke it.
${historyMode ? `
For historical blobs that cannot be edited (synthetic fixtures that predate the
marker, or a revoked credential), add a blob+rule entry with a note to
${HISTORY_ALLOWLIST_PATH}. Never allowlist a live credential.
` : ''}`);
process.exit(1);
