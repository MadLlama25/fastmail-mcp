#!/usr/bin/env node
import { StdioServerTransport } from '@modelcontextprotocol/server/stdio';
import { Server, ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { FastmailAuth, FastmailConfig } from './auth.js';
import { JmapClient, PostSendCleanupError } from './jmap-client.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { CalDAVCalendarClient } from './caldav-client.js';
import { WebDAVFilesClient } from './webdav-files-client.js';
import { validateHttpsUrl } from './url-validation.js';
import { redactBearerTokens, registerSecret } from './coerce.js';
import { formatPostSendCleanupWarning } from './error-format.js';
import { findEnvValue, type ToolContext } from './tools/context.js';
import { buildToolDefinitions, dispatchToolCall } from './tools/index.js';
import { pathToFileURL } from 'node:url';
import { realpathSync } from 'node:fs';

export const SERVER_VERSION = '1.17.3';

export const server = new Server(
  {
    name: 'fastmail-mcp',
    version: SERVER_VERSION,
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

let jmapClient: JmapClient | null = null;
let contactsCalendarClient: ContactsCalendarClient | null = null;
let caldavClient: CalDAVCalendarClient | null = null;
let webdavClient: WebDAVFilesClient | null = null;

function getAuthConfig(): FastmailConfig {
  const tokenInfo = findEnvValue([
    'FASTMAIL_API_TOKEN',
    'USER_CONFIG_FASTMAIL_API_TOKEN',
    'USER_CONFIG_fastmail_api_token',
    'fastmail_api_token',
  ]);
  const apiToken = tokenInfo.value;
  if (!apiToken) {
    throw new ProtocolError(
      ProtocolErrorCode.InvalidRequest,
      'FASTMAIL_API_TOKEN environment variable is required'
    );
  }
  // Register for value-based redaction so an exact token occurrence in any
  // error string is scrubbed even if it doesn't match the token-shape pattern.
  registerSecret(apiToken);

  const baseInfo = findEnvValue([
    'FASTMAIL_BASE_URL',
    'USER_CONFIG_FASTMAIL_BASE_URL',
    'USER_CONFIG_fastmail_base_url',
    'fastmail_base_url',
  ]);

  // Opt-in for self-hosted JMAP servers. Required to use any base URL outside
  // the api.fastmail.com / www.fastmailusercontent.com allowlist (which already
  // covers Fastmail's regional hosts, e.g. phl.api.fastmail.com).
  const unsafeInfo = findEnvValue([
    'FASTMAIL_ALLOW_UNSAFE_BASE_URL',
  ]);
  const allowUnsafeBaseUrl = unsafeInfo.value === 'true' || unsafeInfo.value === '1';

  return { apiToken, baseUrl: baseInfo.value, allowUnsafeBaseUrl };
}

function initializeClient(): JmapClient {
  if (jmapClient) {
    return jmapClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  jmapClient = new JmapClient(auth);
  return jmapClient;
}

function initializeContactsCalendarClient(): ContactsCalendarClient {
  if (contactsCalendarClient) {
    return contactsCalendarClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  contactsCalendarClient = new ContactsCalendarClient(auth);
  return contactsCalendarClient;
}

function initializeCalDAVClient(): CalDAVCalendarClient | null {
  if (caldavClient) return caldavClient;

  const username = findEnvValue([
    'FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_fastmail_caldav_username',
    'fastmail_caldav_username',
  ]).value;
  const password = findEnvValue([
    'FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_fastmail_caldav_password',
    'fastmail_caldav_password',
  ]).value;

  if (!username || !password) return null;

  // Register the CalDAV password (and username) for value-based redaction —
  // Basic-auth credentials aren't covered by the token-shape patterns.
  registerSecret(password);
  registerSecret(username);

  caldavClient = new CalDAVCalendarClient({ username, password });
  return caldavClient;
}

function initializeWebDAVClient(): WebDAVFilesClient | null {
  if (webdavClient) return webdavClient;

  const baseUrl = findEnvValue([
    'FASTMAIL_WEBDAV_URL',
    'USER_CONFIG_FASTMAIL_WEBDAV_URL',
    'USER_CONFIG_fastmail_webdav_url',
    'fastmail_webdav_url',
  ]).value;
  const username = findEnvValue([
    'FASTMAIL_WEBDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_WEBDAV_USERNAME',
    'USER_CONFIG_fastmail_webdav_username',
    'fastmail_webdav_username',
  ]).value;
  const password = findEnvValue([
    'FASTMAIL_WEBDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_WEBDAV_PASSWORD',
    'USER_CONFIG_fastmail_webdav_password',
    'fastmail_webdav_password',
  ]).value;

  if (!baseUrl || !username || !password) return null;

  // The base URL is server config, never a tool argument — tools may only
  // supply relative paths beneath it. HTTPS-only, no embedded credentials.
  validateHttpsUrl(baseUrl, 'FASTMAIL_WEBDAV_URL');
  registerSecret(password);
  registerSecret(username);

  webdavClient = new WebDAVFilesClient({ baseUrl, username, password });
  return webdavClient;
}

const toolContext: ToolContext = {
  serverVersion: SERVER_VERSION,
  getJmapClient: initializeClient,
  getContactsClient: initializeContactsCalendarClient,
  getCalDAVClient: initializeCalDAVClient,
  getWebDAVClient: initializeWebDAVClient,
};

server.setRequestHandler('tools/list', async () => ({
  tools: buildToolDefinitions(),
}));

server.setRequestHandler('tools/call', async (request) => {
  const { name, arguments: args } = request.params;

  try {
    const toolDef = buildToolDefinitions().find((tool) => tool.name === name);
    if (!toolDef) {
      throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
    }
    if (args !== undefined && args !== null && (typeof args !== 'object' || Array.isArray(args))) {
      throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Arguments for tool '${name}' must be an object.`);
    }
    const allowedParams = new Set(Object.keys(toolDef.inputSchema?.properties ?? {}));
    for (const key of Object.keys((args ?? {}) as Record<string, unknown>)) {
      if (!allowedParams.has(key)) {
        throw new ProtocolError(
          ProtocolErrorCode.InvalidParams,
          `Unknown parameter '${key}' for tool '${name}'. Allowed parameters: ${[...allowedParams].join(', ') || '(none)'}.`,
        );
      }
    }

    initializeClient();

    return await dispatchToolCall(name, args as Record<string, unknown> | undefined, toolContext);
  } catch (error) {
    if (error instanceof PostSendCleanupError) {
      // The message was already accepted for delivery. Surface this as a
      // tool-result warning (not a generic failure, which invites a resend).
      return {
        content: [{ type: 'text', text: formatPostSendCleanupWarning(error.message) }],
        isError: true,
      };
    }
    if (error instanceof ProtocolError) {
      // Redact defensively even on the ProtocolError path — in-file
      // ProtocolErrors are static today, but this makes redaction a single
      // choke point so a future error built from dynamic content can't slip a
      // secret through.
      const safe = redactBearerTokens(error.message);
      if (safe === error.message) throw error;
      throw new ProtocolError((error as any).code ?? ProtocolErrorCode.InternalError, safe);
    }
    const raw = error instanceof Error ? error.message : String(error);
    throw new ProtocolError(
      ProtocolErrorCode.InternalError,
      `Tool execution failed: ${redactBearerTokens(raw)}`
    );
  }
});

async function runServer() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error('Fastmail MCP server running on stdio');
}

if (process.argv[1] && import.meta.url === pathToFileURL(realpathSync(process.argv[1])).href) {
  runServer().catch(() => {
    // Avoid logging raw error objects to prevent accidental PII leakage
    console.error('Fastmail MCP server failed to start');
    process.exit(1);
  });
}
