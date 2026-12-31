import { FastmailAuth } from './auth.js';
import { validateFastmailUrl } from './url-validation.js';
import { buildMailboxPathMap, sanitizeEmailOutput } from './email-format.js';
import { mkdir, stat, unlink } from 'fs/promises';
import { basename, dirname } from 'path';
import {
  type AttachmentInput,
  DEFAULT_MAX_ATTACHMENT_BYTES,
  type JmapRequest,
  type JmapResponse,
  type JmapSession,
  PostSendCleanupError,
  type QueryResult,
  jmapFetch,
  readResponseBodyWithLimit,
} from './jmap-transport.js';
import {
  type EmailQueryFilters,
  buildEmailQueryFilter,
  notInAnyMailbox,
} from './jmap-query.js';
import {
  DEFAULT_DOWNLOADS_DIR,
  MIME_BY_EXT,
  decodeBase64Content,
  readConfinedFile,
  safeWritePath,
  validateAttachmentName,
  validateReadPath,
  validateSavePath,
  writeNewConfinedFile,
} from './attachment-files.js';
import {
  type JmapAuthoringHost,
  createDraft as createDraftOp,
  sendDraft as sendDraftOp,
  sendEmail as sendEmailOp,
  updateDraft as updateDraftOp,
} from './jmap-authoring.js';
import {
  type JmapMutationHost,
  addLabels as addLabelsOp,
  archiveEmail as archiveEmailOp,
  bulkAddLabels as bulkAddLabelsOp,
  bulkDelete as bulkDeleteOp,
  bulkMarkRead as bulkMarkReadOp,
  bulkMove as bulkMoveOp,
  bulkPinEmails as bulkPinEmailsOp,
  bulkRemoveLabels as bulkRemoveLabelsOp,
  deleteEmail as deleteEmailOp,
  markEmailRead as markEmailReadOp,
  moveEmail as moveEmailOp,
  pinEmail as pinEmailOp,
  removeLabels as removeLabelsOp,
} from './jmap-mutations.js';
import { type SetMemoResult, setMemo as setMemoOp } from './jmap-memo.js';

export type {
  AttachmentInput,
  EmailQueryFilters,
  JmapRequest,
  JmapResponse,
  JmapSession,
  QueryResult,
};
export { PostSendCleanupError, buildEmailQueryFilter, notInAnyMailbox };

export class JmapClient {
  private auth: FastmailAuth;
  private session: JmapSession | null = null;

  constructor(auth: FastmailAuth) {
    this.auth = auth;
  }

  private mutationHost(): JmapMutationHost {
    return {
      getSession: () => this.getSession(),
      makeRequest: (request) => this.makeRequest(request),
      getMethodResult: (response, index) => this.getMethodResult(response, index),
      getListResult: (response, index) => this.getListResult(response, index),
      getMailboxes: (options) => this.getMailboxes(options),
      findMailboxByRoleOrName: (mailboxes, role, nameFallback) =>
        this.findMailboxByRoleOrName(mailboxes, role, nameFallback),
    };
  }

  private authoringHost(): JmapAuthoringHost {
    return {
      ...this.mutationHost(),
      getIdentities: () => this.getIdentities(),
      resolveAttachments: (inputs, downloadDir) => this.resolveAttachments(inputs, downloadDir),
    };
  }

  /**
   * Extract the result from a JMAP method response, throwing on method-level errors.
   */
  protected getMethodResult(response: JmapResponse, index: number): any {
    if (!response.methodResponses || index >= response.methodResponses.length) {
      throw new Error(
        `JMAP response missing expected method at index ${index} (got ${response.methodResponses?.length ?? 0} responses)`
      );
    }
    const entry = response.methodResponses[index];
    if (!Array.isArray(entry) || entry.length < 2) {
      throw new Error(`JMAP response entry at index ${index} is malformed`);
    }
    const [tag, result] = entry;
    if (tag === 'error') {
      throw new Error(`JMAP error: ${result.type}${result.description ? ' - ' + result.description : ''}`);
    }
    return result;
  }

  /**
   * Extract the .list array from a JMAP method response, with null safety.
   */
  protected getListResult(response: JmapResponse, index: number): any[] {
    const result = this.getMethodResult(response, index);
    return result?.list || [];
  }

  /**
   * Build a QueryResult from a query + get pair.
   * queryIndex is the /query response; listIndex is the /get response.
   */
  protected getQueryResult(response: JmapResponse, queryIndex: number, listIndex: number): QueryResult {
    const queryResult = this.getMethodResult(response, queryIndex);
    const items = this.getListResult(response, listIndex);
    const total = queryResult?.total;
    return total != null ? { items, total } : { items };
  }

  /** Mailbox list + id->path index + Trash/Spam IDs for scoping and output enrichment. */
  private async getMailboxLayout(): Promise<{ mailboxes: any[]; pathById: Map<string, string>; trashSpamIds: string[] }> {
    const mailboxes = await this.getMailboxes({ properties: ['id', 'name', 'parentId', 'role'] });
    return {
      mailboxes,
      pathById: buildMailboxPathMap(mailboxes),
      trashSpamIds: this.getTrashSpamIds(mailboxes),
    };
  }

  private getTrashSpamIds(mailboxes: any[]): string[] {
    return (mailboxes || [])
      .filter(mb => mb && ['trash', 'junk', 'spam'].includes(String(mb.role || '').toLowerCase()))
      .map(mb => mb.id)
      .filter((id): id is string => typeof id === 'string' && id.length > 0);
  }

  /** Attach mailboxPaths, strip internal keywords/nulls/preview padding. */
  private async sanitizeEmails(
    items: any[],
    layout?: { mailboxes?: any[]; pathById?: Map<string, string> },
  ): Promise<any[]> {
    if (!Array.isArray(items) || items.length === 0) return [];
    let pathById = layout?.pathById;
    if (!pathById) {
      const hasMailboxIds = items.some(item => item?.mailboxIds && typeof item.mailboxIds === 'object' && Object.keys(item.mailboxIds).length > 0);
      if (hasMailboxIds) {
        try {
          const mailboxes = layout?.mailboxes ?? await this.getMailboxes({ properties: ['id', 'name', 'parentId', 'role'] });
          pathById = buildMailboxPathMap(mailboxes);
        } catch {
          pathById = undefined;
        }
      }
    }
    return items.map(item => sanitizeEmailOutput(item, pathById));
  }

  private hiddenScopeFilter(baseFilter: any, trashSpamIds: string[]): any {
    const scope = trashSpamIds.length === 1
      ? { inMailbox: trashSpamIds[0] }
      : { operator: 'OR', conditions: trashSpamIds.map(id => ({ inMailbox: id })) };
    if (!baseFilter || Object.keys(baseFilter).length === 0) return scope;
    return { operator: 'AND', conditions: [baseFilter, scope] };
  }

  /**
   * Best-effort note for empty unscoped searches: count matching messages in
   * Trash/Spam that the default filter hid. Never fails the primary search.
   */
  private async hiddenTrashSpamNote(baseFilter: any, trashSpamIds: string[]): Promise<string[] | undefined> {
    if (!trashSpamIds || trashSpamIds.length === 0) return undefined;
    try {
      const session = await this.getSession();
      const response = await this.makeRequest({
        using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
        methodCalls: [
          ['Email/query', {
            accountId: session.accountId,
            filter: this.hiddenScopeFilter(baseFilter, trashSpamIds),
            limit: 1,
            calculateTotal: true,
          }, 'hiddenTrashSpamCheck'],
        ],
      });
      const result = this.getMethodResult(response, 0);
      const count = typeof result?.total === 'number'
        ? result.total
        : (Array.isArray(result?.ids) ? result.ids.length : 0);
      if (count > 0) {
        return [`${count} matching message${count === 1 ? '' : 's'} in Trash/Spam ${count === 1 ? 'is' : 'are'} excluded by default. Pass includeTrashSpam: true to include ${count === 1 ? 'it' : 'them'}.`];
      }
    } catch {
      // The note is supplementary; keep the primary search result authoritative.
    }
    return undefined;
  }

  async getSession(): Promise<JmapSession> {
    if (this.session) {
      return this.session;
    }

    const response = await jmapFetch(this.auth.getSessionUrl(), {
      method: 'GET',
      headers: this.auth.getAuthHeaders()
    });

    if (!response.ok) {
      throw new Error(`Failed to get session: ${response.status}${response.statusText ? ' ' + response.statusText : ''}`);
    }

    const sessionData = await response.json() as any;

    // Validate every URL the server hands us before we send the bearer token to it.
    // The downloadUrl/uploadUrl are URL templates with {accountId}/{blobId}/etc.
    // placeholders, so we strip those for parsing and validate origin only.
    const allowUnsafe = this.auth.getAllowUnsafe();
    const stripTemplate = (url: string) => url.replace(/\{[^}]+\}/g, 'x');
    if (typeof sessionData.apiUrl !== 'string') {
      throw new Error('Invalid session response: apiUrl missing');
    }
    validateFastmailUrl(sessionData.apiUrl, 'session.apiUrl', allowUnsafe);
    // Reject non-string download/upload URLs rather than storing them unvalidated
    // (validate/store must not diverge — a later coercion would otherwise inherit
    // an unchecked value).
    if (sessionData.downloadUrl !== undefined) {
      if (typeof sessionData.downloadUrl !== 'string') {
        throw new Error('Invalid session response: downloadUrl is not a string');
      }
      validateFastmailUrl(stripTemplate(sessionData.downloadUrl), 'session.downloadUrl', allowUnsafe);
    }
    if (sessionData.uploadUrl !== undefined) {
      if (typeof sessionData.uploadUrl !== 'string') {
        throw new Error('Invalid session response: uploadUrl is not a string');
      }
      validateFastmailUrl(stripTemplate(sessionData.uploadUrl), 'session.uploadUrl', allowUnsafe);
    }

    this.session = {
      apiUrl: sessionData.apiUrl,
      accountId: sessionData.primaryAccounts?.['urn:ietf:params:jmap:mail']
        || sessionData.primaryAccounts?.['urn:ietf:params:jmap:core']
        || Object.keys(sessionData.accounts)[0],
      capabilities: sessionData.capabilities,
      downloadUrl: sessionData.downloadUrl,
      uploadUrl: sessionData.uploadUrl,
      primaryAccounts: sessionData.primaryAccounts,
      accounts: sessionData.accounts,
    };

    return this.session;
  }

  async makeRequest(request: JmapRequest): Promise<JmapResponse> {
    const session = await this.getSession();

    const response = await jmapFetch(session.apiUrl, {
      method: 'POST',
      headers: this.auth.getAuthHeaders(),
      body: JSON.stringify(request)
    });

    if (!response.ok) {
      throw new Error(`JMAP request failed: ${response.status}${response.statusText ? ' ' + response.statusText : ''}`);
    }

    const data = await response.json();
    if (!data || !Array.isArray(data.methodResponses)) {
      throw new Error('Invalid JMAP response: missing or malformed methodResponses');
    }
    return data as JmapResponse;
  }

  protected findMailboxByRoleOrName(mailboxes: any[], role: string, nameFallback?: string): any {
    return mailboxes.find(mb => mb.role === role) ||
           (nameFallback ? mailboxes.find(mb => mb.name.toLowerCase().includes(nameFallback)) : undefined);
  }

  async getMailboxes(options?: { properties?: string[]; parentId?: string | null }): Promise<any[]> {
    const session = await this.getSession();

    const args: Record<string, any> = { accountId: session.accountId };
    if (options?.properties && options.properties.length > 0) {
      args.properties = options.properties;
    }

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Mailbox/get', args, 'mailboxes']
      ]
    };

    const response = await this.makeRequest(request);
    let list = this.getListResult(response, 0);
    if (options && Object.prototype.hasOwnProperty.call(options, 'parentId')) {
      const filterParent = options.parentId ?? null;
      list = list.filter((mb: any) => (mb.parentId ?? null) === filterParent);
    }
    return list;
  }

  async getMailboxByName(path: string): Promise<{ id: string; name: string; parentId: string | null; path: string }> {
    if (!path || typeof path !== 'string') {
      throw new Error('path is required and must be a non-empty string');
    }
    const mailboxes = await this.getMailboxes({ properties: ['id', 'name', 'parentId'] });
    const pathById = buildMailboxPathMap(mailboxes);

    for (const mb of mailboxes) {
      if (pathById.get(mb.id) === path) {
        return { id: mb.id, name: mb.name, parentId: mb.parentId ?? null, path };
      }
    }
    throw new Error(`Mailbox not found: ${path}`);
  }

  async createMailbox(name: string, parentId?: string | null): Promise<string> {
    if (!name || typeof name !== 'string') {
      throw new Error('name is required and must be a non-empty string');
    }
    const session = await this.getSession();

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Mailbox/set', {
          accountId: session.accountId,
          create: {
            new1: {
              name,
              parentId: parentId ?? null
            }
          }
        }, 'createMailbox']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getMethodResult(response, 0);

    if (result.notCreated && result.notCreated.new1) {
      const err = result.notCreated.new1;
      const detail = err.description ? ` - ${err.description}` : '';
      const props = err.properties ? ` (properties: ${err.properties.join(', ')})` : '';
      throw new Error(`Failed to create mailbox: ${err.type}${detail}${props}`);
    }

    const created = result.created?.new1;
    if (!created?.id) {
      throw new Error('Mailbox creation reported success but server did not return an ID');
    }
    return created.id;
  }

  async getEmails(mailboxId?: string, limit: number = 20, ascending: boolean = false, includeTrashSpam: boolean = false): Promise<QueryResult> {
    const session = await this.getSession();
    const layout = await this.getMailboxLayout();

    const baseFilter: any = mailboxId ? { inMailbox: mailboxId } : {};
    const excludedTrashSpam = !mailboxId && !includeTrashSpam && layout.trashSpamIds.length > 0;
    const filter = excludedTrashSpam ? notInAnyMailbox(layout.trashSpamIds) : baseFilter;

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/query', {
          accountId: session.accountId,
          filter,
          sort: [{ property: 'receivedAt', isAscending: ascending }],
          limit,
          calculateTotal: true
        }, 'query'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
          properties: ['id', 'mailboxIds', 'subject', 'from', 'to', 'replyTo', 'receivedAt', 'preview', 'hasAttachment']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getQueryResult(response, 0, 1);
    const items = await this.sanitizeEmails(result.items, layout);
    const out: QueryResult = { ...result, items };
    if (excludedTrashSpam && (result.total ?? result.items.length) === 0) {
      const notes = await this.hiddenTrashSpamNote(baseFilter, layout.trashSpamIds);
      if (notes) out.notes = notes;
    }
    return out;
  }

  async getEmailsMetadata(mailboxId?: string, limit: number = 20, ascending: boolean = false, includeTrashSpam: boolean = false): Promise<QueryResult> {
    const session = await this.getSession();
    const layout = await this.getMailboxLayout();

    const baseFilter: any = mailboxId ? { inMailbox: mailboxId } : {};
    const excludedTrashSpam = !mailboxId && !includeTrashSpam && layout.trashSpamIds.length > 0;
    const filter = excludedTrashSpam ? notInAnyMailbox(layout.trashSpamIds) : baseFilter;

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/query', {
          accountId: session.accountId,
          filter,
          sort: [{ property: 'receivedAt', isAscending: ascending }],
          limit,
          calculateTotal: true
        }, 'query'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
          properties: ['id', 'threadId', 'mailboxIds', 'subject', 'from', 'to', 'replyTo', 'receivedAt', 'hasAttachment', 'keywords']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getQueryResult(response, 0, 1);
    const items = await this.sanitizeEmails(result.items, layout);
    const out: QueryResult = { ...result, items };
    if (excludedTrashSpam && (result.total ?? result.items.length) === 0) {
      const notes = await this.hiddenTrashSpamNote(baseFilter, layout.trashSpamIds);
      if (notes) out.notes = notes;
    }
    return out;
  }

  private async fetchEmailById(id: string, includeHtml: boolean): Promise<any> {
    const session = await this.getSession();

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/get', {
          accountId: session.accountId,
          ids: [id],
          properties: ['id', 'mailboxIds', 'subject', 'from', 'to', 'cc', 'bcc', 'replyTo', 'receivedAt', 'textBody', 'htmlBody', 'attachments', 'bodyValues', 'messageId', 'threadId', 'inReplyTo', 'references', 'keywords', 'header:List-Unsubscribe:asURLs'],
          bodyProperties: ['partId', 'blobId', 'type', 'size'],
          fetchTextBodyValues: true,
          fetchHTMLBodyValues: includeHtml,
        }, 'email']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getMethodResult(response, 0);

    if (result.notFound && result.notFound.includes(id)) {
      throw new Error(`Email with ID '${id}' not found`);
    }

    const email = result.list?.[0];
    if (!email) {
      throw new Error(`Email with ID '${id}' not found or not accessible`);
    }

    return email;
  }

  private hasUsableTextBody(email: any): boolean {
    const parts = Array.isArray(email?.textBody) ? email.textBody : [];
    if (parts.length === 0) return false;
    const values = email.bodyValues && typeof email.bodyValues === 'object' ? email.bodyValues : {};
    return parts.some((part: any) => {
      // Some servers (e.g. Fastmail for HTML-only mail) place a text/html part
      // in textBody; that is not a usable plain-text body.
      if (String(part?.type || '').toLowerCase() === 'text/html') return false;
      const value = part?.partId ? values[part.partId]?.value : undefined;
      return typeof value === 'string' && value.trim().length > 0;
    });
  }

  private stripHtmlBody(email: any): void {
    const htmlParts = Array.isArray(email?.htmlBody) ? email.htmlBody : [];
    const htmlPartIds = new Set<string>(htmlParts.map((p: any) => p?.partId).filter((id: unknown): id is string => typeof id === 'string' && id.length > 0));
    delete email.htmlBody;
    if (email.bodyValues && typeof email.bodyValues === 'object') {
      for (const partId of htmlPartIds) delete email.bodyValues[partId];
    }
  }

  async getEmailById(id: string, options: { includeHtml?: boolean } = {}): Promise<any> {
    const includeHtml = options.includeHtml === true;
    let email = await this.fetchEmailById(id, includeHtml);
    if (!includeHtml) {
      if (this.hasUsableTextBody(email)) {
        this.stripHtmlBody(email);
      } else {
        const hasHtmlCandidate = (Array.isArray(email.htmlBody) && email.htmlBody.length > 0)
          || (Array.isArray(email.textBody) && email.textBody.some((part: any) => String(part?.type || '').toLowerCase() === 'text/html'));
        if (hasHtmlCandidate) {
          // HTML-only email: fetch the HTML body values as a fallback.
          email = await this.fetchEmailById(id, true);
        } else {
          this.stripHtmlBody(email);
        }
      }
    }
    const [sanitized] = await this.sanitizeEmails([email]);
    return sanitized;
  }

  async getEmailMetadata(id: string): Promise<any> {
    const session = await this.getSession();

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/get', {
          accountId: session.accountId,
          ids: [id],
          properties: [
            'id',
            'threadId',
            'mailboxIds',
            'keywords',
            'receivedAt',
            'sentAt',
            'subject',
            'from',
            'to',
            'cc',
            'bcc',
            'replyTo',
            'messageId',
            'inReplyTo',
            'references',
            'size',
            'hasAttachment',
          ],
        }, 'emailMetadata']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getMethodResult(response, 0);

    if (result.notFound && result.notFound.includes(id)) {
      throw new Error(`Email with ID '${id}' not found`);
    }

    const email = result.list?.[0];
    if (!email) {
      throw new Error(`Email with ID '${id}' not found or not accessible`);
    }

    const [sanitized] = await this.sanitizeEmails([email]);
    return sanitized;
  }

  async getIdentities(): Promise<any[]> {
    const session = await this.getSession();

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:submission'],
      methodCalls: [
        ['Identity/get', {
          accountId: session.accountId
        }, 'identities']
      ]
    };

    const response = await this.makeRequest(request);
    return this.getListResult(response, 0);
  }

  async getDefaultIdentity(): Promise<any> {
    const identities = await this.getIdentities();

    // Find the default identity (usually the one that can't be deleted)
    return identities.find((id: any) => id.mayDelete === false) || identities[0];
  }

  async sendEmail(email: Parameters<typeof sendEmailOp>[1]): Promise<string> {
    return sendEmailOp(this.authoringHost(), email);
  }

  async createDraft(email: Parameters<typeof createDraftOp>[1]): Promise<string> {
    return createDraftOp(this.authoringHost(), email);
  }

  /** Set or clear the private memo attached to an email. */
  async setMemo(emailId: string, memo: string): Promise<SetMemoResult> {
    return setMemoOp(
      { ...this.mutationHost(), getIdentities: () => this.getIdentities() },
      emailId,
      memo,
    );
  }

  async updateDraft(emailId: string, updates: Parameters<typeof updateDraftOp>[2]): Promise<string> {
    return updateDraftOp(this.authoringHost(), emailId, updates);
  }

  async sendDraft(emailId: string): Promise<string> {
    return sendDraftOp(this.authoringHost(), emailId);
  }

  async getRecentEmails(limit: number = 10, mailboxName: string | null = null, ascending: boolean = false, includeTrashSpam: boolean = false): Promise<QueryResult> {
    const session = await this.getSession();

    const layout = await this.getMailboxLayout();

    let filter: any;
    let excludedTrashSpam = false;
    if (mailboxName) {
      const targetMailbox = layout.mailboxes.find(mb =>
        mb.role === mailboxName.toLowerCase() ||
        String(mb.name || '').toLowerCase().includes(mailboxName.toLowerCase())
      );

      if (!targetMailbox) {
        throw new Error(`Could not find mailbox: ${mailboxName}`);
      }
      filter = { inMailbox: targetMailbox.id };
    } else {
      // No mailbox given: span all folders (Sent, custom folders, ...) but
      // keep Trash and Spam out of "recent emails" unless requested.
      excludedTrashSpam = !includeTrashSpam && layout.trashSpamIds.length > 0;
      filter = excludedTrashSpam ? notInAnyMailbox(layout.trashSpamIds) : {};
    }

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/query', {
          accountId: session.accountId,
          filter,
          sort: [{ property: 'receivedAt', isAscending: ascending }],
          limit: Math.min(limit, 50),
          calculateTotal: true
        }, 'query'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
          properties: ['id', 'threadId', 'mailboxIds', 'subject', 'from', 'to', 'replyTo', 'receivedAt', 'preview', 'hasAttachment', 'keywords', 'header:List-Unsubscribe:asURLs']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getQueryResult(response, 0, 1);
    const items = await this.sanitizeEmails(result.items, layout);
    const out: QueryResult = { ...result, items };
    if (excludedTrashSpam && (result.total ?? result.items.length) === 0) {
      const notes = await this.hiddenTrashSpamNote({}, layout.trashSpamIds);
      if (notes) out.notes = notes;
    }
    return out;
  }

  async markEmailRead(emailId: string, read: boolean = true): Promise<void> {
    return markEmailReadOp(this.mutationHost(), emailId, read);
  }

  async pinEmail(emailId: string, pinned: boolean = true): Promise<void> {
    return pinEmailOp(this.mutationHost(), emailId, pinned);
  }

  async deleteEmail(emailId: string): Promise<void> {
    return deleteEmailOp(this.mutationHost(), emailId);
  }

  async moveEmail(emailId: string, targetMailboxId: string): Promise<void> {
    return moveEmailOp(this.mutationHost(), emailId, targetMailboxId);
  }

  async archiveEmail(emailId: string, targetMailboxId: string): Promise<void> {
    return archiveEmailOp(this.mutationHost(), emailId, targetMailboxId);
  }

  async addLabels(emailId: string, mailboxIds: string[]): Promise<void> {
    return addLabelsOp(this.mutationHost(), emailId, mailboxIds);
  }

  async removeLabels(emailId: string, mailboxIds: string[]): Promise<void> {
    return removeLabelsOp(this.mutationHost(), emailId, mailboxIds);
  }

  async bulkAddLabels(emailIds: string[], mailboxIds: string[]): Promise<void> {
    return bulkAddLabelsOp(this.mutationHost(), emailIds, mailboxIds);
  }

  async bulkRemoveLabels(emailIds: string[], mailboxIds: string[]): Promise<void> {
    return bulkRemoveLabelsOp(this.mutationHost(), emailIds, mailboxIds);
  }

  async getEmailAttachments(emailId: string): Promise<any[]> {
    const session = await this.getSession();

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/get', {
          accountId: session.accountId,
          ids: [emailId],
          properties: ['attachments']
        }, 'getAttachments']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getMethodResult(response, 0);
    const email = result?.list?.[0];
    if (!email) {
      throw new Error(`Email with ID '${emailId}' not found`);
    }
    return email.attachments || [];
  }

  /**
   * Resolve an attachment reference (partId, blobId, or array index) on an
   * email to its metadata. Shared by the download path and by attach-on-send's
   * zero-copy "reuse an existing attachment" source — same-account blobIds are
   * directly valid in Email/set, so no bytes ever need to move for a forward.
   */
  async getAttachmentInfo(emailId: string, attachmentId: string): Promise<{ blobId: string; type: string; name: string; size?: number }> {
    const session = await this.getSession();

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/get', {
          accountId: session.accountId,
          ids: [emailId],
          properties: ['attachments', 'bodyValues'],
          bodyProperties: ['partId', 'blobId', 'size', 'name', 'type']
        }, 'getEmail']
      ]
    };

    const response = await this.makeRequest(request);
    const email = this.getListResult(response, 0)[0];

    if (!email) {
      throw new Error('Email not found');
    }

    // Find attachment by partId or by index
    let attachment = email.attachments?.find((att: any) =>
      att.partId === attachmentId || att.blobId === attachmentId
    );

    // If not found, try by array index
    if (!attachment) {
      const index = parseInt(attachmentId, 10);
      if (!isNaN(index)) {
        attachment = email.attachments?.[index];
      }
    }

    if (!attachment) {
      throw new Error('Attachment not found.');
    }

    return {
      blobId: attachment.blobId,
      type: attachment.type || 'application/octet-stream',
      name: attachment.name || 'attachment',
      size: attachment.size,
    };
  }

  async downloadAttachment(emailId: string, attachmentId: string): Promise<string> {
    const session = await this.getSession();
    const attachment = await this.getAttachmentInfo(emailId, attachmentId);

    // Get the download URL from session
    const downloadUrl = session.downloadUrl;
    if (!downloadUrl) {
      throw new Error('Download capability not available in session');
    }

    // Build download URL
    const url = downloadUrl
      .replace('{accountId}', session.accountId)
      .replace('{blobId}', attachment.blobId)
      .replace('{type}', encodeURIComponent(attachment.type))
      .replace('{name}', encodeURIComponent(attachment.name));

    // Re-validate the substituted URL before it's used to send the bearer token —
    // defends against a template whose placeholders were filled with values that
    // rewrote the origin (belt-and-suspenders over the session-time origin check).
    validateFastmailUrl(url, 'downloadUrl', this.auth.getAllowUnsafe());

    return url;
  }

  static readonly DEFAULT_DOWNLOADS_DIR = DEFAULT_DOWNLOADS_DIR;
  static readonly MIME_BY_EXT = MIME_BY_EXT;
  static validateSavePath = validateSavePath;
  static safeWritePath = safeWritePath;
  static readConfinedFile = readConfinedFile;
  static writeNewConfinedFile = writeNewConfinedFile;
  static validateReadPath = validateReadPath;

  /**
   * Fetch an attachment's bytes into memory. Shared by the local-file download
   * path and any consumer that needs the raw bytes (e.g. re-upload targets).
   */
  async fetchAttachmentBuffer(emailId: string, attachmentId: string): Promise<{ buffer: Buffer; url: string; blobId: string; type: string; name: string }> {
    const session = await this.getSession();
    const info = await this.getAttachmentInfo(emailId, attachmentId);
    const url = await this.downloadAttachment(emailId, attachmentId);
    const configuredLimit = session.capabilities?.['urn:ietf:params:jmap:core']?.maxSizeDownload;
    const maxBytes = typeof configuredLimit === 'number' && configuredLimit > 0
      ? configuredLimit
      : DEFAULT_MAX_ATTACHMENT_BYTES;

    const response = await fetch(url, {
      headers: { 'Authorization': this.auth.getAuthHeaders()['Authorization'] },
      // Never follow a redirect on a token-bearing request — a validated host
      // that 3xx-redirects cross-origin would otherwise have the attachment body
      // silently sourced from a non-allowlisted host.
      redirect: 'error',
    });

    if (!response.ok) {
      throw new Error(`Download failed: ${response.status} ${response.statusText}`);
    }

    const buffer = await readResponseBodyWithLimit(response, maxBytes, 'Attachment download');
    return { buffer, url, ...info };
  }

  async downloadAttachmentToFile(emailId: string, attachmentId: string, savePath: string, downloadDir?: string): Promise<{ url: string; bytesWritten: number; savedPath: string }> {
    // First check + create the parent dir before the (slow) network fetch, to
    // shrink the window in which a co-resident process could swap a checked
    // directory for a symlink.
    await JmapClient.safeWritePath(savePath, downloadDir);
    const { buffer, url } = await this.fetchAttachmentBuffer(emailId, attachmentId);

    // Re-validate immediately before writing (TOCTOU: the target may have been
    // swapped for a symlink during the fetch), then create the file with
    // O_CREAT|O_EXCL|O_NOFOLLOW and write through the verified descriptor, so a
    // symlink planted at (or raced into) the path is never followed. Overwriting
    // a pre-existing regular file stays supported: on EEXIST we re-run the
    // symlink-safe check (which refuses a symlink) and replace the plain file.
    let safePath = await JmapClient.safeWritePath(savePath, downloadDir);
    await mkdir(dirname(safePath), { recursive: true });
    try {
      await JmapClient.writeNewConfinedFile(safePath, buffer, downloadDir);
    } catch (e: any) {
      if (e?.code !== 'EEXIST') throw e;
      safePath = await JmapClient.safeWritePath(savePath, downloadDir); // refuses a symlink at target
      await unlink(safePath);
      await JmapClient.writeNewConfinedFile(safePath, buffer, downloadDir);
    }

    return { url, bytesWritten: buffer.length, savedPath: safePath };
  }

  /**
   * Upload raw bytes to the account's JMAP blob endpoint. The uploadUrl
   * template comes from the session (validated at session time) and is
   * re-validated after substitution, mirroring the download path.
   */
  async uploadBlob(buffer: Buffer, type: string): Promise<{ blobId: string; type: string; size: number }> {
    const session = await this.getSession();
    if (!session.uploadUrl) {
      throw new Error('Upload capability not available in session');
    }
    const maxSize = session.capabilities?.['urn:ietf:params:jmap:core']?.maxSizeUpload;
    if (typeof maxSize === 'number' && buffer.length > maxSize) {
      throw new Error(`Attachment is ${buffer.length} bytes; the server's upload limit is ${maxSize} bytes`);
    }

    const url = session.uploadUrl.replace('{accountId}', session.accountId);
    validateFastmailUrl(url, 'uploadUrl', this.auth.getAllowUnsafe());

    const response = await fetch(url, {
      method: 'POST',
      headers: {
        'Authorization': this.auth.getAuthHeaders()['Authorization'],
        'Content-Type': type || 'application/octet-stream',
      },
      body: new Uint8Array(buffer),
      // Same rationale as the download path: never follow a redirect with a
      // token-bearing request.
      redirect: 'error',
    });

    if (!response.ok) {
      throw new Error(`Blob upload failed: ${response.status} ${response.statusText}`);
    }

    const result: any = await response.json();
    if (!result?.blobId) {
      throw new Error('Blob upload returned no blobId');
    }
    return { blobId: result.blobId, type: result.type || type, size: result.size ?? buffer.length };
  }

  /**
   * Upload a single local-path or base64-content attachment source to a JMAP
   * blob and return the blob reference fields. Shared by resolveAttachments and
   * the upload_attachment tool.
   */
  async uploadAttachmentSource(
    input: { localPath?: string; content?: string; name?: string; type?: string },
    downloadDir?: string,
  ): Promise<{ blobId: string; name: string; type: string; size: number }> {
    const sources = [input.localPath, input.content].filter((v) => v != null).length;
    if (sources !== 1) {
      throw new Error('Attachment upload requires exactly one source: localPath or content (base64)');
    }
    let buffer: Buffer;
    let name: string;
    let extSource: string;
    if (input.content != null) {
      name = validateAttachmentName(input.name ?? '');
      buffer = decodeBase64Content(input.content);
      if (buffer.length > DEFAULT_MAX_ATTACHMENT_BYTES) {
        throw new Error(`Attachment content is ${buffer.length} bytes; attachment uploads are limited to ${DEFAULT_MAX_ATTACHMENT_BYTES} bytes`);
      }
      extSource = name;
    } else {
      const canonical = await JmapClient.validateReadPath(input.localPath!, downloadDir);
      const session = await this.getSession();
      const maxUpload = session.capabilities?.['urn:ietf:params:jmap:core']?.maxSizeUpload;
      const st = await stat(canonical);
      if (st.size > DEFAULT_MAX_ATTACHMENT_BYTES) {
        throw new Error(`Attachment file is ${st.size} bytes; local attachment reads are limited to ${DEFAULT_MAX_ATTACHMENT_BYTES} bytes`);
      }
      if (typeof maxUpload === 'number' && st.size > maxUpload) {
        throw new Error(`Attachment is ${st.size} bytes; the server's upload limit is ${maxUpload} bytes`);
      }
      buffer = await JmapClient.readConfinedFile(canonical, downloadDir);
      name = input.name ? validateAttachmentName(input.name) : validateAttachmentName(basename(canonical));
      extSource = canonical;
    }
    const ext = extSource.split('.').pop()?.toLowerCase() ?? '';
    const type = input.type || JmapClient.MIME_BY_EXT[ext] || 'application/octet-stream';
    const uploaded = await this.uploadBlob(buffer, type);
    return { blobId: uploaded.blobId, name, type, size: uploaded.size ?? buffer.length };
  }

  /**
   * Resolve tool-facing attachment inputs to RFC 8621 attachment parts.
   * Exactly one source per entry:
   *  - { localPath }             file confined to the download directory
   *  - { content, name }         standard base64 uploaded to a blob
   *  - { emailId, attachmentId } zero-copy reuse of an existing attachment's blob
   *  - { blobId, name, type }    a blob already uploaded to this account
   */
  async resolveAttachments(inputs: AttachmentInput[], downloadDir?: string): Promise<any[]> {
    const parts: any[] = [];
    for (const input of inputs) {
      const sources = [input.localPath, input.content, input.emailId, input.blobId].filter((v) => v != null).length;
      if (sources !== 1) {
        throw new Error('Each attachment must specify exactly one source: localPath, content, emailId+attachmentId, or blobId');
      }
      if (input.blobId) {
        parts.push({
          blobId: input.blobId,
          type: input.type || 'application/octet-stream',
          name: input.name || 'attachment',
          disposition: 'attachment',
        });
      } else if (input.emailId) {
        if (!input.attachmentId) {
          throw new Error('attachmentId is required when attaching from an existing email');
        }
        const info = await this.getAttachmentInfo(input.emailId, input.attachmentId);
        parts.push({
          blobId: info.blobId,
          type: input.type || info.type,
          name: input.name || info.name,
          disposition: 'attachment',
        });
      } else {
        const uploaded = await this.uploadAttachmentSource(
          {
            ...(input.localPath != null ? { localPath: input.localPath } : {}),
            ...(input.content != null ? { content: input.content } : {}),
            ...(input.name != null ? { name: input.name } : {}),
            ...(input.type != null ? { type: input.type } : {}),
          },
          downloadDir,
        );
        parts.push({
          blobId: uploaded.blobId,
          type: uploaded.type,
          name: uploaded.name,
          disposition: 'attachment',
        });
      }
    }
    return parts;
  }

  private effectiveAdvancedFilters(filters: EmailQueryFilters, layout: { trashSpamIds: string[] }): EmailQueryFilters {
    const explicitScope = Boolean(filters.mailboxId) || (filters.requiredMailboxIds?.length ?? 0) > 0;
    if (filters.includeTrashSpam || explicitScope || layout.trashSpamIds.length === 0) return filters;
    return {
      ...filters,
      excludeMailboxIds: [...new Set([...(filters.excludeMailboxIds ?? []), ...layout.trashSpamIds])],
    };
  }

  async advancedSearch(filters: EmailQueryFilters): Promise<QueryResult> {
    const session = await this.getSession();
    const layout = await this.getMailboxLayout();
    const explicitScope = Boolean(filters.mailboxId) || (filters.requiredMailboxIds?.length ?? 0) > 0;
    const excludedTrashSpam = !filters.includeTrashSpam && !explicitScope && layout.trashSpamIds.length > 0;
    const baseFilter = buildEmailQueryFilter(filters);
    const finalFilter = buildEmailQueryFilter(this.effectiveAdvancedFilters(filters, layout));

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/query', {
          accountId: session.accountId,
          filter: finalFilter,
          sort: [{ property: 'receivedAt', isAscending: filters.ascending ?? false }],
          limit: Math.min(filters.limit || 50, 100),
          calculateTotal: true
        }, 'query'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
          properties: ['id', 'mailboxIds', 'subject', 'from', 'to', 'cc', 'replyTo', 'receivedAt', 'preview', 'hasAttachment', 'keywords', 'threadId']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getQueryResult(response, 0, 1);
    const items = await this.sanitizeEmails(result.items, layout);
    const out: QueryResult = { ...result, items };
    if (excludedTrashSpam && (result.total ?? result.items.length) === 0) {
      const notes = await this.hiddenTrashSpamNote(baseFilter, layout.trashSpamIds);
      if (notes) out.notes = notes;
    }
    return out;
  }

  async advancedSearchMetadata(filters: EmailQueryFilters): Promise<QueryResult> {
    const session = await this.getSession();
    const layout = await this.getMailboxLayout();
    const explicitScope = Boolean(filters.mailboxId) || (filters.requiredMailboxIds?.length ?? 0) > 0;
    const excludedTrashSpam = !filters.includeTrashSpam && !explicitScope && layout.trashSpamIds.length > 0;
    const baseFilter = buildEmailQueryFilter(filters);
    const finalFilter = buildEmailQueryFilter(this.effectiveAdvancedFilters(filters, layout));

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/query', {
          accountId: session.accountId,
          filter: finalFilter,
          sort: [{ property: 'receivedAt', isAscending: filters.ascending ?? false }],
          limit: Math.min(filters.limit || 50, 100),
          calculateTotal: true
        }, 'query'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
          properties: ['id', 'threadId', 'mailboxIds', 'subject', 'from', 'to', 'cc', 'replyTo', 'receivedAt', 'hasAttachment', 'keywords']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getQueryResult(response, 0, 1);
    const items = await this.sanitizeEmails(result.items, layout);
    const out: QueryResult = { ...result, items };
    if (excludedTrashSpam && (result.total ?? result.items.length) === 0) {
      const notes = await this.hiddenTrashSpamNote(baseFilter, layout.trashSpamIds);
      if (notes) out.notes = notes;
    }
    return out;
  }

  async searchEmails(query: string, limit: number = 20, ascending: boolean = false, excludeDrafts: boolean = false, includeTrashSpam: boolean = false): Promise<QueryResult> {
    const session = await this.getSession();
    const layout = await this.getMailboxLayout();

    // A JMAP FilterCondition ANDs its properties, so text + notKeyword means
    // "matches the query AND is not a draft". Applied server-side in Email/query.
    const baseFilter: any = { text: query };
    if (excludeDrafts) baseFilter.notKeyword = '$draft';
    const excludedTrashSpam = !includeTrashSpam && layout.trashSpamIds.length > 0;
    const filter = excludedTrashSpam
      ? { operator: 'AND', conditions: [baseFilter, notInAnyMailbox(layout.trashSpamIds)] }
      : baseFilter;

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/query', {
          accountId: session.accountId,
          filter,
          sort: [{ property: 'receivedAt', isAscending: ascending }],
          limit,
          calculateTotal: true
        }, 'query'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
          properties: ['id', 'mailboxIds', 'subject', 'from', 'to', 'replyTo', 'receivedAt', 'preview', 'hasAttachment']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getQueryResult(response, 0, 1);
    const items = await this.sanitizeEmails(result.items, layout);
    const out: QueryResult = { ...result, items };
    if (excludedTrashSpam && (result.total ?? result.items.length) === 0) {
      const notes = await this.hiddenTrashSpamNote(baseFilter, layout.trashSpamIds);
      if (notes) out.notes = notes;
    }
    return out;
  }

  async searchEmailsMetadata(query: string, limit: number = 20, ascending: boolean = false, includeTrashSpam: boolean = false): Promise<QueryResult> {
    const session = await this.getSession();
    const layout = await this.getMailboxLayout();
    const baseFilter: any = { text: query };
    const excludedTrashSpam = !includeTrashSpam && layout.trashSpamIds.length > 0;
    const filter = excludedTrashSpam
      ? { operator: 'AND', conditions: [baseFilter, notInAnyMailbox(layout.trashSpamIds)] }
      : baseFilter;

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/query', {
          accountId: session.accountId,
          filter,
          sort: [{ property: 'receivedAt', isAscending: ascending }],
          limit,
          calculateTotal: true
        }, 'query'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
          properties: ['id', 'threadId', 'mailboxIds', 'subject', 'from', 'to', 'replyTo', 'receivedAt', 'hasAttachment', 'keywords']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const result = this.getQueryResult(response, 0, 1);
    const items = await this.sanitizeEmails(result.items, layout);
    const out: QueryResult = { ...result, items };
    if (excludedTrashSpam && (result.total ?? result.items.length) === 0) {
      const notes = await this.hiddenTrashSpamNote(baseFilter, layout.trashSpamIds);
      if (notes) out.notes = notes;
    }
    return out;
  }

  async getThread(threadId: string, includeDrafts: boolean = false): Promise<any[]> {
    const session = await this.getSession();

    // First, check if threadId is actually an email ID and resolve the thread
    let actualThreadId = threadId;

    // Try to get the email first to see if we need to resolve thread ID
    try {
      const emailRequest: JmapRequest = {
        using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
        methodCalls: [
          ['Email/get', {
            accountId: session.accountId,
            ids: [threadId],
            properties: ['threadId']
          }, 'checkEmail']
        ]
      };

      const emailResponse = await this.makeRequest(emailRequest);
      const email = this.getListResult(emailResponse, 0)[0];

      if (email && email.threadId) {
        actualThreadId = email.threadId;
      }
    } catch {
      // If email lookup fails, assume threadId is correct
    }

    // Use Thread/get with the resolved thread ID
    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Thread/get', {
          accountId: session.accountId,
          ids: [actualThreadId]
        }, 'getThread'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'getThread', name: 'Thread/get', path: '/list/*/emailIds' },
          properties: ['id', 'mailboxIds', 'subject', 'from', 'to', 'cc', 'replyTo', 'receivedAt', 'preview', 'hasAttachment', 'keywords', 'threadId']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const threadResult = this.getMethodResult(response, 0);

    // Check if thread was found
    if (threadResult.notFound && threadResult.notFound.includes(actualThreadId)) {
      throw new Error(`Thread with ID '${actualThreadId}' not found`);
    }

    // Drafts (e.g. an in-progress reply) are noise when reading a conversation,
    // so exclude them by default. Identify by the $draft keyword (survives a
    // draft moved out of the Drafts mailbox); opt back in via includeDrafts.
    const emails = this.getListResult(response, 1);
    const filtered = includeDrafts ? emails : emails.filter((e: any) => !e.keywords?.$draft);
    return this.sanitizeEmails(filtered);
  }

  async getThreadMetadata(threadId: string, includeDrafts: boolean = false): Promise<any[]> {
    const session = await this.getSession();

    // Resolve threadId — accept either an email ID or a thread ID, mirroring getThread.
    let actualThreadId = threadId;

    try {
      const emailRequest: JmapRequest = {
        using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
        methodCalls: [
          ['Email/get', {
            accountId: session.accountId,
            ids: [threadId],
            properties: ['threadId']
          }, 'checkEmail']
        ]
      };

      const emailResponse = await this.makeRequest(emailRequest);
      const email = this.getListResult(emailResponse, 0)[0];

      if (email && email.threadId) {
        actualThreadId = email.threadId;
      }
    } catch {
      // If email lookup fails, assume threadId is correct
    }

    const request: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Thread/get', {
          accountId: session.accountId,
          ids: [actualThreadId]
        }, 'getThread'],
        ['Email/get', {
          accountId: session.accountId,
          '#ids': { resultOf: 'getThread', name: 'Thread/get', path: '/list/*/emailIds' },
          properties: ['id', 'threadId', 'mailboxIds', 'subject', 'from', 'to', 'cc', 'replyTo', 'receivedAt', 'hasAttachment', 'keywords']
        }, 'emails']
      ]
    };

    const response = await this.makeRequest(request);
    const threadResult = this.getMethodResult(response, 0);

    if (threadResult.notFound && threadResult.notFound.includes(actualThreadId)) {
      throw new Error(`Thread with ID '${actualThreadId}' not found`);
    }

    const emails = this.getListResult(response, 1);
    const filtered = includeDrafts ? emails : emails.filter((e: any) => !e.keywords?.$draft);
    return this.sanitizeEmails(filtered);
  }

  async getMailboxStats(mailboxId?: string): Promise<any> {
    const session = await this.getSession();

    if (mailboxId) {
      // Get stats for specific mailbox
      const request: JmapRequest = {
        using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
        methodCalls: [
          ['Mailbox/get', {
            accountId: session.accountId,
            ids: [mailboxId],
            properties: ['id', 'name', 'role', 'totalEmails', 'unreadEmails', 'totalThreads', 'unreadThreads']
          }, 'mailbox']
        ]
      };

      const response = await this.makeRequest(request);
      const result = this.getMethodResult(response, 0);
      const mailbox = result?.list?.[0];
      if (!mailbox) {
        throw new Error(`Mailbox not found: ${mailboxId}`);
      }
      return mailbox;
    } else {
      // Get stats for all mailboxes
      const mailboxes = await this.getMailboxes();
      return mailboxes.map(mb => ({
        id: mb.id,
        name: mb.name,
        role: mb.role,
        totalEmails: mb.totalEmails || 0,
        unreadEmails: mb.unreadEmails || 0,
        totalThreads: mb.totalThreads || 0,
        unreadThreads: mb.unreadThreads || 0
      }));
    }
  }

  async getAccountSummary(): Promise<any> {
    const session = await this.getSession();
    const mailboxes = await this.getMailboxes();
    const identities = await this.getIdentities();
    const mailboxPaths = buildMailboxPathMap(mailboxes);

    // Calculate totals
    const totals = mailboxes.reduce((acc, mb) => ({
      totalEmails: acc.totalEmails + (mb.totalEmails || 0),
      unreadEmails: acc.unreadEmails + (mb.unreadEmails || 0),
      totalThreads: acc.totalThreads + (mb.totalThreads || 0),
      unreadThreads: acc.unreadThreads + (mb.unreadThreads || 0)
    }), { totalEmails: 0, unreadEmails: 0, totalThreads: 0, unreadThreads: 0 });

    return {
      accountId: session.accountId,
      mailboxCount: mailboxes.length,
      identityCount: identities.length,
      ...totals,
      mailboxes: mailboxes.map(mb => ({
        id: mb.id,
        name: mb.name,
        path: mailboxPaths.get(mb.id),
        role: mb.role,
        totalEmails: mb.totalEmails || 0,
        unreadEmails: mb.unreadEmails || 0
      }))
    };
  }

  async bulkMarkRead(emailIds: string[], read: boolean = true): Promise<void> {
    return bulkMarkReadOp(this.mutationHost(), emailIds, read);
  }

  async bulkPinEmails(emailIds: string[], pinned: boolean = true): Promise<void> {
    return bulkPinEmailsOp(this.mutationHost(), emailIds, pinned);
  }

  async bulkMove(emailIds: string[], targetMailboxId: string): Promise<void> {
    return bulkMoveOp(this.mutationHost(), emailIds, targetMailboxId);
  }

  async bulkDelete(emailIds: string[]): Promise<void> {
    return bulkDeleteOp(this.mutationHost(), emailIds);
  }
}
