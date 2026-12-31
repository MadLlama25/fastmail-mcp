import type { JmapRequest, JmapResponse, JmapSession } from './jmap-transport.js';

export interface JmapMemoHost {
  getSession(): Promise<JmapSession>;
  makeRequest(request: JmapRequest): Promise<JmapResponse>;
  getMethodResult(response: JmapResponse, index: number): any;
  getIdentities(): Promise<any[]>;
  getMailboxes(options?: { properties?: string[]; parentId?: string | null }): Promise<any[]>;
  findMailboxByRoleOrName(mailboxes: any[], role: string, nameFallback?: string): any;
}

export interface SetMemoResult {
  action: 'created' | 'replaced' | 'cleared' | 'unchanged';
  memoId?: string;
  previousMemoId?: string;
  warning?: string;
}

const MAIL_USING = ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'];

async function destroyMemos(host: JmapMemoHost, accountId: string, ids: string[], action: string): Promise<void> {
  const response = await host.makeRequest({
    using: MAIL_USING,
    methodCalls: [['Email/set', { accountId, destroy: ids }, 'destroyMemos']],
  });
  const result = host.getMethodResult(response, 0);
  const notDestroyed = result?.notDestroyed;
  if (notDestroyed && typeof notDestroyed === 'object' && Object.keys(notDestroyed).length > 0) {
    const [id, err] = Object.entries(notDestroyed)[0] as [string, any];
    throw new Error(`Failed to ${action} memo '${id}': ${err?.type ?? 'unknown error'}${err?.description ? ` - ${err.description}` : ''}`);
  }
}

/**
 * Set or clear the private memo attached to an email.
 *
 * Fastmail stores memos as plain-text emails in the mailbox with role `memos`,
 * linked to the target by an In-Reply-To header carrying the target's
 * Message-ID, with keywords `$memo` and `$seen` (and the target's subject).
 * There is no dedicated memo JMAP method; this follows that representation.
 *
 * An empty/whitespace-only memo clears the existing memo.
 */
export async function setMemo(host: JmapMemoHost, emailId: string, memo: string): Promise<SetMemoResult> {
  if (!emailId || typeof emailId !== 'string') {
    throw new Error('emailId is required');
  }
  if (typeof memo !== 'string') {
    throw new Error('memo must be a string');
  }
  const session = await host.getSession();
  const accountId = session.accountId;

  const targetResponse = await host.makeRequest({
    using: MAIL_USING,
    methodCalls: [
      ['Email/get', {
        accountId,
        ids: [emailId],
        properties: ['id', 'subject', 'messageId'],
      }, 'target'],
    ],
  });
  const targetResult = host.getMethodResult(targetResponse, 0);
  if (Array.isArray(targetResult?.notFound) && targetResult.notFound.includes(emailId)) {
    throw new Error(`Email with ID '${emailId}' not found`);
  }
  const target = targetResult?.list?.[0];
  if (!target) {
    throw new Error(`Email with ID '${emailId}' not found or not accessible`);
  }
  const targetMessageId = Array.isArray(target.messageId) ? target.messageId[0] : target.messageId;
  if (!targetMessageId) {
    throw new Error('Target email has no Message-ID; cannot attach a memo to it');
  }

  const mailboxes = await host.getMailboxes({ properties: ['id', 'name', 'role'] });
  const memosMailbox = host.findMailboxByRoleOrName(mailboxes, 'memos');
  if (!memosMailbox) {
    throw new Error(
      'Memos mailbox not found. Open the Memos view in the Fastmail web app (or create a memo there once) to enable it, then retry.',
    );
  }

  const queryResponse = await host.makeRequest({
    using: MAIL_USING,
    methodCalls: [
      ['Email/query', {
        accountId,
        filter: { inMailbox: memosMailbox.id, header: ['In-Reply-To', targetMessageId] },
        sort: [{ property: 'receivedAt', direction: 'descending' }],
      }, 'memoQuery'],
    ],
  });
  const queryResult = host.getMethodResult(queryResponse, 0);
  const existingIds: string[] = Array.isArray(queryResult?.ids)
    ? queryResult.ids.filter((id: unknown): id is string => typeof id === 'string' && id.length > 0)
    : [];

  const hasMemo = memo.trim().length > 0;
  if (!hasMemo) {
    if (existingIds.length === 0) return { action: 'unchanged' };
    await destroyMemos(host, accountId, existingIds, 'clear');
    return { action: 'cleared', previousMemoId: existingIds[0] };
  }

  const identities = await host.getIdentities();
  const identity = identities.find((candidate: any) => candidate?.mayDelete === false) || identities[0];
  const fromEmail = identity?.email;
  if (typeof fromEmail !== 'string' || !fromEmail.trim()) {
    throw new Error('Could not determine the account email address to author the memo');
  }
  const from = typeof identity?.name === 'string' && identity.name.trim()
    ? [{ name: identity.name, email: fromEmail }]
    : [{ email: fromEmail }];

  const memoEmail = {
    mailboxIds: { [memosMailbox.id]: true },
    keywords: { $seen: true, $memo: true },
    from,
    subject: typeof target.subject === 'string' ? target.subject : '',
    inReplyTo: [targetMessageId],
    textBody: [{ partId: 'text', type: 'text/plain' }],
    bodyValues: { text: { value: memo } },
  };

  const createResponse = await host.makeRequest({
    using: MAIL_USING,
    methodCalls: [
      ['Email/set', {
        accountId,
        create: { memo: memoEmail },
      }, 'createMemo'],
    ],
  });
  const createResult = host.getMethodResult(createResponse, 0);
  const failed = createResult?.notCreated?.memo;
  if (failed) {
    throw new Error(`Failed to save memo: ${failed.type}${failed.description ? ` - ${failed.description}` : ''}`);
  }
  const memoId = createResult?.created?.memo?.id;
  if (typeof memoId !== 'string' || !memoId) {
    throw new Error('Failed to save memo: server returned no id');
  }

  if (existingIds.length > 0) {
    try {
      await destroyMemos(host, accountId, existingIds, 'remove previous');
    } catch (e) {
      return {
        action: 'created',
        memoId,
        previousMemoId: existingIds[0],
        warning: `New memo saved, but the previous memo could not be removed: ${e instanceof Error ? e.message : String(e)}`,
      };
    }
    return { action: 'replaced', memoId, previousMemoId: existingIds[0] };
  }
  return { action: 'created', memoId };
}
