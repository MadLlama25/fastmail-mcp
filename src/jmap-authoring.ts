import { applyIdentitySignature, autoSignatureEnabled, type IdentitySignature } from './signature.js';
import {
  type AttachmentInput,
  type JmapRequest,
  type JmapResponse,
  type JmapSession,
  MASKED_EMAIL_CAPABILITY,
  PostSendCleanupError,
  matchesIdentity,
} from './jmap-transport.js';

export interface JmapAuthoringHost {
  getSession(): Promise<JmapSession>;
  makeRequest(request: JmapRequest): Promise<JmapResponse>;
  getMethodResult(response: JmapResponse, index: number): any;
  getListResult(response: JmapResponse, index: number): any[];
  getIdentities(): Promise<any[]>;
  getMailboxes(options?: { properties?: string[]; parentId?: string | null }): Promise<any[]>;
  findMailboxByRoleOrName(mailboxes: any[], role: string, nameFallback?: string): any;
  resolveAttachments(inputs: AttachmentInput[], downloadDir?: string): Promise<any[]>;
}

/**
 * Look up whether an address is a Masked Email in an allowed state.
 * Missing capability/API errors return `unavailable` so existing ordinary
 * identities keep working; malformed responses are rejected.
 */
async function lookupMaskedEmail(host: JmapAuthoringHost, address: string): Promise<
  | { status: 'allowed' }
  | { status: 'blocked'; state: string }
  | { status: 'not-found' }
  | { status: 'unavailable' }
> {
  let session: JmapSession;
  try {
    session = await host.getSession();
  } catch {
    return { status: 'unavailable' };
  }
  if (!session.capabilities?.[MASKED_EMAIL_CAPABILITY]
    || !session.accounts?.[session.accountId]?.accountCapabilities?.[MASKED_EMAIL_CAPABILITY]) {
    return { status: 'unavailable' };
  }
  let response: JmapResponse;
  try {
    response = await host.makeRequest({
      using: ['urn:ietf:params:jmap:core', MASKED_EMAIL_CAPABILITY],
      methodCalls: [['MaskedEmail/get', { accountId: session.accountId }, 'maskedEmails']],
    });
  } catch {
    return { status: 'unavailable' };
  }
  const entry = response?.methodResponses?.[0];
  if (!Array.isArray(entry) || entry.length < 2 || typeof entry[0] !== 'string') {
    throw new Error('Could not verify Masked Email ownership: invalid MaskedEmail/get response');
  }
  const [method, result] = entry;
  if (method === 'error') return { status: 'unavailable' };
  if (method !== 'MaskedEmail/get'
    || result?.accountId !== session.accountId || !Array.isArray(result.list)) {
    throw new Error('Could not verify Masked Email ownership: invalid MaskedEmail/get response');
  }
  const matches = result.list.filter((mask: any) =>
    typeof mask?.email === 'string' && mask.email.toLowerCase() === address.toLowerCase());
  if (matches.length === 0) return { status: 'not-found' };
  // If duplicates ever exist, reject when any record for the address is not
  // in an allowed state rather than letting list order decide.
  const blocked = matches.find((mask: any) => mask?.state !== 'enabled' && mask?.state !== 'disabled');
  if (blocked) {
    return { status: 'blocked', state: typeof blocked.state === 'string' ? blocked.state : 'unknown' };
  }
  return { status: 'allowed' };
}

/** Verify authorship without treating received headers as proof of ownership. */
async function resolveSender(host: JmapAuthoringHost, from?: string): Promise<{
  from: { email: string; name?: string };
  identityId?: string;
  signature?: IdentitySignature;
}> {
  const identities = await host.getIdentities();
  if (!identities?.length) throw new Error('No sending identities found');
  const identity = from
    ? identities.find(id => id.email.toLowerCase() === from.toLowerCase())
      || identities.find(id => matchesIdentity(id.email, from))
    : identities.find(id => id.mayDelete === false) || identities[0];
  const effectiveFrom = from || identity?.email;
  const maskLookup = effectiveFrom
    ? await lookupMaskedEmail(host, effectiveFrom)
    : { status: 'unavailable' as const };

  if (maskLookup.status === 'blocked') {
    const reason = maskLookup.state === 'deleted' || maskLookup.state === 'pending'
      ? maskLookup.state
      : 'in an unsupported state';
    throw new Error(`Masked Email address is ${reason} and cannot be used for sending or editing. Choose a verified identity or an owned Masked Email address in the enabled or disabled state.`);
  }
  if (identity) {
    return {
      from: { name: identity.name, email: from || identity.email },
      identityId: identity.id,
      signature: autoSignatureEnabled() ? {
        textSignature: identity.textSignature,
        htmlSignature: identity.htmlSignature,
      } : undefined,
    };
  }
  if (maskLookup.status === 'allowed') {
    if (!from) {
      throw new Error('From address is not verified for sending. Choose a verified identity or an owned Masked Email address in the enabled or disabled state.');
    }
    // A mask has no display name; never expose the primary identity's name here.
    return { from: { email: from } };
  }
  if (maskLookup.status === 'not-found') {
    throw new Error('From address is not verified for sending. Choose a verified identity or an owned Masked Email address in the enabled or disabled state.');
  }
  throw new Error('From address is not verified for sending. Masked Email ownership lookup is unavailable; choose one of your verified identities.');
}

async function createMaskedSendingIdentity(host: JmapAuthoringHost, from: string): Promise<string> {
  const session = await host.getSession();
  const identityResponse = await host.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:submission'],
    methodCalls: [['Identity/set', {
      accountId: session.accountId,
      create: { maskedSender: { email: from, name: '' } },
    }, 'createMaskedIdentity']],
  });
  const identityResult = host.getMethodResult(identityResponse, 0);
  const error = identityResult.notCreated?.maskedSender;
  if (error) {
    throw new Error(`Failed to create Masked Email sending identity: ${error.type}${error.description ? ' - ' + error.description : ''}`);
  }
  const identityId = identityResult.created?.maskedSender?.id;
  if (!identityId || typeof identityId !== 'string') {
    throw new Error('Masked Email sending identity creation returned no identity ID');
  }
  return identityId;
}

/** true = clean, false = still draft / not in Sent, null = could not verify. */
async function readBackSendCleanup(
  host: JmapAuthoringHost,
  emailId: string,
  sentMailboxId: string,
  fromDraft: boolean,
): Promise<boolean | null> {
  try {
    const session = await host.getSession();
    const response = await host.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/get', { accountId: session.accountId, ids: [emailId], properties: ['id', 'keywords', 'mailboxIds'] }, 'checkCleanup'],
      ],
    });
    const list = host.getListResult(response, 0);
    const current = list[0];
    if (!current || typeof current !== 'object') return null;
    const cleanKeywords = !fromDraft || !current.keywords?.$draft;
    const inSent = !!current.mailboxIds?.[sentMailboxId];
    return cleanKeywords && inSent;
  } catch {
    return null;
  }
}

/**
 * Verify that the implicit Email/set triggered by onSuccessUpdateEmail moved
 * the submitted message to Sent and cleared $draft. If the server reports a
 * cleanup failure, or omits the implicit response and a readback shows the
 * message is still a draft / outside Sent, retry the Email/set patch once.
 * The EmailSubmission itself is never retried: the message has already been
 * accepted for delivery. If cleanup still fails, throw an explicit
 * sent-but-cleanup-failed error telling the caller not to resend.
 */
async function verifyPostSendCleanup(host: JmapAuthoringHost, params: {
  emailId: string;
  submissionId: string;
  response: JmapResponse;
  submissionIndex: number;
  sentMailboxId: string;
  fromDraft: boolean;
}): Promise<void> {
  const { emailId, submissionId, response, submissionIndex, sentMailboxId, fromDraft } = params;
  const trailing = (response.methodResponses || []).slice(submissionIndex + 1);
  const implicitSet = trailing.find((entry: any) => Array.isArray(entry) && entry[0] === 'Email/set') as any;
  const implicitError = trailing.find((entry: any) => Array.isArray(entry) && entry[0] === 'error') as any;

  let failure: any = null;
  if (implicitSet) {
    failure = implicitSet[1]?.notUpdated?.[emailId] ?? null;
    if (!failure) return; // cleanup acknowledged
  } else if (implicitError) {
    failure = implicitError[1] ?? { type: 'serverError' };
  } else {
    // No implicit Email/set response in the reply. Ask the server for the
    // message's current state; only treat it as failed when we positively
    // see it is still a draft or not in Sent.
    const state = await readBackSendCleanup(host, emailId, sentMailboxId, fromDraft);
    if (state !== false) return;
    failure = { type: 'cleanupNotApplied', description: 'message is still a draft or not in Sent' };
  }

  const fixReasonBase = `${failure.type || 'error'}${failure.description ? ' - ' + failure.description : ''}`;
  const patch: Record<string, any> = fromDraft
    ? { mailboxIds: { [sentMailboxId]: true }, 'keywords/$draft': null, 'keywords/$seen': true }
    : { mailboxIds: { [sentMailboxId]: true }, keywords: { $seen: true } };
  let fixReason = fixReasonBase;
  try {
    const session = await host.getSession();
    const fixResponse = await host.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/set', { accountId: session.accountId, update: { [emailId]: patch } }, 'fixCleanup'],
      ],
    });
    const fixResult = host.getMethodResult(fixResponse, 0);
    const fixErr = fixResult?.notUpdated?.[emailId];
    const acknowledged = fixResult?.updated && Object.prototype.hasOwnProperty.call(fixResult.updated, emailId);
    if (!fixErr && acknowledged) return;
    fixReason = fixErr
      ? `${fixErr.type}${fixErr.description ? ' - ' + fixErr.description : ''}`
      : 'cleanup update was not acknowledged';
  } catch (error) {
    fixReason = error instanceof Error ? error.message : String(error);
  }

  throw new PostSendCleanupError(
    `Email was sent (submission ID: ${submissionId}), but post-send cleanup failed for message '${emailId}': ${fixReason}. ` +
    `Do not resend it. Move the message to Sent and remove its draft status manually.`,
    submissionId,
    emailId,
  );
}

export async function sendEmail(host: JmapAuthoringHost, email: {
  to: string[];
  cc?: string[];
  bcc?: string[];
  subject: string;
  textBody?: string;
  htmlBody?: string;
  from?: string;
  mailboxId?: string;
  inReplyTo?: string[];
  references?: string[];
  replyTo?: string[];
  attachments?: AttachmentInput[];
  downloadDir?: string;
}): Promise<string> {
  const session = await host.getSession();

  const sender = await resolveSender(host, email.from);
  const fromEmail = sender.from.email;

  // Get the mailbox IDs we need
  const mailboxes = await host.getMailboxes();
  const draftsMailbox = host.findMailboxByRoleOrName(mailboxes, 'drafts', 'draft');
  const sentMailbox = host.findMailboxByRoleOrName(mailboxes, 'sent', 'sent');

  if (!draftsMailbox) {
    throw new Error('Could not find Drafts mailbox to save email');
  }
  if (!sentMailbox) {
    throw new Error('Could not find Sent mailbox to move email after sending');
  }

  // Use provided mailboxId or default to drafts for initial creation
  const initialMailboxId = email.mailboxId || draftsMailbox.id;

  // Ensure we have at least one body type
  if (!email.textBody && !email.htmlBody) {
    throw new Error('Either textBody or htmlBody must be provided');
  }

  const { textBody, htmlBody } = applyIdentitySignature(email, sender.signature);

  const initialMailboxIds: Record<string, boolean> = {};
  initialMailboxIds[initialMailboxId] = true;

  const sentMailboxIds: Record<string, boolean> = {};
  sentMailboxIds[sentMailbox.id] = true;

  // Resolve attachment sources (upload local files, reuse existing blobs)
  // before creating the email so a failed upload never leaves a draft behind.
  const resolvedAttachments = email.attachments?.length
    ? await host.resolveAttachments(email.attachments, email.downloadDir)
    : undefined;

  const identityId = sender.identityId || await createMaskedSendingIdentity(host, fromEmail);

  const emailObject = {
    mailboxIds: initialMailboxIds,
    keywords: { $draft: true },
    from: [sender.from],
    to: email.to.map(addr => ({ email: addr })),
    cc: email.cc?.map(addr => ({ email: addr })) || [],
    bcc: email.bcc?.map(addr => ({ email: addr })) || [],
    subject: email.subject,
    ...(email.inReplyTo && { inReplyTo: email.inReplyTo }),
    ...(email.references && { references: email.references }),
    ...(email.replyTo?.length && { replyTo: email.replyTo.map(addr => ({ email: addr })) }),
    textBody: textBody ? [{ partId: 'text', type: 'text/plain' }] : undefined,
    htmlBody: htmlBody ? [{ partId: 'html', type: 'text/html' }] : undefined,
    bodyValues: {
      ...(textBody && { text: { value: textBody } }),
      ...(htmlBody && { html: { value: htmlBody } })
    },
    // RFC 8621 §4.6 convenience property: the server assembles the final
    // multipart bodyStructure from textBody/htmlBody/attachments itself.
    // Never hand-build bodyStructure alongside these — mixing is forbidden.
    ...(resolvedAttachments?.length && { attachments: resolvedAttachments }),
  };

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail', 'urn:ietf:params:jmap:submission'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        create: { draft: emailObject }
      }, 'createEmail'],
      ['EmailSubmission/set', {
        accountId: session.accountId,
        create: {
          submission: {
            emailId: '#draft',
            identityId,
            envelope: {
              mailFrom: { email: fromEmail },
              rcptTo: [
                ...email.to.map(addr => ({ email: addr })),
                ...(email.cc || []).map(addr => ({ email: addr })),
                ...(email.bcc || []).map(addr => ({ email: addr })),
              ]
            }
          }
        },
        onSuccessUpdateEmail: {
          '#submission': {
            mailboxIds: sentMailboxIds,
            keywords: { $seen: true }
          }
        }
      }, 'submitEmail']
    ]
  };

  const response = await host.makeRequest(request);

  const emailResult = host.getMethodResult(response, 0);
  if (emailResult.notCreated?.draft) {
    const err = emailResult.notCreated.draft;
    throw new Error(`Failed to create email: ${err.type}${err.description ? ' - ' + err.description : ''}`);
  }

  const emailId = emailResult.created?.draft?.id;
  if (!emailId) {
    throw new Error('Email creation returned no email ID');
  }

  const submissionResult = host.getMethodResult(response, 1);
  if (submissionResult.notCreated?.submission) {
    const err = submissionResult.notCreated.submission;
    throw new Error(`Failed to submit email: ${err.type}${err.description ? ' - ' + err.description : ''}`);
  }

  const submissionId = submissionResult.created?.submission?.id;
  if (!submissionId) {
    throw new Error('Email submission returned no submission ID');
  }

  await verifyPostSendCleanup(host, {
    emailId,
    submissionId,
    response,
    submissionIndex: 1,
    sentMailboxId: sentMailbox.id,
    fromDraft: false,
  });

  return submissionId;
}

export async function createDraft(host: JmapAuthoringHost, email: {
  to?: string[];
  cc?: string[];
  bcc?: string[];
  subject?: string;
  textBody?: string;
  htmlBody?: string;
  from?: string;
  mailboxId?: string;
  inReplyTo?: string[];
  references?: string[];
  replyTo?: string[];
  attachments?: AttachmentInput[];
  downloadDir?: string;
}): Promise<string> {
  const session = await host.getSession();

  // Validate at least one meaningful field is present
  if (!email.to?.length && !email.subject && !email.textBody && !email.htmlBody && !email.attachments?.length) {
    throw new Error('At least one of to, subject, textBody, htmlBody, or attachments must be provided');
  }

  const sender = await resolveSender(host, email.from);

  const { textBody, htmlBody } = applyIdentitySignature(email, sender.signature);

  // Resolve drafts mailbox
  let draftMailboxId: string;
  if (email.mailboxId) {
    draftMailboxId = email.mailboxId;
  } else {
    const mailboxes = await host.getMailboxes();
    const draftsMailbox = host.findMailboxByRoleOrName(mailboxes, 'drafts', 'draft');
    if (!draftsMailbox) {
      throw new Error('Could not find Drafts mailbox');
    }
    draftMailboxId = draftsMailbox.id;
  }

  const mailboxIds: Record<string, boolean> = {};
  mailboxIds[draftMailboxId] = true;

  const emailObject: any = {
    mailboxIds,
    keywords: { $draft: true },
    from: [sender.from],
  };

  if (email.to?.length) emailObject.to = email.to.map(addr => ({ email: addr }));
  if (email.cc?.length) emailObject.cc = email.cc.map(addr => ({ email: addr }));
  if (email.bcc?.length) emailObject.bcc = email.bcc.map(addr => ({ email: addr }));
  if (email.subject) emailObject.subject = email.subject;
  if (email.inReplyTo?.length) emailObject.inReplyTo = email.inReplyTo;
  if (email.references?.length) emailObject.references = email.references;
  if (email.replyTo?.length) emailObject.replyTo = email.replyTo.map(addr => ({ email: addr }));
  if (textBody) emailObject.textBody = [{ partId: 'text', type: 'text/plain' }];
  if (htmlBody) emailObject.htmlBody = [{ partId: 'html', type: 'text/html' }];
  if (textBody || htmlBody) {
    emailObject.bodyValues = {
      ...(textBody && { text: { value: textBody } }),
      ...(htmlBody && { html: { value: htmlBody } })
    };
  }
  if (email.attachments?.length) {
    // RFC 8621 convenience property — server assembles bodyStructure.
    emailObject.attachments = await host.resolveAttachments(email.attachments, email.downloadDir);
  }

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        create: { draft: emailObject }
      }, 'createDraft']
    ]
  };

  const response = await host.makeRequest(request);

  const result = host.getMethodResult(response, 0);

  // Propagate server-provided error details from notCreated
  if (result.notCreated?.draft) {
    const err = result.notCreated.draft;
    throw new Error(`Failed to create draft: ${err.type}${err.description ? ' - ' + err.description : ''}`);
  }

  // Throw if created ID is missing instead of returning silently
  const emailId = result.created?.draft?.id;
  if (!emailId) {
    throw new Error('Draft creation returned no email ID');
  }

  return emailId;
}

export async function updateDraft(host: JmapAuthoringHost, emailId: string, updates: {
  to?: string[];
  cc?: string[];
  bcc?: string[];
  subject?: string;
  textBody?: string;
  htmlBody?: string;
  from?: string;
  replyTo?: string[];
  attachments?: AttachmentInput[];
  downloadDir?: string;
}): Promise<string> {
  const session = await host.getSession();

  // Fetch the existing email
  const getRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['id', 'subject', 'from', 'to', 'cc', 'bcc', 'replyTo', 'inReplyTo', 'references', 'textBody', 'htmlBody', 'bodyValues', 'mailboxIds', 'keywords', 'attachments'],
        bodyProperties: ['partId', 'blobId', 'type', 'size', 'name', 'disposition', 'cid'],
        fetchTextBodyValues: true,
        fetchHTMLBodyValues: true,
      }, 'getEmail']
    ]
  };

  const getResponse = await host.makeRequest(getRequest);
  const existingResult = host.getMethodResult(getResponse, 0);
  const existingEmail = existingResult.list?.[0];
  if (!existingEmail) {
    throw new Error(`Email with ID '${emailId}' not found`);
  }

  // Verify it's a draft
  if (!existingEmail.keywords?.$draft) {
    throw new Error('Cannot edit a non-draft email');
  }
  if (typeof existingResult.state !== 'string' || !existingResult.state) {
    throw new Error('Draft update requires the Email/get state; original draft was not changed');
  }

  const previousFrom = existingEmail.from?.[0]?.email;
  const sender = await resolveSender(host, updates.from || previousFrom);

  // Require replacement of every existing MIME body part when changing senders.
  // A masked sender can obscure the previous identity, and stale or edited signatures
  // may no longer match its configured signature exactly.
  if (autoSignatureEnabled() && sender.from.email.toLowerCase() !== previousFrom?.toLowerCase()) {
    const missing: string[] = [];
    for (const [field, type] of [['textBody', 'text/plain'], ['htmlBody', 'text/html']] as const) {
      if (typeof updates[field] !== 'string' && existingEmail[field]?.some((part: any) => part.type === type)) {
        missing.push(field);
      }
    }
    if (missing.length) {
      throw new Error(`To change the sender, explicitly replace ${missing.join(' and ')} and remove any previous personal signature. The original draft was not changed.`);
    }
  }

  // Note: when a draft has only one body, the server aliases that one part into
  // BOTH the textBody and htmlBody lists (e.g. a text-only draft lists the text/plain
  // part under htmlBody too, with type "text/plain"). Select by each part's actual
  // MIME type — not mere presence in a list — so we never synthesise phantom parts.
  const bodyValues = existingEmail.bodyValues || {};

  // Merge: updates override existing values
  const mergedSubject = updates.subject !== undefined ? updates.subject : (existingEmail.subject || '');
  const mergedTo = updates.to !== undefined ? updates.to.map(addr => ({ email: addr })) : (existingEmail.to || []);
  const mergedCc = updates.cc !== undefined ? updates.cc.map(addr => ({ email: addr })) : (existingEmail.cc || []);
  const mergedBcc = updates.bcc !== undefined ? updates.bcc.map(addr => ({ email: addr })) : (existingEmail.bcc || []);
  const mergedReplyTo = updates.replyTo !== undefined ? updates.replyTo.map(addr => ({ email: addr })) : (existingEmail.replyTo || null);

  // Only sign replacements; untouched bodies are carried over verbatim below.

  const emailObject: any = {
    mailboxIds: existingEmail.mailboxIds,
    // Keep every existing keyword; editing the subject should not clear
    // $flagged/$seen/custom labels. The replacement is still a draft.
    keywords: { ...existingEmail.keywords, $draft: true },
    from: [sender.from],
    to: mergedTo,
    cc: mergedCc,
    bcc: mergedBcc,
    subject: mergedSubject,
    ...(existingEmail.inReplyTo?.length && { inReplyTo: existingEmail.inReplyTo }),
    ...(existingEmail.references?.length && { references: existingEmail.references }),
    ...(mergedReplyTo?.length && { replyTo: mergedReplyTo }),
  };

  // Preserve every existing part of each MIME type when the caller did not
  // replace that body. A subject-only edit must not collapse a multi-part
  // body or drop alternatives; if a part has no retrievable value we cannot
  // faithfully rebuild the draft, so fail before anything is written.
  const preservedBodyValues: Record<string, { value: string }> = {};
  const buildBodyParts = (
    field: 'textBody' | 'htmlBody',
    mimeType: string,
    replacement: string | undefined,
    newPartId: string,
  ): any[] | undefined => {
    if (replacement !== undefined) {
      if (!replacement) return undefined;
      let partId = newPartId;
      if (Object.prototype.hasOwnProperty.call(preservedBodyValues, partId)) partId = `${newPartId}-new`;
      preservedBodyValues[partId] = { value: replacement };
      return [{ partId, type: mimeType }];
    }
    const existingParts = (existingEmail[field] || []).filter((part: any) => part.type === mimeType);
    if (existingParts.length === 0) return undefined;
    const copied: any[] = [];
    for (const part of existingParts) {
      const value = part.partId != null ? bodyValues[part.partId]?.value : undefined;
      if (typeof value !== 'string') {
        throw new Error(
          `Cannot safely preserve existing ${field} (${mimeType}) body part '${part.partId ?? 'unknown'}': ` +
          `its value was not returned by the server, so recreating the draft would lose content. ` +
          `The original draft was not changed. Provide ${field} explicitly to replace it.`
        );
      }
      preservedBodyValues[part.partId] = { value };
      copied.push({ partId: part.partId, type: mimeType });
    }
    return copied;
  };

  // applyIdentitySignature only signs caller-provided replacements; untouched
  // bodies (undefined here) are carried over verbatim above.
  const { textBody: replacementText, htmlBody: replacementHtml } = applyIdentitySignature(updates, sender.signature);
  const preservedTextParts = buildBodyParts('textBody', 'text/plain', replacementText, 'text');
  const preservedHtmlParts = buildBodyParts('htmlBody', 'text/html', replacementHtml, 'html');
  if (preservedTextParts) emailObject.textBody = preservedTextParts;
  if (preservedHtmlParts) emailObject.htmlBody = preservedHtmlParts;
  if (Object.keys(preservedBodyValues).length > 0) emailObject.bodyValues = preservedBodyValues;

  // Carry existing attachments into the recreated draft — the recreate used
  // to silently strip them. Same-account blobIds are directly reusable, so
  // this is metadata-only. Newly supplied attachments are appended.
  const carriedAttachments = (existingEmail.attachments ?? []).map((att: any) => ({
    blobId: att.blobId,
    type: att.type || 'application/octet-stream',
    name: att.name || 'attachment',
    disposition: att.disposition || 'attachment',
    ...(att.cid && { cid: att.cid }),
  }));
  const newAttachments = updates.attachments?.length
    ? await host.resolveAttachments(updates.attachments, updates.downloadDir)
    : [];
  if (carriedAttachments.length || newAttachments.length) {
    emailObject.attachments = [...carriedAttachments, ...newAttachments];
  }

  // JMAP /set is atomic per object, not per method call (RFC 8620 §5.3).
  // Never destroy the original in the create request: creation can fail
  // independently (e.g. overQuota) while destruction succeeds.
  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        ifInState: existingResult.state,
        create: { draft: emailObject },
      }, 'updateDraft']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notCreated?.draft) {
    const err = result.notCreated.draft;
    throw new Error(`Failed to create updated draft: ${err.type}${err.description ? ' - ' + err.description : ''}`);
  }

  const newEmailId = result.created?.draft?.id;
  if (typeof newEmailId !== 'string' || !newEmailId || newEmailId === emailId) {
    throw new Error('Draft update returned no valid replacement email ID; original draft was not deleted');
  }

  // The create response's state includes our new draft. If anything changes
  // before cleanup, fail closed and keep both drafts instead of discarding
  // a concurrent edit. Never retry cleanup without the state precondition.
  try {
    if (typeof result.newState !== 'string' || !result.newState) {
      throw new Error('Email/set response is missing newState');
    }
    const cleanupResponse = await host.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/set', {
          accountId: session.accountId,
          ifInState: result.newState,
          destroy: [emailId],
        }, 'removeOriginalDraft'],
      ],
    });
    const cleanup = host.getMethodResult(cleanupResponse, 0);
    if (cleanup.notDestroyed?.[emailId]) {
      throw new Error(`Original draft deletion failed: ${cleanup.notDestroyed[emailId].type}`);
    }
    if (!Array.isArray(cleanup.destroyed) || !cleanup.destroyed.includes(emailId)) {
      throw new Error('Original draft deletion was not acknowledged');
    }
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    throw new Error(
      `Updated draft saved as '${newEmailId}', but deletion of original draft '${emailId}' was not confirmed. ` +
      `Do not repeat the edit automatically; inspect these draft IDs before retrying cleanup. ${reason}`,
    );
  }

  return newEmailId;
}

export async function sendDraft(host: JmapAuthoringHost, emailId: string): Promise<string> {
  const session = await host.getSession();

  // Fetch the existing email to verify it's a draft
  const getRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['id', 'from', 'to', 'cc', 'bcc', 'replyTo', 'keywords'],
      }, 'getEmail']
    ]
  };

  const getResponse = await host.makeRequest(getRequest);
  const email = host.getListResult(getResponse, 0)[0];
  if (!email) {
    throw new Error(`Email with ID '${emailId}' not found`);
  }

  if (!email.keywords?.$draft) {
    throw new Error('Cannot send a non-draft email');
  }

  // Collect all recipients for the envelope
  const allRecipients: { email: string }[] = [
    ...(email.to || []),
    ...(email.cc || []),
    ...(email.bcc || []),
  ];

  if (allRecipients.length === 0) {
    throw new Error('Draft has no recipients');
  }

  // Determine identity from the email's from field
  const fromEmail = email.from?.[0]?.email;
  if (!fromEmail) {
    throw new Error('Draft has no from address');
  }

  const sender = await resolveSender(host, fromEmail);

  // Find the Sent mailbox
  const mailboxes = await host.getMailboxes();
  const sentMailbox = host.findMailboxByRoleOrName(mailboxes, 'sent', 'sent');
  if (!sentMailbox) {
    throw new Error('Could not find Sent mailbox');
  }

  const identityId = sender.identityId || await createMaskedSendingIdentity(host, fromEmail);

  const sentMailboxIds: Record<string, boolean> = {};
  sentMailboxIds[sentMailbox.id] = true;

  // Submit the draft
  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail', 'urn:ietf:params:jmap:submission'],
    methodCalls: [
      ['EmailSubmission/set', {
        accountId: session.accountId,
        create: {
          submission: {
            emailId,
            identityId,
            envelope: {
              mailFrom: { email: fromEmail },
              rcptTo: allRecipients.map(addr => ({ email: addr.email })),
            }
          }
        },
        onSuccessUpdateEmail: {
          '#submission': {
            mailboxIds: sentMailboxIds,
            'keywords/$draft': null,
            'keywords/$seen': true,
          }
        }
      }, 'submitDraft']
    ]
  };

  const response = await host.makeRequest(request);
  const submissionResult = host.getMethodResult(response, 0);
  if (submissionResult.notCreated?.submission) {
    const err = submissionResult.notCreated.submission;
    throw new Error(`Failed to submit draft: ${err.type}${err.description ? ' - ' + err.description : ''}`);
  }

  const submissionId = submissionResult.created?.submission?.id;
  if (!submissionId) {
    throw new Error('Draft submission returned no submission ID');
  }

  await verifyPostSendCleanup(host, {
    emailId,
    submissionId,
    response,
    submissionIndex: 0,
    sentMailboxId: sentMailbox.id,
    fromDraft: true,
  });

  return submissionId;
}
