import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { coerceRecipients, coerceStrictBool, coerceStringArray } from '../coerce.js';
import { requireConfirmation } from '../confirm.js';
import { resolveReplyRecipients, shouldSendReply } from '../reply.js';
import { autoSignatureEnabled } from '../signature.js';
import {
  ATTACHMENTS_INPUT_SCHEMA,
  type ToolContext,
  type ToolResult,
  getDownloadDir,
  jsonResult,
  textResult,
} from './context.js';

export function getEmailWriteToolDefinitions(): any[] {
  const signaturesEnabled = autoSignatureEnabled();
  const signatureNote = signaturesEnabled
    ? ' Automatic signatures are enabled (FASTMAIL_AUTO_SIGNATURE). The sending identity\'s configured signature is appended only if nonblank for the body part\'s format. Avoid duplicate sign-offs in signed parts.'
    : ' Automatic signatures are disabled (FASTMAIL_AUTO_SIGNATURE).';
  const editSignatureNote = signaturesEnabled
    ? ' Only replaced body parts are signed. When changing the sender, replace every existing body part to avoid retaining old signatures.'
    : '';

  return [
    {
      name: 'list_identities',
      description: 'List sending identities (email addresses that can be used for sending)',
      inputSchema: {
        type: 'object',
        properties: {},
      },
    },
    {
      name: 'send_email',
      description: 'Send an email. An owned Masked Email from address (not pending or deleted) without a matching sending identity creates a persistent sending identity before submission; existing identities are rechecked against the mask state.' + signatureNote,
      inputSchema: {
        type: 'object',
        properties: {
          to: {
            oneOf: [
              { type: 'array', items: { type: 'string' } },
              { type: 'string' },
            ],
            description: 'Recipient email addresses (array of strings, or a comma-separated string)',
          },
          cc: {
            type: 'array',
            items: { type: 'string' },
            description: 'CC email addresses (optional)',
          },
          bcc: {
            type: 'array',
            items: { type: 'string' },
            description: 'BCC email addresses (optional)',
          },
          from: {
            type: 'string',
            description: 'Verified identity or owned Masked Email address that is not pending or deleted (optional, defaults to account primary email)',
          },
          mailboxId: {
            type: 'string',
            description: 'Mailbox ID to save the email to (optional, defaults to Drafts folder)',
          },
          subject: {
            type: 'string',
            description: 'Email subject',
          },
          textBody: {
            type: 'string',
            description: 'Plain text body (optional)',
          },
          htmlBody: {
            type: 'string',
            description: 'HTML body (optional)',
          },
          inReplyTo: {
            type: 'array',
            items: { type: 'string' },
            description: 'Message-ID(s) of the email being replied to (optional, for threading)',
          },
          references: {
            type: 'array',
            items: { type: 'string' },
            description: 'Full reference chain of Message-IDs (optional, for threading)',
          },
          replyTo: {
            type: 'array',
            items: { type: 'string' },
            description: 'Reply-To email addresses (replies go here instead of to the sender)',
          },
          attachments: ATTACHMENTS_INPUT_SCHEMA,
        },
        required: ['to', 'subject'],
      },
    },
    {
      name: 'reply_email',
      description: 'Reply to an existing email with proper threading headers (In-Reply-To, References). Automatically fetches the original email to build the reply chain. By default sends immediately; set send=false to save as a draft instead. Sending from an owned Masked Email (not pending or deleted) may create a persistent sending identity; saving a draft does not.' + signatureNote,
      inputSchema: {
        type: 'object',
        properties: {
          originalEmailId: {
            type: 'string',
            description: 'ID of the email to reply to',
          },
          to: {
            type: 'array',
            items: { type: 'string' },
            description: 'Recipient email addresses (optional, defaults to the original Reply-To, then sender)',
          },
          cc: {
            type: 'array',
            items: { type: 'string' },
            description: 'CC email addresses (optional)',
          },
          bcc: {
            type: 'array',
            items: { type: 'string' },
            description: 'BCC email addresses (optional)',
          },
          from: {
            type: 'string',
            description: 'Verified identity or owned Masked Email address that is not pending or deleted (optional, defaults to account primary email)',
          },
          textBody: {
            type: 'string',
            description: 'Plain text body (optional)',
          },
          htmlBody: {
            type: 'string',
            description: 'HTML body (optional)',
          },
          send: {
            type: ['boolean', 'string'],
            description: 'Whether to send the reply immediately (default: true). Set to false to save as draft instead.',
          },
          replyTo: {
            type: 'array',
            items: { type: 'string' },
            description: 'Reply-To email addresses (replies go here instead of to the sender)',
          },
          attachments: ATTACHMENTS_INPUT_SCHEMA,
        },
        required: ['originalEmailId'],
      },
    },
    {
      name: 'create_draft',
      description: 'Create an email draft without sending it. Supports threading headers for replies. IMPORTANT: each call creates a new draft — do not call twice for the same message.' + signatureNote,
      inputSchema: {
        type: 'object',
        properties: {
          to: {
            type: 'array',
            items: { type: 'string' },
            description: 'Recipient email addresses (optional)',
          },
          cc: {
            type: 'array',
            items: { type: 'string' },
            description: 'CC email addresses (optional)',
          },
          bcc: {
            type: 'array',
            items: { type: 'string' },
            description: 'BCC email addresses (optional)',
          },
          from: {
            type: 'string',
            description: 'Verified identity or owned Masked Email address that is not pending or deleted (optional, defaults to account primary email)',
          },
          mailboxId: {
            type: 'string',
            description: 'Mailbox ID to save the draft to (optional, defaults to Drafts folder)',
          },
          subject: {
            type: 'string',
            description: 'Email subject (optional)',
          },
          textBody: {
            type: 'string',
            description: 'Plain text body (optional)',
          },
          htmlBody: {
            type: 'string',
            description: 'HTML body (optional)',
          },
          inReplyTo: {
            type: 'array',
            items: { type: 'string' },
            description: 'Message-IDs to reply to (optional, for threading)',
          },
          references: {
            type: 'array',
            items: { type: 'string' },
            description: 'Message-IDs for References header (optional, for threading)',
          },
          replyTo: {
            type: 'array',
            items: { type: 'string' },
            description: 'Reply-To email addresses (replies go here instead of to the sender)',
          },
          attachments: ATTACHMENTS_INPUT_SCHEMA,
        },
      },
    },
    {
      name: 'edit_draft',
      description: 'Edit an existing draft email by saving a replacement before deleting the original. Only fields you provide will be changed; existing keywords, attachments, and untouched multi-part bodies are preserved (edits that cannot faithfully rebuild a body are rejected before writing). Concurrent changes can leave both drafts. If cleanup fails, the error includes the saved replacement ID: inspect both drafts instead of automatically repeating the edit.' + signatureNote + editSignatureNote,
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'The ID of the draft email to edit',
          },
          to: {
            type: 'array',
            items: { type: 'string' },
            description: 'Updated recipient email addresses (optional, keeps existing if omitted)',
          },
          cc: {
            type: 'array',
            items: { type: 'string' },
            description: 'Updated CC email addresses (optional)',
          },
          bcc: {
            type: 'array',
            items: { type: 'string' },
            description: 'Updated BCC email addresses (optional)',
          },
          from: {
            type: 'string',
            description: 'Updated verified identity or owned Masked Email address that is not pending or deleted (optional)',
          },
          subject: {
            type: 'string',
            description: 'Updated email subject (optional)',
          },
          textBody: {
            type: 'string',
            description: 'Updated plain text body (optional)',
          },
          htmlBody: {
            type: 'string',
            description: 'Updated HTML body (optional)',
          },
          replyTo: {
            type: 'array',
            items: { type: 'string' },
            description: 'Reply-To email addresses (replies go here instead of to the sender)',
          },
          attachments: ATTACHMENTS_INPUT_SCHEMA,
        },
        required: ['emailId'],
      },
    },
    {
      name: 'send_draft',
      description: 'Send an existing draft email. The draft must have recipients (to/cc/bcc) and a from address. An owned Masked Email from address (not pending or deleted) without a matching sending identity creates a persistent sending identity before submission; existing identities are rechecked against the mask state. After sending, the email is moved to the Sent folder and the draft keyword is removed. If that cleanup cannot be confirmed, the tool returns a warning with the message ID — do not resend it.',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'The ID of the draft email to send',
          },
        },
        required: ['emailId'],
      },
    },
    {
      name: 'mark_email_read',
      description: 'Mark an email as read or unread',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to mark',
          },
          read: {
            type: 'boolean',
            description: 'true to mark as read, false to mark as unread',
            default: true,
          },
        },
        required: ['emailId'],
      },
    },
    {
      name: 'pin_email',
      description: 'Pin or unpin an email',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to pin/unpin',
          },
          pinned: {
            type: 'boolean',
            description: 'true to pin, false to unpin',
            default: true,
          },
        },
        required: ['emailId'],
      },
    },
    {
      name: 'delete_email',
      description: 'Delete an email (move to trash)',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to delete',
          },
        },
        required: ['emailId'],
      },
    },
    {
      name: 'move_email',
      description: 'Move an email to a different mailbox',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to move',
          },
          targetMailboxId: {
            type: 'string',
            description: 'ID of the target mailbox',
          },
        },
        required: ['emailId', 'targetMailboxId'],
      },
    },
    {
      name: 'archive_email',
      description: 'Archive an email — move it to the target mailbox AND mark it as read in a single atomic JMAP operation. Equivalent to calling move_email followed by mark_email_read, but in one MCP call and one Email/set patch (the move and the read flag land together or not at all). For trashing an email, use delete_email instead — that follows a different convention and does not auto-mark-read.',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to archive',
          },
          targetMailboxId: {
            type: 'string',
            description: 'ID of the destination mailbox',
          },
        },
        required: ['emailId', 'targetMailboxId'],
      },
    },
    {
      name: 'add_labels',
      description: 'Add labels (mailboxes) to an email without removing existing ones',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to add labels to',
          },
          mailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of mailbox IDs to add as labels',
          },
        },
        required: ['emailId', 'mailboxIds'],
      },
    },
    {
      name: 'remove_labels',
      description: 'Remove specific labels (mailboxes) from an email',
      inputSchema: {
        type: 'object',
        properties: {
          emailId: {
            type: 'string',
            description: 'ID of the email to remove labels from',
          },
          mailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of mailbox IDs to remove as labels',
          },
        },
        required: ['emailId', 'mailboxIds'],
      },
    },
    {
      name: 'bulk_mark_read',
      description: 'Mark multiple emails as read/unread',
      inputSchema: {
        type: 'object',
        properties: {
          emailIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of email IDs to mark',
          },
          read: {
            type: 'boolean',
            description: 'true to mark as read, false as unread',
            default: true,
          },
        },
        required: ['emailIds'],
      },
    },
    {
      name: 'bulk_pin',
      description: 'Pin or unpin multiple emails',
      inputSchema: {
        type: 'object',
        properties: {
          emailIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of email IDs to pin/unpin',
          },
          pinned: {
            type: 'boolean',
            description: 'true to pin, false to unpin',
            default: true,
          },
        },
        required: ['emailIds'],
      },
    },
    {
      name: 'bulk_move',
      description: 'Move multiple emails to a mailbox',
      inputSchema: {
        type: 'object',
        properties: {
          emailIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of email IDs to move',
          },
          targetMailboxId: {
            type: 'string',
            description: 'ID of target mailbox',
          },
        },
        required: ['emailIds', 'targetMailboxId'],
      },
    },
    {
      name: 'bulk_delete',
      description: 'Delete multiple emails (move to trash)',
      inputSchema: {
        type: 'object',
        properties: {
          emailIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of email IDs to delete',
          },
        },
        required: ['emailIds'],
      },
    },
    {
      name: 'bulk_add_labels',
      description: 'Add labels to multiple emails simultaneously',
      inputSchema: {
        type: 'object',
        properties: {
          emailIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of email IDs to add labels to',
          },
          mailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of mailbox IDs to add as labels',
          },
        },
        required: ['emailIds', 'mailboxIds'],
      },
    },
    {
      name: 'bulk_remove_labels',
      description: 'Remove labels from multiple emails simultaneously',
      inputSchema: {
        type: 'object',
        properties: {
          emailIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of email IDs to remove labels from',
          },
          mailboxIds: {
            type: 'array',
            items: { type: 'string' },
            description: 'Array of mailbox IDs to remove as labels',
          },
        },
        required: ['emailIds', 'mailboxIds'],
      },
    },
  ];
}

export async function handleEmailWriteTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  const client = ctx.getJmapClient();

  switch (name) {
    case 'list_identities': {
      const identities = await client.getIdentities();
      return jsonResult(identities);
    }

    case 'send_email': {
      const { from, mailboxId, subject, textBody, htmlBody, inReplyTo, references } = args as any;
      const { to: toArray, cc, bcc, replyTo } = coerceRecipients(args as any);
      requireConfirmation(args?.confirm, 'send this email');
      if (!toArray || toArray.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'to field is required and must be a non-empty array');
      }
      if (!subject) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'subject is required');
      }
      if (!textBody && !htmlBody) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Either textBody or htmlBody is required');
      }

      const submissionId = await client.sendEmail({
        to: toArray,
        cc,
        bcc,
        from,
        mailboxId,
        subject,
        textBody,
        htmlBody,
        // Coerce so a lenient client's stringified array doesn't reach the JMAP
        // Email object as a bare string (consistent with the recipient fields).
        inReplyTo: coerceStringArray(inReplyTo),
        references: coerceStringArray(references),
        replyTo,
        attachments: args?.attachments,
        downloadDir: getDownloadDir(),
      });

      return textResult(`Email sent successfully. Submission ID: ${submissionId}`);
    }

    case 'reply_email': {
      const { originalEmailId, from, textBody, htmlBody, send } = args as any;
      const { to: toArray, cc, bcc, replyTo } = coerceRecipients(args as any);
      const shouldSend = shouldSendReply(send);
      if (shouldSend) requireConfirmation(args?.confirm, 'send this reply');
      if (!originalEmailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'originalEmailId is required');
      }
      if (shouldSend && !textBody && !htmlBody) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Either textBody or htmlBody is required');
      }

      // Fetch the original email to get threading headers
      const originalEmail = await client.getEmailById(originalEmailId);

      // Build threading headers
      const originalMessageId = originalEmail.messageId?.[0];
      if (!originalMessageId) {
        throw new ProtocolError(ProtocolErrorCode.InternalError, 'Original email does not have a Message-ID; cannot thread reply');
      }

      const inReplyToHeader = [originalMessageId];
      const referencesHeader = [
        ...(originalEmail.references || []),
        originalMessageId,
      ];

      // Build subject with Re: prefix
      let replySubject = originalEmail.subject || '';
      if (!/^Re:/i.test(replySubject)) {
        replySubject = `Re: ${replySubject}`;
      }

      // Explicit `to` wins; otherwise reply where the sender asked replies to go
      // (Reply-To), falling back to From only when Reply-To is absent.
      const replyRecipients = resolveReplyRecipients(toArray, originalEmail);

      if (replyRecipients.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Could not determine reply recipient. Please provide "to" explicitly.');
      }

      const replyParams = {
        to: replyRecipients,
        cc,
        bcc,
        from,
        subject: replySubject,
        textBody,
        htmlBody,
        inReplyTo: inReplyToHeader,
        references: referencesHeader,
        replyTo,
        attachments: args?.attachments,
        downloadDir: getDownloadDir(),
      };

      if (!shouldSend) {
        const emailId = await client.createDraft(replyParams);
        return textResult(`Reply draft saved successfully (Email ID: ${emailId}). Subject: ${replySubject}`);
      }

      const submissionId = await client.sendEmail(replyParams);
      return textResult(`Reply sent successfully. Submission ID: ${submissionId}`);
    }

    case 'create_draft': {
      const { from, mailboxId, subject, textBody, htmlBody, inReplyTo, references, attachments } = args as any;
      const { to, cc, bcc, replyTo } = coerceRecipients(args as any);

      if (!to?.length && !subject && !textBody && !htmlBody && !attachments?.length) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'At least one of to, subject, textBody, htmlBody, or attachments must be provided');
      }

      const emailId = await client.createDraft({
        to,
        cc,
        bcc,
        from,
        mailboxId,
        subject,
        textBody,
        htmlBody,
        inReplyTo: coerceStringArray(inReplyTo),
        references: coerceStringArray(references),
        replyTo,
        attachments,
        downloadDir: getDownloadDir(),
      });

      const summary = [
        `Draft created successfully (Email ID: ${emailId}).`,
        subject ? `Subject: ${subject}` : null,
        to?.length ? `To: ${to.join(', ')}` : null,
        cc?.length ? `CC: ${cc.join(', ')}` : null,
      ].filter(Boolean).join(' ');

      return textResult(summary);
    }

    case 'edit_draft': {
      const { emailId, from, subject, textBody, htmlBody } = args as any;
      const { to, cc, bcc, replyTo } = coerceRecipients(args as any);
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }

      const newEmailId = await client.updateDraft(emailId, {
        to,
        cc,
        bcc,
        from,
        subject,
        textBody,
        htmlBody,
        replyTo,
        attachments: args?.attachments,
        downloadDir: getDownloadDir(),
      });

      return textResult(`Draft updated successfully. New Email ID: ${newEmailId} (old draft ${emailId} was replaced)`);
    }

    case 'send_draft': {
      const { emailId } = args as any;
      requireConfirmation(args?.confirm, 'send this draft');
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }

      const submissionId = await client.sendDraft(emailId);
      return textResult(`Draft sent successfully. Submission ID: ${submissionId}`);
    }

    case 'mark_email_read': {
      const { emailId } = args as any;
      // Coerce so a stringified "false" from a lenient client doesn't read as truthy.
      const read = coerceStrictBool(args?.read, 'read') ?? true;
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      await client.markEmailRead(emailId, read);
      return textResult(`Email ${read ? 'marked as read' : 'marked as unread'} successfully`);
    }

    case 'pin_email': {
      const { emailId } = args as any;
      const pinned = coerceStrictBool(args?.pinned, 'pinned') ?? true;
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      await client.pinEmail(emailId, pinned);
      return textResult(`Email ${pinned ? 'pinned' : 'unpinned'} successfully`);
    }

    case 'delete_email': {
      const { emailId } = args as any;
      requireConfirmation(args?.confirm, 'delete this email');
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      await client.deleteEmail(emailId);
      return textResult('Email deleted successfully (moved to trash)');
    }

    case 'move_email': {
      const { emailId, targetMailboxId } = args as any;
      if (!emailId || !targetMailboxId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId and targetMailboxId are required');
      }
      await client.moveEmail(emailId, targetMailboxId);
      return textResult('Email moved successfully');
    }

    case 'archive_email': {
      const { emailId, targetMailboxId } = (args ?? {}) as any;
      if (!emailId || !targetMailboxId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId and targetMailboxId are required');
      }
      await client.archiveEmail(emailId, targetMailboxId);
      return textResult('Email archived successfully (moved to target mailbox and marked as read)');
    }

    case 'add_labels': {
      const { emailId, mailboxIds } = args as any;
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
      }
      await client.addLabels(emailId, mailboxIds);
      return textResult('Labels added successfully to email');
    }

    case 'remove_labels': {
      const { emailId, mailboxIds } = args as any;
      if (!emailId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailId is required');
      }
      if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
      }
      await client.removeLabels(emailId, mailboxIds);
      return textResult('Labels removed successfully from email');
    }

    case 'bulk_mark_read': {
      const { emailIds } = args as any;
      const read = coerceStrictBool(args?.read, 'read') ?? true;
      if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      await client.bulkMarkRead(emailIds, read);
      return textResult(`${emailIds.length} emails ${read ? 'marked as read' : 'marked as unread'} successfully`);
    }

    case 'bulk_pin': {
      const { emailIds } = args as any;
      const pinned = coerceStrictBool(args?.pinned, 'pinned') ?? true;
      if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      await client.bulkPinEmails(emailIds, pinned);
      return textResult(`${emailIds.length} emails ${pinned ? 'pinned' : 'unpinned'} successfully`);
    }

    case 'bulk_move': {
      const { emailIds, targetMailboxId } = args as any;
      if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      if (!targetMailboxId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'targetMailboxId is required');
      }
      await client.bulkMove(emailIds, targetMailboxId);
      return textResult(`${emailIds.length} emails moved successfully`);
    }

    case 'bulk_delete': {
      const { emailIds } = args as any;
      requireConfirmation(args?.confirm, 'delete these emails');
      if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      await client.bulkDelete(emailIds);
      return textResult(`${emailIds.length} emails deleted successfully (moved to trash)`);
    }

    case 'bulk_add_labels': {
      const { emailIds, mailboxIds } = args as any;
      if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
      }
      await client.bulkAddLabels(emailIds, mailboxIds);
      return textResult(`Labels added successfully to ${emailIds.length} emails`);
    }

    case 'bulk_remove_labels': {
      const { emailIds, mailboxIds } = args as any;
      if (!emailIds || !Array.isArray(emailIds) || emailIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      if (!mailboxIds || !Array.isArray(mailboxIds) || mailboxIds.length === 0) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'mailboxIds array is required and must not be empty');
      }
      await client.bulkRemoveLabels(emailIds, mailboxIds);
      return textResult(`Labels removed successfully from ${emailIds.length} emails`);
    }

    default:
      return null;
  }
}
