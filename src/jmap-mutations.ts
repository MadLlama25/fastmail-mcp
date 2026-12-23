import type { JmapRequest, JmapResponse, JmapSession } from './jmap-transport.js';

export interface JmapMutationHost {
  getSession(): Promise<JmapSession>;
  makeRequest(request: JmapRequest): Promise<JmapResponse>;
  getMethodResult(response: JmapResponse, index: number): any;
  getListResult(response: JmapResponse, index: number): any[];
  getMailboxes(options?: { properties?: string[]; parentId?: string | null }): Promise<any[]>;
  findMailboxByRoleOrName(mailboxes: any[], role: string, nameFallback?: string): any;
}

export async function markEmailRead(host: JmapMutationHost, emailId: string, read: boolean = true): Promise<void> {
  const session = await host.getSession();

  const update: Record<string, any> = {};
  update[emailId] = read
    ? { 'keywords/$seen': true }
    : { 'keywords/$seen': null };

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update
      }, 'updateEmail']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && result.notUpdated[emailId]) {
    throw new Error(`Failed to mark email as ${read ? 'read' : 'unread'}.`);
  }
}

export async function pinEmail(host: JmapMutationHost, emailId: string, pinned: boolean = true): Promise<void> {
  const session = await host.getSession();

  const update: Record<string, any> = {};
  update[emailId] = pinned
    ? { 'keywords/$flagged': true }
    : { 'keywords/$flagged': null };

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update
      }, 'pinEmail']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && result.notUpdated[emailId]) {
    const err = result.notUpdated[emailId];
    const detail = err.description ? ` - ${err.description}` : '';
    throw new Error(`Failed to ${pinned ? 'pin' : 'unpin'} email: ${err.type}${detail}`);
  }
}

export async function deleteEmail(host: JmapMutationHost, emailId: string): Promise<void> {
  const session = await host.getSession();

  // Find the trash mailbox
  const mailboxes = await host.getMailboxes();
  const trashMailbox = host.findMailboxByRoleOrName(mailboxes, 'trash', 'trash');

  if (!trashMailbox) {
    throw new Error('Could not find Trash mailbox');
  }

  const trashMailboxIds: Record<string, boolean> = {};
  trashMailboxIds[trashMailbox.id] = true;

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: {
            mailboxIds: trashMailboxIds
          }
        }
      }, 'moveToTrash']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && result.notUpdated[emailId]) {
    throw new Error('Failed to delete email.');
  }
}

export async function moveEmail(host: JmapMutationHost, emailId: string, targetMailboxId: string): Promise<void> {
  const session = await host.getSession();

  // Fetch current mailboxIds to build a proper JMAP patch
  const getRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['mailboxIds']
      }, 'getEmail']
    ]
  };
  const getResponse = await host.makeRequest(getRequest);
  const email = host.getListResult(getResponse, 0)[0];

  // Build patch: remove from all current mailboxes, add to target
  const patch: Record<string, boolean | null> = {};
  if (email?.mailboxIds) {
    for (const mbId of Object.keys(email.mailboxIds)) {
      patch[`mailboxIds/${mbId}`] = null;
    }
  }
  patch[`mailboxIds/${targetMailboxId}`] = true;

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: patch
        }
      }, 'moveEmail']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && result.notUpdated[emailId]) {
    throw new Error('Failed to move email.');
  }
}

export async function archiveEmail(host: JmapMutationHost, emailId: string, targetMailboxId: string): Promise<void> {
  const session = await host.getSession();

  const getRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['mailboxIds']
      }, 'getEmail']
    ]
  };
  const getResponse = await host.makeRequest(getRequest);
  const email = host.getListResult(getResponse, 0)[0];

  if (!email) {
    throw new Error(`Email not found: ${emailId}`);
  }

  const patch: Record<string, boolean | null> = {};
  if (email.mailboxIds) {
    for (const mbId of Object.keys(email.mailboxIds)) {
      patch[`mailboxIds/${mbId}`] = null;
    }
  }
  patch[`mailboxIds/${targetMailboxId}`] = true;
  patch['keywords/$seen'] = true;

  const setRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: patch
        }
      }, 'archiveEmail']
    ]
  };

  const response = await host.makeRequest(setRequest);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && result.notUpdated[emailId]) {
    const err = result.notUpdated[emailId];
    const detail = err.description ? ` - ${err.description}` : '';
    throw new Error(`Failed to archive email: ${err.type}${detail}`);
  }
}

export async function addLabels(host: JmapMutationHost, emailId: string, mailboxIds: string[]): Promise<void> {
  const session = await host.getSession();

  // Build patch object to add specific mailboxIds
  const patch: Record<string, any> = {};
  mailboxIds.forEach(mailboxId => {
    patch[`mailboxIds/${mailboxId}`] = true;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: patch
        }
      }, 'addLabels']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && result.notUpdated[emailId]) {
    const err = result.notUpdated[emailId];
    const detail = err.description ? ` - ${err.description}` : '';
    throw new Error(`Failed to add labels to email: ${err.type}${detail}`);
  }
}

export async function removeLabels(host: JmapMutationHost, emailId: string, mailboxIds: string[]): Promise<void> {
  const session = await host.getSession();

  // Build patch object to remove specific mailboxIds
  const patch: Record<string, any> = {};
  mailboxIds.forEach(mailboxId => {
    patch[`mailboxIds/${mailboxId}`] = null;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: patch
        }
      }, 'removeLabels']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && result.notUpdated[emailId]) {
    const err = result.notUpdated[emailId];
    const detail = err.description ? ` - ${err.description}` : '';
    throw new Error(`Failed to remove labels from email: ${err.type}${detail}`);
  }
}

export async function bulkAddLabels(host: JmapMutationHost, emailIds: string[], mailboxIds: string[]): Promise<void> {
  const session = await host.getSession();

  // Build patch object to add specific mailboxIds
  const patch: Record<string, any> = {};
  mailboxIds.forEach(mailboxId => {
    patch[`mailboxIds/${mailboxId}`] = true;
  });

  const updates: Record<string, any> = {};
  emailIds.forEach(id => {
    updates[id] = patch;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkAddLabels']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && Object.keys(result.notUpdated).length > 0) {
    throw new Error('Failed to add labels to some emails.');
  }
}

export async function bulkRemoveLabels(host: JmapMutationHost, emailIds: string[], mailboxIds: string[]): Promise<void> {
  const session = await host.getSession();

  // Build patch object to remove specific mailboxIds
  const patch: Record<string, any> = {};
  mailboxIds.forEach(mailboxId => {
    patch[`mailboxIds/${mailboxId}`] = null;
  });

  const updates: Record<string, any> = {};
  emailIds.forEach(id => {
    updates[id] = patch;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkRemoveLabels']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && Object.keys(result.notUpdated).length > 0) {
    throw new Error('Failed to remove labels from some emails.');
  }
}

export async function bulkMarkRead(host: JmapMutationHost, emailIds: string[], read: boolean = true): Promise<void> {
  const session = await host.getSession();

  const updates: Record<string, any> = {};
  emailIds.forEach(id => {
    updates[id] = read
      ? { 'keywords/$seen': true }
      : { 'keywords/$seen': null };
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkUpdate']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && Object.keys(result.notUpdated).length > 0) {
    throw new Error('Failed to update some emails.');
  }
}

export async function bulkPinEmails(host: JmapMutationHost, emailIds: string[], pinned: boolean = true): Promise<void> {
  const session = await host.getSession();

  const updates: Record<string, any> = {};
  emailIds.forEach(id => {
    updates[id] = pinned
      ? { 'keywords/$flagged': true }
      : { 'keywords/$flagged': null };
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkFlag']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && Object.keys(result.notUpdated).length > 0) {
    throw new Error('Failed to pin/unpin some emails.');
  }
}

export async function bulkMove(host: JmapMutationHost, emailIds: string[], targetMailboxId: string): Promise<void> {
  const session = await host.getSession();

  // Fetch current mailboxIds for all emails to build proper JMAP patches
  const getRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: emailIds,
        properties: ['id', 'mailboxIds']
      }, 'getEmails']
    ]
  };
  const getResponse = await host.makeRequest(getRequest);
  const emails: any[] = host.getListResult(getResponse, 0);
  const mailboxMap: Record<string, Record<string, boolean>> = {};
  emails.forEach((e: any) => { mailboxMap[e.id] = e.mailboxIds || {}; });

  // Build patch per email: remove all current mailboxes, add target
  const updates: Record<string, any> = {};
  emailIds.forEach(id => {
    const patch: Record<string, boolean | null> = {};
    for (const mbId of Object.keys(mailboxMap[id] || {})) {
      patch[`mailboxIds/${mbId}`] = null;
    }
    patch[`mailboxIds/${targetMailboxId}`] = true;
    updates[id] = patch;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkMove']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && Object.keys(result.notUpdated).length > 0) {
    throw new Error('Failed to move some emails.');
  }
}

export async function bulkDelete(host: JmapMutationHost, emailIds: string[]): Promise<void> {
  const session = await host.getSession();

  // Find the trash mailbox
  const mailboxes = await host.getMailboxes();
  const trashMailbox = host.findMailboxByRoleOrName(mailboxes, 'trash', 'trash');

  if (!trashMailbox) {
    throw new Error('Could not find Trash mailbox');
  }

  const trashMailboxIds: Record<string, boolean> = {};
  trashMailboxIds[trashMailbox.id] = true;

  const updates: Record<string, any> = {};
  emailIds.forEach(id => {
    updates[id] = { mailboxIds: trashMailboxIds };
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkDelete']
    ]
  };

  const response = await host.makeRequest(request);
  const result = host.getMethodResult(response, 0);

  if (result.notUpdated && Object.keys(result.notUpdated).length > 0) {
    throw new Error('Failed to delete some emails.');
  }
}
