import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { requireConfirmation } from '../confirm.js';
import { type ToolContext, type ToolResult, clampLimit, formatQueryResult, jsonResult, textResult } from './context.js';

export function getContactToolDefinitions(): any[] {
  return [
    {
      name: 'list_contacts',
      description: 'List contacts from the address book. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          limit: {
            type: 'number',
            description: 'Maximum number of contacts to return (default: 50)',
            default: 50,
          },
        },
      },
    },
    {
      name: 'get_contact',
      description: 'Get a specific contact by ID',
      inputSchema: {
        type: 'object',
        properties: {
          contactId: {
            type: 'string',
            description: 'ID of the contact to retrieve',
          },
        },
        required: ['contactId'],
      },
    },
    {
      name: 'search_contacts',
      description: 'Search contacts by name or email. When the server reports a total match count, results are wrapped in a {"total", "items"} JSON envelope; otherwise a bare JSON array is returned.',
      inputSchema: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: 'Search query string',
          },
          limit: {
            type: 'number',
            description: 'Maximum number of results (default: 20)',
            default: 20,
          },
        },
        required: ['query'],
      },
    },
    {
      name: 'create_contact',
      description: 'Create a new contact in the address book. Requires a name or at least one email address. Requires an API token with read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          name: {
            type: 'object',
            description: 'Structured name; provide full and/or given/surname',
            properties: {
              given: { type: 'string' },
              surname: { type: 'string' },
              full: { type: 'string', description: 'Full display name' },
            },
          },
          emails: {
            type: 'array',
            description: 'Email addresses (replaces ALL existing emails on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                address: { type: 'string' },
                label: { type: 'string', description: 'Optional label, e.g. work / home' },
              },
              required: ['address'],
            },
          },
          phones: {
            type: 'array',
            description: 'Phone numbers (replaces ALL existing phones on update)',
            items: {
              type: 'object',
              properties: {
                number: { type: 'string' },
                label: { type: 'string' },
              },
              required: ['number'],
            },
          },
          addresses: {
            type: 'array',
            description: 'Postal addresses as free-form text (replaces ALL existing on update)',
            items: {
              type: 'object',
              properties: {
                full: { type: 'string', description: 'Full address as one string' },
                label: { type: 'string' },
              },
              required: ['full'],
            },
          },
          notes: { type: 'string', description: 'Free-form note (replaces the existing note on update)' },
          addressBookId: { type: 'string', description: 'Target address book id (default book when omitted)' },
        },
      },
    },
    {
      name: 'update_contact',
      description: 'Update an existing contact. Each provided field WHOLLY REPLACES the stored value (e.g. emails: [] removes all emails) — unspecified fields are left untouched. Requires read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          contactId: { type: 'string', description: 'ID of the contact to update' },
          name: {
            type: 'object',
            description: 'Structured name; provide full and/or given/surname',
            properties: {
              given: { type: 'string' },
              surname: { type: 'string' },
              full: { type: 'string', description: 'Full display name' },
            },
          },
          emails: {
            type: 'array',
            description: 'Email addresses (replaces ALL existing emails on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                address: { type: 'string' },
                label: { type: 'string', description: 'Optional label, e.g. work / home' },
              },
              required: ['address'],
            },
          },
          phones: {
            type: 'array',
            description: 'Phone numbers (replaces ALL existing phones on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                number: { type: 'string' },
                label: { type: 'string' },
              },
              required: ['number'],
            },
          },
          addresses: {
            type: 'array',
            description: 'Postal addresses as free-form text (replaces ALL existing on update; [] clears)',
            items: {
              type: 'object',
              properties: {
                full: { type: 'string', description: 'Full address as one string' },
                label: { type: 'string' },
              },
              required: ['full'],
            },
          },
          notes: { type: 'string', description: 'Free-form note (replaces the existing note on update; empty string clears)' },
          expectState: { type: 'string', description: 'Optional JMAP state precondition (ifInState); update fails with stateMismatch if contacts changed since this state' },
        },
        required: ['contactId'],
      },
    },
    {
      name: 'delete_contact',
      description: 'Permanently delete a contact from the address book. This cannot be undone. Requires read-write contacts scope.',
      inputSchema: {
        type: 'object',
        properties: {
          contactId: { type: 'string', description: 'ID of the contact to delete' },
          expectState: { type: 'string', description: 'Optional JMAP state precondition (ifInState)' },
        },
        required: ['contactId'],
      },
    },
  ];
}

export async function handleContactTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  switch (name) {
    case 'list_contacts': {
      const { limit } = args as any;
      const contactsClient = ctx.getContactsClient();
      const result = await contactsClient.getContacts(clampLimit(limit, 50, 200));
      return textResult(formatQueryResult(result));
    }

    case 'get_contact': {
      const { contactId } = args as any;
      if (!contactId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
      }
      const contactsClient = ctx.getContactsClient();
      const contact = await contactsClient.getContactById(contactId);
      return jsonResult(contact);
    }

    case 'search_contacts': {
      const { query, limit } = args as any;
      if (!query) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'query is required');
      }
      const contactsClient = ctx.getContactsClient();
      const result = await contactsClient.searchContacts(query, clampLimit(limit, 20, 100));
      return textResult(formatQueryResult(result));
    }

    case 'create_contact': {
      const { name: contactName, emails, phones, addresses, notes, addressBookId } = args as any;
      const contactsClient = ctx.getContactsClient();
      const contactId = await contactsClient.createContact({ name: contactName, emails, phones, addresses, notes, addressBookId });
      return textResult(`Contact created successfully. Contact ID: ${contactId}`);
    }

    case 'update_contact': {
      requireConfirmation(args?.confirm, 'overwrite this contact');
      const { contactId, name: contactName, emails, phones, addresses, notes, expectState } = args as any;
      if (!contactId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
      }
      const contactsClient = ctx.getContactsClient();
      await contactsClient.updateContact(contactId, { name: contactName, emails, phones, addresses, notes, expectState });
      return textResult(`Contact updated successfully. Contact ID: ${contactId}`);
    }

    case 'delete_contact': {
      const { contactId, expectState } = args as any;
      requireConfirmation(args?.confirm, 'delete this contact');
      if (!contactId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'contactId is required');
      }
      const contactsClient = ctx.getContactsClient();
      await contactsClient.deleteContact(contactId, expectState);
      return textResult(`Contact deleted. Contact ID: ${contactId}`);
    }

    default:
      return null;
  }
}
