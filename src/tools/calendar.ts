import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { coerceStrictBool } from '../coerce.js';
import { requireConfirmation } from '../confirm.js';
import { type ToolContext, type ToolResult, clampLimit, jsonResult, textResult } from './context.js';

const CALDAV_NOT_CONFIGURED = 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.';

export function getCalendarToolDefinitions(): any[] {
  return [
    {
      name: 'list_calendars',
      description: 'List all calendars',
      inputSchema: {
        type: 'object',
        properties: {},
      },
    },
    {
      name: 'list_calendar_events',
      description: 'List events from a calendar. Supply both startDate and endDate to expand recurring series into dated occurrences (including exceptions). With either bound missing, results remain series-level. Occurrences share the series id/url; recurrenceId identifies the original occurrence time, not a separate editable event. Pass query to filter by text in the title, description, location, organizer, or participants (case-insensitive).',
      inputSchema: {
        type: 'object',
        properties: {
          calendarId: {
            type: 'string',
            description: 'ID of the calendar (optional, defaults to all calendars)',
          },
          startDate: {
            type: 'string',
            description: 'Filter events starting from this date (ISO 8601, e.g. 2026-03-23T00:00:00Z)',
          },
          endDate: {
            type: 'string',
            description: 'Filter events ending before this date (ISO 8601, e.g. 2026-03-30T00:00:00Z)',
          },
          query: {
            type: 'string',
            description: 'Case-insensitive text filter matched against title, description, location, organizer, and participant names/emails (optional)',
          },
          limit: {
            type: 'number',
            description: 'Maximum number of events to return (default: 50)',
            default: 50,
          },
        },
      },
    },
    {
      name: 'get_calendar_event',
      description: 'Get a specific calendar event by ID. Returns organizer and participants when available.',
      inputSchema: {
        type: 'object',
        properties: {
          eventId: {
            type: 'string',
            description: 'ID of the event to retrieve',
          },
        },
        required: ['eventId'],
      },
    },
    {
      name: 'create_calendar_event',
      description: 'Create a new calendar event. Supports date-only (e.g. 2026-04-01) for all-day events. DTEND is exclusive per RFC 5545 — a one-day event on April 1 needs end: 2026-04-02.',
      inputSchema: {
        type: 'object',
        properties: {
          calendarId: {
            type: 'string',
            description: 'ID of the calendar to create the event in',
          },
          title: {
            type: 'string',
            description: 'Event title',
          },
          description: {
            type: 'string',
            description: 'Event description (optional)',
          },
          start: {
            type: 'string',
            description: 'Start time in ISO 8601 format (e.g. 2026-04-07T14:00:00Z) or date-only for all-day events (e.g. 2026-04-07)',
          },
          end: {
            type: 'string',
            description: 'End time in ISO 8601 format. For all-day events, DTEND is exclusive — a one-day event on April 1 requires end: 2026-04-02',
          },
          location: {
            type: 'string',
            description: 'Event location (optional)',
          },
          transparency: {
            type: 'string',
            enum: ['OPAQUE', 'TRANSPARENT'],
            description: 'Busy-time transparency (TRANSP, optional). OPAQUE blocks free/busy time, TRANSPARENT does not. Omitted means server default (OPAQUE).',
          },
          timeZone: {
            type: 'string',
            description: 'IANA time zone for start/end (optional, e.g. Europe/London). start/end must then be local times without Z/offset (e.g. 2026-04-07T09:00:00); the event stays at that wall-clock time across DST. Ignored for date-only events.',
          },
          participants: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                email: { type: 'string', description: 'Participant email address' },
                name: { type: 'string', description: 'Participant display name (optional)' },
              },
              required: ['email'],
            },
            description: 'Event participants (optional). Automatically adds ORGANIZER from CalDAV username.',
          },
        },
        required: ['calendarId', 'title', 'start', 'end'],
      },
    },
    {
      name: 'update_calendar_event',
      description: 'Update an existing calendar event. Preserves all existing data (attendees, reminders, recurrence rules, etc.) not being changed. Omit a field to leave it unchanged; passing an empty/whitespace string for title, description, or location is rejected (use clearFields to delete description/location). Floating times preserve the original timezone; explicit UTC/offset times convert to UTC. WARNING: providing participants replaces ALL existing attendee data (acceptance status, roles, etc.). participants: [] removes all attendees.',
      inputSchema: {
        type: 'object',
        properties: {
          eventId: {
            type: 'string',
            description: 'ID of the event to update',
          },
          title: {
            type: 'string',
            description: 'New event title',
          },
          description: {
            type: 'string',
            description: 'New event description',
          },
          start: {
            type: 'string',
            description: 'New start time in ISO 8601 format. Floating times (no Z/offset) preserve original timezone',
          },
          end: {
            type: 'string',
            description: 'New end time in ISO 8601 format. DTEND is exclusive per RFC 5545',
          },
          location: {
            type: 'string',
            description: 'New event location',
          },
          transparency: {
            type: 'string',
            enum: ['OPAQUE', 'TRANSPARENT'],
            description: 'New busy-time transparency (TRANSP). OPAQUE blocks free/busy time, TRANSPARENT does not.',
          },
          timeZone: {
            type: 'string',
            description: 'IANA time zone (e.g. Europe/London) for the start/end given in this call; requires start and/or end as local times without Z/offset. Does not re-tag times you do not pass.',
          },
          participants: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                email: { type: 'string', description: 'Participant email address' },
                name: { type: 'string', description: 'Participant display name (optional)' },
              },
              required: ['email'],
            },
            description: 'Replaces ALL existing attendees. Empty array removes all attendees. Omit to preserve existing attendees.',
          },
          clearFields: {
            type: 'array',
            items: { type: 'string', enum: ['description', 'location', 'transparency'] },
            description: 'Property names to delete from the event. Allowed: description, location, transparency. Cannot also pass the same field as a value.',
          },
          confirmRecurring: {
            type: 'boolean',
            description: 'Required when changing start/end on a recurring event with exceptions. Acknowledges that orphaned exception overrides will be removed.',
          },
        },
        required: ['eventId'],
      },
    },
    {
      name: 'rsvp_event',
      description: 'Respond to a calendar invitation by setting your attendee PARTSTAT (accepted, declined, or tentative) on the event. Your attendee address defaults to the CalDAV username; pass attendee to override it. For recurring events this updates the series (master event), matching update_calendar_event. Fails if you are only the organizer or no matching attendee exists.',
      inputSchema: {
        type: 'object',
        properties: {
          eventId: {
            type: 'string',
            description: 'UID of the event to respond to, or its exact calendar object URL when the UID is ambiguous',
          },
          response: {
            type: 'string',
            enum: ['accepted', 'declined', 'tentative'],
            description: 'Your response: accepted, declined, or tentative',
          },
          attendee: {
            type: 'string',
            description: 'Email address of your ATTENDEE line (optional, defaults to FASTMAIL_CALDAV_USERNAME)',
          },
        },
        required: ['eventId', 'response'],
      },
    },
    {
      name: 'delete_calendar_event',
      description: 'Delete a calendar event by UID or exact object URL. Ambiguous UIDs that exist in multiple calendars are rejected — pass the exact event URL to choose one. Deleting a recurring event removes the entire series and requires confirmRecurring: true.',
      inputSchema: {
        type: 'object',
        properties: {
          eventId: {
            type: 'string',
            description: 'UID of the event, or its exact calendar object URL when the UID is ambiguous',
          },
          confirmRecurring: {
            type: 'boolean',
            description: 'Required to delete a recurring event; acknowledges that the entire series will be removed',
          },
        },
        required: ['eventId'],
      },
    },
  ];
}

// Calendar operations use CalDAV directly.
// JMAP Calendars: spec not yet finalized, Fastmail has not enabled JMAP calendar support.
// Existing JMAP calendar code in contacts-calendar.ts has known bugs and must not be used.
export async function handleCalendarTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  switch (name) {
    case 'list_calendars': {
      const davClient = ctx.getCalDAVClient();
      if (!davClient) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, CALDAV_NOT_CONFIGURED);
      }
      const calendars = await davClient.getCalendars();
      return jsonResult(calendars);
    }

    case 'list_calendar_events': {
      const { calendarId, limit, startDate, endDate, query } = args as any;
      const davClient = ctx.getCalDAVClient();
      if (!davClient) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, CALDAV_NOT_CONFIGURED);
      }
      const events = await davClient.getCalendarEvents(calendarId, clampLimit(limit, 50, 500), startDate, endDate, query);
      return jsonResult(events);
    }

    case 'get_calendar_event': {
      const { eventId } = args as any;
      if (!eventId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'eventId is required');
      }
      const davClient = ctx.getCalDAVClient();
      if (!davClient) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, CALDAV_NOT_CONFIGURED);
      }
      const event = await davClient.getCalendarEventById(eventId);
      return jsonResult(event);
    }

    case 'create_calendar_event': {
      const { calendarId, title, description, start, end, location, transparency, timeZone, participants } = args as any;
      if (!calendarId || !title || !start || !end) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'calendarId, title, start, and end are required');
      }
      const davClient = ctx.getCalDAVClient();
      if (!davClient) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, CALDAV_NOT_CONFIGURED);
      }
      const eventId = await davClient.createCalendarEvent({
        calendarId, title, description, start, end, location, transparency, timeZone, participants,
      });
      return textResult(`Calendar event created. Event ID: ${eventId}`);
    }

    case 'update_calendar_event': {
      requireConfirmation(args?.confirm, 'update this calendar event');
      const { eventId, title, description, start, end, location, transparency, timeZone, participants, clearFields, confirmRecurring } = args as any;
      if (!eventId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'eventId is required');
      }
      const hasClearFields = Array.isArray(clearFields) && clearFields.length > 0;
      if (title === undefined && description === undefined && start === undefined && end === undefined && location === undefined && transparency === undefined && participants === undefined && !hasClearFields) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'At least one field to update must be provided (title, description, start, end, location, transparency, participants, or clearFields)');
      }
      const davClient = ctx.getCalDAVClient();
      if (!davClient) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, CALDAV_NOT_CONFIGURED);
      }
      // Coerce confirmRecurring — a lenient client sending the string "false"
      // would otherwise read as truthy and authorize destructive pruning of
      // recurrence exceptions the caller explicitly declined to remove.
      const fields = {
        title, description, start, end, location, transparency, timeZone, participants, clearFields,
        confirmRecurring: coerceStrictBool(confirmRecurring, 'confirmRecurring') ?? false,
      };
      await davClient.updateCalendarEvent(eventId, fields);
      return textResult(`Calendar event updated. Event ID: ${eventId}`);
    }

    case 'rsvp_event': {
      requireConfirmation(args?.confirm, 'send this RSVP');
      const { eventId, response, attendee } = args as any;
      if (!eventId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'eventId is required');
      }
      if (response === undefined || response === null || response === '') {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'response is required (accepted, declined, or tentative)');
      }
      const davClient = ctx.getCalDAVClient();
      if (!davClient) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, CALDAV_NOT_CONFIGURED);
      }
      const result = await davClient.rsvpEvent(eventId, response, attendee);
      return textResult(`RSVP recorded: ${result.response} for ${result.attendee} on event ${eventId}`);
    }

    case 'delete_calendar_event': {
      const { eventId, confirmRecurring } = args as any;
      requireConfirmation(args?.confirm, 'delete this calendar event');
      if (!eventId) {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'eventId is required');
      }
      const davClient = ctx.getCalDAVClient();
      if (!davClient) {
        throw new ProtocolError(ProtocolErrorCode.InvalidRequest, CALDAV_NOT_CONFIGURED);
      }
      await davClient.deleteCalendarEvent(eventId, coerceStrictBool(confirmRecurring, 'confirmRecurring') ?? false);
      return textResult(`Calendar event deleted. Event ID: ${eventId}`);
    }

    default:
      return null;
  }
}
