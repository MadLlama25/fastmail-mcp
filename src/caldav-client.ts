import { randomUUID } from 'node:crypto';
import { DAVClient, DAVCalendar, DAVCalendarObject } from 'tsdav';
import { noRedirectFetch } from './safe-fetch.js';
// rrule is used for RRULE expansion when detecting orphaned exception VEVENTs
// during recurring event time changes. This allows selective pruning — only
// exceptions whose RECURRENCE-ID no longer matches a valid occurrence are removed.
// If this dependency is undesirable, the alternative is to remove ALL exception
// VEVENTs when start/end changes on a recurring event (matching Google Calendar
// behavior). The rrule package has a single transitive dependency (tslib).
import rruleLib from 'rrule';
const { rrulestr, RRule } = rruleLib;

import {
  type CalendarEvent,
  type CalendarInfo,
  detectLineEnding,
  extractVEvent,
  findICalComponentSpans,
  formatICalDate,
  isRecurringVEvent,
  normalizeMasterVEventFirst,
  parseAllICalProperties,
  parseCalendarObject,
  parseICalDateAsUTC,
  parseICalValue,
} from './ical-parse.js';
import {
  escapeICalText,
  foldICalLine,
  formatDateTimeProperty,
  insertBeforeEndVEvent,
  isDateOnlyProperty,
  normalizeRsvpStatus,
  normalizeTimeZone,
  normalizeTransparency,
  quoteParamValue,
  removeAllICalProperties,
  removeExceptionVEvents,
  removeOrphanedVTimezones,
  replaceICalProperty,
  requireNonEmpty,
  resolveDisplayName,
  setAttendeePartStat,
  toICalUTC,
  validateAttendeeEmail,
  validateClearFields,
  validateDateConsistency,
  validateDateTimeOrder,
  type RsvpStatus,
} from './ical-patch.js';

export * from './ical-parse.js';
export * from './ical-patch.js';

export interface CalDAVConfig {
  username: string;
  password: string;
  serverUrl?: string;
}

/**
 * Assert a tsdav write (create/update/delete calendar object) actually succeeded.
 * tsdav returns the raw Response(s) without throwing on 4xx/5xx, so without this
 * a server-side rejection would be reported to the caller as success. Accepts a
 * single Response or an array; treats a missing status as success (older tsdav
 * shapes) but fails loudly on any status outside 2xx.
 */
async function assertDavOk(resp: unknown, action: string): Promise<void> {
  const responses = Array.isArray(resp) ? resp : [resp];
  for (const r of responses) {
    const status = (r as any)?.status;
    const ok = (r as any)?.ok;
    const statusBad = typeof status === 'number' && (status < 200 || status >= 300);
    if (!statusBad && ok !== false) continue;
    let detail = '';
    try {
      if (typeof (r as any)?.text === 'function') {
        const body = await (r as any).text();
        const m = String(body).match(/<(?:[A-Za-z0-9]+:)?responsedescription[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9]+:)?responsedescription>/i);
        if (m && m[1].trim()) detail = ` — ${m[1].trim()}`;
      }
    } catch { /* body unavailable/consumed */ }
    if (statusBad) {
      throw new Error(`Failed to ${action}: server returned ${status}${(r as any)?.statusText ? ' ' + (r as any).statusText : ''}${detail}`);
    }
    throw new Error(`Failed to ${action}: server rejected the request${detail}`);
  }
}

function eventMatchesQuery(event: CalendarEvent, needle: string): boolean {
  const fields: Array<string | undefined> = [
    event.title,
    event.description,
    event.location,
    event.organizer?.name,
    event.organizer?.email,
    ...(event.participants ?? []).flatMap((participant) => [participant.name, participant.email]),
  ];
  return fields.some((value) => typeof value === 'string' && value.toLowerCase().includes(needle));
}

export class CalDAVCalendarClient {
  private config: CalDAVConfig;
  private client: DAVClient | null = null;
  private calendars: DAVCalendar[] | null = null;

  constructor(config: CalDAVConfig) {
    this.config = config;
  }

  private async getClient(): Promise<DAVClient> {
    if (this.client) return this.client;

    this.client = new DAVClient({
      serverUrl: this.config.serverUrl || 'https://caldav.fastmail.com',
      credentials: {
        username: this.config.username,
        password: this.config.password,
      },
      authMethod: 'Basic',
      defaultAccountType: 'caldav',
      fetch: noRedirectFetch,
    });

    await this.client.login();
    return this.client;
  }

  async getCalendars(): Promise<CalendarInfo[]> {
    const client = await this.getClient();
    const calendars = await client.fetchCalendars();
    this.calendars = calendars;

    return calendars
      .filter(c => c.displayName !== 'DEFAULT_TASK_CALENDAR_NAME')
      .map(c => ({
        id: c.url || '',
        displayName: typeof c.displayName === 'string' && c.displayName ? c.displayName : 'Unnamed',
        url: c.url || '',
        description: c.description || undefined,
        color: (c as any).calendarColor || undefined,
      }));
  }

  async getCalendarEvents(calendarId?: string, limit: number = 50, startDate?: string, endDate?: string, query?: string): Promise<CalendarEvent[]> {
    const client = await this.getClient();

    if (!this.calendars) {
      this.calendars = await client.fetchCalendars();
    }

    let targetCalendars = this.calendars.filter(
      c => c.displayName !== 'DEFAULT_TASK_CALENDAR_NAME'
    );
    if (calendarId) {
      targetCalendars = targetCalendars.filter(
        c => c.url === calendarId || c.displayName === calendarId
      );
    }

    // Only expand explicitly bounded queries. Expanding a one-sided query with
    // the legacy 1970/2099 defaults could materialize decades of occurrences.
    const expandOccurrences = Boolean(startDate && endDate);
    const fetchOptions: any = {};
    if (startDate || endDate) {
      fetchOptions.timeRange = {
        start: startDate || '1970-01-01T00:00:00Z',
        end: endDate || '2099-12-31T23:59:59Z',
      };
    }

    if (expandOccurrences) fetchOptions.expand = true;

    const needle = typeof query === 'string' ? query.trim().toLowerCase() : '';
    const allEvents: CalendarEvent[] = [];
    for (const cal of targetCalendars) {
      const objects = await client.fetchCalendarObjects({ calendar: cal, ...fetchOptions });
      for (const obj of objects) {
        if (!expandOccurrences) {
          // Preserve the historical series-level result for unbounded queries.
          const event = parseCalendarObject(obj);
          // The returned event stays core-fields-only; parse a separate copy
          // with participants when a text query may match an attendee.
          if (needle && !eventMatchesQuery(parseCalendarObject(obj, { includeParticipants: true }), needle)) {
            continue;
          }
          allEvents.push(event);
          continue;
        }
        // RFC 4791 section 9.6.5: the server applies RRULE/RDATE/EXDATE and
        // overridden instances, converts zoned date-times to UTC, and returns
        // one VEVENT per occurrence (possibly many in the same resource).
        const vevents = findICalComponentSpans(obj.data || '', 'VEVENT').map(span => span.text);
        for (const vevent of vevents) {
          if (parseICalValue(vevent, 'RRULE') || parseICalValue(vevent, 'RDATE')) {
            throw new Error('CalDAV server returned an unexpanded recurrence for a bounded query');
          }
          const status = parseICalValue(vevent, 'STATUS');
          if (status?.toUpperCase() === 'CANCELLED') continue;
          const event = parseCalendarObject({ ...obj, data: vevent });
          if (needle && !eventMatchesQuery(parseCalendarObject({ ...obj, data: vevent }, { includeParticipants: true }), needle)) {
            continue;
          }
          const recurrenceId = formatICalDate(parseICalValue(vevent, 'RECURRENCE-ID'));
          if (recurrenceId) event.recurrenceId = recurrenceId;
          if (status) event.status = status;
          allEvents.push(event);
        }
      }
    }

    // Sort by start date ascending
    allEvents.sort((a, b) => (a.start || '').localeCompare(b.start || ''));

    return allEvents.slice(0, limit);
  }

  private async findCalendarObjectByUID(eventId: string): Promise<DAVCalendarObject | null> {
    const client = await this.getClient();

    if (!this.calendars) {
      this.calendars = await client.fetchCalendars();
    }

    const uidMatches: Array<{ obj: DAVCalendarObject; cal: any }> = [];
    for (const cal of this.calendars) {
      const objects = await client.fetchCalendarObjects({ calendar: cal });
      for (const obj of objects) {
        const vevent = extractVEvent(obj.data || '');
        if (!vevent) continue;
        const uid = parseICalValue(vevent, 'UID');
        // An exact object URL is unambiguous; prefer it over UID lookup.
        if (obj.url === eventId) {
          return obj;
        }
        if (uid === eventId) {
          uidMatches.push({ obj, cal });
        }
      }
    }

    if (uidMatches.length === 0) return null;
    if (uidMatches.length === 1) return uidMatches[0].obj;

    const candidates = uidMatches
      .map(m => `${m.obj.url} in "${m.cal.displayName || 'Unnamed'}"`)
      .join('; ');
    throw new Error(
      `Event ID '${eventId}' is ambiguous: it matches ${uidMatches.length} calendar events (${candidates}). ` +
      `Pass the exact event URL as eventId to choose one.`
    );
  }

  async getCalendarEventById(eventId: string): Promise<CalendarEvent> {
    const obj = await this.findCalendarObjectByUID(eventId);
    // Throw rather than return null so the MCP tool surfaces a real not-found
    // error — matches updateCalendarEvent/deleteCalendarEvent below. A null
    // here used to reach callers as a successful "null" tool response.
    if (!obj) {
      throw new Error(`Calendar event not found: ${eventId}`);
    }
    return parseCalendarObject(obj, { includeParticipants: true });
  }

  async createCalendarEvent(event: {
    calendarId: string;
    title: string;
    description?: string;
    start: string;
    end: string;
    location?: string;
    transparency?: 'OPAQUE' | 'TRANSPARENT';
    timeZone?: string;
    participants?: Array<{ email: string; name?: string }>;
  }): Promise<string> {
    const client = await this.getClient();

    if (!this.calendars) {
      this.calendars = await client.fetchCalendars();
    }

    const targetCal = this.calendars.find(
      c => c.url === event.calendarId || c.displayName === event.calendarId
    );
    if (!targetCal) {
      throw new Error(`Calendar not found: ${event.calendarId}`);
    }

    const uid = `${Date.now()}-${randomUUID()}@fastmail-mcp`;
    const now = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');

    // Format start/end with all-day event support
    const timeZone = event.timeZone ? normalizeTimeZone(event.timeZone) : undefined;
    const startResult = formatDateTimeProperty('DTSTART', event.start, null, '\r\n', timeZone);
    const endResult = formatDateTimeProperty('DTEND', event.end, null, '\r\n', timeZone);

    // Value type consistency check
    validateDateConsistency(
      startResult.isDateOnly,
      endResult.isDateOnly,
      event.start,
      event.end
    );

    const icalLines = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//fastmail-mcp//CalDAV//EN',
      'BEGIN:VEVENT',
      `UID:${uid}`,
      `DTSTAMP:${now}`,
      `LAST-MODIFIED:${now}`,
      startResult.line,
      endResult.line,
      foldICalLine(`SUMMARY:${escapeICalText(event.title)}`),
    ];

    if (event.description) {
      icalLines.push(foldICalLine(`DESCRIPTION:${escapeICalText(event.description)}`));
    }
    if (event.location) {
      icalLines.push(foldICalLine(`LOCATION:${escapeICalText(event.location)}`));
    }
    // TRANSP (RFC 5545 §3.8.2.7) — whitelist the two legal values so nothing
    // caller-supplied can be injected into the iCal body.
    if (event.transparency) {
      icalLines.push(`TRANSP:${normalizeTransparency(event.transparency)}`);
    }

    // Participant support
    if (event.participants && event.participants.length > 0) {
      // Validate all emails first
      for (const p of event.participants) {
        validateAttendeeEmail(p.email);
      }

      // ORGANIZER required when ATTENDEEs present. Validate the username as a
      // strict addr-spec (rejects ; , : CR LF etc.) so it can't corrupt or inject
      // into the ORGANIZER line when embedded below.
      const caldavUsername = this.config.username;
      validateAttendeeEmail(caldavUsername);
      const displayName = resolveDisplayName(process.env.FASTMAIL_CALDAV_DISPLAY_NAME, caldavUsername);
      const cnPart = `;CN=${quoteParamValue(displayName)}`;
      icalLines.push(foldICalLine(`ORGANIZER${cnPart}:mailto:${caldavUsername}`));

      // ATTENDEE lines — do NOT emit RSVP=TRUE by default (RFC 5545 §3.2.17 defaults to FALSE)
      for (const p of event.participants) {
        const cnParam = p.name ? `;CN=${quoteParamValue(p.name)}` : '';
        icalLines.push(foldICalLine(`ATTENDEE${cnParam}:mailto:${p.email}`));
      }
    }

    icalLines.push('END:VEVENT');
    icalLines.push('END:VCALENDAR');

    // Trailing CRLF per RFC 5545 §3.1
    const ical = icalLines.join('\r\n') + '\r\n';

    const createResp = await client.createCalendarObject({
      calendar: targetCal,
      filename: `${uid}.ics`,
      iCalString: ical,
    });
    await assertDavOk(createResp, 'create calendar event');

    return uid;
  }

  async updateCalendarEvent(eventId: string, fields: {
    title?: string;
    description?: string;
    start?: string;
    end?: string;
    location?: string;
    transparency?: 'OPAQUE' | 'TRANSPARENT';
    timeZone?: string;
    participants?: Array<{ email: string; name?: string }>;
    clearFields?: string[];
    confirmRecurring?: boolean;
  }): Promise<string> {
    const client = await this.getClient();
    const obj = await this.findCalendarObjectByUID(eventId);
    if (!obj) {
      throw new Error(`Calendar event not found: ${eventId}`);
    }

    if (!obj.data || !obj.data.includes('BEGIN:VEVENT')) {
      throw new Error('Cannot update event: no iCal data found');
    }

    // Validate date inputs early before any processing
    const datePattern = /^\d{4}-\d{2}-\d{2}$/;
    const dateTimePattern = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/;
    if (fields.start !== undefined && !datePattern.test(fields.start) && !dateTimePattern.test(fields.start)) {
      throw new Error(`Invalid start date format: ${fields.start}. Expected ISO 8601 (e.g. 2026-04-07T14:00:00Z or 2026-04-07)`);
    }
    if (fields.end !== undefined && !datePattern.test(fields.end) && !dateTimePattern.test(fields.end)) {
      throw new Error(`Invalid end date format: ${fields.end}. Expected ISO 8601 (e.g. 2026-04-07T14:00:00Z or 2026-04-07)`);
    }
    // timeZone only tags the start/end passed in this call; it never re-tags existing times.
    if (fields.timeZone !== undefined && fields.start === undefined && fields.end === undefined) {
      throw new Error('timeZone requires start and/or end in the same update');
    }
    const timeZone = fields.timeZone !== undefined ? normalizeTimeZone(fields.timeZone) : undefined;

    // Validate clearFields: only the optional, string-settable, not-otherwise-
    // clearable fields may be cleared, and a field can't be both set and cleared.
    const CLEARABLE_FIELDS = new Set(['description', 'location', 'transparency']);
    const providedStringFields = new Set<string>();
    if (fields.description !== undefined) providedStringFields.add('description');
    if (fields.location !== undefined) providedStringFields.add('location');
    if (fields.transparency !== undefined) providedStringFields.add('transparency');
    validateClearFields(fields.clearFields, CLEARABLE_FIELDS, providedStringFields);

    const lineEnding = detectLineEnding(obj.data);
    const fold = (line: string) => foldICalLine(line, lineEnding);

    // All patch helpers target the FIRST VEVENT — make sure that's the master,
    // not an overridden instance (component order is not guaranteed by RFC).
    const normalizedData = normalizeMasterVEventFirst(obj.data);

    // Capture original VEVENT before any patching for reads
    const originalVevent = extractVEvent(normalizedData);
    if (!originalVevent) {
      throw new Error('Cannot update event: no VEVENT block found');
    }

    const existingUid = parseICalValue(originalVevent, 'UID') || eventId;
    let data = normalizedData;

    // --- Recurring event guard ---
    const hasRecurrence = isRecurringVEvent(originalVevent);
    const isTimeChange = fields.start !== undefined || fields.end !== undefined;

    if (hasRecurrence && isTimeChange) {
      // Find exception VEVENTs (same UID, have RECURRENCE-ID)
      const allVevents = findICalComponentSpans(data, 'VEVENT').map(span => span.text);
      const exceptions = allVevents.filter((v: string) => /^RECURRENCE-ID[;:]/m.test(v));

      if (exceptions.length > 0) {
        // Check which exceptions would be orphaned
        const rruleLine = parseICalValue(originalVevent, 'RRULE');
        const existingStart = parseICalValue(originalVevent, 'DTSTART');
        const newStartRaw = fields.start || (existingStart ? formatICalDate(existingStart) : undefined);

        if (!rruleLine) {
          // RDATE-only recurrence cannot be expanded via rrule; require explicit
          // confirmation before changing times of a series with exceptions.
          if (!fields.confirmRecurring) {
            throw new Error(
              `This recurring event has ${exceptions.length} exception(s). ` +
              `Changing start/end may invalidate them. Pass confirmRecurring: true to proceed.`
            );
          }
        } else if (newStartRaw) {
          try {
            // Convert offset-bearing timestamps to UTC before passing to rrule
            let dtStartForRrule: string;
            if (/[+-]\d{2}:\d{2}$/.test(newStartRaw)) {
              dtStartForRrule = toICalUTC(newStartRaw).replace(/Z$/, '');
            } else {
              dtStartForRrule = newStartRaw.replace(/[-:]/g, '').replace(/Z$/, '');
            }
            const rruleString = `RRULE:${rruleLine}\nDTSTART:${dtStartForRrule}`;
            const rule = rrulestr(rruleString, { forceset: false }) as InstanceType<typeof RRule>;

            // DoS guard: rule.between() iterates every occurrence from DTSTART up
            // to the window. A hostile sub-daily frequency (FREQ=SECONDLY/MINUTELY/
            // HOURLY) on an event whose exception RECURRENCE-ID is far from DTSTART
            // forces astronomically many iterations. Calendar events can be authored
            // by third parties (invitations), so skip selective pruning for sub-daily
            // rules and fall through to the best-effort path (no deletion).
            const freq = (rule as any).options?.freq;
            if (typeof freq === 'number' && freq >= RRule.HOURLY) {
              throw new Error('skip-pruning: sub-daily recurrence frequency');
            }

            // Pre-parse exception times so the work budget is checked before
            // any rule.between() call. A coarse rule (DAILY/WEEKLY/MONTHLY/
            // YEARLY) anchored far in the past with many exceptions still makes
            // each between() iterate from DTSTART to the exception date.
            const exceptionRecDates: Date[] = [];
            for (const excVevent of exceptions) {
              const recIdRaw = parseICalValue(excVevent, 'RECURRENCE-ID');
              if (!recIdRaw) continue;
              const recIdFormatted = formatICalDate(recIdRaw);
              if (!recIdFormatted) continue;
              // Parse naive datetimes as UTC to match rrule's naive-as-UTC
              // convention — new Date() would use the process's local TZ and
              // flag every valid exception as an orphan when TZ != UTC.
              exceptionRecDates.push(parseICalDateAsUTC(recIdFormatted));
            }

            // Conservative occurrences-per-exception estimate: between()
            // iterates forward from DTSTART, so budget the total across all
            // exceptions and skip pruning when a hostile invitation would pin
            // the CPU. Falling through leaves exceptions intact (no deletion).
            const PRUNE_WORK_BUDGET = 50_000;
            const dtstart = (rule as any).options?.dtstart as Date | undefined;
            if (!dtstart || Number.isNaN(dtstart.getTime())) {
              throw new Error('skip-pruning: recurrence start unavailable');
            }
            const intervalDays =
              freq === RRule.YEARLY ? 365 :
              freq === RRule.MONTHLY ? 28 :
              freq === RRule.WEEKLY ? 7 :
              1; // DAILY or unknown — most conservative (smallest interval)
            let estimatedWork = 0;
            for (const recDate of exceptionRecDates) {
              const spanMs = Math.max(0, recDate.getTime() - dtstart.getTime());
              estimatedWork += Math.max(1, Math.ceil(spanMs / (intervalDays * 86_400_000)));
              if (estimatedWork > PRUNE_WORK_BUDGET) {
                throw new Error('skip-pruning: recurrence work budget exceeded');
              }
            }

            const orphanedDates: Date[] = [];
            const validDates: Date[] = [];
            for (const recDate of exceptionRecDates) {
              // Check if this recurrence-id still matches an occurrence
              const matches = rule.between(
                new Date(recDate.getTime() - 1000),
                new Date(recDate.getTime() + 1000),
                true
              );
              if (matches.length === 0) {
                orphanedDates.push(recDate);
              } else {
                validDates.push(recDate);
              }
            }

            if (orphanedDates.length > 0 && !fields.confirmRecurring) {
              // List the orphaned exceptions
              const dateList = orphanedDates.map(d => d.toISOString().slice(0, 10)).join(', ');
              throw new Error(
                `This recurring event has ${exceptions.length} exception(s). ` +
                `Changing start/end will orphan ${orphanedDates.length} of them (${dateList}). ` +
                `These will be removed to prevent server errors. Pass confirmRecurring: true to proceed.`
              );
            }

            // If confirmRecurring, remove orphaned exceptions after patching
            if (orphanedDates.length > 0 && fields.confirmRecurring) {
              data = removeExceptionVEvents(data, orphanedDates);
            }
          } catch (e) {
            if (e instanceof Error && e.message.includes('confirmRecurring')) throw e;
            // If RRULE parsing fails, proceed without pruning (best effort)
          }
        }
      }
    }

    // --- Patch fields ---
    let startIsDateOnly: boolean | null = null;
    let endIsDateOnly: boolean | null = null;
    let timeChanged = false;

    if (fields.title !== undefined) {
      const title = requireNonEmpty(fields.title, 'title');
      data = replaceICalProperty(data, 'SUMMARY', fold(`SUMMARY:${escapeICalText(title)}`));
    }

    if (fields.description !== undefined) {
      const description = requireNonEmpty(fields.description, 'description');
      data = replaceICalProperty(data, 'DESCRIPTION', fold(`DESCRIPTION:${escapeICalText(description)}`));
    }

    if (fields.start !== undefined) {
      const result = formatDateTimeProperty('DTSTART', fields.start, originalVevent, lineEnding, timeZone);
      data = replaceICalProperty(data, 'DTSTART', result.line);
      startIsDateOnly = result.isDateOnly;
      timeChanged = true;
    }

    if (fields.end !== undefined) {
      const result = formatDateTimeProperty('DTEND', fields.end, originalVevent, lineEnding, timeZone);
      data = replaceICalProperty(data, 'DTEND', result.line);
      endIsDateOnly = result.isDateOnly;
      // Remove DURATION — DTEND and DURATION are mutually exclusive (RFC 5545 §3.6.1)
      data = removeAllICalProperties(data, 'DURATION');
      timeChanged = true;
    }

    // Value type consistency: check against existing properties when only one is provided
    if (fields.start !== undefined && fields.end === undefined) {
      const existingEndLines = parseAllICalProperties(originalVevent, 'DTEND');
      if (existingEndLines.length > 0) {
        endIsDateOnly = isDateOnlyProperty(existingEndLines[0]);
        validateDateConsistency(startIsDateOnly, endIsDateOnly);
      }
    } else if (fields.end !== undefined && fields.start === undefined) {
      const existingStartLines = parseAllICalProperties(originalVevent, 'DTSTART');
      if (existingStartLines.length > 0) {
        startIsDateOnly = isDateOnlyProperty(existingStartLines[0]);
        validateDateConsistency(startIsDateOnly, endIsDateOnly);
      }
    } else if (fields.start !== undefined && fields.end !== undefined) {
      validateDateConsistency(startIsDateOnly, endIsDateOnly, fields.start, fields.end);
    }
    // Catch an updated start/end pair that leaves DTEND <= DTSTART (e.g. a
    // start-only move past the existing end) before asking the server to store
    // an invalid VEVENT.
    validateDateTimeOrder(data);

    if (fields.location !== undefined) {
      const location = requireNonEmpty(fields.location, 'location');
      data = replaceICalProperty(data, 'LOCATION', fold(`LOCATION:${escapeICalText(location)}`));
    }

    if (fields.transparency !== undefined) {
      data = replaceICalProperty(data, 'TRANSP', `TRANSP:${normalizeTransparency(fields.transparency)}`);
    }

    // Clear requested fields by removing the property line entirely.
    if (fields.clearFields && fields.clearFields.length > 0) {
      const KEY_BY_FIELD: Record<string, string> = { description: 'DESCRIPTION', location: 'LOCATION', transparency: 'TRANSP' };
      for (const field of fields.clearFields) {
        data = replaceICalProperty(data, KEY_BY_FIELD[field], null);
      }
    }

    if (fields.participants !== undefined) {
      // Validate emails
      for (const p of fields.participants) {
        validateAttendeeEmail(p.email);
      }
      // Remove all existing ATTENDEE lines
      data = removeAllICalProperties(data, 'ATTENDEE');
      // Clearing all participants must also strip ORGANIZER — an ORGANIZER with
      // no ATTENDEEs is a malformed scheduling VEVENT (RFC 5545 §3.8.4.3). On the
      // length>0 path below the ORGANIZER is re-added, so this is gated to ===0.
      if (fields.participants.length === 0) {
        data = removeAllICalProperties(data, 'ORGANIZER');
      }
      // Build and insert all ATTENDEE lines in one pass
      if (fields.participants.length > 0) {
        const attendeeLines = fields.participants.map(p => {
          const cnParam = p.name ? `;CN=${quoteParamValue(p.name)}` : '';
          return fold(`ATTENDEE${cnParam}:mailto:${p.email}`);
        }).join(lineEnding);
        data = insertBeforeEndVEvent(data, attendeeLines);
      }
      // Add ORGANIZER if absent and participants are being added (RFC 5545 §3.8.4.1)
      if (fields.participants.length > 0 && !/^ORGANIZER[;:]/m.test(extractVEvent(data) || '')) {
        const caldavUsername = this.config.username;
        // Same strict addr-spec validation as the create path: a username
        // containing CR/LF, ';', or ':' would otherwise inject iCal lines.
        try {
          validateAttendeeEmail(caldavUsername);
        } catch {
          throw new Error('Cannot add participants: CalDAV username is not an email address, required for ORGANIZER');
        }
        const displayName = resolveDisplayName(process.env.FASTMAIL_CALDAV_DISPLAY_NAME, caldavUsername);
        const cnPart = displayName ? `;CN=${quoteParamValue(displayName)}` : '';
        data = replaceICalProperty(data, 'ORGANIZER', fold(`ORGANIZER${cnPart}:mailto:${caldavUsername}`));
      }
    }

    // --- SEQUENCE increment ---
    const hasAttendees = /^ATTENDEE[;:]/m.test(originalVevent);
    const schedulingSignificant = fields.start !== undefined || fields.end !== undefined ||
      fields.participants !== undefined || fields.location !== undefined;

    if (hasAttendees && schedulingSignificant) {
      const existingSeq = parseInt(parseICalValue(originalVevent, 'SEQUENCE') || '0', 10) || 0;
      data = replaceICalProperty(data, 'SEQUENCE', `SEQUENCE:${existingSeq + 1}`);
    }

    // --- Update DTSTAMP and LAST-MODIFIED ---
    const now = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
    data = replaceICalProperty(data, 'DTSTAMP', `DTSTAMP:${now}`);
    data = replaceICalProperty(data, 'LAST-MODIFIED', `LAST-MODIFIED:${now}`);

    // --- Orphaned VTIMEZONE cleanup (LAST — after all modifications) ---
    if (timeChanged) {
      data = removeOrphanedVTimezones(data);
    }

    obj.data = data;
    const updateResp = await client.updateCalendarObject({ calendarObject: obj });
    await assertDavOk(updateResp, 'update calendar event');

    return existingUid;
  }

  /**
   * Respond to a calendar invitation by setting the PARTSTAT parameter on the
   * matching ATTENDEE line. For recurring events this updates the series
   * (master VEVENT), matching update_calendar_event's series-level behaviour.
   */
  async rsvpEvent(
    eventId: string,
    response: unknown,
    attendee?: string,
  ): Promise<{ eventId: string; attendee: string; response: RsvpStatus }> {
    const status = normalizeRsvpStatus(response);
    const attendeeEmail = (typeof attendee === 'string' && attendee.trim() ? attendee : this.config.username)?.trim();
    if (!attendeeEmail) {
      throw new Error('attendee email is required (set FASTMAIL_CALDAV_USERNAME or pass attendee)');
    }
    const client = await this.getClient();
    const obj = await this.findCalendarObjectByUID(eventId);
    if (!obj) {
      throw new Error(`Calendar event not found: ${eventId}`);
    }
    if (!obj.data || !obj.data.includes('BEGIN:VEVENT')) {
      throw new Error('Cannot respond to event: no iCal data found');
    }

    const normalizedData = normalizeMasterVEventFirst(obj.data);
    let data = setAttendeePartStat(normalizedData, attendeeEmail, status);
    const now = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
    data = replaceICalProperty(data, 'DTSTAMP', `DTSTAMP:${now}`);
    data = replaceICalProperty(data, 'LAST-MODIFIED', `LAST-MODIFIED:${now}`);

    obj.data = data;
    const updateResp = await client.updateCalendarObject({ calendarObject: obj });
    await assertDavOk(updateResp, 'update calendar event RSVP');

    return { eventId, attendee: attendeeEmail, response: status };
  }

  async deleteCalendarEvent(eventId: string, confirmRecurring: boolean = false): Promise<void> {
    const client = await this.getClient();
    const obj = await this.findCalendarObjectByUID(eventId);
    if (!obj) {
      throw new Error(`Calendar event not found: ${eventId}`);
    }

    const normalizedData = normalizeMasterVEventFirst(obj.data || '');
    const vevent = extractVEvent(normalizedData);
    const isRecurring = isRecurringVEvent(vevent);
    if (isRecurring && !confirmRecurring) {
      throw new Error(
        `Event '${eventId}' is a recurring event; deleting it removes the entire series. ` +
        `Pass confirmRecurring: true to confirm.`
      );
    }

    const deleteResp = await client.deleteCalendarObject({ calendarObject: obj });
    await assertDavOk(deleteResp, 'delete calendar event');
  }
}
