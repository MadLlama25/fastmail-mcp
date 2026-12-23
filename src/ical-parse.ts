import type { DAVCalendarObject } from 'tsdav';

export interface CalendarInfo {
  id: string;
  displayName: string;
  url: string;
  description?: string;
  color?: string;
}

export interface Participant {
  email: string;
  name?: string;
  role?: string;       // REQ-PARTICIPANT, OPT-PARTICIPANT, CHAIR
  status?: string;     // PARTSTAT: ACCEPTED, DECLINED, TENTATIVE, NEEDS-ACTION
  cutype?: string;     // CUTYPE: INDIVIDUAL, ROOM, RESOURCE, GROUP, UNKNOWN
  rsvp?: boolean;      // RSVP: TRUE/FALSE
}

export interface CalendarEvent {
  id: string;
  url: string;
  title: string;
  description?: string;
  start?: string;
  end?: string;
  location?: string;
  /** Original occurrence time; id/url still identify the series for existing CRUD tools. */
  recurrenceId?: string;
  status?: string;
  transparency?: string;   // TRANSP: OPAQUE or TRANSPARENT
  timeZone?: string;       // TZID of DTSTART; absent for UTC, floating and all-day times
  organizer?: Participant;
  participants?: Participant[];
}

export interface ICalComponentSpan {
  /** Character offset of the first character of the BEGIN line. */
  start: number;
  /** Character offset one past the last character of the END line (no newline). */
  end: number;
  /** Exact source slice for this component block. */
  text: string;
}

// RFC 5545 folding: any line starting with space or tab is a continuation of
// the previous content line, so it is never a structural BEGIN/END boundary —
// even if its text reads " BEGIN:VALARM" or " END:VEVENT".
export function isFoldedContinuation(line: string): boolean {
  return line.startsWith(' ') || line.startsWith('\t');
}

/**
 * Detect line ending style from iCal data.
 */
export function detectLineEnding(data: string): string {
  return data.includes('\r\n') ? '\r\n' : '\n';
}

/**
 * Find BEGIN:<name> ... END:<name> component blocks, ignoring folded
 * continuation lines as structural boundaries and tracking nesting of the same
 * component via depth. Offsets refer to the original string so callers can
 * reorder or splice blocks without rewriting line endings.
 */
export function findICalComponentSpans(data: string, componentName: string): ICalComponentSpan[] {
  const beginTag = `BEGIN:${componentName}`;
  const endTag = `END:${componentName}`;
  const spans: ICalComponentSpan[] = [];
  let depth = 0;
  let blockStart = -1;
  let lineStart = 0;

  while (lineStart < data.length) {
    let lineEnd = data.indexOf('\n', lineStart);
    const nextLineStart = lineEnd === -1 ? data.length : lineEnd + 1;
    if (lineEnd === -1) lineEnd = data.length;
    let contentEnd = lineEnd;
    if (contentEnd > lineStart && data[contentEnd - 1] === '\r') contentEnd--;
    const line = data.slice(lineStart, contentEnd);

    if (!isFoldedContinuation(line)) {
      const trimmed = line.trim();
      if (trimmed === beginTag) {
        depth++;
        if (depth === 1) blockStart = lineStart;
      } else if (trimmed === endTag) {
        if (depth > 0) depth--;
        if (depth === 0 && blockStart !== -1) {
          spans.push({ start: blockStart, end: contentEnd, text: data.slice(blockStart, contentEnd) });
          blockStart = -1;
        }
      }
    }
    lineStart = nextLineStart;
  }
  return spans;
}

/**
 * Extract the VEVENT block from iCalendar data.
 * This avoids matching properties from VTIMEZONE or other components.
 */
export function extractVEvent(data: string): string | null {
  return findICalComponentSpans(data, 'VEVENT')[0]?.text ?? null;
}

/**
 * Find the index of the first colon that separates iCal property parameters
 * from the property value. Colons inside quoted parameter values (e.g.
 * DELEGATED-FROM="mailto:boss@example.com") are skipped.
 * Also correctly handles properties like DESCRIPTION;ALTREP="http://...":text
 */
export function findValueBoundary(line: string): number {
  let inQuote = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      inQuote = !inQuote;
    } else if (ch === ':' && !inQuote) {
      return i;
    }
  }
  return -1;
}

function componentRootDepth(lines: string[]): { depth: number; rootType: string | null } {
  let rootType: string | null = null;
  for (const rawLine of lines) {
    const line = rawLine.replace(/\r$/, '');
    if (isFoldedContinuation(line)) continue;
    const trimmed = line.trim();
    if (trimmed.startsWith('BEGIN:')) {
      rootType = trimmed.slice('BEGIN:'.length).toUpperCase();
      break;
    }
  }
  // A VEVENT/VTIMEZONE passed on its own allows depth 1; a full VCALENDAR
  // wrapper places VEVENT properties at depth 2. Bare property lines are 0.
  return { depth: rootType === 'VCALENDAR' ? 2 : (rootType ? 1 : 0), rootType };
}

/**
 * Parse an iCalendar property value from within a VEVENT block.
 * Handles simple (KEY:value), parameterized (KEY;TZID=...:value),
 * and VALUE=DATE (KEY;VALUE=DATE:20260319) forms.
 * Also handles line folding (continuation lines starting with space/tab).
 */
export function parseICalValue(vevent: string, key: string): string | undefined {
  const lines = vevent.split(/\r?\n/);
  const regex = new RegExp(`^${key}[;:]`);
  const allowedDepth = componentRootDepth(lines).depth;
  let depth = 0;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].replace(/\r$/, '');
    if (isFoldedContinuation(line)) continue;
    const trimmed = line.trim();
    if (trimmed.startsWith('BEGIN:')) { depth++; continue; }
    if (trimmed.startsWith('END:')) { depth = Math.max(0, depth - 1); continue; }
    if (depth > allowedDepth) continue;
    if (!regex.test(line)) continue;

    let fullLine = line;
    for (let j = i + 1; j < lines.length; j++) {
      const next = lines[j];
      if (next.startsWith(' ') || next.startsWith('\t')) {
        fullLine += next.substring(1);
      } else {
        break;
      }
    }

    // Use quote-aware colon detection for the parameter/value boundary
    const colonIdx = findValueBoundary(fullLine);
    if (colonIdx === -1) return undefined;
    return fullLine.substring(colonIdx + 1).trim();
  }
  return undefined;
}

/**
 * Return all occurrences of a property key as full unfolded raw lines.
 * Needed because ATTENDEE/EXDATE etc. can appear multiple times.
 */
export function parseAllICalProperties(vevent: string, key: string): string[] {
  const lines = vevent.split(/\r?\n/);
  const regex = new RegExp(`^${key}[;:]`);
  const allowedDepth = componentRootDepth(lines).depth;
  const results: string[] = [];
  let depth = 0;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].replace(/\r$/, '');
    if (isFoldedContinuation(line)) continue;
    const trimmed = line.trim();
    if (trimmed.startsWith('BEGIN:')) { depth++; continue; }
    if (trimmed.startsWith('END:')) { depth = Math.max(0, depth - 1); continue; }
    if (depth > allowedDepth) continue;
    if (!regex.test(line)) continue;

    // Unfold continuation lines
    let fullLine = line;
    for (let j = i + 1; j < lines.length; j++) {
      const next = lines[j];
      if (next.startsWith(' ') || next.startsWith('\t')) {
        fullLine += next.substring(1);
        i = j; // skip continuation lines in outer loop
      } else {
        break;
      }
    }
    results.push(fullLine);
  }

  return results;
}

/**
 * Parse a raw ATTENDEE or ORGANIZER line into a Participant.
 * Uses quote-aware scanning for parameter/value boundary detection.
 */
export function parseAttendee(rawLine: string): Participant {
  // Find the parameter/value boundary (first colon outside quotes)
  const boundaryIdx = findValueBoundary(rawLine);
  const paramPart = boundaryIdx >= 0 ? rawLine.substring(0, boundaryIdx) : rawLine;
  const valuePart = boundaryIdx >= 0 ? rawLine.substring(boundaryIdx + 1) : '';

  // Extract email from cal-address value
  const email = valuePart.replace(/^mailto:/i, '');

  // Split parameters on semicolons, respecting quotes
  const params: string[] = [];
  let current = '';
  let inQuote = false;
  // Skip the property name (ATTENDEE or ORGANIZER) — start after first ;
  const firstSemi = paramPart.indexOf(';');
  const paramStr = firstSemi >= 0 ? paramPart.substring(firstSemi + 1) : '';

  for (let i = 0; i < paramStr.length; i++) {
    const ch = paramStr[i];
    if (ch === '"') {
      inQuote = !inQuote;
      current += ch;
    } else if (ch === ';' && !inQuote) {
      if (current) params.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  if (current) params.push(current);

  // Extract known parameters
  const result: Participant = { email };

  for (const param of params) {
    const eqIdx = param.indexOf('=');
    if (eqIdx === -1) continue;
    const pName = param.substring(0, eqIdx).toUpperCase();
    let pValue = param.substring(eqIdx + 1);
    // Strip surrounding quotes
    if (pValue.startsWith('"') && pValue.endsWith('"')) {
      pValue = pValue.slice(1, -1);
    }

    switch (pName) {
      case 'CN':
        if (pValue) result.name = pValue;
        break;
      case 'PARTSTAT':
        result.status = pValue;
        break;
      case 'ROLE':
        result.role = pValue;
        break;
      case 'CUTYPE':
        result.cutype = pValue;
        break;
      case 'RSVP':
        result.rsvp = pValue.toUpperCase() === 'TRUE';
        break;
    }
  }

  return result;
}

/**
 * Format an iCalendar date/datetime string to ISO 8601.
 * Input formats: 20260320T083000, 20260320T083000Z, 20260324
 * Output: 2026-03-20T08:30:00, 2026-03-20T08:30:00Z, 2026-03-24
 */
export function formatICalDate(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.replace(/\r/g, '');

  // All-day date: 20260324 (8 digits)
  if (/^\d{8}$/.test(cleaned)) {
    return `${cleaned.slice(0, 4)}-${cleaned.slice(4, 6)}-${cleaned.slice(6, 8)}`;
  }

  // DateTime: 20260320T083000 or 20260320T083000Z
  const dtMatch = cleaned.match(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})(Z?)$/);
  if (dtMatch) {
    const [, y, m, d, hh, mm, ss, z] = dtMatch;
    return `${y}-${m}-${d}T${hh}:${mm}:${ss}${z}`;
  }

  return cleaned;
}

/**
 * Parse an ISO-ish date/datetime string in a fixed UTC frame.
 * Naive datetimes ("2026-03-20T09:30:00") are interpreted as UTC — matching
 * rrule's naive-as-UTC convention — instead of the process's local timezone,
 * which `new Date(...)` would use. Without this, orphaned-exception detection
 * compares RECURRENCE-IDs and RRULE occurrences in two different timezone
 * frames whenever TZ != UTC, flagging valid exceptions as orphans.
 */
export function parseICalDateAsUTC(iso: string): Date {
  if (/^\d{4}-\d{2}-\d{2}$/.test(iso)) return new Date(iso + 'T00:00:00Z');
  if (/Z$|[+-]\d{2}:?\d{2}$/.test(iso)) return new Date(iso);
  return new Date(iso + 'Z');
}

/**
 * Reorder VEVENT blocks so the master (no RECURRENCE-ID) comes first.
 * RFC 5545/4791 do not guarantee component ordering — a resource authored by
 * a third-party client may list an overridden instance before the master.
 * All in-place patch helpers target the first VEVENT, so without this
 * normalization an exception-first payload would have its exception patched
 * (and the recurring-event guard skipped) instead of the master.
 */
export function normalizeMasterVEventFirst(icalData: string): string {
  const spans = findICalComponentSpans(icalData, 'VEVENT');
  if (spans.length < 2) return icalData;
  const first = spans[0];
  if (!/^RECURRENCE-ID[;:]/m.test(first.text)) return icalData;
  const master = spans.find(span => !/^RECURRENCE-ID[;:]/m.test(span.text));
  if (!master) return icalData;
  // Swap the two blocks in place, preserving all surrounding text and line endings.
  return icalData.slice(0, first.start) + master.text +
    icalData.slice(first.end, master.start) + first.text +
    icalData.slice(master.end);
}

export function isRecurringVEvent(vevent: string | null | undefined): boolean {
  return !!vevent && (/^RRULE[;:]/m.test(vevent) || /^RDATE[;:]/m.test(vevent));
}

/**
 * Parse an iCalendar DURATION value and compute end datetime.
 * RFC 5545 §3.3.6: [+/-]P[nW | nDTnHnMnS]
 * Returns ISO 8601 end datetime, or undefined for malformed input.
 */
export function parseICalDuration(duration: string, start: string): string | undefined {
  const m = duration.match(/^([+-])?P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/);
  if (!m) return undefined;

  const [, sign, weeks, days, hours, minutes, seconds] = m;

  // At least one component must be present (reject bare "P")
  if (!weeks && !days && !hours && !minutes && !seconds) return undefined;
  // If T is present in input, at least one time component must exist (reject "P1DT")
  if (duration.includes('T') && !hours && !minutes && !seconds) return undefined;

  const ms =
    (parseInt(weeks || '0', 10) * 7 * 86400000) +
    (parseInt(days || '0', 10) * 86400000) +
    (parseInt(hours || '0', 10) * 3600000) +
    (parseInt(minutes || '0', 10) * 60000) +
    (parseInt(seconds || '0', 10) * 1000);

  const startDate = new Date(start);
  if (isNaN(startDate.getTime())) return undefined;

  const endMs = sign === '-' ? startDate.getTime() - ms : startDate.getTime() + ms;
  const endDate = new Date(endMs);

  // Return in same format as input start
  if (/^\d{4}-\d{2}-\d{2}$/.test(start)) {
    // Date-only: return date-only
    return endDate.toISOString().slice(0, 10);
  }

  // Floating time (no Z, no offset): return floating to match start format.
  // new Date() interprets floating as local, so we add the duration in ms
  // and format back as floating by doing manual arithmetic instead of toISOString().
  const isFloating = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/.test(start);
  if (isFloating) {
    // Parse start components directly to avoid local-time interpretation
    const [datePart, timePart] = start.split('T');
    const [y, mo, d] = datePart.split('-').map(Number);
    const [h, mi, s] = timePart.split(':').map(Number);
    const utcStart = Date.UTC(y, mo - 1, d, h, mi, s);
    const utcEnd = sign === '-' ? utcStart - ms : utcStart + ms;
    const e = new Date(utcEnd);
    const pad = (n: number) => String(n).padStart(2, '0');
    return `${e.getUTCFullYear()}-${pad(e.getUTCMonth() + 1)}-${pad(e.getUTCDate())}T${pad(e.getUTCHours())}:${pad(e.getUTCMinutes())}:${pad(e.getUTCSeconds())}`;
  }

  return endDate.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

/**
 * Unescape an iCalendar text value (RFC 5545 §3.3.11).
 * Reverses escaping of newlines, semicolons, commas, and backslashes.
 *
 * Done in a single left-to-right pass so each escape is decoded exactly once.
 * Chained .replace() calls re-scan the whole string and corrupt an escaped
 * backslash that precedes an escapable char: e.g. "\\n" (an escaped backslash
 * followed by a literal "n") would have its second "\n" turned into a newline,
 * yielding "\<newline>" instead of the correct "\n".
 */
export function unescapeICalText(value: string): string {
  return value.replace(/\\(\\|;|,|[nN])/g, (_, ch) => {
    if (ch === 'n' || ch === 'N') return '\n';
    if (ch === ',') return ',';
    if (ch === ';') return ';';
    return '\\';
  });
}

function addParticipantsToEvent(event: CalendarEvent, vevent: string): void {
  const attendeeLines = parseAllICalProperties(vevent, 'ATTENDEE');
  if (attendeeLines.length > 0) {
    event.participants = attendeeLines.map(parseAttendee);
  }
  const organizerLines = parseAllICalProperties(vevent, 'ORGANIZER');
  if (organizerLines.length > 0) {
    event.organizer = parseAttendee(organizerLines[0]);
  }
}

export function parseCalendarObject(obj: DAVCalendarObject, options?: { includeParticipants?: boolean }): CalendarEvent {
  const vevent = extractVEvent(normalizeMasterVEventFirst(obj.data || ''));
  if (!vevent) {
    // No VEVENT found — return minimal event
    return {
      id: obj.url || '',
      url: obj.url || '',
      title: 'Untitled',
    };
  }

  const title = parseICalValue(vevent, 'SUMMARY') || 'Untitled';
  const description = parseICalValue(vevent, 'DESCRIPTION');
  const rawStart = parseICalValue(vevent, 'DTSTART');
  const rawEnd = parseICalValue(vevent, 'DTEND');
  const location = parseICalValue(vevent, 'LOCATION');
  const transparency = parseICalValue(vevent, 'TRANSP');
  const tzMatch = parseAllICalProperties(vevent, 'DTSTART')[0]?.match(/;TZID=("[^"]*"|[^;:]+)/);
  const timeZone = tzMatch ? tzMatch[1].replace(/^"|"$/g, '') : undefined;
  const uid = parseICalValue(vevent, 'UID') || obj.url || '';

  // DURATION parsing: compute end from start + duration if DTEND absent
  if (!rawEnd && rawStart) {
    const rawDuration = parseICalValue(vevent, 'DURATION');
    if (rawDuration) {
      const startIso = formatICalDate(rawStart);
      if (startIso) {
        const computedEnd = parseICalDuration(rawDuration, startIso);
        if (computedEnd) {
          // computedEnd is already ISO format, return it directly
          const event: CalendarEvent = {
            id: uid,
            url: obj.url || '',
            title: unescapeICalText(title),
            description: description ? unescapeICalText(description) : undefined,
            start: formatICalDate(rawStart),
            end: computedEnd,
            location: location ? unescapeICalText(location) : undefined,
            transparency,
            timeZone,
          };
          if (options?.includeParticipants) {
            addParticipantsToEvent(event, vevent);
          }
          return event;
        }
      }
    }
  }

  const event: CalendarEvent = {
    id: uid,
    url: obj.url || '',
    title: unescapeICalText(title),
    description: description ? unescapeICalText(description) : undefined,
    start: formatICalDate(rawStart),
    end: formatICalDate(rawEnd),
    location: location ? unescapeICalText(location) : undefined,
    transparency,
    timeZone,
  };

  if (options?.includeParticipants) {
    addParticipantsToEvent(event, vevent);
  }

  return event;
}
