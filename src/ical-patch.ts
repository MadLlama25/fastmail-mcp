import {
  detectLineEnding,
  extractVEvent,
  findValueBoundary,
  formatICalDate,
  isFoldedContinuation,
  parseAllICalProperties,
  parseICalDateAsUTC,
  parseICalValue,
} from './ical-parse.js';

/**
 * Resolve the ORGANIZER display name from a raw env value, falling back when
 * it is unset, blank, or an unresolved MCPB config placeholder like
 * "${user_config.fastmail_caldav_display_name}" — a raw process.env read here
 * would otherwise embed the literal placeholder into generated iCal.
 */
export function resolveDisplayName(raw: string | undefined, fallback: string): string {
  const trimmed = raw?.trim();
  if (!trimmed || /\$\{[^}]+\}/.test(trimmed)) return fallback;
  return trimmed;
}

/**
 * Validate a caller-supplied TRANSP value (RFC 5545 §3.8.2.7). Whitelisted so
 * nothing caller-supplied can inject extra lines into the iCal body.
 */
export function normalizeTransparency(value: string): 'OPAQUE' | 'TRANSPARENT' {
  const transp = value.toUpperCase();
  if (transp !== 'OPAQUE' && transp !== 'TRANSPARENT') {
    throw new Error(`Invalid transparency: ${value}. Expected OPAQUE or TRANSPARENT`);
  }
  return transp;
}

/**
 * Validate a caller-supplied IANA time zone and return its canonical name.
 * Charset check rejects offset zones like "+01:00" (Intl accepts them, but they
 * are not TZIDs) and anything that could break out of the TZID parameter.
 */
export function normalizeTimeZone(value: string): string {
  let tz: string;
  try {
    tz = new Intl.DateTimeFormat('en-US', { timeZone: value }).resolvedOptions().timeZone;
  } catch {
    throw new Error(`Invalid timeZone: ${value}. Expected an IANA name like Europe/London`);
  }
  if (!/^[A-Za-z][A-Za-z0-9_+/-]*$/.test(tz)) {
    throw new Error(`Invalid timeZone: ${value}. Expected an IANA name like Europe/London`);
  }
  return tz;
}

/**
 * Convert an ISO 8601 datetime string to iCalendar UTC format.
 * Handles timezone offsets by converting to UTC via Date.
 * Preserves floating times (no offset, no Z) as-is.
 * e.g. "2026-04-07T18:45:00+10:00" → "20260407T084500Z"
 */
export function toICalUTC(isoString: string): string {
  // Guard: date-only input must be handled by caller, not passed here
  if (/^\d{4}-\d{2}-\d{2}$/.test(isoString)) {
    throw new Error('date-only input must be handled by caller, not passed to toICalUTC');
  }
  // Floating time (no offset, no Z) — preserve as local iCal datetime
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/.test(isoString)) {
    return isoString.replace(/[-:]/g, '');
  }
  const d = new Date(isoString);
  if (isNaN(d.getTime())) throw new Error(`Invalid date: ${isoString}`);
  return d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
}

/**
 * Fold an iCalendar content line at 75 octets per RFC 5545 §3.1.
 * @param lineEnding Line ending to use for fold breaks (default '\r\n')
 */
export function foldICalLine(line: string, lineEnding: string = '\r\n'): string {
  const parts: string[] = [];
  while (Buffer.byteLength(line, 'utf8') > 75) {
    // Find the largest character count that fits in 75 bytes
    let cut = 75;
    while (cut > 0 && Buffer.byteLength(line.slice(0, cut), 'utf8') > 75) {
      cut--;
    }
    // Don't split a surrogate pair (characters outside BMP like emoji)
    if (cut > 0 && cut < line.length) {
      const code = line.charCodeAt(cut);
      if (code >= 0xDC00 && code <= 0xDFFF) cut--;
    }
    parts.push(line.slice(0, cut));
    line = ' ' + line.slice(cut);
  }
  parts.push(line);
  return parts.join(lineEnding);
}

/**
 * Replace or insert an iCal property within the first VEVENT block.
 * Operates on lines only within the first BEGIN:VEVENT/END:VEVENT pair,
 * skipping nested sub-components (VALARM etc.).
 * @param newLine Pre-folded replacement line, or null to remove the property.
 */
export function replaceICalProperty(icalData: string, key: string, newLine: string | null): string {
  if (!icalData) throw new Error('replaceICalProperty: empty input');

  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  const veventStart = lines.findIndex(l => !isFoldedContinuation(l) && l.trim() === 'BEGIN:VEVENT');
  if (veventStart === -1) throw new Error('replaceICalProperty: BEGIN:VEVENT not found');

  let veventEnd = -1;
  let depth = 0;
  for (let i = veventStart; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    const trimmed = lines[i].trim();
    if (trimmed.startsWith('BEGIN:')) depth++;
    if (trimmed.startsWith('END:')) {
      depth--;
      if (depth === 0) {
        veventEnd = i;
        break;
      }
    }
  }
  if (veventEnd === -1) throw new Error('replaceICalProperty: END:VEVENT not found');

  const propRegex = new RegExp(`^${key}[;:]`);
  let foundIdx = -1;
  let foundEndIdx = -1;
  let nestDepth = 0;

  for (let i = veventStart + 1; i < veventEnd; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    const trimmed = lines[i].trim();
    if (trimmed.startsWith('BEGIN:')) { nestDepth++; continue; }
    if (trimmed.startsWith('END:')) { nestDepth--; continue; }
    if (nestDepth > 0) continue;

    if (propRegex.test(lines[i])) {
      foundIdx = i;
      // Find end of this property (including continuation lines)
      foundEndIdx = i + 1;
      while (foundEndIdx < veventEnd && (lines[foundEndIdx].startsWith(' ') || lines[foundEndIdx].startsWith('\t'))) {
        foundEndIdx++;
      }
      break;
    }
  }

  if (foundIdx >= 0) {
    // Replace or remove existing property
    const newLines = newLine !== null ? newLine.split(/\r?\n/) : [];
    lines.splice(foundIdx, foundEndIdx - foundIdx, ...newLines);
  } else if (newLine !== null) {
    // Insert before the first sub-component (e.g. VALARM) when present —
    // RFC 5545 ABNF is `eventprop *alarmc`, so properties must precede alarms.
    let insertAt = veventEnd;
    for (let i = veventStart + 1; i < veventEnd; i++) {
      if (isFoldedContinuation(lines[i])) continue;
      if (lines[i].trim().startsWith('BEGIN:')) { insertAt = i; break; }
    }
    const newLines = newLine.split(/\r?\n/);
    lines.splice(insertAt, 0, ...newLines);
  }

  return lines.join(lineEnding);
}

/**
 * Remove ALL occurrences of a property within the first VEVENT block.
 * Skips nested sub-components.
 */
export function removeAllICalProperties(icalData: string, key: string): string {
  if (!icalData) throw new Error('removeAllICalProperties: empty input');

  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  const veventStart = lines.findIndex(l => !isFoldedContinuation(l) && l.trim() === 'BEGIN:VEVENT');
  if (veventStart === -1) throw new Error('removeAllICalProperties: BEGIN:VEVENT not found');

  let veventEnd = -1;
  let depth = 0;
  for (let i = veventStart; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    const trimmed = lines[i].trim();
    if (trimmed.startsWith('BEGIN:')) depth++;
    if (trimmed.startsWith('END:')) {
      depth--;
      if (depth === 0) {
        veventEnd = i;
        break;
      }
    }
  }
  if (veventEnd === -1) throw new Error('removeAllICalProperties: END:VEVENT not found');

  const propRegex = new RegExp(`^${key}[;:]`);
  // Collect indices to remove (in reverse order to avoid index shifting)
  const toRemove: Array<[number, number]> = [];
  let nestDepth = 0;

  for (let i = veventStart + 1; i < veventEnd; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    const trimmed = lines[i].trim();
    if (trimmed.startsWith('BEGIN:')) { nestDepth++; continue; }
    if (trimmed.startsWith('END:')) { nestDepth--; continue; }
    if (nestDepth > 0) continue;

    if (propRegex.test(lines[i])) {
      const startIdx = i;
      let endIdx = i + 1;
      while (endIdx < veventEnd && (lines[endIdx].startsWith(' ') || lines[endIdx].startsWith('\t'))) {
        endIdx++;
      }
      toRemove.push([startIdx, endIdx - startIdx]);
      i = endIdx - 1; // skip past continuation lines
    }
  }

  // Remove in reverse to preserve indices
  for (let r = toRemove.length - 1; r >= 0; r--) {
    lines.splice(toRemove[r][0], toRemove[r][1]);
  }

  return lines.join(lineEnding);
}

/**
 * Insert a property line into the first VEVENT block, before any sub-components
 * (VALARM etc.) per RFC 5545 ABNF (eventprop before alarmc).
 * Falls back to before END:VEVENT if no sub-components exist.
 */
export function insertBeforeEndVEvent(icalData: string, newLine: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  const veventStart = lines.findIndex(l => !isFoldedContinuation(l) && l.trim() === 'BEGIN:VEVENT');
  if (veventStart === -1) throw new Error('insertBeforeEndVEvent: BEGIN:VEVENT not found');

  let veventEnd = -1;
  let firstSubComponent = -1;
  let depth = 0;
  for (let i = veventStart; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    const trimmed = lines[i].trim();
    if (trimmed.startsWith('BEGIN:')) {
      depth++;
      // Track first nested sub-component (depth 2 = inside VEVENT)
      if (depth === 2 && firstSubComponent === -1) {
        firstSubComponent = i;
      }
    }
    if (trimmed.startsWith('END:')) {
      depth--;
      if (depth === 0) { veventEnd = i; break; }
    }
  }
  if (veventEnd === -1) throw new Error('insertBeforeEndVEvent: END:VEVENT not found');

  // Insert before first sub-component (VALARM etc.) or before END:VEVENT
  const insertIdx = firstSubComponent !== -1 ? firstSubComponent : veventEnd;
  const newLines = newLine.split(/\r?\n/);
  lines.splice(insertIdx, 0, ...newLines);
  return lines.join(lineEnding);
}

/**
 * Remove orphaned VTIMEZONE blocks whose TZID has no remaining references
 * in the file (outside VTIMEZONE blocks themselves).
 */
export function removeOrphanedVTimezones(icalData: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  // Find all VTIMEZONE blocks and their TZIDs
  const tzBlocks: Array<{ tzid: string; start: number; end: number }> = [];
  for (let i = 0; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    if (lines[i].trim() === 'BEGIN:VTIMEZONE') {
      const blockStart = i;
      let blockEnd = -1;
      for (let j = i + 1; j < lines.length; j++) {
        if (isFoldedContinuation(lines[j])) continue;
        if (lines[j].trim() === 'END:VTIMEZONE') {
          blockEnd = j;
          break;
        }
      }
      if (blockEnd === -1) { i = lines.length; break; }
      // Use parseICalValue for proper unfolding support
      const tzBlock = lines.slice(blockStart, blockEnd + 1).join('\n');
      const tzid = parseICalValue(tzBlock, 'TZID') || '';
      tzBlocks.push({ tzid, start: blockStart, end: blockEnd });
      i = blockEnd;
    }
  }

  if (tzBlocks.length === 0) return icalData;

  // Build content outside VTIMEZONE blocks for reference scanning
  const nonTzLines: string[] = [];
  let inTz = false;
  for (let i = 0; i < lines.length; i++) {
    if (!isFoldedContinuation(lines[i])) {
      if (lines[i].trim() === 'BEGIN:VTIMEZONE') { inTz = true; continue; }
      if (lines[i].trim() === 'END:VTIMEZONE') { inTz = false; continue; }
    }
    if (!inTz) nonTzLines.push(lines[i]);
  }
  // Unfold before scanning so a reference split across a folded line isn't
  // missed, and check both bare and quoted parameter forms.
  const nonTzContent = nonTzLines.join('\n').replace(/\n[ \t]/g, '');

  // Check each VTIMEZONE for references
  const orphaned = tzBlocks.filter(tz => {
    if (!tz.tzid) return false;
    return !nonTzContent.includes(`;TZID=${tz.tzid}`) &&
           !nonTzContent.includes(`;TZID="${tz.tzid}"`);
  });

  // Remove orphaned blocks in reverse order
  for (let i = orphaned.length - 1; i >= 0; i--) {
    lines.splice(orphaned[i].start, orphaned[i].end - orphaned[i].start + 1);
  }

  return lines.join(lineEnding);
}

/**
 * Remove exception VEVENT blocks whose RECURRENCE-ID matches one of the orphaned dates.
 * Operates on the full iCal string. Never touches the master VEVENT (no RECURRENCE-ID).
 */
export function removeExceptionVEvents(icalData: string, orphanedRecurrenceIds: Date[]): string {
  if (orphanedRecurrenceIds.length === 0) return icalData;

  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  // Find all VEVENT blocks
  const veventBlocks: Array<{ start: number; end: number; recurrenceId?: string }> = [];
  for (let i = 0; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    if (lines[i].trim() === 'BEGIN:VEVENT') {
      const blockStart = i;
      for (let j = i + 1; j < lines.length; j++) {
        if (isFoldedContinuation(lines[j])) continue;
        if (lines[j].trim() === 'END:VEVENT') {
          // Extract RECURRENCE-ID using parseICalValue for consistency
          // with the orphan detection code path (handles unfolding)
          const veventText = lines.slice(blockStart, j + 1).join('\n');
          const recId = parseICalValue(veventText, 'RECURRENCE-ID');
          veventBlocks.push({ start: blockStart, end: j, recurrenceId: recId });
          i = j;
          break;
        }
      }
    }
  }

  // Only remove exception VEVENTs (those with RECURRENCE-ID) that are orphaned.
  // Compare on ISO date strings (YYYY-MM-DD or YYYY-MM-DDTHH:MM:SS) to avoid
  // timezone interpretation issues (floating vs UTC) with millisecond comparison.
  const orphanedDateStrings = orphanedRecurrenceIds.map(d => {
    // Normalize to ISO date string for comparison
    return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
  });
  const toRemove = veventBlocks.filter(block => {
    if (!block.recurrenceId) return false; // master VEVENT — never remove
    const recIdFormatted = formatICalDate(block.recurrenceId);
    if (!recIdFormatted) return false;
    // Compare in a fixed UTC frame — naive datetimes must not be interpreted
    // in the process's local timezone (must match orphan-detection's frame).
    const recDate = parseICalDateAsUTC(recIdFormatted);
    const recDateStr = recDate.toISOString().replace(/\.\d{3}Z$/, 'Z');
    return orphanedDateStrings.includes(recDateStr);
  });

  // Remove in reverse order
  for (let i = toRemove.length - 1; i >= 0; i--) {
    lines.splice(toRemove[i].start, toRemove[i].end - toRemove[i].start + 1);
  }

  return lines.join(lineEnding);
}

/**
 * Escape a text value for use in an iCalendar property (RFC 5545 §3.3.11).
 * Backslashes, newlines, commas, and semicolons must be escaped.
 */
export function escapeICalText(value: string): string {
  return value
    // Normalize CRLF and BARE CR to LF first — a lone \r would otherwise pass
    // through untouched and act as a line terminator for downstream parsers,
    // reopening the property-injection class the date paths are guarded against.
    .replace(/\r\n?/g, '\n')
    // Strip remaining control characters (HTAB is legal in iCal TEXT; LF is
    // escaped below).
    // eslint-disable-next-line no-control-regex
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '')
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\n/g, '\\n');
}

/**
 * Validate and serialize a date/datetime value for use in DTSTART/DTEND.
 * Accepts only:
 *   - YYYY-MM-DD                       (date-only)
 *   - YYYY-MM-DDTHH:MM:SS              (floating local)
 *   - YYYY-MM-DDTHH:MM:SSZ             (UTC)
 *   - YYYY-MM-DDTHH:MM:SS+HH:MM        (with offset, normalized to UTC)
 * Rejects any control characters or unexpected content. Returns the ICS-safe
 * serialized form (no `-` or `:`, with `Z` suffix for instants, or `YYYYMMDD`
 * for date-only). Throws on invalid input.
 */
export function validateAndFormatICalDate(value: string, fieldName: string): string {
  if (typeof value !== 'string') {
    throw new Error(`${fieldName} must be a string`);
  }
  // eslint-disable-next-line no-control-regex
  if (/[\x00-\x1F\x7F]/.test(value)) {
    throw new Error(`${fieldName} contains control characters`);
  }
  const trimmed = value.trim();
  // Date-only: 2026-04-18
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
    const d = new Date(trimmed + 'T00:00:00Z');
    if (Number.isNaN(d.getTime())) throw new Error(`${fieldName} is not a valid date`);
    return trimmed.replace(/-/g, '');
  }
  // Datetime forms: floating, UTC (Z), or with offset (+/-HH:MM, +/-HHMM, +/-HH)
  const dtMatch = /^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2}:\d{2})(Z|[+-]\d{2}:?\d{0,2})?$/.exec(trimmed);
  if (!dtMatch) {
    throw new Error(`${fieldName} must be ISO-8601 date or datetime (got: ${trimmed.slice(0, 60)})`);
  }
  const [, datePart, timePart, tz] = dtMatch;
  const isoForParse = `${datePart}T${timePart}${tz || ''}`;
  const d = new Date(isoForParse);
  if (Number.isNaN(d.getTime())) {
    throw new Error(`${fieldName} is not a valid datetime`);
  }
  if (!tz) {
    // Floating: emit as-is without zone designator
    return `${datePart.replace(/-/g, '')}T${timePart.replace(/:/g, '')}`;
  }
  // UTC or offset: normalize to UTC instant
  const utc = d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
  return utc;
}

/**
 * Loud-reject a settable string field that was provided but is empty,
 * whitespace-only, or null. Callers invoke this only for fields that were
 * actually present (!== undefined), so silently omitting a field stays distinct
 * from explicitly blanking it. Returns the trimmed value.
 */
export function requireNonEmpty(value: unknown, fieldName: string): string {
  if (typeof value !== 'string' || value.trim() === '') {
    throw new Error(`${fieldName} cannot be empty; omit the field to leave it unchanged`);
  }
  return value.trim();
}

/**
 * Validate a clearFields list: every entry must be in the allowed set, and no
 * entry may also appear as a settable param (can't both set and clear a field).
 * No-op when clearFields is empty/undefined.
 */
export function validateClearFields(clearFields: string[] | undefined, allowed: Set<string>, provided: Set<string>): void {
  if (!clearFields || clearFields.length === 0) return;
  for (const field of clearFields) {
    if (!allowed.has(field)) {
      throw new Error(`Cannot clear "${field}"; clearable fields are: ${[...allowed].join(', ')}`);
    }
    if (provided.has(field)) {
      throw new Error(`cannot both set and clear ${field}; pass it as a value or in clearFields, not both`);
    }
  }
}

/**
 * Validate an email address for use in ATTENDEE lines.
 * Prevents iCal property injection via malicious email values.
 */
export type RsvpStatus = 'ACCEPTED' | 'DECLINED' | 'TENTATIVE';

/** Normalize a caller-supplied RSVP response to an RFC 5545 PARTSTAT value. */
export function normalizeRsvpStatus(value: unknown): RsvpStatus {
  if (typeof value !== 'string') {
    throw new Error('response is required and must be one of: accepted, declined, tentative');
  }
  const normalized = value.trim().toLowerCase();
  if (normalized === 'accepted' || normalized === 'accept') return 'ACCEPTED';
  if (normalized === 'declined' || normalized === 'decline') return 'DECLINED';
  if (normalized === 'tentative') return 'TENTATIVE';
  throw new Error(`Invalid RSVP response: ${value}. Expected accepted, declined, or tentative`);
}

type LogicalLine = { start: number; end: number; text: string };

/** Collect logical (unfolded) content lines, remembering their physical span. */
function logicalLines(lines: string[]): LogicalLine[] {
  const result: LogicalLine[] = [];
  for (let i = 0; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    let text = lines[i];
    let end = i;
    while (end + 1 < lines.length && isFoldedContinuation(lines[end + 1])) {
      end++;
      text += lines[end].slice(1);
    }
    result.push({ start: i, end, text });
  }
  return result;
}

function extractMailto(line: string): string {
  const boundary = findValueBoundary(line);
  if (boundary < 0) return '';
  return line.slice(boundary + 1).trim().replace(/^mailto:/i, '');
}

function setPartStatParameter(line: string, status: RsvpStatus): string {
  const boundary = findValueBoundary(line);
  const head = boundary >= 0 ? line.slice(0, boundary) : line;
  const value = boundary >= 0 ? line.slice(boundary) : '';

  // Split the parameter section on semicolons outside quoted strings.
  const segments: string[] = [];
  let current = '';
  let inQuote = false;
  for (const ch of head) {
    if (ch === '"') {
      inQuote = !inQuote;
      current += ch;
    } else if (ch === ';' && !inQuote) {
      segments.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  segments.push(current);

  let replaced = false;
  const updated = segments.map((segment, index) => {
    if (index === 0) return segment; // property name
    const eq = segment.indexOf('=');
    const name = (eq >= 0 ? segment.slice(0, eq) : segment).trim().toUpperCase();
    if (name === 'PARTSTAT') {
      replaced = true;
      return 'PARTSTAT=' + status;
    }
    return segment;
  });
  if (!replaced) updated.push('PARTSTAT=' + status);
  return updated.join(';') + value;
}

/**
 * Set the PARTSTAT parameter on the ATTENDEE line matching `attendeeEmail`
 * within the first VEVENT, preserving every other property, parameter, fold,
 * and line ending in the calendar object. Throws when no attendee matches or
 * when the address is only the ORGANIZER.
 */
export function setAttendeePartStat(icalData: string, attendeeEmail: string, status: RsvpStatus): string {
  if (!icalData) throw new Error('setAttendeePartStat: empty input');
  const target = attendeeEmail.trim().toLowerCase();
  if (!target) throw new Error('attendee email is required');

  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  const veventStart = lines.findIndex((l) => !isFoldedContinuation(l) && l.trim() === 'BEGIN:VEVENT');
  if (veventStart === -1) throw new Error('setAttendeePartStat: BEGIN:VEVENT not found');
  let veventEnd = -1;
  let depth = 0;
  for (let i = veventStart; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue;
    const trimmed = lines[i].trim();
    if (trimmed.startsWith('BEGIN:')) depth++;
    if (trimmed.startsWith('END:')) {
      depth--;
      if (depth === 0) {
        veventEnd = i;
        break;
      }
    }
  }
  if (veventEnd === -1) throw new Error('setAttendeePartStat: END:VEVENT not found');

  const inner = logicalLines(lines.slice(veventStart + 1, veventEnd));
  const attendees: string[] = [];
  let organizerEmail: string | undefined;
  let nestDepth = 0;
  const replacements: Array<{ start: number; end: number; text: string }> = [];

  for (const entry of inner) {
    const text = entry.text;
    const trimmed = text.trim();
    if (trimmed.startsWith('BEGIN:')) { nestDepth++; continue; }
    if (trimmed.startsWith('END:')) { nestDepth--; continue; }
    if (nestDepth > 0) continue;
    if (/^ATTENDEE(?:[;:]|$)/i.test(text)) {
      const email = extractMailto(text);
      attendees.push(email);
      if (email.toLowerCase() === target) {
        replacements.push({
          start: entry.start + veventStart + 1,
          end: entry.end + veventStart + 1,
          text: setPartStatParameter(text, status),
        });
      }
    } else if (/^ORGANIZER(?:[;:]|$)/i.test(text)) {
      organizerEmail = extractMailto(text);
    }
  }

  if (replacements.length === 0) {
    if (organizerEmail && organizerEmail.toLowerCase() === target) {
      throw new Error(`You are the organizer (${attendeeEmail}); there is no attendee response to update.`);
    }
    const known = attendees.filter(Boolean);
    const hint = known.length > 0 ? ` Event attendees: ${known.join(', ')}` : ' The event has no attendees.';
    throw new Error(`No ATTENDEE matches '${attendeeEmail}'.${hint}`);
  }

  // Apply from the bottom up so earlier indices stay valid.
  for (const replacement of replacements.sort((a, b) => b.start - a.start)) {
    const folded = foldICalLine(replacement.text, lineEnding).split(/\r?\n/);
    lines.splice(replacement.start, replacement.end - replacement.start + 1, ...folded);
  }
  return lines.join(lineEnding);
}

export function validateAttendeeEmail(email: string): void {
  if (!email || typeof email !== 'string') {
    throw new Error('Participant email is required');
  }
  if (!/^[^@]+@[^@]+$/.test(email)) {
    throw new Error(`Invalid participant email: ${email}`);
  }
  if (/[\r\n:;"\\]|\s/.test(email)) {
    throw new Error(`Invalid participant email (contains illegal characters): ${email}`);
  }
}

/**
 * Quote a CN parameter value per RFC 5545 §3.2.
 * Uses DQUOTE quoting (NOT escapeICalText backslash escaping).
 * Literal DQUOTEs in the value are replaced with single quotes since
 * RFC 5545 has no escape mechanism for DQUOTE inside quoted parameter values.
 * RFC 6868 caret encoding (^') exists but is poorly adopted;
 * single-quote replacement matches Python icalendar/Outlook behavior.
 */
export function quoteParamValue(value: string): string {
  // Strip newlines and remaining control characters to prevent iCal property
  // injection via CN values (RFC 5545 QSAFE-CHAR excludes controls other than
  // SP/HTAB).
  let cleaned = value
    .replace(/[\r\n]+/g, ' ')
    // eslint-disable-next-line no-control-regex
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, ' ');
  // Replace literal double quotes with single quotes
  cleaned = cleaned.replace(/"/g, "'");
  // Quote if contains comma, semicolon, colon, or if the original had double quotes
  if (/[,;:]/.test(cleaned) || value.includes('"')) {
    return `"${cleaned}"`;
  }
  return cleaned;
}

/**
 * Format a start/end input value into the correct iCal property line.
 * Handles three cases:
 * 1. Date-only (2026-04-01) → DTXXX;VALUE=DATE:20260401
 * 2. Floating time (2026-03-20T09:30:00) → preserve original TZID
 * 3. UTC/offset (2026-03-20T09:30:00Z) → DTXXX:20260320T093000Z
 * An explicit (normalized) timeZone tags floating times with that TZID instead of case 2.
 */
export function formatDateTimeProperty(
  propName: string,
  value: string,
  originalVevent: string | null,
  lineEnding: string,
  timeZone?: string
): { line: string; isDateOnly: boolean } {
  // Same guard as validateAndFormatICalDate (v1.9.3): reject control characters
  // outright so a hostile value can never reach the property-serialization paths.
  if (typeof value !== 'string') {
    throw new Error(`${propName} must be a string`);
  }
  // eslint-disable-next-line no-control-regex
  if (/[\x00-\x1F\x7F]/.test(value)) {
    throw new Error(`${propName} contains control characters`);
  }

  // Date-only (timeZone is ignored: all-day values cannot carry a TZID)
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    const d = new Date(value);
    if (isNaN(d.getTime()) || !d.toISOString().startsWith(value)) {
      throw new Error(`Invalid date: ${value}`);
    }
    const icalDate = value.replace(/-/g, '');
    return { line: foldICalLine(`${propName};VALUE=DATE:${icalDate}`, lineEnding), isDateOnly: true };
  }

  // Floating time (no offset, no Z)
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/.test(value)) {
    const icalTime = value.replace(/[-:]/g, '');
    if (timeZone) {
      return { line: foldICalLine(`${propName};TZID=${timeZone}:${icalTime}`, lineEnding), isDateOnly: false };
    }
    // Try to preserve original TZID
    if (originalVevent) {
      const rawLines = parseAllICalProperties(originalVevent, propName);
      if (rawLines.length > 0) {
        const tzMatch = rawLines[0].match(/;TZID=("[^"]*"|[^;:]+)/);
        if (tzMatch) {
          return { line: foldICalLine(`${propName};TZID=${tzMatch[1]}:${icalTime}`, lineEnding), isDateOnly: false };
        }
      }
      // If propName is DTEND and no TZID found (DURATION-based), fall back to DTSTART's TZID
      if (propName === 'DTEND') {
        const startLines = parseAllICalProperties(originalVevent, 'DTSTART');
        if (startLines.length > 0) {
          const tzMatch = startLines[0].match(/;TZID=("[^"]*"|[^;:]+)/);
          if (tzMatch) {
            return { line: foldICalLine(`${propName};TZID=${tzMatch[1]}:${icalTime}`, lineEnding), isDateOnly: false };
          }
        }
      }
    }
    // No TZID to preserve — emit as floating
    return { line: foldICalLine(`${propName}:${icalTime}`, lineEnding), isDateOnly: false };
  }

  // UTC or offset — convert to UTC
  if (timeZone) {
    throw new Error(`${propName}: timeZone requires a local time without Z or offset (e.g. 2026-04-07T09:00:00), got ${value}`);
  }
  return { line: foldICalLine(`${propName}:${toICalUTC(value)}`, lineEnding), isDateOnly: false };
}

/**
 * Check if a raw iCal property line represents a date-only value (VALUE=DATE).
 */
export function isDateOnlyProperty(rawLine: string): boolean {
  return /;VALUE=DATE[;:]/.test(rawLine) || rawLine.endsWith(';VALUE=DATE');
}

function nextDay(dateStr: string): string {
  const d = new Date(dateStr);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}

/**
 * Validate that DTSTART and DTEND have consistent value types and DTEND > DTSTART.
 */
export function validateDateConsistency(
  startIsDateOnly: boolean | null,
  endIsDateOnly: boolean | null,
  startValue?: string,
  endValue?: string
): void {
  if (startIsDateOnly !== null && endIsDateOnly !== null) {
    if (startIsDateOnly !== endIsDateOnly) {
      throw new Error('DTSTART and DTEND must have the same value type (both date-only or both datetime) per RFC 5545 §3.6.1');
    }
  }

  // Validate DTEND > DTSTART when both are date-only
  if (startValue && endValue && startIsDateOnly && endIsDateOnly) {
    if (startValue >= endValue) {
      throw new Error(
        `DTEND is exclusive per RFC 5545 — for a one-day event on ${startValue}, ` +
        `pass end: '${nextDay(startValue)}'`
      );
    }
  }
}

/**
 * Ensure DTEND is after DTSTART on the resulting VEVENT, including when only
 * one of start/end was supplied and the other comes from the existing event.
 * Fastmail rejects an event whose DTEND <= DTSTART with 403 valid-calendar-data;
 * catching it here gives the caller an actionable error before any write.
 */
export function validateDateTimeOrder(icalData: string): void {
  const vevent = extractVEvent(icalData);
  if (!vevent) return;
  const rawStart = parseICalValue(vevent, 'DTSTART');
  const rawEnd = parseICalValue(vevent, 'DTEND');
  if (!rawStart || !rawEnd) return; // DURATION-based event or incomplete pair
  const startIso = formatICalDate(rawStart);
  const endIso = formatICalDate(rawEnd);
  if (!startIso || !endIso) return;
  const startDateOnly = /^\d{4}-\d{2}-\d{2}$/.test(startIso);
  const endDateOnly = /^\d{4}-\d{2}-\d{2}$/.test(endIso);
  if (startDateOnly !== endDateOnly) return; // type mismatch handled elsewhere
  if (startDateOnly) {
    if (startIso >= endIso) {
      throw new Error(`DTEND must occur after DTSTART (start ${startIso}, end ${endIso}).`);
    }
    return;
  }
  const start = parseICalDateAsUTC(startIso);
  const end = parseICalDateAsUTC(endIso);
  if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime())) return;
  if (end.getTime() <= start.getTime()) {
    throw new Error(
      `DTEND must occur after DTSTART (start ${startIso}, end ${endIso}). ` +
      `When moving an event past its existing end, provide both start and end.`,
    );
  }
}
