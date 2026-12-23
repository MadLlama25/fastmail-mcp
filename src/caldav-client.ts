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

export interface CalDAVConfig {
  username: string;
  password: string;
  serverUrl?: string;
}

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

/**
 * Extract the VEVENT block from iCalendar data.
 * This avoids matching properties from VTIMEZONE or other components.
 */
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

// RFC 5545 folding: any line starting with space or tab is a continuation of
// the previous content line, so it is never a structural BEGIN/END boundary —
// even if its text reads " BEGIN:VALARM" or " END:VEVENT".
function isFoldedContinuation(line: string): boolean {
  return line.startsWith(' ') || line.startsWith('\t');
}

interface ICalComponentSpan {
  /** Character offset of the first character of the BEGIN line. */
  start: number;
  /** Character offset one past the last character of the END line (no newline). */
  end: number;
  /** Exact source slice for this component block. */
  text: string;
}

/**
 * Find BEGIN:<name> ... END:<name> component blocks, ignoring folded
 * continuation lines as structural boundaries and tracking nesting of the same
 * component via depth. Offsets refer to the original string so callers can
 * reorder or splice blocks without rewriting line endings.
 */
function findICalComponentSpans(data: string, componentName: string): ICalComponentSpan[] {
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

/**
 * Parse an iCalendar property value from within a VEVENT block.
 * Handles simple (KEY:value), parameterized (KEY;TZID=...:value),
 * and VALUE=DATE (KEY;VALUE=DATE:20260319) forms.
 * Also handles line folding (continuation lines starting with space/tab).
 */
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
 * Detect line ending style from iCal data.
 */
export function detectLineEnding(data: string): string {
  return data.includes('\r\n') ? '\r\n' : '\n';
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
  let rawEnd = parseICalValue(vevent, 'DTEND');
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
function formatDateTimeProperty(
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
function isDateOnlyProperty(rawLine: string): boolean {
  return /;VALUE=DATE[;:]/.test(rawLine) || rawLine.endsWith(';VALUE=DATE');
}

/**
 * Validate that DTSTART and DTEND have consistent value types and DTEND > DTSTART.
 */
function validateDateConsistency(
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

function nextDay(dateStr: string): string {
  const d = new Date(dateStr);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}

/**
 * Ensure DTEND is after DTSTART on the resulting VEVENT, including when only
 * one of start/end was supplied and the other comes from the existing event.
 * Fastmail rejects an event whose DTEND <= DTSTART with 403 valid-calendar-data;
 * catching it here gives the caller an actionable error before any write.
 */
function validateDateTimeOrder(icalData: string): void {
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

function isRecurringVEvent(vevent: string | null | undefined): boolean {
  return !!vevent && (/^RRULE[;:]/m.test(vevent) || /^RDATE[;:]/m.test(vevent));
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

  async getCalendarEvents(calendarId?: string, limit: number = 50, startDate?: string, endDate?: string): Promise<CalendarEvent[]> {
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

    const allEvents: CalendarEvent[] = [];
    for (const cal of targetCalendars) {
      const objects = await client.fetchCalendarObjects({ calendar: cal, ...fetchOptions });
      for (const obj of objects) {
        if (!expandOccurrences) {
          // Preserve the historical series-level result for unbounded queries.
          allEvents.push(parseCalendarObject(obj));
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

    const uid = `${Date.now()}-${Math.random().toString(36).slice(2)}@fastmail-mcp`;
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
