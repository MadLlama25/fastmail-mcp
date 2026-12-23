import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';

function ical(uid: string, summary: string, extra: string[] = []): string {
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'BEGIN:VEVENT',
    `UID:${uid}`,
    'DTSTAMP:20260401T000000Z',
    'DTSTART:20260406T100000Z',
    'DTEND:20260406T110000Z',
    `SUMMARY:${summary}`,
    ...extra,
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
}

function makeDupClient() {
  const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
  const personal = { url: '/cal/personal/copy.ics', data: ical('same@fm', 'Personal Copy'), etag: '"p1"' };
  const shared = { url: '/cal/shared/copy.ics', data: ical('same@fm', 'Shared Copy'), etag: '"s1"' };
  const dav = {
    login: mock.fn(async () => {}),
    fetchCalendars: mock.fn(async () => [
      { displayName: 'Personal', url: '/cal/personal/' },
      { displayName: 'Shared', url: '/cal/shared/' },
    ]),
    fetchCalendarObjects: mock.fn(async ({ calendar }: any) =>
      calendar.url === '/cal/personal/' ? [personal] : [shared]),
    updateCalendarObject: mock.fn(async (_args: any) => ({})),
    deleteCalendarObject: mock.fn(async (_args: any) => ({})),
  };
  (client as any).client = dav;
  return { client, dav, personal, shared };
}

describe('calendar event targeting', () => {
  it('rejects update when the UID exists in more than one calendar, naming candidates', async () => {
    const { client, dav } = makeDupClient();
    await assert.rejects(
      () => client.updateCalendarEvent('same@fm', { title: 'Changed' }),
      (err: Error) => {
        assert.match(err.message, /ambiguous/i);
        assert.match(err.message, /\/cal\/personal\/copy\.ics/);
        assert.match(err.message, /\/cal\/shared\/copy\.ics/);
        assert.match(err.message, /Personal/);
        assert.match(err.message, /Shared/);
        return true;
      },
    );
    assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
  });

  it('rejects delete when the UID exists in more than one calendar', async () => {
    const { client, dav } = makeDupClient();
    await assert.rejects(() => client.deleteCalendarEvent('same@fm'), /ambiguous/i);
    assert.equal(dav.deleteCalendarObject.mock.callCount(), 0);
  });

  it('rejects read when the UID exists in more than one calendar', async () => {
    const { client } = makeDupClient();
    await assert.rejects(() => client.getCalendarEventById('same@fm'), /ambiguous/i);
  });

  it('updates the exact object selected by URL when duplicate UIDs exist', async () => {
    const { client, dav, personal, shared } = makeDupClient();
    await client.updateCalendarEvent('/cal/shared/copy.ics', { title: 'Changed' });
    assert.equal(dav.updateCalendarObject.mock.callCount(), 1);
    assert.equal(dav.updateCalendarObject.mock.calls[0].arguments[0].calendarObject.url, shared.url);
    assert.ok(!dav.updateCalendarObject.mock.calls[0].arguments[0].calendarObject.url.includes('personal'));
    assert.notEqual(shared.url, personal.url);
  });
});

describe('recurring event deletion', () => {
  function makeRecurringClient(extra: string[]) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const obj = { url: '/cal/recur.ics', data: ical('recur@fm', 'Weekly', extra), etag: '"r1"' };
    const dav = {
      login: mock.fn(async () => {}),
      fetchCalendars: mock.fn(async () => [{ displayName: 'Personal', url: '/cal/personal/' }]),
      fetchCalendarObjects: mock.fn(async () => [obj]),
      deleteCalendarObject: mock.fn(async (_args: any) => ({})),
    };
    (client as any).client = dav;
    return { client, dav };
  }

  it('requires confirmRecurring before deleting an entire recurring series', async () => {
    const { client, dav } = makeRecurringClient(['RRULE:FREQ=WEEKLY;COUNT=10']);
    await assert.rejects(
      () => client.deleteCalendarEvent('recur@fm'),
      (err: Error) => {
        assert.match(err.message, /confirmRecurring/i);
        assert.match(err.message, /entire series|recurring/i);
        return true;
      },
    );
    assert.equal(dav.deleteCalendarObject.mock.callCount(), 0);
  });

  it('deletes the recurring series after confirmRecurring: true', async () => {
    const { client, dav } = makeRecurringClient(['RRULE:FREQ=WEEKLY;COUNT=10']);
    await client.deleteCalendarEvent('recur@fm', true);
    assert.equal(dav.deleteCalendarObject.mock.callCount(), 1);
    assert.equal(dav.deleteCalendarObject.mock.calls[0].arguments[0].calendarObject.url, '/cal/recur.ics');
  });

  it('deletes a non-recurring event without confirmation', async () => {
    const { client, dav } = makeRecurringClient([]);
    await client.deleteCalendarEvent('recur@fm');
    assert.equal(dav.deleteCalendarObject.mock.callCount(), 1);
  });
});
