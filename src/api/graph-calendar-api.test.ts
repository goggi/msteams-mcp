/**
 * Unit tests for Microsoft Graph Calendar API client.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';

const mocks = vi.hoisted(() => ({
  requireGraphTokenAsync: vi.fn(),
  httpRequest: vi.fn(),
}));

vi.mock('../utils/auth-guards.js', () => ({
  requireGraphTokenAsync: mocks.requireGraphTokenAsync,
}));

vi.mock('../utils/http.js', () => ({
  httpRequest: mocks.httpRequest,
}));

import { listCalendarEvents, getCalendarEvent, respondToCalendarEvent } from './graph-calendar-api.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';

describe('graph-calendar-api', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    mocks.requireGraphTokenAsync.mockResolvedValue(ok('mock-graph-token'));
  });

  it('lists calendar events, applies timezone header, and filters cancelled/declined by default', async () => {
    mocks.httpRequest.mockResolvedValue(ok({
      status: 200,
      headers: new Headers(),
      data: {
        value: [
          {
            id: 'e1',
            subject: '1:1 Goran/Ramesh',
            start: { dateTime: '2026-11-26T12:30:00.0000000', timeZone: 'Europe/Stockholm' },
            end: { dateTime: '2026-11-26T13:00:00.0000000', timeZone: 'Europe/Stockholm' },
            isAllDay: false,
            isCancelled: false,
            showAs: 'busy',
            responseStatus: { response: 'accepted' },
            isOrganizer: false,
            organizer: { emailAddress: { name: 'Ramesh', address: 'ramesh@tui.co.uk' } },
            attendees: [
              { type: 'required', status: { response: 'accepted' }, emailAddress: { name: 'Goran', address: 'goran@tui.se' } },
              { type: 'optional', status: { response: 'none' }, emailAddress: { name: 'Bob', address: 'bob@tui.se' } },
            ],
            isOnlineMeeting: true,
            onlineMeeting: { joinUrl: 'https://teams.microsoft.com/l/meetup-join/abc' },
            bodyPreview: 'Weekly catchup',
            type: 'occurrence',
          },
          {
            id: 'e-cancelled',
            subject: 'Canceled standup',
            start: { dateTime: '2026-11-26T10:00:00.0000000', timeZone: 'Europe/Stockholm' },
            end: { dateTime: '2026-11-26T10:15:00.0000000', timeZone: 'Europe/Stockholm' },
            isCancelled: true,
            responseStatus: { response: 'accepted' },
          },
          {
            id: 'e-declined',
            subject: 'Declined sync',
            start: { dateTime: '2026-11-26T14:00:00.0000000', timeZone: 'Europe/Stockholm' },
            end: { dateTime: '2026-11-26T14:30:00.0000000', timeZone: 'Europe/Stockholm' },
            isCancelled: false,
            responseStatus: { response: 'declined' },
          },
        ],
      },
    }));

    const result = await listCalendarEvents({
      startDate: '2026-11-26T00:00:00+01:00',
      endDate: '2026-11-26T23:59:59+01:00',
      timezone: 'Europe/Stockholm',
    });

    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.count).toBe(1);
      expect(result.value.events[0]).toMatchObject({
        id: 'e1',
        subject: '1:1 Goran/Ramesh',
        start: '2026-11-26T12:30:00',
        end: '2026-11-26T13:00:00',
        attendeeCount: 2,
        myResponse: 'accepted',
        joinUrl: 'https://teams.microsoft.com/l/meetup-join/abc',
      });
    }

    const reqInit = mocks.httpRequest.mock.calls[0][1] as { headers: Record<string, string> };
    expect(reqInit.headers.Prefer).toBe('outlook.timezone="Europe/Stockholm"');
  });

  it('rejects invalid date ranges without calling Graph', async () => {
    const badStart = await listCalendarEvents({ startDate: 'nope' });
    expect(badStart.ok).toBe(false);
    if (!badStart.ok) expect(badStart.error.code).toBe(ErrorCode.INVALID_INPUT);

    const reversed = await listCalendarEvents({
      startDate: '2026-11-27T00:00:00Z',
      endDate: '2026-11-26T00:00:00Z',
    });
    expect(reversed.ok).toBe(false);
    if (!reversed.ok) expect(reversed.error.code).toBe(ErrorCode.INVALID_INPUT);
    expect(mocks.httpRequest).not.toHaveBeenCalled();
  });

  it('reads a single event and cleans HTML agenda body', async () => {
    mocks.httpRequest.mockResolvedValue(ok({
      status: 200,
      headers: new Headers(),
      data: {
        id: 'ev-1',
        subject: 'Architecture Sync',
        start: { dateTime: '2026-11-26T09:45:00.0000000', timeZone: 'Europe/Stockholm' },
        end: { dateTime: '2026-11-26T10:15:00.0000000', timeZone: 'Europe/Stockholm' },
        body: {
          contentType: 'html',
          content: '<style>.x{color:blue}</style><p>Agenda:</p><ul><li>Logging</li><li>Nordics</li></ul>',
        },
      },
    }));

    const result = await getCalendarEvent('ev-1', { timezone: 'Europe/Stockholm' });
    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.bodyContentType).toBe('text');
      expect(result.value.body).toContain('Agenda:');
      expect(result.value.body).toContain('- Logging');
      expect(result.value.body).not.toContain('color:blue');
    }
  });

  it('accepts, tentatively accepts, and declines invitations with optional comment', async () => {
    mocks.httpRequest.mockResolvedValue(ok({
      status: 202,
      headers: new Headers(),
      data: '',
    }));

    const acceptRes = await respondToCalendarEvent('ev-1', 'accept');
    expect(acceptRes.ok).toBe(true);
    expect(mocks.httpRequest.mock.calls[0][0]).toBe('https://graph.microsoft.com/v1.0/me/events/ev-1/accept');
    expect(JSON.parse((mocks.httpRequest.mock.calls[0][1] as { body: string }).body)).toEqual({ sendResponse: true });

    const declineRes = await respondToCalendarEvent('ev-2', 'decline', {
      comment: 'Double-booked with architecture sync, will catch up async.',
    });
    expect(declineRes.ok).toBe(true);
    if (declineRes.ok) {
      expect(declineRes.value).toEqual({
        eventId: 'ev-2',
        response: 'decline',
        sendResponse: true,
        comment: 'Double-booked with architecture sync, will catch up async.',
      });
    }
    expect(mocks.httpRequest.mock.calls[1][0]).toBe('https://graph.microsoft.com/v1.0/me/events/ev-2/decline');
    expect(JSON.parse((mocks.httpRequest.mock.calls[1][1] as { body: string }).body)).toEqual({
      sendResponse: true,
      comment: 'Double-booked with architecture sync, will catch up async.',
    });

    const tentativeRes = await respondToCalendarEvent('ev-3', 'tentative', { sendResponse: false });
    expect(tentativeRes.ok).toBe(true);
    expect(mocks.httpRequest.mock.calls[2][0]).toBe('https://graph.microsoft.com/v1.0/me/events/ev-3/tentativelyAccept');
    expect(JSON.parse((mocks.httpRequest.mock.calls[2][1] as { body: string }).body)).toEqual({ sendResponse: false });
  });

  it('rejects a response comment when sendResponse is false', async () => {
    const res = await respondToCalendarEvent('ev-1', 'decline', {
      comment: 'Cannot make it',
      sendResponse: false,
    });
    expect(res.ok).toBe(false);
    if (!res.ok) expect(res.error.code).toBe(ErrorCode.INVALID_INPUT);
    expect(mocks.httpRequest).not.toHaveBeenCalled();
  });

  it('retries with sendResponse=false when organizer disabled responses and no comment was given', async () => {
    mocks.httpRequest
      .mockResolvedValueOnce(err(createError(
        ErrorCode.INVALID_INPUT,
        "HTTP 400: The meeting organizer hasn't requested a response.",
      )))
      .mockResolvedValueOnce(ok({ status: 202, headers: new Headers(), data: '' }));

    const res = await respondToCalendarEvent('ev-allhands', 'accept');
    expect(res.ok).toBe(true);
    if (res.ok) {
      expect(res.value).toEqual({
        eventId: 'ev-allhands',
        response: 'accept',
        sendResponse: false,
      });
    }
    expect(mocks.httpRequest).toHaveBeenCalledTimes(2);
    expect(JSON.parse((mocks.httpRequest.mock.calls[1][1] as { body: string }).body)).toEqual({
      sendResponse: false,
    });
  });
});
