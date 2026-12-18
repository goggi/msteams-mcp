/**
 * Microsoft Graph Calendar API client.
 *
 * Uses the shared Teams MSAL session's Microsoft Graph token (Calendars.Read /
 * Calendars.ReadWrite) to return complete calendar views including personal
 * blocks, all-day events, attendees, RSVP statuses, and agendas.
 */

import { httpRequest } from '../utils/http.js';
import { GRAPH_CALENDAR_API } from '../utils/api-config.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { emailHtmlToText } from '../utils/parsers-html.js';
import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';

// ─────────────────────────────────────────────────────────────────────────────
// Constants
// ─────────────────────────────────────────────────────────────────────────────

const DEFAULT_EVENT_LIMIT = 50;
const MAX_EVENT_LIMIT = 100;

const EVENT_LIST_SELECT_FIELDS = [
  'id',
  'subject',
  'start',
  'end',
  'isAllDay',
  'isCancelled',
  'showAs',
  'responseStatus',
  'responseRequested',
  'isOrganizer',
  'organizer',
  'attendees',
  'location',
  'isOnlineMeeting',
  'onlineMeeting',
  'onlineMeetingUrl',
  'webLink',
  'bodyPreview',
  'type',
  'importance',
  'categories',
].join(',');

const EVENT_FULL_SELECT_FIELDS = [
  EVENT_LIST_SELECT_FIELDS,
  'body',
  'sensitivity',
  'seriesMasterId',
].join(',');

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

export interface CalendarAttendee {
  name: string;
  email: string;
  type: 'required' | 'optional' | 'resource';
  response: string;
}

export interface CalendarEventSummary {
  id: string;
  subject: string;
  start: string;
  end: string;
  timeZone: string;
  isAllDay: boolean;
  isCancelled: boolean;
  showAs: string;
  myResponse: string;
  responseRequested?: boolean;
  isOrganizer: boolean;
  organizer?: { name: string; email: string };
  attendeeCount: number;
  attendees: CalendarAttendee[];
  location?: string;
  isOnlineMeeting: boolean;
  joinUrl?: string;
  webLink?: string;
  eventType: string;
  importance?: string;
  categories: string[];
  preview: string;
}

export interface CalendarEventFull extends CalendarEventSummary {
  body: string;
  bodyContentType: 'text' | 'html';
  sensitivity?: string;
  seriesMasterId?: string;
}

export interface ListCalendarEventsOptions {
  /** Start of date range (ISO 8601). Defaults to start of today (local time). */
  startDate?: string;
  /** End of date range (ISO 8601). Defaults to end of today (local time). */
  endDate?: string;
  /** IANA or Windows timezone for returned start/end times (defaults to local timezone). */
  timezone?: string;
  /** Include cancelled events (default: false). */
  includeCancelled?: boolean;
  /** Include events you declined (default: false). */
  includeDeclined?: boolean;
  /** Maximum events to return (default: 50, max: 100). */
  limit?: number;
}

export interface ListCalendarEventsResult {
  startDate: string;
  endDate: string;
  timezone: string;
  count: number;
  events: CalendarEventSummary[];
}

export interface GetCalendarEventOptions {
  timezone?: string;
  rawHtml?: boolean;
}

export type CalendarEventResponseType = 'accept' | 'decline' | 'tentative';

export interface RespondToCalendarEventOptions {
  /** Optional message sent to the organizer (e.g., reason for declining). */
  comment?: string;
  /** Whether to send a response email to the organizer (default: true). */
  sendResponse?: boolean;
}

export interface RespondToCalendarEventResult {
  eventId: string;
  response: CalendarEventResponseType;
  sendResponse: boolean;
  comment?: string;
}

// ─────────────────────────────────────────────────────────────────────────────
// Raw Graph Shapes
// ─────────────────────────────────────────────────────────────────────────────

interface RawDateTimeTimeZone {
  dateTime?: string;
  timeZone?: string;
}

interface RawAttendee {
  type?: string;
  status?: { response?: string };
  emailAddress?: { name?: string; address?: string };
}

interface RawGraphEvent {
  id?: string;
  subject?: string;
  start?: RawDateTimeTimeZone;
  end?: RawDateTimeTimeZone;
  isAllDay?: boolean;
  isCancelled?: boolean;
  showAs?: string;
  responseStatus?: { response?: string };
  responseRequested?: boolean;
  isOrganizer?: boolean;
  organizer?: { emailAddress?: { name?: string; address?: string } };
  attendees?: RawAttendee[];
  location?: { displayName?: string };
  isOnlineMeeting?: boolean;
  onlineMeeting?: { joinUrl?: string } | null;
  onlineMeetingUrl?: string | null;
  webLink?: string;
  bodyPreview?: string;
  body?: { contentType?: string; content?: string };
  type?: string;
  importance?: string;
  sensitivity?: string;
  seriesMasterId?: string;
  categories?: string[];
}

// ─────────────────────────────────────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────────────────────────────────────

function getDefaultTimezone(): string {
  return Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC';
}

function getTodayBounds(): { start: string; end: string } {
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0, 0);
  const end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
  return { start: start.toISOString(), end: end.toISOString() };
}

function getCalendarHeaders(token: string, timezone: string): Record<string, string> {
  // Sanitize header value against CR/LF or quote injection
  const safeTz = timezone.replace(/["\r\n]/g, '');
  return {
    Authorization: `Bearer ${token}`,
    Accept: 'application/json',
    'Content-Type': 'application/json',
    Prefer: `outlook.timezone="${safeTz}"`,
  };
}

function normalizeAttendeeType(raw?: string): CalendarAttendee['type'] {
  const lower = (raw || '').toLowerCase();
  if (lower === 'optional') return 'optional';
  if (lower === 'resource') return 'resource';
  return 'required';
}

function parseAttendees(raw?: RawAttendee[]): CalendarAttendee[] {
  if (!Array.isArray(raw)) return [];
  return raw
    .map((a): CalendarAttendee | null => {
      const email = a.emailAddress?.address?.trim() ?? '';
      const name = a.emailAddress?.name?.trim() || email;
      if (!name && !email) return null;
      return {
        name,
        email,
        type: normalizeAttendeeType(a.type),
        response: a.status?.response ?? 'none',
      };
    })
    .filter((entry): entry is CalendarAttendee => entry !== null);
}

function trimFractionalSeconds(dt?: string): string {
  if (!dt) return '';
  return dt.replace(/\.0000000$/, '');
}

function parseEventSummary(raw: RawGraphEvent, fallbackTz: string): CalendarEventSummary {
  const attendees = parseAttendees(raw.attendees);
  const orgEmail = raw.organizer?.emailAddress?.address?.trim() ?? '';
  const orgName = raw.organizer?.emailAddress?.name?.trim() || orgEmail;
  const location = raw.location?.displayName?.trim() || undefined;
  const joinUrl = raw.onlineMeeting?.joinUrl || raw.onlineMeetingUrl || undefined;

  return {
    id: raw.id ?? '',
    subject: raw.subject || '(No subject)',
    start: trimFractionalSeconds(raw.start?.dateTime),
    end: trimFractionalSeconds(raw.end?.dateTime),
    timeZone: raw.start?.timeZone || fallbackTz,
    isAllDay: raw.isAllDay === true,
    isCancelled: raw.isCancelled === true,
    showAs: raw.showAs ?? 'unknown',
    myResponse: raw.responseStatus?.response ?? 'none',
    ...(typeof raw.responseRequested === 'boolean' ? { responseRequested: raw.responseRequested } : {}),
    isOrganizer: raw.isOrganizer === true,
    ...(orgName || orgEmail ? { organizer: { name: orgName, email: orgEmail } } : {}),
    attendeeCount: attendees.length,
    attendees,
    ...(location ? { location } : {}),
    isOnlineMeeting: raw.isOnlineMeeting === true,
    ...(joinUrl ? { joinUrl } : {}),
    ...(raw.webLink ? { webLink: raw.webLink } : {}),
    eventType: raw.type ?? 'singleInstance',
    ...(raw.importance ? { importance: raw.importance } : {}),
    categories: Array.isArray(raw.categories) ? raw.categories : [],
    preview: raw.bodyPreview ?? '',
  };
}

function parseEventFull(raw: RawGraphEvent, fallbackTz: string, rawHtml: boolean): CalendarEventFull {
  const summary = parseEventSummary(raw, fallbackTz);
  const contentType = raw.body?.contentType?.toLowerCase() === 'html' ? 'html' : 'text';
  const rawContent = raw.body?.content ?? '';
  const body = contentType === 'html' && !rawHtml
    ? emailHtmlToText(rawContent)
    : rawContent;

  return {
    ...summary,
    body,
    bodyContentType: rawHtml && contentType === 'html' ? 'html' : 'text',
    ...(raw.sensitivity ? { sensitivity: raw.sensitivity } : {}),
    ...(raw.seriesMasterId ? { seriesMasterId: raw.seriesMasterId } : {}),
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// API Functions
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Lists Outlook calendar events for a date range (defaults to today).
 * Includes personal blocks, all-day events, attendees, RSVP status, and previews.
 */
export async function listCalendarEvents(
  options: ListCalendarEventsOptions = {},
): Promise<Result<ListCalendarEventsResult>> {
  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const today = getTodayBounds();
  const startRaw = options.startDate ?? today.start;
  const endRaw = options.endDate ?? today.end;

  const startParsed = new Date(startRaw);
  if (Number.isNaN(startParsed.getTime())) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      `Invalid 'startDate' timestamp: "${startRaw}". Expected ISO 8601 format.`,
      { retryable: false },
    ));
  }

  const endParsed = new Date(endRaw);
  if (Number.isNaN(endParsed.getTime())) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      `Invalid 'endDate' timestamp: "${endRaw}". Expected ISO 8601 format.`,
      { retryable: false },
    ));
  }

  if (endParsed.getTime() < startParsed.getTime()) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      'endDate must be on or after startDate.',
      { retryable: false },
    ));
  }

  const timezone = options.timezone?.trim() || getDefaultTimezone();
  const limit = Math.min(Math.max(1, options.limit ?? DEFAULT_EVENT_LIMIT), MAX_EVENT_LIMIT);
  const startDate = startParsed.toISOString();
  const endDate = endParsed.toISOString();

  const params = new URLSearchParams({
    startDateTime: startDate,
    endDateTime: endDate,
    '$top': String(limit),
    '$orderby': 'start/dateTime asc',
    '$select': EVENT_LIST_SELECT_FIELDS,
  });

  const response = await httpRequest<{ value?: RawGraphEvent[] }>(
    `${GRAPH_CALENDAR_API.calendarView}?${params.toString()}`,
    {
      method: 'GET',
      headers: getCalendarHeaders(tokenResult.value, timezone),
    },
  );

  if (!response.ok) return response;

  const includeCancelled = options.includeCancelled === true;
  const includeDeclined = options.includeDeclined === true;

  const events = (Array.isArray(response.value.data.value) ? response.value.data.value : [])
    .map(ev => parseEventSummary(ev, timezone))
    .filter(ev => {
      if (!includeCancelled && ev.isCancelled) return false;
      if (!includeDeclined && ev.myResponse.toLowerCase() === 'declined') return false;
      return true;
    });

  return ok({
    startDate,
    endDate,
    timezone,
    count: events.length,
    events,
  });
}

/**
 * Fetches full details (including cleaned agenda/body and attendees) for one calendar event.
 */
export async function getCalendarEvent(
  eventId: string,
  options: GetCalendarEventOptions = {},
): Promise<Result<CalendarEventFull>> {
  const trimmedId = eventId.trim();
  if (!trimmedId) {
    return err(createError(ErrorCode.INVALID_INPUT, 'eventId cannot be empty', { retryable: false }));
  }

  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const timezone = options.timezone?.trim() || getDefaultTimezone();
  const params = new URLSearchParams({ '$select': EVENT_FULL_SELECT_FIELDS });

  const response = await httpRequest<RawGraphEvent>(
    `${GRAPH_CALENDAR_API.event(trimmedId)}?${params.toString()}`,
    {
      method: 'GET',
      headers: getCalendarHeaders(tokenResult.value, timezone),
    },
  );

  if (!response.ok) return response;

  return ok(parseEventFull(response.value.data, timezone, options.rawHtml === true));
}

const RESPONSE_ACTION_MAP: Record<CalendarEventResponseType, 'accept' | 'decline' | 'tentativelyAccept'> = {
  accept: 'accept',
  decline: 'decline',
  tentative: 'tentativelyAccept',
};

/**
 * Responds to an Outlook calendar invitation (accept, decline, or tentative),
 * with an optional message sent to the organizer.
 */
export async function respondToCalendarEvent(
  eventId: string,
  responseType: CalendarEventResponseType,
  options: RespondToCalendarEventOptions = {},
): Promise<Result<RespondToCalendarEventResult>> {
  const trimmedId = eventId.trim();
  if (!trimmedId) {
    return err(createError(ErrorCode.INVALID_INPUT, 'eventId cannot be empty', { retryable: false }));
  }

  const sendResponse = options.sendResponse !== false;
  const trimmedComment = options.comment?.trim();

  if (trimmedComment && !sendResponse) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      'Cannot include a comment when sendResponse is false (Microsoft Graph only delivers comments when sendResponse is true).',
      { retryable: false },
    ));
  }

  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const action = RESPONSE_ACTION_MAP[responseType];
  const headers = {
    Authorization: `Bearer ${tokenResult.value}`,
    Accept: 'application/json',
    'Content-Type': 'application/json',
  };
  const body: { sendResponse: boolean; comment?: string } = { sendResponse };
  if (trimmedComment) {
    body.comment = trimmedComment;
  }

  let effectiveSendResponse = sendResponse;
  let res = await httpRequest<unknown>(
    GRAPH_CALENDAR_API.eventAction(trimmedId, action),
    {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
    },
  );

  // Large/all-hands invites often set responseRequested=false. Exchange rejects
  // sendResponse=true on those with "hasn't requested a response". When no comment
  // was requested, retry cleanly with sendResponse=false (matching Outlook UI).
  if (
    !res.ok
    && effectiveSendResponse
    && !trimmedComment
    && /hasn't requested a response/i.test(res.error.message)
  ) {
    effectiveSendResponse = false;
    res = await httpRequest<unknown>(
      GRAPH_CALENDAR_API.eventAction(trimmedId, action),
      {
        method: 'POST',
        headers,
        body: JSON.stringify({ sendResponse: false }),
      },
    );
  }

  if (!res.ok) return res;

  return ok({
    eventId: trimmedId,
    response: responseType,
    sendResponse: effectiveSendResponse,
    ...(trimmedComment ? { comment: trimmedComment } : {}),
  });
}
