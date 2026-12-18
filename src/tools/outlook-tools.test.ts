/**
 * Unit tests for Outlook Mail MCP tool handlers.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';

const mocks = vi.hoisted(() => ({
  listMailFolders: vi.fn(),
  listMailMessages: vi.fn(),
  getMailMessage: vi.fn(),
  getMailThread: vi.fn(),
  markMailRead: vi.fn(),
  listCalendarEvents: vi.fn(),
  getCalendarEvent: vi.fn(),
  respondToCalendarEvent: vi.fn(),
}));

vi.mock('../api/graph-mail-api.js', () => ({
  listMailFolders: mocks.listMailFolders,
  listMailMessages: mocks.listMailMessages,
  getMailMessage: mocks.getMailMessage,
  getMailThread: mocks.getMailThread,
  markMailRead: mocks.markMailRead,
}));
vi.mock('../api/graph-calendar-api.js', () => ({
  listCalendarEvents: mocks.listCalendarEvents,
  getCalendarEvent: mocks.getCalendarEvent,
  respondToCalendarEvent: mocks.respondToCalendarEvent,
}));
vi.mock('./index.js', () => ({
  handleApiResult: (
    result: { ok: boolean; value?: unknown; error?: unknown },
    transform: (value: unknown) => Record<string, unknown>,
  ) => (result.ok
    ? { success: true, data: transform(result.value) }
    : { success: false, error: result.error }),
}));

import {
  outlookListFoldersTool,
  outlookListMessagesTool,
  outlookGetMessageTool,
  outlookGetThreadTool,
  outlookMarkReadTool,
  outlookListEventsTool,
  outlookGetEventTool,
  outlookRespondEventTool,
} from './outlook-tools.js';
import { ok } from '../types/result.js';

const mockCtx = {} as never;

describe('outlook-tools', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('lists folders through outlook_list_folders', async () => {
    mocks.listMailFolders.mockResolvedValue(ok({
      count: 1,
      folders: [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 0, unreadItemCount: 2, totalItemCount: 10 }],
    }));

    const parsed = outlookListFoldersTool.schema.parse({});
    const result = await outlookListFoldersTool.handler(parsed, mockCtx);
    expect(result.success).toBe(true);
    if (result.success) {
      expect(result.data.count).toBe(1);
    }
  });

  it('lists messages with defaults through outlook_list_messages', async () => {
    mocks.listMailMessages.mockResolvedValue(ok({
      folder: 'inbox',
      count: 0,
      messages: [],
    }));

    const parsed = outlookListMessagesTool.schema.parse({});
    const result = await outlookListMessagesTool.handler(parsed, mockCtx);
    expect(result.success).toBe(true);
    expect(mocks.listMailMessages).toHaveBeenCalledWith({
      folder: 'inbox',
      since: undefined,
      unreadOnly: false,
      from: undefined,
      limit: 25,
      cursor: undefined,
    });
  });

  it('validates outlook_mark_read requires messageId or messageIds', () => {
    expect(outlookMarkReadTool.schema.safeParse({}).success).toBe(false);
    expect(outlookMarkReadTool.schema.safeParse({ messageId: 'm1' }).success).toBe(true);
    expect(outlookMarkReadTool.schema.safeParse({ messageIds: ['m1', 'm2'], isRead: false }).success).toBe(true);
  });

  it('merges messageId and messageIds in outlook_mark_read', async () => {
    mocks.markMailRead.mockResolvedValue(ok({
      isRead: true,
      updatedCount: 2,
      failedCount: 0,
      updated: [
        { id: 'm1', isRead: true },
        { id: 'm2', isRead: true },
      ],
      failed: [],
    }));

    const parsed = outlookMarkReadTool.schema.parse({ messageId: 'm1', messageIds: ['m2'] });
    const result = await outlookMarkReadTool.handler(parsed, mockCtx);
    expect(result.success).toBe(true);
    expect(mocks.markMailRead).toHaveBeenCalledWith(['m1', 'm2'], true);
  });

  it('reads single message and thread through handlers', async () => {
    mocks.getMailMessage.mockResolvedValue(ok({ id: 'm1', subject: 'Hi', body: 'Hello' }));
    mocks.getMailThread.mockResolvedValue(ok({ conversationId: 'c1', count: 1, messages: [] }));

    const msgRes = await outlookGetMessageTool.handler(
      outlookGetMessageTool.schema.parse({ messageId: 'm1' }),
      mockCtx,
    );
    expect(msgRes.success).toBe(true);

    const threadRes = await outlookGetThreadTool.handler(
      outlookGetThreadTool.schema.parse({ conversationId: 'c1' }),
      mockCtx,
    );
    expect(threadRes.success).toBe(true);
  });

  it('lists and reads calendar events through outlook calendar handlers', async () => {
    mocks.listCalendarEvents.mockResolvedValue(ok({
      startDate: '2026-11-26T00:00:00Z',
      endDate: '2026-11-26T23:59:59Z',
      timezone: 'Europe/Stockholm',
      count: 1,
      events: [],
    }));
    mocks.getCalendarEvent.mockResolvedValue(ok({ id: 'ev-1', subject: '1:1' }));

    const listRes = await outlookListEventsTool.handler(
      outlookListEventsTool.schema.parse({}),
      mockCtx,
    );
    expect(listRes.success).toBe(true);

    const getRes = await outlookGetEventTool.handler(
      outlookGetEventTool.schema.parse({ eventId: 'ev-1' }),
      mockCtx,
    );
    expect(getRes.success).toBe(true);

    mocks.respondToCalendarEvent.mockResolvedValue(ok({
      eventId: 'ev-1',
      response: 'decline',
      sendResponse: true,
      comment: 'Conflict today',
    }));
    expect(
      outlookRespondEventTool.schema.safeParse({
        eventId: 'ev-1',
        response: 'decline',
        comment: 'Conflict today',
        sendResponse: false,
      }).success,
    ).toBe(false);

    const respondRes = await outlookRespondEventTool.handler(
      outlookRespondEventTool.schema.parse({
        eventId: 'ev-1',
        response: 'decline',
        comment: 'Conflict today',
      }),
      mockCtx,
    );
    expect(respondRes.success).toBe(true);
    expect(mocks.respondToCalendarEvent).toHaveBeenCalledWith('ev-1', 'decline', {
      comment: 'Conflict today',
      sendResponse: true,
    });
  });
});
