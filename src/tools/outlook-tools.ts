/**
 * Outlook Mail MCP tool handlers (via Microsoft Graph using the shared Teams session).
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolContext, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import {
  listMailFolders,
  listMailMessages,
  getMailMessage,
  getMailThread,
  markMailRead,
} from '../api/graph-mail-api.js';
import {
  listCalendarEvents,
  getCalendarEvent,
  respondToCalendarEvent,
} from '../api/graph-calendar-api.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const OutlookListFoldersInputSchema = z.object({
  limit: z.number().int().min(1).max(100).optional().default(50),
  includeHidden: z.boolean().optional().default(false),
});

export const OutlookListMessagesInputSchema = z.object({
  folder: z.string().optional().default('inbox'),
  since: z.string().optional(),
  unreadOnly: z.boolean().optional().default(false),
  from: z.string().optional(),
  limit: z.number().int().min(1).max(100).optional().default(25),
  cursor: z.string().min(1).optional(),
});

export const OutlookGetMessageInputSchema = z.object({
  messageId: z.string().min(1, 'messageId cannot be empty'),
  rawHtml: z.boolean().optional().default(false),
  includeAttachments: z.boolean().optional().default(true),
});

export const OutlookGetThreadInputSchema = z.object({
  conversationId: z.string().min(1, 'conversationId cannot be empty'),
  limit: z.number().int().min(1).max(100).optional().default(25),
  order: z.enum(['asc', 'desc']).optional().default('asc'),
  rawHtml: z.boolean().optional().default(false),
});

export const OutlookMarkReadInputSchema = z.object({
  messageId: z.string().min(1).optional(),
  messageIds: z.array(z.string().min(1)).min(1).max(50).optional(),
  isRead: z.boolean().optional().default(true),
}).refine(d => Boolean(d.messageId) || (Array.isArray(d.messageIds) && d.messageIds.length > 0), {
  message: 'Provide either messageId or messageIds',
});

export const OutlookListEventsInputSchema = z.object({
  startDate: z.string().optional(),
  endDate: z.string().optional(),
  timezone: z.string().optional(),
  includeCancelled: z.boolean().optional().default(false),
  includeDeclined: z.boolean().optional().default(false),
  limit: z.number().int().min(1).max(100).optional().default(50),
});

export const OutlookGetEventInputSchema = z.object({
  eventId: z.string().min(1, 'eventId cannot be empty'),
  timezone: z.string().optional(),
  rawHtml: z.boolean().optional().default(false),
});

export const OutlookRespondEventInputSchema = z.object({
  eventId: z.string().min(1, 'eventId cannot be empty'),
  response: z.enum(['accept', 'decline', 'tentative']),
  comment: z.string().max(4000).optional(),
  sendResponse: z.boolean().optional().default(true),
}).refine(d => !(d.comment?.trim() && d.sendResponse === false), {
  message: 'Cannot include a comment when sendResponse is false',
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const listFoldersToolDefinition: Tool = {
  name: 'outlook_list_folders',
  description: 'List Outlook mail folders with unread and total message counts. Uses the same Teams authentication — no separate login required.',
  inputSchema: {
    type: 'object',
    properties: {
      limit: {
        type: 'number',
        description: 'Maximum number of folders to return (default: 50, max: 100)',
      },
      includeHidden: {
        type: 'boolean',
        description: 'Include hidden folders (default: false)',
      },
    },
  },
};

const listMessagesToolDefinition: Tool = {
  name: 'outlook_list_messages',
  description: 'List Outlook emails ordered newest-first. Supports folder filtering (inbox, sentitems, archive, drafts, deleteditems, junkemail, all, or a folder ID), ISO 8601 `since` cutoff, `unreadOnly`, exact sender `from`, and `cursor` pagination. Returns stable `internetMessageId`, `conversationId`, `isRead`, `webLink`, and preview. Strictly read-only — never marks emails as read.',
  inputSchema: {
    type: 'object',
    properties: {
      folder: {
        type: 'string',
        description: 'Folder name/alias ("inbox", "sentitems", "archive", "drafts", "deleteditems", "junkemail", "all") or a Graph folder ID (default: "inbox")',
      },
      since: {
        type: 'string',
        description: 'ISO 8601 timestamp (e.g., "2026-11-25T08:00:00Z"). Returns messages received at or after this time.',
      },
      unreadOnly: {
        type: 'boolean',
        description: 'If true, returns only unread emails (default: false)',
      },
      from: {
        type: 'string',
        description: 'Exact sender email address to filter by (e.g., "alice@company.com")',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of messages per page (default: 25, max: 100)',
      },
      cursor: {
        type: 'string',
        description: 'Opaque `nextCursor` returned by a previous call to fetch the next page. When supplied, folder/since/unreadOnly/from/limit are ignored.',
      },
    },
  },
};

const getMessageToolDefinition: Tool = {
  name: 'outlook_get_message',
  description: 'Read a single Outlook email with its full body (converted to readable plain text by default), recipients, webLink, internetMessageId, and attachment metadata. Strictly read-only — never changes Outlook read/unread status.',
  inputSchema: {
    type: 'object',
    properties: {
      messageId: {
        type: 'string',
        description: 'The Graph message `id` returned by outlook_list_messages or outlook_get_thread',
      },
      rawHtml: {
        type: 'boolean',
        description: 'If true, returns raw HTML body instead of cleaned plain text (default: false)',
      },
      includeAttachments: {
        type: 'boolean',
        description: 'If true and the email has attachments, includes attachment names, types, and sizes (default: true)',
      },
    },
    required: ['messageId'],
  },
};

const getThreadToolDefinition: Tool = {
  name: 'outlook_get_thread',
  description: 'Read all emails in an Outlook conversation thread by `conversationId`, sorted chronologically (default: oldest-first). Strictly read-only.',
  inputSchema: {
    type: 'object',
    properties: {
      conversationId: {
        type: 'string',
        description: 'The Outlook `conversationId` returned by outlook_list_messages or outlook_get_message',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of messages to return (default: 25, max: 100)',
      },
      order: {
        type: 'string',
        enum: ['asc', 'desc'],
        description: 'Sort order by receivedDateTime: "asc" (oldest-first, default) or "desc" (newest-first)',
      },
      rawHtml: {
        type: 'boolean',
        description: 'If true, returns raw HTML bodies instead of cleaned plain text (default: false)',
      },
    },
    required: ['conversationId'],
  },
};

const markReadToolDefinition: Tool = {
  name: 'outlook_mark_read',
  description: 'Mark one or more Outlook emails as read (default) or unread. Pass either `messageId` or `messageIds` (up to 50).',
  inputSchema: {
    type: 'object',
    properties: {
      messageId: {
        type: 'string',
        description: 'Single Graph message `id` to update',
      },
      messageIds: {
        type: 'array',
        items: { type: 'string' },
        description: 'List of Graph message `id` values to update (max 50)',
      },
      isRead: {
        type: 'boolean',
        description: 'Set true to mark as read (default), false to mark as unread',
      },
    },
  },
};

const listEventsToolDefinition: Tool = {
  name: 'outlook_list_events',
  description: 'List Outlook calendar events for a date range (defaults to today). Unlike teams_get_meetings, this uses Microsoft Graph Calendar and includes personal blocks, all-day events, attendees with RSVP status, location, joinUrl, and agenda previews. Uses the same Teams authentication — read-only.',
  inputSchema: {
    type: 'object',
    properties: {
      startDate: {
        type: 'string',
        description: 'Start of date range (ISO 8601, e.g., "2026-11-26T00:00:00+01:00"). Defaults to start of today.',
      },
      endDate: {
        type: 'string',
        description: 'End of date range (ISO 8601, e.g., "2026-11-26T23:59:59+01:00"). Defaults to end of today.',
      },
      timezone: {
        type: 'string',
        description: 'IANA or Windows timezone for returned start/end times (e.g., "Europe/Stockholm"). Defaults to local timezone.',
      },
      includeCancelled: {
        type: 'boolean',
        description: 'Include cancelled events (default: false)',
      },
      includeDeclined: {
        type: 'boolean',
        description: 'Include events you declined (default: false)',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of events to return (default: 50, max: 100)',
      },
    },
  },
};

const getEventToolDefinition: Tool = {
  name: 'outlook_get_event',
  description: 'Read full details for a single Outlook calendar event, including cleaned agenda/body text, attendees and RSVP statuses, location, joinUrl, and webLink. Read-only.',
  inputSchema: {
    type: 'object',
    properties: {
      eventId: {
        type: 'string',
        description: 'The Graph event `id` returned by outlook_list_events',
      },
      timezone: {
        type: 'string',
        description: 'IANA or Windows timezone for returned start/end times (defaults to local timezone)',
      },
      rawHtml: {
        type: 'boolean',
        description: 'If true, returns raw HTML body instead of cleaned plain text (default: false)',
      },
    },
    required: ['eventId'],
  },
};

const respondEventToolDefinition: Tool = {
  name: 'outlook_respond_event',
  description: 'Accept, decline, or tentatively accept an Outlook calendar invitation, with an optional message sent to the organizer (e.g., when declining).',
  inputSchema: {
    type: 'object',
    properties: {
      eventId: {
        type: 'string',
        description: 'The Graph event `id` returned by outlook_list_events or outlook_get_event',
      },
      response: {
        type: 'string',
        enum: ['accept', 'decline', 'tentative'],
        description: 'RSVP response: "accept", "decline", or "tentative"',
      },
      comment: {
        type: 'string',
        description: 'Optional message sent to the organizer along with your response (useful when declining)',
      },
      sendResponse: {
        type: 'boolean',
        description: 'Whether to notify the organizer (default: true; must be true when providing a comment)',
      },
    },
    required: ['eventId', 'response'],
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleListFolders(
  input: z.infer<typeof OutlookListFoldersInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const result = await listMailFolders({
    limit: input.limit,
    includeHidden: input.includeHidden,
  });

  return handleApiResult(result, (value) => ({
    count: value.count,
    folders: value.folders,
  }));
}

async function handleListMessages(
  input: z.infer<typeof OutlookListMessagesInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const result = await listMailMessages({
    folder: input.folder,
    since: input.since,
    unreadOnly: input.unreadOnly,
    from: input.from,
    limit: input.limit,
    cursor: input.cursor,
  });

  return handleApiResult(result, (value) => ({
    folder: value.folder,
    count: value.count,
    ...(value.nextCursor ? { nextCursor: value.nextCursor } : {}),
    messages: value.messages,
  }));
}

async function handleGetMessage(
  input: z.infer<typeof OutlookGetMessageInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const result = await getMailMessage(input.messageId, {
    rawHtml: input.rawHtml,
    includeAttachments: input.includeAttachments,
  });

  return handleApiResult(result, (value) => ({
    message: value,
  }));
}

async function handleGetThread(
  input: z.infer<typeof OutlookGetThreadInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const result = await getMailThread(input.conversationId, {
    limit: input.limit,
    order: input.order,
    rawHtml: input.rawHtml,
  });

  return handleApiResult(result, (value) => ({
    conversationId: value.conversationId,
    count: value.count,
    messages: value.messages,
  }));
}

async function handleMarkRead(
  input: z.infer<typeof OutlookMarkReadInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const ids: string[] = [];
  if (input.messageId) ids.push(input.messageId);
  if (input.messageIds) ids.push(...input.messageIds);

  const result = await markMailRead(ids, input.isRead);

  return handleApiResult(result, (value) => ({
    isRead: value.isRead,
    updatedCount: value.updatedCount,
    failedCount: value.failedCount,
    updated: value.updated,
    ...(value.failed.length > 0 ? { failed: value.failed } : {}),
  }));
}

async function handleListEvents(
  input: z.infer<typeof OutlookListEventsInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const result = await listCalendarEvents({
    startDate: input.startDate,
    endDate: input.endDate,
    timezone: input.timezone,
    includeCancelled: input.includeCancelled,
    includeDeclined: input.includeDeclined,
    limit: input.limit,
  });

  return handleApiResult(result, (value) => ({
    startDate: value.startDate,
    endDate: value.endDate,
    timezone: value.timezone,
    count: value.count,
    events: value.events,
  }));
}

async function handleGetEvent(
  input: z.infer<typeof OutlookGetEventInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const result = await getCalendarEvent(input.eventId, {
    timezone: input.timezone,
    rawHtml: input.rawHtml,
  });

  return handleApiResult(result, (value) => ({
    event: value,
  }));
}

async function handleRespondEvent(
  input: z.infer<typeof OutlookRespondEventInputSchema>,
  _ctx: ToolContext,
): Promise<ToolResult> {
  const result = await respondToCalendarEvent(input.eventId, input.response, {
    comment: input.comment,
    sendResponse: input.sendResponse,
  });

  return handleApiResult(result, (value) => ({
    eventId: value.eventId,
    response: value.response,
    sendResponse: value.sendResponse,
    ...(value.comment ? { comment: value.comment } : {}),
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const outlookListFoldersTool: RegisteredTool<typeof OutlookListFoldersInputSchema> = {
  definition: listFoldersToolDefinition,
  schema: OutlookListFoldersInputSchema,
  handler: handleListFolders,
};

export const outlookListMessagesTool: RegisteredTool<typeof OutlookListMessagesInputSchema> = {
  definition: listMessagesToolDefinition,
  schema: OutlookListMessagesInputSchema,
  handler: handleListMessages,
};

export const outlookGetMessageTool: RegisteredTool<typeof OutlookGetMessageInputSchema> = {
  definition: getMessageToolDefinition,
  schema: OutlookGetMessageInputSchema,
  handler: handleGetMessage,
};

export const outlookGetThreadTool: RegisteredTool<typeof OutlookGetThreadInputSchema> = {
  definition: getThreadToolDefinition,
  schema: OutlookGetThreadInputSchema,
  handler: handleGetThread,
};

export const outlookMarkReadTool: RegisteredTool<typeof OutlookMarkReadInputSchema> = {
  definition: markReadToolDefinition,
  schema: OutlookMarkReadInputSchema,
  handler: handleMarkRead,
};

export const outlookListEventsTool: RegisteredTool<typeof OutlookListEventsInputSchema> = {
  definition: listEventsToolDefinition,
  schema: OutlookListEventsInputSchema,
  handler: handleListEvents,
};

export const outlookGetEventTool: RegisteredTool<typeof OutlookGetEventInputSchema> = {
  definition: getEventToolDefinition,
  schema: OutlookGetEventInputSchema,
  handler: handleGetEvent,
};

export const outlookRespondEventTool: RegisteredTool<typeof OutlookRespondEventInputSchema> = {
  definition: respondEventToolDefinition,
  schema: OutlookRespondEventInputSchema,
  handler: handleRespondEvent,
};

/** All Outlook Mail & Calendar tools. */
export const outlookTools = [
  outlookListFoldersTool,
  outlookListMessagesTool,
  outlookGetMessageTool,
  outlookGetThreadTool,
  outlookMarkReadTool,
  outlookListEventsTool,
  outlookGetEventTool,
  outlookRespondEventTool,
];
