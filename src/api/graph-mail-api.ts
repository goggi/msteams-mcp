/**
 * Microsoft Graph Mail API client.
 *
 * Uses the Microsoft Graph access token from the shared Teams MSAL session
 * (scopes include Mail.Read / Mail.ReadWrite) — no separate Outlook login or
 * app registration required.
 */

import { httpRequest } from '../utils/http.js';
import { GRAPH_MAIL_API } from '../utils/api-config.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { emailHtmlToText } from '../utils/parsers-html.js';
import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';

// ─────────────────────────────────────────────────────────────────────────────
// Constants
// ─────────────────────────────────────────────────────────────────────────────

const DEFAULT_MAIL_LIMIT = 25;
const MAX_MAIL_LIMIT = 100;
const DEFAULT_FOLDER_LIMIT = 50;
const MAX_MARK_READ_BATCH = 50;

const LIST_SELECT_FIELDS = [
  'id',
  'internetMessageId',
  'conversationId',
  'parentFolderId',
  'subject',
  'from',
  'toRecipients',
  'ccRecipients',
  'receivedDateTime',
  'sentDateTime',
  'isRead',
  'hasAttachments',
  'importance',
  'flag',
  'webLink',
  'bodyPreview',
].join(',');

const FULL_SELECT_FIELDS = [
  LIST_SELECT_FIELDS,
  'body',
  'replyTo',
  'categories',
  'isDraft',
].join(',');

const FOLDER_ALIASES: Record<string, string> = {
  inbox: 'inbox',
  sent: 'sentitems',
  sentitems: 'sentitems',
  'sent items': 'sentitems',
  archive: 'archive',
  draft: 'drafts',
  drafts: 'drafts',
  deleted: 'deleteditems',
  deleteditems: 'deleteditems',
  'deleted items': 'deleteditems',
  trash: 'deleteditems',
  junk: 'junkemail',
  junkemail: 'junkemail',
  'junk email': 'junkemail',
  spam: 'junkemail',
  outbox: 'outbox',
};

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

export interface MailAddress {
  name: string;
  email: string;
}

export interface MailFolder {
  id: string;
  displayName: string;
  parentFolderId?: string;
  childFolderCount: number;
  unreadItemCount: number;
  totalItemCount: number;
}

export interface MailAttachmentInfo {
  id: string;
  name: string;
  contentType?: string;
  size?: number;
  isInline?: boolean;
}

export interface MailMessageSummary {
  id: string;
  internetMessageId?: string;
  conversationId?: string;
  parentFolderId?: string;
  subject: string;
  from?: MailAddress;
  toRecipients: MailAddress[];
  ccRecipients: MailAddress[];
  receivedDateTime?: string;
  sentDateTime?: string;
  isRead: boolean;
  hasAttachments: boolean;
  importance?: string;
  flagStatus?: string;
  webLink?: string;
  preview: string;
}

export interface MailMessageFull extends MailMessageSummary {
  body: string;
  bodyContentType: 'text' | 'html';
  replyTo: MailAddress[];
  categories: string[];
  isDraft: boolean;
  attachments?: MailAttachmentInfo[];
}

export interface ListMailFoldersOptions {
  limit?: number;
  includeHidden?: boolean;
}

export interface ListMailFoldersResult {
  count: number;
  folders: MailFolder[];
}

export interface ListMailMessagesOptions {
  folder?: string;
  since?: string;
  unreadOnly?: boolean;
  from?: string;
  limit?: number;
  cursor?: string;
}

export interface ListMailMessagesResult {
  folder: string;
  count: number;
  messages: MailMessageSummary[];
  nextCursor?: string;
}

export interface GetMailMessageOptions {
  rawHtml?: boolean;
  includeAttachments?: boolean;
}

export interface GetMailThreadOptions {
  limit?: number;
  order?: 'asc' | 'desc';
  rawHtml?: boolean;
}

export interface GetMailThreadResult {
  conversationId: string;
  count: number;
  messages: MailMessageFull[];
}

export interface MarkMailReadResult {
  isRead: boolean;
  updatedCount: number;
  failedCount: number;
  updated: Array<{ id: string; isRead: boolean }>;
  failed: Array<{ id: string; error: string }>;
}

// ─────────────────────────────────────────────────────────────────────────────
// Raw Graph Shapes
// ─────────────────────────────────────────────────────────────────────────────

interface RawEmailAddress {
  emailAddress?: {
    name?: string;
    address?: string;
  };
}

interface RawGraphMessage {
  id?: string;
  internetMessageId?: string;
  conversationId?: string;
  parentFolderId?: string;
  subject?: string;
  from?: RawEmailAddress;
  toRecipients?: RawEmailAddress[];
  ccRecipients?: RawEmailAddress[];
  replyTo?: RawEmailAddress[];
  receivedDateTime?: string;
  sentDateTime?: string;
  isRead?: boolean;
  isDraft?: boolean;
  hasAttachments?: boolean;
  importance?: string;
  flag?: { flagStatus?: string };
  categories?: string[];
  webLink?: string;
  bodyPreview?: string;
  body?: {
    contentType?: string;
    content?: string;
  };
}

interface RawGraphFolder {
  id?: string;
  displayName?: string;
  parentFolderId?: string;
  childFolderCount?: number;
  unreadItemCount?: number;
  totalItemCount?: number;
}

interface RawGraphAttachment {
  id?: string;
  name?: string;
  contentType?: string;
  size?: number;
  isInline?: boolean;
}

// ─────────────────────────────────────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────────────────────────────────────

function getGraphHeaders(token: string): Record<string, string> {
  return {
    Authorization: `Bearer ${token}`,
    Accept: 'application/json',
    'Content-Type': 'application/json',
  };
}

function escapeODataString(value: string): string {
  return value.replace(/'/g, "''");
}

/**
 * Resolves a human-friendly folder name/alias to a Microsoft Graph folder path segment.
 * Returns null for "all" / empty (queries across all folders via /me/messages).
 */
export function resolveMailFolder(folder?: string): string | null {
  if (!folder) return null;
  const trimmed = folder.trim();
  if (!trimmed) return null;
  const lower = trimmed.toLowerCase();
  if (lower === 'all') return null;
  return FOLDER_ALIASES[lower] ?? trimmed;
}

/**
 * Validates that a pagination cursor points strictly to Microsoft Graph /me/.
 */
export function isValidGraphCursor(cursor: string): boolean {
  try {
    const parsed = new URL(cursor);
    return parsed.protocol === 'https:'
      && parsed.hostname === 'graph.microsoft.com'
      && (parsed.pathname.startsWith('/v1.0/me/') || parsed.pathname.startsWith('/beta/me/'));
  } catch {
    return false;
  }
}

function parseAddress(raw?: RawEmailAddress): MailAddress | undefined {
  const email = raw?.emailAddress?.address?.trim();
  const name = raw?.emailAddress?.name?.trim();
  if (!email && !name) return undefined;
  return {
    name: name || email || '',
    email: email || '',
  };
}

function parseAddressList(raw?: RawEmailAddress[]): MailAddress[] {
  if (!Array.isArray(raw)) return [];
  return raw
    .map(parseAddress)
    .filter((entry): entry is MailAddress => entry !== undefined);
}

function parseMessageSummary(raw: RawGraphMessage): MailMessageSummary {
  return {
    id: raw.id ?? '',
    internetMessageId: raw.internetMessageId,
    conversationId: raw.conversationId,
    parentFolderId: raw.parentFolderId,
    subject: raw.subject || '(No subject)',
    from: parseAddress(raw.from),
    toRecipients: parseAddressList(raw.toRecipients),
    ccRecipients: parseAddressList(raw.ccRecipients),
    receivedDateTime: raw.receivedDateTime,
    sentDateTime: raw.sentDateTime,
    isRead: raw.isRead === true,
    hasAttachments: raw.hasAttachments === true,
    importance: raw.importance,
    flagStatus: raw.flag?.flagStatus,
    webLink: raw.webLink,
    preview: raw.bodyPreview ?? '',
  };
}

function parseMessageFull(raw: RawGraphMessage, rawHtml: boolean): MailMessageFull {
  const summary = parseMessageSummary(raw);
  const contentType = raw.body?.contentType?.toLowerCase() === 'html' ? 'html' : 'text';
  const rawContent = raw.body?.content ?? '';
  const body = contentType === 'html' && !rawHtml
    ? emailHtmlToText(rawContent)
    : rawContent;

  return {
    ...summary,
    body,
    bodyContentType: rawHtml && contentType === 'html' ? 'html' : 'text',
    replyTo: parseAddressList(raw.replyTo),
    categories: Array.isArray(raw.categories) ? raw.categories : [],
    isDraft: raw.isDraft === true,
  };
}

function parseFolder(raw: RawGraphFolder): MailFolder {
  return {
    id: raw.id ?? '',
    displayName: raw.displayName ?? '(Unnamed folder)',
    parentFolderId: raw.parentFolderId,
    childFolderCount: typeof raw.childFolderCount === 'number' ? raw.childFolderCount : 0,
    unreadItemCount: typeof raw.unreadItemCount === 'number' ? raw.unreadItemCount : 0,
    totalItemCount: typeof raw.totalItemCount === 'number' ? raw.totalItemCount : 0,
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// API Functions
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Lists Outlook mail folders with unread and total counts.
 */
export async function listMailFolders(
  options: ListMailFoldersOptions = {},
): Promise<Result<ListMailFoldersResult>> {
  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const limit = Math.min(Math.max(1, options.limit ?? DEFAULT_FOLDER_LIMIT), MAX_MAIL_LIMIT);
  const params = new URLSearchParams({
    '$top': String(limit),
    '$select': 'id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount',
  });
  if (options.includeHidden) {
    params.set('includeHiddenFolders', 'true');
  }

  const response = await httpRequest<{ value?: RawGraphFolder[] }>(
    `${GRAPH_MAIL_API.folders}?${params.toString()}`,
    {
      method: 'GET',
      headers: getGraphHeaders(tokenResult.value),
    },
  );

  if (!response.ok) return response;

  const folders = Array.isArray(response.value.data.value)
    ? response.value.data.value.map(parseFolder)
    : [];

  return ok({
    count: folders.length,
    folders,
  });
}

/**
 * Lists Outlook messages ordered newest-first, with optional folder, timestamp,
 * unread, sender, and cursor pagination support.
 */
export async function listMailMessages(
  options: ListMailMessagesOptions = {},
): Promise<Result<ListMailMessagesResult>> {
  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  let url: string;
  const resolvedFolder = resolveMailFolder(options.folder);
  const folderLabel = resolvedFolder ?? 'all';

  if (options.cursor) {
    if (!isValidGraphCursor(options.cursor)) {
      return err(createError(
        ErrorCode.INVALID_INPUT,
        'Invalid pagination cursor. Expected a Microsoft Graph /me/ nextLink URL.',
        { retryable: false },
      ));
    }
    url = options.cursor;
  } else {
    const limit = Math.min(Math.max(1, options.limit ?? DEFAULT_MAIL_LIMIT), MAX_MAIL_LIMIT);
    const filters: string[] = [];

    if (options.since) {
      const parsed = new Date(options.since);
      if (Number.isNaN(parsed.getTime())) {
        return err(createError(
          ErrorCode.INVALID_INPUT,
          `Invalid 'since' timestamp: "${options.since}". Expected ISO 8601 format (e.g., "2026-11-25T00:00:00Z").`,
          { retryable: false },
        ));
      }
      filters.push(`receivedDateTime ge ${parsed.toISOString()}`);
    }

    if (options.unreadOnly) {
      filters.push('isRead eq false');
    }

    if (options.from?.trim()) {
      const escapedFrom = escapeODataString(options.from.trim());
      filters.push(`from/emailAddress/address eq '${escapedFrom}'`);
    }

    // Microsoft Graph requires the $orderby property (receivedDateTime) to appear
    // first in $filter when combining $filter + $orderby, or it may reject with
    // InefficientFilter. Prepend a lower bound when filtering without `since`.
    if (filters.length > 0 && !options.since) {
      filters.unshift('receivedDateTime ge 1900-01-01T00:00:00Z');
    }

    const params = new URLSearchParams({
      '$top': String(limit),
      '$orderby': 'receivedDateTime desc',
      '$select': LIST_SELECT_FIELDS,
    });
    if (filters.length > 0) {
      params.set('$filter', filters.join(' and '));
    }

    const baseEndpoint = resolvedFolder
      ? GRAPH_MAIL_API.folderMessages(resolvedFolder)
      : GRAPH_MAIL_API.messages;
    url = `${baseEndpoint}?${params.toString()}`;
  }

  const response = await httpRequest<{
    value?: RawGraphMessage[];
    '@odata.nextLink'?: string;
  }>(url, {
    method: 'GET',
    headers: getGraphHeaders(tokenResult.value),
  });

  if (!response.ok) return response;

  const messages = Array.isArray(response.value.data.value)
    ? response.value.data.value.map(parseMessageSummary)
    : [];

  return ok({
    folder: folderLabel,
    count: messages.length,
    messages,
    ...(response.value.data['@odata.nextLink']
      ? { nextCursor: response.value.data['@odata.nextLink'] }
      : {}),
  });
}

/**
 * Fetches a single Outlook message with full body and optional attachment metadata.
 * Strictly read-only: never changes the message's isRead state.
 */
export async function getMailMessage(
  messageId: string,
  options: GetMailMessageOptions = {},
): Promise<Result<MailMessageFull>> {
  const trimmedId = messageId.trim();
  if (!trimmedId) {
    return err(createError(ErrorCode.INVALID_INPUT, 'messageId cannot be empty', { retryable: false }));
  }

  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const params = new URLSearchParams({ '$select': FULL_SELECT_FIELDS });
  const response = await httpRequest<RawGraphMessage>(
    `${GRAPH_MAIL_API.message(trimmedId)}?${params.toString()}`,
    {
      method: 'GET',
      headers: getGraphHeaders(tokenResult.value),
    },
  );

  if (!response.ok) return response;

  const message = parseMessageFull(response.value.data, options.rawHtml === true);

  if (message.hasAttachments && options.includeAttachments !== false) {
    const attParams = new URLSearchParams({
      '$select': 'id,name,contentType,size,isInline',
      '$top': '50',
    });
    const attRes = await httpRequest<{ value?: RawGraphAttachment[] }>(
      `${GRAPH_MAIL_API.attachments(trimmedId)}?${attParams.toString()}`,
      {
        method: 'GET',
        headers: getGraphHeaders(tokenResult.value),
      },
    );
    if (attRes.ok && Array.isArray(attRes.value.data.value)) {
      message.attachments = attRes.value.data.value.map(a => ({
        id: a.id ?? '',
        name: a.name ?? '(unnamed)',
        contentType: a.contentType,
        size: a.size,
        isInline: a.isInline,
      }));
    }
  }

  return ok(message);
}

/**
 * Fetches all messages belonging to an Outlook conversation thread, sorted chronologically.
 */
export async function getMailThread(
  conversationId: string,
  options: GetMailThreadOptions = {},
): Promise<Result<GetMailThreadResult>> {
  const trimmedId = conversationId.trim();
  if (!trimmedId) {
    return err(createError(ErrorCode.INVALID_INPUT, 'conversationId cannot be empty', { retryable: false }));
  }

  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const limit = Math.min(Math.max(1, options.limit ?? DEFAULT_MAIL_LIMIT), MAX_MAIL_LIMIT);
  const escapedId = escapeODataString(trimmedId);

  // Graph Mail rejects combining `conversationId eq` with `$orderby=receivedDateTime`,
  // so we sort client-side after fetching.
  const params = new URLSearchParams({
    '$filter': `conversationId eq '${escapedId}'`,
    '$top': String(limit),
    '$select': FULL_SELECT_FIELDS,
  });

  const response = await httpRequest<{ value?: RawGraphMessage[] }>(
    `${GRAPH_MAIL_API.messages}?${params.toString()}`,
    {
      method: 'GET',
      headers: getGraphHeaders(tokenResult.value),
    },
  );

  if (!response.ok) return response;

  const rawHtml = options.rawHtml === true;
  const order = options.order ?? 'asc';
  const messages = (Array.isArray(response.value.data.value) ? response.value.data.value : [])
    .map(m => parseMessageFull(m, rawHtml))
    .sort((a, b) => {
      const ta = a.receivedDateTime ? new Date(a.receivedDateTime).getTime() : 0;
      const tb = b.receivedDateTime ? new Date(b.receivedDateTime).getTime() : 0;
      return order === 'desc' ? tb - ta : ta - tb;
    });

  return ok({
    conversationId: trimmedId,
    count: messages.length,
    messages,
  });
}

/**
 * Marks one or more Outlook messages as read or unread.
 */
export async function markMailRead(
  messageIds: string[],
  isRead: boolean = true,
): Promise<Result<MarkMailReadResult>> {
  const uniqueIds = [...new Set(messageIds.map(id => id.trim()).filter(Boolean))];
  if (uniqueIds.length === 0) {
    return err(createError(ErrorCode.INVALID_INPUT, 'At least one messageId is required', { retryable: false }));
  }
  if (uniqueIds.length > MAX_MARK_READ_BATCH) {
    return err(createError(
      ErrorCode.INVALID_INPUT,
      `Too many message IDs (${uniqueIds.length}). Maximum per call is ${MAX_MARK_READ_BATCH}.`,
      { retryable: false },
    ));
  }

  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const updated: Array<{ id: string; isRead: boolean }> = [];
  const failed: Array<{ id: string; error: string }> = [];
  let firstAuthError: Result<never> | null = null;

  for (const id of uniqueIds) {
    const response = await httpRequest<{ id?: string; isRead?: boolean }>(
      GRAPH_MAIL_API.message(id),
      {
        method: 'PATCH',
        headers: getGraphHeaders(tokenResult.value),
        body: JSON.stringify({ isRead }),
      },
    );

    if (response.ok) {
      updated.push({ id, isRead: response.value.data.isRead ?? isRead });
    } else {
      if (
        !firstAuthError
        && (response.error.code === ErrorCode.AUTH_EXPIRED || response.error.code === ErrorCode.AUTH_REQUIRED)
      ) {
        firstAuthError = response;
      }
      failed.push({ id, error: response.error.message });
    }
  }

  // If every item failed due to an auth error, return it directly so the server's
  // auto-login middleware can refresh and retry once.
  if (updated.length === 0 && firstAuthError) {
    return firstAuthError;
  }

  return ok({
    isRead,
    updatedCount: updated.length,
    failedCount: failed.length,
    updated,
    failed,
  });
}
