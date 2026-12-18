/**
 * Unit tests for Microsoft Graph Mail API client.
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

import {
  listMailFolders,
  listMailMessages,
  getMailMessage,
  getMailThread,
  markMailRead,
  resolveMailFolder,
  isValidGraphCursor,
} from './graph-mail-api.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';

describe('resolveMailFolder', () => {
  it('maps well-known aliases and returns null for all/empty', () => {
    expect(resolveMailFolder()).toBeNull();
    expect(resolveMailFolder('')).toBeNull();
    expect(resolveMailFolder('all')).toBeNull();
    expect(resolveMailFolder('ALL')).toBeNull();
    expect(resolveMailFolder('Inbox')).toBe('inbox');
    expect(resolveMailFolder('Sent Items')).toBe('sentitems');
    expect(resolveMailFolder('sent')).toBe('sentitems');
    expect(resolveMailFolder('archive')).toBe('archive');
    expect(resolveMailFolder('Trash')).toBe('deleteditems');
    expect(resolveMailFolder('AAMkCustomFolderId==')).toBe('AAMkCustomFolderId==');
  });
});

describe('isValidGraphCursor', () => {
  it('accepts only https Microsoft Graph /me/ URLs', () => {
    expect(isValidGraphCursor('https://graph.microsoft.com/v1.0/me/messages?$skip=25')).toBe(true);
    expect(isValidGraphCursor('https://graph.microsoft.com/beta/me/mailFolders/inbox/messages?$skip=10')).toBe(true);
    expect(isValidGraphCursor('https://evil.example/v1.0/me/messages')).toBe(false);
    expect(isValidGraphCursor('http://graph.microsoft.com/v1.0/me/messages')).toBe(false);
    expect(isValidGraphCursor('https://graph.microsoft.com/v1.0/users/other/messages')).toBe(false);
    expect(isValidGraphCursor('not-a-url')).toBe(false);
  });
});

describe('graph-mail-api', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    mocks.requireGraphTokenAsync.mockResolvedValue(ok('mock-graph-token'));
  });

  it('lists mail folders with counts', async () => {
    mocks.httpRequest.mockResolvedValue(ok({
      status: 200,
      headers: new Headers(),
      data: {
        value: [
          { id: 'f1', displayName: 'Inbox', childFolderCount: 0, unreadItemCount: 3, totalItemCount: 42 },
          { id: 'f2', displayName: 'Sent Items', childFolderCount: 0, unreadItemCount: 0, totalItemCount: 15 },
        ],
      },
    }));

    const result = await listMailFolders({ limit: 10 });
    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.count).toBe(2);
      expect(result.value.folders[0]).toMatchObject({
        id: 'f1',
        displayName: 'Inbox',
        unreadItemCount: 3,
        totalItemCount: 42,
      });
    }
    const calledUrl = mocks.httpRequest.mock.calls[0][0] as string;
    expect(calledUrl).toContain('https://graph.microsoft.com/v1.0/me/mailFolders?');
    expect(calledUrl).toContain('%24top=10');
  });

  it('lists messages with folder, since, unreadOnly, and from filters ordered for Graph', async () => {
    mocks.httpRequest.mockResolvedValue(ok({
      status: 200,
      headers: new Headers(),
      data: {
        value: [
          {
            id: 'm1',
            internetMessageId: '<abc@tui.se>',
            conversationId: 'conv-1',
            subject: 'Rollout update',
            from: { emailAddress: { name: 'Alice', address: 'alice@tui.se' } },
            toRecipients: [{ emailAddress: { name: 'Goran', address: 'goran@tui.se' } }],
            receivedDateTime: '2026-11-26T07:00:00Z',
            isRead: false,
            hasAttachments: false,
            webLink: 'https://outlook.office365.com/owa/?ItemID=m1',
            bodyPreview: 'Hello Goran',
          },
        ],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$skip=25',
      },
    }));

    const result = await listMailMessages({
      folder: 'Inbox',
      since: '2026-11-25T10:00:00+01:00',
      unreadOnly: true,
      from: "o'brien@tui.se",
      limit: 10,
    });

    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.folder).toBe('inbox');
      expect(result.value.count).toBe(1);
      expect(result.value.nextCursor).toContain('$skip=25');
      expect(result.value.messages[0]).toMatchObject({
        id: 'm1',
        internetMessageId: '<abc@tui.se>',
        subject: 'Rollout update',
        isRead: false,
      });
    }

    const calledUrl = new URL(mocks.httpRequest.mock.calls[0][0] as string);
    expect(calledUrl.pathname).toBe('/v1.0/me/mailFolders/inbox/messages');
    expect(calledUrl.searchParams.get('$orderby')).toBe('receivedDateTime desc');
    expect(calledUrl.searchParams.get('$filter')).toBe(
      "receivedDateTime ge 2026-11-25T09:00:00.000Z and isRead eq false and from/emailAddress/address eq 'o''brien@tui.se'",
    );
  });

  it('prepends receivedDateTime bound when filtering without since to avoid InefficientFilter', async () => {
    mocks.httpRequest.mockResolvedValue(ok({
      status: 200,
      headers: new Headers(),
      data: { value: [] },
    }));

    await listMailMessages({ folder: 'all', unreadOnly: true });

    const calledUrl = new URL(mocks.httpRequest.mock.calls[0][0] as string);
    expect(calledUrl.pathname).toBe('/v1.0/me/messages');
    expect(calledUrl.searchParams.get('$filter')).toBe(
      'receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false',
    );
  });

  it('rejects untrusted pagination cursors and invalid since timestamps', async () => {
    const badCursor = await listMailMessages({ cursor: 'https://evil.test/v1.0/me/messages' });
    expect(badCursor.ok).toBe(false);
    if (!badCursor.ok) expect(badCursor.error.code).toBe(ErrorCode.INVALID_INPUT);

    const badSince = await listMailMessages({ since: 'not-a-date' });
    expect(badSince.ok).toBe(false);
    if (!badSince.ok) expect(badSince.error.code).toBe(ErrorCode.INVALID_INPUT);
    expect(mocks.httpRequest).not.toHaveBeenCalled();
  });

  it('reads a full HTML email cleanly without leaking style tags and fetches attachment metadata', async () => {
    mocks.httpRequest
      .mockResolvedValueOnce(ok({
        status: 200,
        headers: new Headers(),
        data: {
          id: 'm2',
          subject: 'Spec',
          isRead: false,
          hasAttachments: true,
          body: {
            contentType: 'html',
            content: '<html><head><style>body { color: red; }</style></head><body><!-- secret --><p>Hi Goran,</p><p>Please review.</p></body></html>',
          },
        },
      }))
      .mockResolvedValueOnce(ok({
        status: 200,
        headers: new Headers(),
        data: {
          value: [
            { id: 'att-1', name: 'spec.pdf', contentType: 'application/pdf', size: 1234, isInline: false },
          ],
        },
      }));

    const result = await getMailMessage('m2');
    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.bodyContentType).toBe('text');
      expect(result.value.body).toBe('Hi Goran,\n\nPlease review.');
      expect(result.value.body).not.toContain('color: red');
      expect(result.value.body).not.toContain('secret');
      expect(result.value.attachments).toEqual([
        { id: 'att-1', name: 'spec.pdf', contentType: 'application/pdf', size: 1234, isInline: false },
      ]);
    }
  });

  it('fetches and sorts a conversation thread chronologically', async () => {
    mocks.httpRequest.mockResolvedValue(ok({
      status: 200,
      headers: new Headers(),
      data: {
        value: [
          { id: 'm-later', receivedDateTime: '2026-11-26T08:00:00Z', subject: 'Re: Hi', body: { contentType: 'text', content: 'Second' } },
          { id: 'm-first', receivedDateTime: '2026-11-25T08:00:00Z', subject: 'Hi', body: { contentType: 'text', content: 'First' } },
        ],
      },
    }));

    const result = await getMailThread('conv-123');
    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.messages.map(m => m.id)).toEqual(['m-first', 'm-later']);
    }
    const calledUrl = new URL(mocks.httpRequest.mock.calls[0][0] as string);
    expect(calledUrl.searchParams.get('$orderby')).toBeNull();
    expect(calledUrl.searchParams.get('$filter')).toBe("conversationId eq 'conv-123'");
  });

  it('marks messages read/unread and reports partial failures transparently', async () => {
    mocks.httpRequest
      .mockResolvedValueOnce(ok({ status: 200, headers: new Headers(), data: { id: 'm1', isRead: true } }))
      .mockResolvedValueOnce(err(createError(ErrorCode.NOT_FOUND, 'HTTP 404: Not Found')));

    const result = await markMailRead(['m1', 'm1', 'm2'], true);
    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.updatedCount).toBe(1);
      expect(result.value.failedCount).toBe(1);
      expect(result.value.updated).toEqual([{ id: 'm1', isRead: true }]);
      expect(result.value.failed[0].id).toBe('m2');
    }
    expect(mocks.httpRequest).toHaveBeenCalledTimes(2);
  });

  it('propagates AUTH_EXPIRED from markMailRead when all calls fail with auth error', async () => {
    const authErr = createError(ErrorCode.AUTH_EXPIRED, 'HTTP 401: Unauthorized');
    mocks.httpRequest.mockResolvedValueOnce(err(authErr));

    const result = await markMailRead(['m1'], false);
    expect(result).toEqual(err(authErr));
  });
});
