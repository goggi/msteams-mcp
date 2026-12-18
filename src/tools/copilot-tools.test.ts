import { describe, expect, it, vi } from 'vitest';

const mocks = vi.hoisted(() => ({
  refresh: vi.fn(),
  send: vi.fn(),
  read: vi.fn(() => null),
}));
vi.mock('../copilot/auth.js', () => ({ loginCopilot: vi.fn(), refreshCopilotHeadless: mocks.refresh }));
vi.mock('../copilot/client.js', () => ({ sendCopilotChat: mocks.send, CopilotClientError: class extends Error {}, COPILOT_THINK_DEEPER_TIMEOUT_MS: 300_000 }));
vi.mock('../copilot/session.js', () => ({ readCopilotSession: mocks.read }));

import { copilotChatTool, CopilotChatInputSchema } from './copilot-tools.js';

describe('Copilot chat refresh routing', () => {
  it('refreshes a missing cache once and sends with the refreshed session', async () => {
    const session = { endpoint: 'wss://example', token: 'secret', expiresAt: Date.now() + 1000, audience: 'audience', identity: {} };
    mocks.refresh.mockResolvedValueOnce(session);
    mocks.send.mockResolvedValueOnce({ text: 'answer', correlationId: 'safe-id' });
    const result = await copilotChatTool.handler({ prompt: 'hello', mode: 'auto' }, {} as never);
    expect(result).toEqual({ success: true, data: { text: 'answer', correlationId: 'safe-id', mode: 'auto' } });
    expect(mocks.refresh).toHaveBeenCalledTimes(1);
    expect(mocks.send).toHaveBeenCalledWith('hello', session, 120_000, { mode: 'auto' });
  });

  it('uses the extended timeout for think deeper mode', async () => {
    const session = { endpoint: 'wss://example', token: 'secret', expiresAt: Date.now() + 1000, audience: 'audience', identity: {} };
    mocks.refresh.mockResolvedValueOnce(session);
    mocks.send.mockResolvedValueOnce({ text: 'deeper answer', correlationId: 'deep-id' });
    const result = await copilotChatTool.handler({ prompt: 'hello', mode: 'think_deeper' }, {} as never);
    expect(result).toEqual({ success: true, data: { text: 'deeper answer', correlationId: 'deep-id', mode: 'think_deeper' } });
    expect(mocks.send).toHaveBeenCalledWith('hello', session, 300_000, { mode: 'think_deeper' });
  });

  it('streams deltas as progress with a running character count when the client asked for progress', async () => {
    const session = { endpoint: 'wss://example', token: 'secret', expiresAt: Date.now() + 1000, audience: 'audience', identity: {} };
    mocks.refresh.mockResolvedValueOnce(session);
    mocks.send.mockImplementationOnce(async (_prompt: string, _session: unknown, _timeout: number, options: { onDelta?: (delta: string) => void }) => {
      options.onDelta?.('Rain');
      options.onDelta?.(' forms');
      return { text: 'Rain forms', correlationId: 'stream-id' };
    });
    const reportProgress = vi.fn();
    const result = await copilotChatTool.handler({ prompt: 'hello', mode: 'quick_response' }, { reportProgress } as never);
    expect(result).toEqual({ success: true, data: { text: 'Rain forms', correlationId: 'stream-id', mode: 'quick_response' } });
    expect(reportProgress.mock.calls).toEqual([[4, 'Rain'], [10, ' forms']]);
  });

  it('continues a conversation and returns its ID', async () => {
    const session = { endpoint: 'wss://example', token: 'secret', expiresAt: Date.now() + 1000, audience: 'audience', identity: {} };
    const conversationId = 'a5bfa337-c200-46cf-89e6-f153ce4e0013';
    mocks.refresh.mockResolvedValueOnce(session);
    mocks.send.mockResolvedValueOnce({ text: 'PELICAN-47', correlationId: 'turn-2', conversationId });
    const input = CopilotChatInputSchema.parse({ prompt: 'What was the code word?', mode: 'quick_response', conversationId });
    const result = await copilotChatTool.handler(input, {} as never);
    expect(result).toEqual({ success: true, data: { text: 'PELICAN-47', conversationId, correlationId: 'turn-2', mode: 'quick_response' } });
    expect(mocks.send).toHaveBeenCalledWith('What was the code word?', session, 120_000, { mode: 'quick_response', conversationId });
  });

  it('rejects a conversation ID that did not come from Copilot', () => {
    expect(CopilotChatInputSchema.safeParse({ prompt: 'hi', conversationId: 'not-a-conversation' }).success).toBe(false);
  });

  it('defaults and validates the response mode', () => {
    expect(CopilotChatInputSchema.parse({ prompt: 'hi' }).mode).toBe('think_deeper');
    expect(CopilotChatInputSchema.safeParse({ prompt: 'hi', mode: 'fast' }).success).toBe(false);
  });
});
