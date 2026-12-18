import { describe, expect, it } from 'vitest';
import { buildCopilotRequest, collectCopilotResponse, CopilotFrameParser, CopilotStreamAssembler, RECORD_SEPARATOR } from './protocol.js';
import type { CopilotIdentity } from './session.js';

const identity: CopilotIdentity = {
  source: 'officeweb', product: 'officeweb', agentHost: 'officeweb', licenseType: 'Copilot',
  isEdu: false, agent: 'default', scenario: 'chat',
};

describe('Copilot protocol', () => {
  it('builds the verified frame with fresh correlation IDs', () => {
    const first = buildCopilotRequest('hello', identity);
    const second = buildCopilotRequest('hello', identity);
    expect(first.payload.endsWith(RECORD_SEPARATOR)).toBe(true);
    expect(first.payload).not.toContain('access_token');
    expect(first.correlation.requestId).not.toBe(second.correlation.requestId);
    const body = JSON.parse(first.payload.slice(0, -1));
    expect(body).toMatchObject({ type: 4, invocationId: '0', target: 'chat' });
    expect(body.arguments[0].message.text).toBe('hello');
    expect(body.arguments[0].clientCorrelationId).toBe(first.correlation.requestId);
  });

  it('selects the response tone for each mode', () => {
    const auto = buildCopilotRequest('hello', identity, { mode: 'auto' });
    const fallback = buildCopilotRequest('hello', identity);
    const quick = buildCopilotRequest('hello', identity, { mode: 'quick_response' });
    const deeper = buildCopilotRequest('hello', identity, { mode: 'think_deeper' });

    expect(JSON.parse(auto.payload.slice(0, -1)).arguments[0].tone).toBe('Magic');
    expect(auto.mode).toBe('auto');
    expect(fallback.mode).toBe('think_deeper');
    expect(JSON.parse(fallback.payload.slice(0, -1)).arguments[0].tone).toBe('Reasoning');
    expect(JSON.parse(quick.payload.slice(0, -1)).arguments[0].tone).toBe('Chat');
    expect(JSON.parse(deeper.payload.slice(0, -1)).arguments[0].tone).toBe('Reasoning');
    expect(() => buildCopilotRequest('hello', identity, { mode: 'fast' } as never)).toThrow('Unsupported Copilot mode');
  });

  it('starts a new conversation by default and continues a given one', () => {
    const fresh = buildCopilotRequest('hello', identity);
    const freshArgs = JSON.parse(fresh.payload.slice(0, -1)).arguments[0];
    expect(freshArgs.isStartOfSession).toBe(true);
    expect(freshArgs.conversationId).toBeUndefined();

    const conversationId = fresh.correlation.conversationId;
    const next = buildCopilotRequest('again', identity, { conversationId });
    const nextArgs = JSON.parse(next.payload.slice(0, -1)).arguments[0];
    expect(next.correlation.conversationId).toBe(conversationId);
    expect(next.correlation.sessionId).not.toBe(fresh.correlation.sessionId);
    expect(nextArgs.isStartOfSession).toBe(false);
    expect(nextArgs.conversationId).toBe(conversationId);
    expect(() => buildCopilotRequest('x', identity, { conversationId: 'abc&access_token=1' })).toThrow('Invalid Copilot conversation ID');
  });

  it('parses fragmented and multiple RS frames', () => {
    const parser = new CopilotFrameParser();
    expect(parser.push('{"type":1')).toEqual([]);
    expect(parser.push('}' + RECORD_SEPARATOR + '{"type":6}' + RECORD_SEPARATOR)).toEqual([{ type: 1 }, { type: 6 }]);
  });

  it('waits for handshake, final item, and completion', async () => {
    const listeners = new Map<string, (event: { data?: unknown }) => void>();
    const sent: string[] = [];
    const socket = {
      readyState: 1, send: (value: string) => sent.push(value), close: () => undefined,
      addEventListener: (type: string, listener: (event: { data?: unknown }) => void) => listeners.set(type, listener),
      removeEventListener: (type: string) => listeners.delete(type),
    };
    const request = buildCopilotRequest('hello', identity);
    const resultPromise = collectCopilotResponse(socket, request, 500);
    listeners.get('message')?.({ data: '{}' + RECORD_SEPARATOR });
    listeners.get('message')?.({ data: JSON.stringify({ type: 2, item: { result: { value: 'Success' }, messages: [{ author: 'bot', text: 'world' }] } }) + RECORD_SEPARATOR });
    listeners.get('message')?.({ data: JSON.stringify({ type: 3 }) + RECORD_SEPARATOR });
    await expect(resultPromise).resolves.toEqual({ text: 'world', correlationId: request.correlation.requestId, conversationId: request.correlation.conversationId });
    expect(sent).toHaveLength(2);
    expect(JSON.parse(sent[0].slice(0, -1))).toEqual({ protocol: 'json', version: 1 });
  });

  it('fails safely on backend errors, timeout, and early close', async () => {
    const request = buildCopilotRequest('hello', identity);
    const makeSocket = () => {
      const listeners = new Map<string, (event: { data?: unknown }) => void>();
      return {
        readyState: 1, send: () => undefined, close: () => undefined,
        addEventListener: (type: string, listener: (event: { data?: unknown }) => void) => listeners.set(type, listener),
        removeEventListener: (type: string) => listeners.delete(type), listeners,
      };
    };
    const backend = makeSocket();
    const backendResult = collectCopilotResponse(backend, request, 100);
    backend.listeners.get('message')?.({ data: '{}' + RECORD_SEPARATOR });
    backend.listeners.get('message')?.({ data: JSON.stringify({ type: 7 }) + RECORD_SEPARATOR });
    await expect(backendResult).rejects.toThrow('backend');

    const timeout = makeSocket();
    await expect(collectCopilotResponse(timeout, request, 5)).rejects.toThrow('timed out');

    const closed = makeSocket();
    const closeResult = collectCopilotResponse(closed, request, 100);
    closed.listeners.get('close')?.({});
    await expect(closeResult).rejects.toThrow('closed');
  });

  // Frame shapes as captured from a live reply on 2026-12-18 (content replaced).
  const MESSAGE_ID = '9df6600f-1e23-4510-bfcd-0737fd9b601d';
  const open = (text: string) => ({
    cursor: { j: `$['${MESSAGE_ID}'].adaptiveCards[0].body[0].text`, p: -1 },
    messages: [{ text, author: 'bot', messageId: MESSAGE_ID, adaptiveCards: [{ type: 'AdaptiveCard', body: [{ type: 'TextBlock', text }] }] }],
    streamingMode: 'Full',
  });
  const delta = (text: string) => ({ writeAtCursor: text, streamingMode: 'Delta' });
  const snapshot = (text: string) => ({ messages: [{ text, author: 'bot', messageId: MESSAGE_ID }], streamingMode: 'Full', isLastUpdate: true });

  it('assembles opening text, cursor deltas, and a matching snapshot', () => {
    const assembler = new CopilotStreamAssembler();
    const out = [
      assembler.push({ throttling: { maxNumUserMessagesInConversation: 600 } }),
      assembler.push(open('Rain')),
      assembler.push(delta(' forms')),
      assembler.push(delta('.')),
      assembler.push(snapshot('Rain forms.')),
    ];
    expect(out).toEqual(['', 'Rain', ' forms', '.', '']);
    expect(assembler.isDiverged).toBe(false);
  });

  it('reports a snapshot that only extends the streamed text', () => {
    const assembler = new CopilotStreamAssembler();
    assembler.push(open('Rain'));
    expect(assembler.push(snapshot('Rain forms.'))).toBe(' forms.');
  });

  it('stops streaming when a snapshot rewrites text already streamed', () => {
    const assembler = new CopilotStreamAssembler();
    assembler.push(open('Rain'));
    assembler.push(delta(' forms'));
    expect(assembler.push(snapshot('Sorry, I cannot help with that.'))).toBe('');
    expect(assembler.isDiverged).toBe(true);
    expect(assembler.push(delta(' more'))).toBe('');
  });

  it('ignores user and non-chat messages and unverified cursor positions', () => {
    const assembler = new CopilotStreamAssembler();
    expect(assembler.push({ messages: [{ text: 'prompt', author: 'user', messageId: 'u1' }] })).toBe('');
    expect(assembler.push({ messages: [{ text: 'searching', author: 'bot', messageId: 'p1', messageType: 'InternalSearchQuery' }] })).toBe('');
    assembler.push(open('Rain'));
    expect(assembler.push({ cursor: { j: `$['${MESSAGE_ID}'].adaptiveCards[0].body[0].text`, p: 2 } })).toBe('');
    expect(assembler.push(delta(' forms'))).toBe('');
  });

  it('streams update frames to the listener and still resolves the final text', async () => {
    const listeners = new Map<string, (event: { data?: unknown }) => void>();
    const socket = {
      readyState: 1, send: () => undefined, close: () => undefined,
      addEventListener: (type: string, listener: (event: { data?: unknown }) => void) => listeners.set(type, listener),
      removeEventListener: (type: string) => listeners.delete(type),
    };
    const request = buildCopilotRequest('hello', identity);
    const deltas: string[] = [];
    let calls = 0;
    const resultPromise = collectCopilotResponse(socket, request, 500, text => {
      deltas.push(text);
      calls += 1;
      if (calls === 1) throw new Error('listener bug must not abort the request');
    });
    const send = (value: unknown) => listeners.get('message')?.({ data: JSON.stringify(value) + RECORD_SEPARATOR });
    listeners.get('message')?.({ data: '{}' + RECORD_SEPARATOR });
    send({ type: 1, target: 'update', arguments: [open('Rain')] });
    send({ type: 1, target: 'update', arguments: [delta(' forms')] });
    send({ type: 1, target: 'update', arguments: [snapshot('Rain forms')] });
    send({ type: 2, invocationId: '0', item: { result: { value: 'Success' }, messages: [{ author: 'user', text: 'hello' }, { author: 'bot', text: 'Rain forms' }] } });
    send({ type: 3, invocationId: '0' });
    await expect(resultPromise).resolves.toMatchObject({ text: 'Rain forms' });
    expect(deltas).toEqual(['Rain', ' forms']);
  });

  it('reports the finished text on isLastUpdate, before the turn completes', async () => {
    const listeners = new Map<string, (event: { data?: unknown }) => void>();
    const socket = {
      readyState: 1, send: () => undefined, close: () => undefined,
      addEventListener: (type: string, listener: (event: { data?: unknown }) => void) => listeners.set(type, listener),
      removeEventListener: (type: string) => listeners.delete(type),
    };
    const request = buildCopilotRequest('hello', identity);
    const completed: Array<[string, string]> = [];
    const resultPromise = collectCopilotResponse(socket, request, 500, undefined, (text, id) => completed.push([text, id]));
    const send = (value: unknown) => listeners.get('message')?.({ data: JSON.stringify(value) + RECORD_SEPARATOR });
    listeners.get('message')?.({ data: '{}' + RECORD_SEPARATOR });
    send({ type: 1, target: 'update', arguments: [open('Rain')] });
    send({ type: 1, target: 'update', arguments: [delta(' forms')] });
    expect(completed).toEqual([]);
    send({ type: 1, target: 'update', arguments: [snapshot('Rain forms')] });
    send({ type: 1, target: 'update', arguments: [{ ...snapshot('Rain forms'), isLastUpdate: undefined }] });
    expect(completed).toEqual([['Rain forms', request.correlation.conversationId]]);
    send({ type: 2, invocationId: '0', item: { result: { value: 'Success' }, messages: [{ author: 'bot', text: 'Rain forms' }] } });
    send({ type: 3, invocationId: '0' });
    await expect(resultPromise).resolves.toMatchObject({ text: 'Rain forms' });
  });

  it('fails with a throttle error when Copilot rate-limits the user', async () => {
    const listeners = new Map<string, (event: { data?: unknown }) => void>();
    const socket = {
      readyState: 1, send: () => undefined, close: () => undefined,
      addEventListener: (type: string, listener: (event: { data?: unknown }) => void) => listeners.set(type, listener),
      removeEventListener: (type: string) => listeners.delete(type),
    };
    const request = buildCopilotRequest('hello', identity);
    const resultPromise = collectCopilotResponse(socket, request, 500);
    listeners.get('message')?.({ data: '{}' + RECORD_SEPARATOR });
    listeners.get('message')?.({ data: JSON.stringify({ type: 2, invocationId: '0', item: { result: { value: 'Throttled', errorCode: 'PerUserThrottled' }, messages: [{ author: 'bot', text: 'We are temporarily unable to respond.' }] } }) + RECORD_SEPARATOR });
    await expect(resultPromise).rejects.toThrow('throttled');
  });
});
