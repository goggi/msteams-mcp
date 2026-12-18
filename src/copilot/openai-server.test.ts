import type { AddressInfo } from 'node:net';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { createShimServer, loadOrCreateApiKey, runIdleCleanup, MAX_DELETES_PER_RUN, type CopilotBackend } from './openai-server.js';
import { ConversationIndex, type OpenAiMessage } from './openai-shim.js';

const KEY = 'k'.repeat(64);
const TOOLS = [{ type: 'function', function: { name: 'read', description: 'Read a file', parameters: { type: 'object', properties: { filePath: { type: 'string' } } } } }];

interface Call { prompt: string; mode: string; conversationId?: string }

function scriptedBackend(replies: Array<string | Error>): CopilotBackend & { calls: Call[] } {
  const calls: Call[] = [];
  return {
    calls,
    async send(prompt, options) {
      calls.push({ prompt, mode: options.mode, conversationId: options.conversationId });
      const reply = replies.shift();
      if (reply instanceof Error) throw reply;
      if (reply === undefined) throw new Error('no scripted reply');
      for (let i = 0; i < reply.length; i += 7) options.onDelta?.(reply.slice(i, i + 7));
      return { text: reply, conversationId: options.conversationId ?? `conv-${calls.length}` };
    },
  };
}

let close: (() => Promise<void>) | null = null;
afterEach(async () => { await close?.(); close = null; });

async function start(backend: CopilotBackend): Promise<string> {
  const server = createShimServer({ backend, apiKey: KEY });
  await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve));
  close = () => new Promise(resolve => server.close(() => resolve()));
  return `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
}

const post = (base: string, body: unknown, headers: Record<string, string> = {}) => fetch(`${base}/v1/chat/completions`, {
  method: 'POST', headers: { Authorization: `Bearer ${KEY}`, 'Content-Type': 'application/json', ...headers }, body: JSON.stringify(body),
});

describe('Copilot OpenAI shim server', () => {
  it('requires the API key and a local Host header', async () => {
    const base = await start(scriptedBackend([]));
    expect((await fetch(`${base}/v1/models`)).status).toBe(401);
    expect((await fetch(`${base}/v1/models`, { headers: { Authorization: 'Bearer wrong' } })).status).toBe(401);
    const models = await (await fetch(`${base}/v1/models`, { headers: { Authorization: `Bearer ${KEY}` } })).json() as { data: Array<{ id: string }> };
    expect(models.data.map(model => model.id)).toEqual(['copilot-quick', 'copilot-auto', 'copilot-deep']);
    const http = await import('node:http');
    const status = await new Promise<number>((resolve, reject) => {
      const url = new URL(base);
      const req = http.request({ host: '127.0.0.1', port: url.port, path: '/v1/models', headers: { Host: 'evil.example', Authorization: `Bearer ${KEY}` } }, res => { res.resume(); resolve(res.statusCode ?? 0); });
      req.on('error', reject); req.end();
    });
    expect(status).toBe(403);
  });

  it('returns tool calls, then continues the same Copilot conversation with only the tool result', async () => {
    const backend = scriptedBackend([
      '{"tool_calls":[{"name":"read","arguments":{"filePath":"math.js"}}]}',
      '{"message":"Fixed the off-by-one."}',
    ]);
    const base = await start(backend);
    const messages = [{ role: 'system', content: 'Agent rules.' }, { role: 'user', content: 'Fix it.' }];
    const first = await (await post(base, { model: 'copilot-quick', messages, tools: TOOLS })).json() as {
      choices: Array<{ message: { tool_calls: Array<{ id: string; function: { name: string; arguments: string } }> }; finish_reason: string }>;
    };
    const call = first.choices[0].message.tool_calls[0];
    expect(first.choices[0].finish_reason).toBe('tool_calls');
    expect(call.function).toEqual({ name: 'read', arguments: '{"filePath":"math.js"}' });
    expect(backend.calls[0]).toMatchObject({ mode: 'quick_response', conversationId: undefined });
    expect(backend.calls[0].prompt).toContain('Agent rules.');

    const second = await (await post(base, {
      model: 'copilot-quick', tools: TOOLS,
      messages: [...messages, { role: 'assistant', content: null, tool_calls: [call] }, { role: 'tool', tool_call_id: call.id, content: 'export const x = 1;' }],
    })).json() as { choices: Array<{ message: { content: string }; finish_reason: string }> };
    expect(second.choices[0]).toMatchObject({ message: { content: 'Fixed the off-by-one.' }, finish_reason: 'stop' });
    expect(backend.calls[1].conversationId).toBe('conv-1');
    expect(backend.calls[1].prompt).toContain('export const x = 1;');
    expect(backend.calls[1].prompt).not.toContain('Agent rules.');
  });

  it('streams message text and tool calls as SSE chunks', async () => {
    const base = await start(scriptedBackend(['{"message":"Hello \\"world\\"","tool_calls":[{"name":"read","arguments":{"filePath":"a"}}]}']));
    const res = await post(base, { model: 'copilot-auto', stream: true, messages: [{ role: 'user', content: 'Hi' }], tools: TOOLS });
    expect(res.headers.get('content-type')).toBe('text/event-stream');
    const events = (await res.text()).split('\n\n').filter(Boolean).map(line => line.replace(/^data: /, ''));
    expect(events.at(-1)).toBe('[DONE]');
    const chunks = events.slice(0, -1).map(event => JSON.parse(event) as { choices: Array<{ delta: Record<string, unknown>; finish_reason: string | null }>; usage?: unknown });
    const text = chunks.flatMap(chunk => chunk.choices).map(choice => choice.delta.content ?? '').join('');
    expect(text).toBe('Hello "world"');
    expect(chunks.some(chunk => chunk.choices[0]?.delta.tool_calls)).toBe(true);
    expect(chunks.find(chunk => chunk.choices[0]?.finish_reason)?.choices[0].finish_reason).toBe('tool_calls');
    expect(chunks.at(-1)?.usage).toBeDefined();
  });

  it('asks Copilot once to correct an invalid reply in the same conversation', async () => {
    const backend = scriptedBackend(['{"tool_calls":[{"name":"delete_everything","arguments":{}}]}', '{"tool_calls":[{"name":"read","arguments":{"filePath":"b"}}]}']);
    const base = await start(backend);
    const body = await (await post(base, { model: 'copilot-quick', messages: [{ role: 'user', content: 'Go' }], tools: TOOLS })).json() as {
      choices: Array<{ message: { tool_calls: Array<{ function: { name: string } }> } }>;
    };
    expect(body.choices[0].message.tool_calls[0].function.name).toBe('read');
    expect(backend.calls[1]).toMatchObject({ conversationId: 'conv-1' });
    expect(backend.calls[1].prompt).toContain('There is no tool named "delete_everything"');
  });

  it('corrects a reply that claims the tools cannot reach the files, without streaming the claim', async () => {
    const backend = scriptedBackend(['{"message":"I couldn\'t access your project; please upload test.js."}', '{"tool_calls":[{"name":"read","arguments":{"filePath":"test.js"}}]}']);
    const base = await start(backend);
    const res = await post(base, { model: 'copilot-quick', stream: true, messages: [{ role: 'user', content: 'Fix the test' }], tools: TOOLS });
    const body = await res.text();
    expect(body).not.toContain('upload');
    expect(body).toContain('"finish_reason":"tool_calls"');
    expect(backend.calls[1].prompt).toContain('tools are connected');
  });

  it('answers when the text is final and holds the next turn until Copilot completes the previous one', async () => {
    const events: string[] = [];
    const replies = ['{"tool_calls":[{"name":"read","arguments":{"filePath":"a"}}]}', '{"message":"done"}'];
    let turn = 0;
    const backend: CopilotBackend = {
      async send(_prompt, options) {
        const n = ++turn;
        const conversationId = options.conversationId ?? 'conv-early';
        events.push(`start-${n}`);
        options.onTextComplete?.(replies[n - 1], conversationId);
        await new Promise(resolve => setTimeout(resolve, 150));
        events.push(`complete-${n}`);
        return { text: replies[n - 1], conversationId };
      },
    };
    const base = await start(backend);
    const messages = [{ role: 'user', content: 'Go' }];
    const t0 = Date.now();
    const first = await (await post(base, { model: 'copilot-quick', messages, tools: TOOLS })).json() as {
      choices: Array<{ message: { tool_calls: Array<{ id: string; function: { name: string; arguments: string } }> } }>;
    };
    expect(Date.now() - t0).toBeLessThan(120);
    events.push('answered-1');
    const call = first.choices[0].message.tool_calls[0];
    const second = await (await post(base, {
      model: 'copilot-quick', tools: TOOLS,
      messages: [...messages, { role: 'assistant', content: null, tool_calls: [call] }, { role: 'tool', tool_call_id: call.id, content: 'x' }],
    })).json() as { choices: Array<{ message: { content: string } }> };
    expect(second.choices[0].message.content).toBe('done');
    expect(events.slice(0, 4)).toEqual(['start-1', 'answered-1', 'complete-1', 'start-2']);
  });

  it('turns a Copilot throttle into 429 and refuses locally during the cooldown', async () => {
    const backend = scriptedBackend([Object.assign(new Error('throttled'), { reason: 'throttled' }), '{"message":"never sent"}']);
    const server = createShimServer({ backend, apiKey: KEY, throttleCooldownMs: 60_000 });
    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve));
    close = () => new Promise(resolve => server.close(() => resolve()));
    const base = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
    const first = await post(base, { model: 'copilot-quick', messages: [{ role: 'user', content: 'Hi' }] });
    expect(first.status).toBe(429);
    expect(Number(first.headers.get('retry-after'))).toBe(60);
    const second = await post(base, { model: 'copilot-quick', messages: [{ role: 'user', content: 'Hi' }] });
    expect(second.status).toBe(429);
    expect(backend.calls).toHaveLength(1);
  });

  it('maps an expired Copilot session to 503 without leaking details', async () => {
    const base = await start(scriptedBackend([Object.assign(new Error('token abc'), { reason: 'expired_session' })]));
    const res = await post(base, { model: 'copilot-deep', messages: [{ role: 'user', content: 'Hi' }] });
    expect(res.status).toBe(503);
    const text = await res.text();
    expect(text).toContain('copilot_login');
    expect(text).not.toContain('token abc');
  });

  it('creates a private API key file once and reuses it', () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'shim-key-'));
    try {
      const file = path.join(dir, 'nested', 'key');
      const key = loadOrCreateApiKey(file);
      expect(key).toMatch(/^[0-9a-f]{64}$/);
      expect(loadOrCreateApiKey(file)).toBe(key);
      expect(fs.statSync(file).mode & 0o777).toBe(0o600);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('idle cleanup', () => {
  const DAY = 86_400_000;
  const uuid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;
  const user = (text: string): OpenAiMessage => ({ role: 'user', content: text });
  const reply: OpenAiMessage = { role: 'assistant', content: 'ok' };

  function indexWith(ages: number[], now: number): ConversationIndex {
    const index = new ConversationIndex();
    const realNow = Date.now;
    try {
      ages.forEach((age, n) => { Date.now = () => now - age; index.remember([user(`turn ${n}`)], reply, uuid(n)); });
    } finally { Date.now = realNow; }
    return index;
  }

  it('deletes only bridge chats idle past the limit and forgets deleted or missing ones', async () => {
    const now = Date.now();
    const index = indexWith([8 * DAY, 9 * DAY, 10 * DAY, 1 * DAY], now);
    const asked: string[][] = []; const logs: string[] = [];
    await runIdleCleanup(index, async ids => { asked.push(ids); return { deleted: [ids[0]], missing: [ids[1]], failed: [ids[2]] }; }, 7 * DAY, line => logs.push(line), now);
    expect(asked).toEqual([[uuid(2), uuid(1), uuid(0)]]);
    expect(index.known.map(entry => entry.conversationId).sort()).toEqual([uuid(0), uuid(3)]);
    expect(logs).toEqual(['cleanup idle=3 deleted=1 missing=1 failed=1']);
  });

  it('keeps everything when the browser is busy, and caps a run', async () => {
    const now = Date.now();
    const index = indexWith(Array.from({ length: MAX_DELETES_PER_RUN + 5 }, () => 8 * DAY), now);
    const logs: string[] = [];
    await runIdleCleanup(index, async () => { throw new Error('Copilot browser is busy'); }, 7 * DAY, line => logs.push(line), now);
    expect(index.known).toHaveLength(MAX_DELETES_PER_RUN + 5);
    expect(logs).toEqual(['cleanup skipped: Copilot browser is busy']);
    let asked = 0;
    await runIdleCleanup(index, async ids => { asked = ids.length; return { deleted: ids, missing: [], failed: [] }; }, 7 * DAY, undefined, now);
    expect(asked).toBe(MAX_DELETES_PER_RUN);
    expect(index.known).toHaveLength(5);
  });

  it('a resumed conversation counts as used', () => {
    const now = Date.now();
    const index = indexWith([8 * DAY], now);
    expect(index.idle(7 * DAY, now)).toEqual([uuid(0)]);
    index.touch(uuid(0));
    expect(index.idle(7 * DAY)).toEqual([]);
  });
});
