import { describe, expect, it, vi } from 'vitest';
import { ErrorCode, createError } from './types/errors.js';

const { refreshTokensViaBrowser } = vi.hoisted(() => ({ refreshTokensViaBrowser: vi.fn() }));
vi.mock('./auth/token-refresh.js', () => ({ refreshTokensViaBrowser }));
vi.mock('./tools/registry.js', () => ({
  getToolDefinitions: () => [],
  invokeTool: vi.fn(async (name: string, args: { prompt?: string }, ctx: { reportProgress?: (progress: number, message?: string) => void }) => {
    if (args.prompt === 'stream') {
      ctx.reportProgress?.(4, 'Rain');
      ctx.reportProgress?.(10, ' forms');
      return { success: true, data: { text: 'Rain forms', streamedToCaller: ctx.reportProgress !== undefined } };
    }
    return name.startsWith('copilot_')
    ? { success: false, error: createError(args.prompt === 'runtime' ? ErrorCode.UNKNOWN : ErrorCode.AUTH_REQUIRED, args.prompt === 'runtime' ? 'Copilot requires Node 22 or newer with native WebSocket support.' : 'raw backend token must not escape') }
    : { success: true, data: {} };
  }),
}));

import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createServer } from './server.js';

describe('Copilot server routing', () => {
  it('does not auto-login Teams or expose the underlying Copilot error', async () => {
    const server = await createServer();
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await server.connect(serverTransport);
    const client = new Client({ name: 'test', version: '1.0.0' }, { capabilities: {} });
    await client.connect(clientTransport);
    const response = await client.callTool({ name: 'copilot_chat', arguments: { prompt: 'hello' } });
    const text = (response.content as Array<{ type: string; text?: string }>).find(item => item.type === 'text')?.text ?? '';
    expect(text).toContain('Copilot authentication is required.');
    expect(text).toContain('copilot_login');
    expect(text).not.toContain('raw backend token');
    expect(refreshTokensViaBrowser).not.toHaveBeenCalled();
    await client.close();
    await server.close();
  });

  it('preserves the allowlisted runtime requirement without leaking details', async () => {
    const server = await createServer();
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await server.connect(serverTransport);
    const client = new Client({ name: 'test', version: '1.0.0' }, { capabilities: {} });
    await client.connect(clientTransport);
    const response = await client.callTool({ name: 'copilot_chat', arguments: { prompt: 'runtime' } });
    const text = (response.content as Array<{ type: string; text?: string }>).find(item => item.type === 'text')?.text ?? '';
    expect(text).toContain('Node 22');
    expect(text).not.toContain('raw backend');
    await client.close();
    await server.close();
  });

  it('forwards tool progress as MCP progress notifications only when the client asks', async () => {
    const server = await createServer();
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await server.connect(serverTransport);
    const client = new Client({ name: 'test', version: '1.0.0' }, { capabilities: {} });
    await client.connect(clientTransport);
    const progress: Array<{ progress: number; message?: string }> = [];
    const streamed = await client.callTool({ name: 'copilot_chat', arguments: { prompt: 'stream' } }, undefined, {
      onprogress: value => { progress.push({ progress: value.progress, message: value.message }); },
    });
    expect(progress).toEqual([{ progress: 4, message: 'Rain' }, { progress: 10, message: ' forms' }]);
    expect((streamed.content as Array<{ text?: string }>)[0].text).toContain('"streamedToCaller": true');
    const plain = await client.callTool({ name: 'copilot_chat', arguments: { prompt: 'stream' } });
    expect((plain.content as Array<{ text?: string }>)[0].text).toContain('"streamedToCaller": false');
    await client.close();
    await server.close();
  });
});
