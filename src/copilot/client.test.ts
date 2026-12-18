import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { describe, expect, it } from 'vitest';
import { CHROME_USER_AGENT } from '../utils/api-config.js';
import { CopilotClientError, sendCopilotChat } from './client.js';

const session = {
  endpoint: 'wss://substrate.office.com/m365Copilot/Chathub/123e4567-e89b-12d3-a456-426614174000@123e4567-e89b-12d3-a456-426614174001',
  token: 'token', expiresAt: Date.now() + 60_000, audience: 'https://substrate.office.com/sydney' as const,
  identity: { source: 'officeweb', product: 'officeweb', agentHost: 'officeweb', licenseType: 'Copilot', isEdu: false, agent: 'default', scenario: 'chat' },
  capturedAt: Date.now(),
};

describe('Copilot client deadline', () => {
  it('uses one deadline across socket open and response', async () => {
    const original = (globalThis as unknown as { WebSocket?: unknown }).WebSocket;
    class DelayedSocket {
      readyState = 0;
      private listeners = new Map<string, (event: { data?: unknown }) => void>();
      constructor(_url: string) { setTimeout(() => { this.readyState = 1; this.listeners.get('open')?.({}); }, 25); }
      addEventListener(type: string, listener: (event: { data?: unknown }) => void) { this.listeners.set(type, listener); }
      removeEventListener(type: string) { this.listeners.delete(type); }
      send(_data: string) { /* no response: remaining deadline must expire */ }
      close() { this.readyState = 3; }
    }
    (globalThis as unknown as { WebSocket: unknown }).WebSocket = DelayedSocket;
    try {
      const started = Date.now();
      await expect(sendCopilotChat('hello', session, 40)).rejects.toBeInstanceOf(CopilotClientError);
      expect(Date.now() - started).toBeLessThan(100);
    } finally {
      (globalThis as unknown as { WebSocket?: unknown }).WebSocket = original;
    }
  });

  it('sends the Chrome user-agent on the real WebSocket upgrade handshake', async () => {
    let receivedUserAgent: string | undefined;
    const server = http.createServer();
    server.on('upgrade', (req, socket) => {
      receivedUserAgent = req.headers['user-agent'];
      socket.destroy();
    });
    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve));
    const { port } = server.address() as AddressInfo;
    try {
      await expect(
        sendCopilotChat('hello', { ...session, endpoint: `ws://127.0.0.1:${port}/m365Copilot/Chathub/test` }, 2000),
      ).rejects.toBeInstanceOf(CopilotClientError);
      expect(receivedUserAgent).toBe(CHROME_USER_AGENT);
      expect(receivedUserAgent).not.toBe('node');
    } finally {
      await new Promise<void>(resolve => server.close(() => resolve()));
    }
  });
});
