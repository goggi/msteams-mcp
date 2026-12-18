import { createHash } from 'node:crypto';
import http from 'node:http';
import type { AddressInfo, Socket } from 'node:net';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { CHROME_USER_AGENT } from '../utils/api-config.js';
import { BrowserSocket, browserFetch, closeBrowserTransport } from './request-transport.js';

// These tests launch the installed Chrome against a local server.
const requests: http.IncomingHttpHeaders[] = [];
let server: http.Server;
let origin: string;

/** Echoes one short text frame back over a minimal RFC 6455 handshake. */
function acceptWebSocket(req: http.IncomingMessage, socket: Socket): void {
  requests.push(req.headers);
  const accept = createHash('sha1')
    .update(`${req.headers['sec-websocket-key']}258EAFA5-E914-47DA-95CA-C5AB0DC85B11`)
    .digest('base64');
  socket.write(`HTTP/1.1 101 Switching Protocols\r\nUpgrade: websocket\r\nConnection: Upgrade\r\nSec-WebSocket-Accept: ${accept}\r\n\r\n`);
  socket.on('data', (frame: Buffer) => {
    const opcode = frame[0] & 0x0f;
    if (opcode !== 1) { socket.end(); return; }
    const length = frame[1] & 0x7f;
    const mask = frame.subarray(2, 6);
    const text = Buffer.from(frame.subarray(6, 6 + length).map((byte, i) => byte ^ mask[i % 4])).toString();
    const reply = Buffer.from(`echo:${text}`);
    socket.write(Buffer.concat([Buffer.from([0x81, reply.length]), reply]));
  });
}

beforeAll(async () => {
  // Reach the loopback test server from a fulfilled stub page (Chrome's Local
  // Network Access check blocks that; real Microsoft endpoints are public).
  process.env.MSTEAMS_BROWSER_LAUNCH_ARGS = '--disable-features=LocalNetworkAccessChecks';

  server = http.createServer((req, res) => {
    let body = '';
    req.on('data', (chunk) => { body += chunk; });
    req.on('end', () => {
      res.setHeader('Access-Control-Allow-Origin', origin);
      res.setHeader('Access-Control-Allow-Headers', 'authorization, content-type');
      res.setHeader('Access-Control-Allow-Methods', 'GET, POST');
      res.setHeader('Access-Control-Expose-Headers', 'location');
      if (req.method === 'OPTIONS') { res.end(); return; }
      requests.push(req.headers);
      if (req.url === '/empty') { res.statusCode = 204; res.end(); return; }
      res.setHeader('Content-Type', 'application/json');
      res.setHeader('Location', '/threads/19:abc@thread.v2');
      res.statusCode = req.url === '/missing' ? 404 : 201;
      res.end(JSON.stringify({ method: req.method, body }));
    });
  });
  server.on('upgrade', acceptWebSocket);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  origin = `http://localhost:${(server.address() as AddressInfo).port}`;
});

afterAll(async () => {
  await closeBrowserTransport();
  await new Promise((resolve) => server.close(resolve));
});

describe('browserFetch', () => {
  it('sends the request from Chrome on the caller origin', async () => {
    const response = await browserFetch(`${origin}/api`, {
      method: 'POST',
      headers: { Authorization: 'Bearer test', 'Content-Type': 'application/json', Origin: origin, 'User-Agent': 'node' },
      body: '{"a":1}',
    });

    expect(response.status).toBe(201);
    expect(response.headers.get('location')).toBe('/threads/19:abc@thread.v2');
    expect(await response.json()).toEqual({ method: 'POST', body: '{"a":1}' });
    const headers = requests.at(-1)!;
    expect(headers['user-agent']).toBe(CHROME_USER_AGENT);
    expect(headers['sec-ch-ua']).toContain('Google Chrome');
    expect(headers.origin).toBe(origin);
    expect(headers.authorization).toBe('Bearer test');
  }, 30_000);

  it('returns error statuses and empty bodies like fetch', async () => {
    const missing = await browserFetch(`${origin}/missing`, { headers: { Origin: origin } });
    expect(missing.status).toBe(404);
    const empty = await browserFetch(`${origin}/empty`, { headers: { Origin: origin } });
    expect(empty.status).toBe(204);
    expect(await empty.text()).toBe('');
  }, 30_000);

  it('reports blocked requests as network failures', async () => {
    await expect(browserFetch(`${origin}/api`, { headers: { Origin: 'https://example.invalid' } }))
      .rejects.toThrow('Failed to fetch in Chrome');
  }, 30_000);

  it('honours an aborted signal', async () => {
    const controller = new AbortController();
    controller.abort();
    await expect(browserFetch(`${origin}/api`, { signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
  });
});

describe('BrowserSocket', () => {
  it('opens a Chrome WebSocket and relays messages', async () => {
    const socket = new BrowserSocket(`ws://127.0.0.1:${(server.address() as AddressInfo).port}/socket`, origin);
    const reply = await new Promise<unknown>((resolve, reject) => {
      socket.addEventListener('open', () => socket.send('hello'));
      socket.addEventListener('message', (event) => resolve(event.data));
      socket.addEventListener('close', () => reject(new Error('closed early')));
    });

    expect(reply).toBe('echo:hello');
    const headers = requests.at(-1)!;
    expect(headers['user-agent']).toBe(CHROME_USER_AGENT);
    expect(headers.origin).toBe(origin);
    socket.close();
  }, 30_000);
});
