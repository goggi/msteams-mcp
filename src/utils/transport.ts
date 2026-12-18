/**
 * Selects how outbound API requests reach Microsoft.
 *
 * - `direct` (default): Node's fetch, with a Chrome user-agent.
 * - `browser`: the installed Chrome makes each request from a page on the
 *   caller's origin, so the TLS handshake and browser headers are Chrome's own.
 *
 * Set `MSTEAMS_TRANSPORT=browser` or call `setRequestTransport('browser')`
 * (the CLI's `--browser` flag) to opt in.
 */

import { withChromeUserAgent } from './api-config.js';

export type RequestTransport = 'direct' | 'browser';

let transport: RequestTransport = process.env.MSTEAMS_TRANSPORT === 'browser' ? 'browser' : 'direct';

export function setRequestTransport(next: RequestTransport): void {
  transport = next;
}

export function getRequestTransport(): RequestTransport {
  return transport;
}

/** Fetch through the selected transport. Accepts string bodies only in browser mode. */
export async function transportFetch(url: string, init: RequestInit = {}): Promise<Response> {
  if (transport === 'browser') {
    const { browserFetch } = await import('../browser/request-transport.js');
    return browserFetch(url, init);
  }
  return fetch(url, { ...init, headers: withChromeUserAgent(init.headers) });
}

/**
 * Closes any Chrome started for browser mode. Browser-mode WebSockets (Copilot)
 * start a session without going through transportFetch, so this keys off the
 * selected transport rather than whether a request was made; it is a safe no-op
 * when no session exists. In direct mode it loads nothing.
 */
export async function closeRequestTransport(): Promise<void> {
  if (transport !== 'browser') return;
  const { closeBrowserTransport } = await import('../browser/request-transport.js');
  await closeBrowserTransport();
}
