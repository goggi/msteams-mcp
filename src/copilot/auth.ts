/** Copilot browser bootstrap and token capture. */

import * as fs from 'node:fs';
import * as path from 'node:path';
import type { Page } from 'playwright';
import { createBrowserContext, closeBrowser, type BrowserManager } from '../browser/context.js';
import { CONFIG_DIR } from '../auth/session-store.js';
import {
  COPILOT_AUDIENCE,
  COPILOT_HOST,
  COPILOT_ROUTE_QUERY_KEYS,
  type CopilotIdentity,
  type CopilotSession,
  validateCopilotToken,
  validateCopilotEndpoint,
  writeCopilotSession,
} from './session.js';

export const COPILOT_CHAT_URL = 'https://m365.cloud.microsoft/chat';
export const COPILOT_LOGIN_TIMEOUT_MS = 5 * 60 * 1000;

const LOCK_PATH = path.join(CONFIG_DIR, 'browser-profile', 'SingletonLock');

export function isActiveProfileLock(lockPath = LOCK_PATH): boolean {
  try { fs.lstatSync(lockPath); } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return false;
    return true;
  }
  try {
    const target = fs.readlinkSync(lockPath);
    const match = target.match(/-(\d+)$/);
    if (!match) return true;
    try { process.kill(Number(match[1]), 0); return true; } catch (error) {
      return (error as NodeJS.ErrnoException).code !== 'ESRCH';
    }
  } catch {
    // A lock that cannot be inspected is treated as active. The shared browser
    // context owns stale-lock cleanup; Copilot must never remove a live lock.
    return true;
  }
}

export function isCopilotBrowserBusy(): boolean {
  return isActiveProfileLock();
}

export function copilotLoginTimeouts(timeoutMs: number): { headlessMs: number; visibleMs: number } {
  const headlessMs = Math.min(30_000, Math.floor(timeoutMs / 2));
  return { headlessMs, visibleMs: Math.max(1_000, timeoutMs - headlessMs) };
}

function queryIdentity(url: URL): CopilotIdentity {
  const value = (key: (typeof COPILOT_ROUTE_QUERY_KEYS)[number]): string => {
    const result = url.searchParams.get(key);
    if (!result || result.length > 256 || [...result].some(char => { const code = char.charCodeAt(0); return code <= 31 || code === 127; })) throw new Error('Invalid Copilot identity');
    return result;
  };
  const isEdu = value('isEdu');
  if (isEdu !== 'true' && isEdu !== 'false') throw new Error('Invalid Copilot identity');
  return {
    source: value('source'), product: value('product'), agentHost: value('agentHost'),
    licenseType: value('licenseType'), isEdu: isEdu === 'true', agent: value('agent'), scenario: value('scenario'),
  };
}

/** Parse a captured WebSocket URL and discard all credential/correlation query parameters. */
export function parseCopilotWebSocketUrl(rawUrl: string, now = Date.now()): CopilotSession {
  let url: URL;
  try { url = new URL(rawUrl); } catch { throw new Error('Invalid Copilot connection'); }
  if (url.hostname !== COPILOT_HOST || (url.protocol !== 'wss:' && url.protocol !== 'ws:')) {
    throw new Error('Invalid Copilot connection');
  }
  const token = url.searchParams.get('access_token');
  if (!token) throw new Error('Copilot login did not provide a token');
  const { expiresAt } = validateCopilotToken(token, now);
  const endpoint = new URL(url.toString());
  endpoint.search = '';
  for (const key of COPILOT_ROUTE_QUERY_KEYS) {
    const value = url.searchParams.get(key);
    if (value !== null) endpoint.searchParams.set(key, value);
  }
  const identity = queryIdentity(url);
  return {
    endpoint: validateCopilotEndpoint(endpoint.toString()),
    token,
    expiresAt,
    audience: COPILOT_AUDIENCE,
    identity,
    capturedAt: now,
  };
}

function captureFromPage(page: Page, timeoutMs: number): Promise<CopilotSession> {
  return new Promise((resolve, reject) => {
    let settled = false;
    const timer = setTimeout(() => finish(new Error('Copilot login timed out')), timeoutMs);
    const finish = (error: Error | null, session?: CopilotSession) => {
      if (settled) return;
      settled = true; clearTimeout(timer); page.off('websocket', onWebSocket);
      if (error) reject(error); else resolve(session!);
    };
    const onWebSocket = (socket: { url(): string }) => {
      try {
        const session = parseCopilotWebSocketUrl(socket.url());
        finish(null, session);
      } catch {
        // Other Microsoft sockets are expected during navigation.
      }
    };
    page.on('websocket', onWebSocket);
    void (async () => {
      try {
        // Listener is installed before navigation. A clean navigation starts the
        // socket without sending a prompt or touching a persisted conversation.
        await page.goto(COPILOT_CHAT_URL, { waitUntil: 'domcontentloaded' });
      } catch {
        finish(new Error('Copilot page navigation failed'));
      }
    })();
  });
}

async function capture(headless: boolean, timeoutMs: number): Promise<CopilotSession> {
  if (isActiveProfileLock()) throw new Error('Copilot browser is busy');
  let manager: BrowserManager | null = null;
  try {
    manager = await createBrowserContext({ headless, recoverProfileLock: false });
    const session = await captureFromPage(manager.page, timeoutMs);
    writeCopilotSession(session);
    return session;
  } finally {
    if (manager) {
      // Copilot never owns the Teams session state. Saving it could overwrite
      // a concurrent Teams login, so always close without storage-state write.
      await closeBrowser(manager, false).catch(() => undefined);
    }
  }
}

export async function loginCopilot(options: { forceNew?: boolean; timeoutMs?: number } = {}): Promise<CopilotSession> {
  const timeoutMs = options.timeoutMs ?? COPILOT_LOGIN_TIMEOUT_MS;
  if (!options.forceNew) {
    try {
      const { readCopilotSession, isCopilotSessionValid } = await import('./session.js');
      const cached = readCopilotSession();
      if (isCopilotSessionValid(cached)) return cached;
    } catch { /* fall through to bootstrap */ }
  }
  try {
    const budget = copilotLoginTimeouts(timeoutMs);
    return await capture(true, budget.headlessMs);
  } catch {
    // Explicit login may require MFA. Retry once visibly; chat never does this.
    return capture(false, copilotLoginTimeouts(timeoutMs).visibleMs);
  }
}

/** Automatic chat refresh: exactly one silent browser attempt. */
export async function refreshCopilotHeadless(timeoutMs: number): Promise<CopilotSession> {
  return capture(true, timeoutMs);
}
