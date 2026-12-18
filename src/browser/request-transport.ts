/**
 * Browser request transport.
 *
 * Runs API requests and WebSockets inside the installed Chrome so Microsoft
 * sees Chrome's own network stack (TLS handshake, HTTP/2 settings, client
 * hints) rather than Node's. Each request runs from a blank page served on the
 * request's Origin (Teams by default), so CORS behaves as it does for the web
 * app. The page is a local stub: no Microsoft web app code is loaded.
 *
 * The browser uses a temporary profile and sends no cookies; requests carry
 * the same bearer and Skype tokens as direct mode. This keeps it independent
 * of the persistent login profile, which login and token renewal may be using.
 */

import { randomUUID } from 'node:crypto';
import { chromium, type Browser, type BrowserContext, type Page } from 'playwright';
import { CHROME_USER_AGENT, DEFAULT_TEAMS_BASE_URL } from '../utils/api-config.js';

/** Path of the stub document that gives a page its origin. */
const ORIGIN_DOCUMENT_PATH = '/__msteams_cli_origin__';
const ORIGIN_DOCUMENT = '<!doctype html><title>msteams</title>';
const BINDING = '__msteamsSocketEvent';

/** Headers the browser sets itself and will not take from a script. */
const BROWSER_MANAGED_HEADERS = [
  'user-agent', 'origin', 'referer', 'cookie', 'host', 'content-length', 'connection', 'accept-encoding',
];
const NULL_BODY_STATUSES = new Set([101, 103, 204, 205, 304]);

interface BrowserSession {
  browser: Browser;
  context: BrowserContext;
  pages: Map<string, Promise<Page>>;
  sockets: Map<string, BrowserSocket>;
}

let sessionPromise: Promise<BrowserSession> | null = null;

function getChannel(): 'chrome' | 'msedge' {
  return process.platform === 'win32' ? 'msedge' : 'chrome';
}

function getSession(): Promise<BrowserSession> {
  if (sessionPromise) return sessionPromise;

  const pending = (async () => {
    let browser: Browser | undefined;
    // Extra Chrome flags, comma-separated. Used by tests (and corp workarounds)
    // e.g. MSTEAMS_BROWSER_LAUNCH_ARGS=--disable-features=LocalNetworkAccessChecks
    // so a loopback test server is reachable; real Microsoft endpoints are public
    // and never hit this check.
    const extraArgs = (process.env.MSTEAMS_BROWSER_LAUNCH_ARGS ?? '')
      .split(',').map((arg) => arg.trim()).filter(Boolean);
    try {
      browser = await chromium.launch({ channel: getChannel(), headless: true, args: extraArgs });
      // Headless Chrome reports "HeadlessChrome"; send the regular Chrome string.
      const context = await browser.newContext({ userAgent: CHROME_USER_AGENT });
      const session: BrowserSession = { browser, context, pages: new Map(), sockets: new Map() };
      await context.exposeBinding(BINDING, (_source, id: string, type: string, payload: SocketEventPayload) => {
        session.sockets.get(id)?.dispatch(type, payload);
      });
      return session;
    } catch (error) {
      await browser?.close().catch(() => {});
      const message = error instanceof Error ? error.message.split('\n')[0] : String(error);
      throw new Error(`Could not start Chrome for browser mode: ${message}`);
    }
  })();
  sessionPromise = pending;
  void pending.catch(() => {
    if (sessionPromise === pending) sessionPromise = null;
  });
  return pending;
}

function normaliseOrigin(origin: string | null | undefined): string {
  try {
    return new URL(origin || DEFAULT_TEAMS_BASE_URL).origin;
  } catch {
    return new URL(DEFAULT_TEAMS_BASE_URL).origin;
  }
}

async function getPage(origin: string): Promise<Page> {
  const session = await getSession();
  let page = session.pages.get(origin);
  if (!page) {
    page = (async () => {
      const created = await session.context.newPage();
      const url = `${origin}${ORIGIN_DOCUMENT_PATH}`;
      // Serve the stub locally: the page gets the origin without contacting it.
      await created.route(url, (route) => route.fulfill({ status: 200, contentType: 'text/html', body: ORIGIN_DOCUMENT }));
      await created.goto(url, { waitUntil: 'domcontentloaded' });
      await created.unroute(url);
      return created;
    })();
    session.pages.set(origin, page);
    page.catch(() => session.pages.delete(origin));
  }
  return page;
}

function abortError(): Error {
  const error = new Error('This operation was aborted');
  error.name = 'AbortError';
  return error;
}

function bodyToString(body: RequestInit['body']): string | undefined {
  if (body === undefined || body === null) return undefined;
  if (typeof body === 'string') return body;
  if (body instanceof URLSearchParams) return body.toString();
  throw new Error('Browser mode supports text request bodies only');
}

interface PageFetchResult {
  ok: boolean;
  status?: number;
  statusText?: string;
  headers?: [string, string][];
  body?: string;
  name?: string;
  message?: string;
}

/** Fetch run by Chrome from a page on the request's Origin. */
export async function browserFetch(url: string, init: RequestInit = {}): Promise<Response> {
  if (init.signal?.aborted) throw abortError();

  const headers = new Headers(init.headers);
  const origin = normaliseOrigin(headers.get('origin'));
  for (const name of BROWSER_MANAGED_HEADERS) headers.delete(name);
  const request = {
    id: randomUUID(),
    url,
    method: init.method ?? 'GET',
    headers: [...headers.entries()],
    body: bodyToString(init.body),
  };

  const { signal } = init;
  let page: Page | undefined;
  let onAbort: (() => void) | undefined;
  const aborted = new Promise<never>((_, reject) => {
    if (!signal) return;
    onAbort = () => {
      reject(abortError());
      page?.evaluate((id) => {
        (window as unknown as { __msteamsRequests?: Map<string, AbortController> }).__msteamsRequests?.get(id)?.abort();
      }, request.id).catch(() => {});
    };
    signal.addEventListener('abort', onAbort, { once: true });
    if (signal.aborted) onAbort();
  });

  try {
    page = await Promise.race([getPage(origin), aborted]);
    if (signal?.aborted) throw abortError();
    const evaluation = page.evaluate(async (req): Promise<PageFetchResult> => {
      const registry = ((window as unknown as { __msteamsRequests?: Map<string, AbortController> })
        .__msteamsRequests ??= new Map());
      const controller = new AbortController();
      registry.set(req.id, controller);
      try {
        const response = await fetch(req.url, {
          method: req.method,
          headers: req.headers,
          body: req.body,
          credentials: 'omit',
          cache: 'no-store',
          signal: controller.signal,
        });
        return {
          ok: true,
          status: response.status,
          statusText: response.statusText,
          headers: [...response.headers.entries()],
          body: await response.text(),
        };
      } catch (error) {
        const e = error as Error;
        return { ok: false, name: e.name, message: e.message };
      } finally {
        registry.delete(req.id);
      }
    }, request);

    const result = await Promise.race([evaluation, aborted]);

    if (!result.ok) {
      if (result.name === 'AbortError') throw abortError();
      // Chrome hides the cause of network and CORS failures from scripts.
      throw new TypeError(`Failed to fetch in Chrome: ${result.message ?? 'network error'}`);
    }
    const status = result.status ?? 0;
    return new Response(NULL_BODY_STATUSES.has(status) ? null : result.body ?? '', {
      status,
      statusText: result.statusText,
      headers: result.headers,
    });
  } finally {
    if (onAbort) signal?.removeEventListener('abort', onAbort);
  }
}

interface SocketEventPayload {
  data?: string;
  code?: number;
  reason?: string;
}

type SocketListener = (event: { data?: unknown; code?: number; reason?: string; error?: unknown }) => void;

/**
 * WebSocket opened by Chrome from a page on the given origin, exposed through
 * the subset of the WebSocket API that the Copilot client uses.
 */
export class BrowserSocket {
  readyState = 0;
  private readonly id = randomUUID();
  private readonly listeners = new Map<string, Set<SocketListener>>();
  private page: Page | null = null;
  private session: BrowserSession | null = null;

  constructor(url: string, origin: string) {
    void this.open(url, normaliseOrigin(origin));
  }

  private async open(url: string, origin: string): Promise<void> {
    try {
      this.session = await getSession();
      this.session.sockets.set(this.id, this);
      this.page = await getPage(origin);
      if (this.readyState === 3) return;
      await this.page.evaluate(({ id, url: socketUrl, binding }) => {
        const report = (window as unknown as Record<string, (...args: unknown[]) => void>)[binding];
        const sockets = ((window as unknown as { __msteamsSockets?: Map<string, WebSocket> })
          .__msteamsSockets ??= new Map());
        const socket = new WebSocket(socketUrl);
        sockets.set(id, socket);
        socket.addEventListener('open', () => report(id, 'open', {}));
        socket.addEventListener('message', async (event) => {
          const data = typeof event.data === 'string' ? event.data : await new Blob([event.data]).text();
          report(id, 'message', { data });
        });
        socket.addEventListener('error', () => report(id, 'error', {}));
        socket.addEventListener('close', (event) => {
          sockets.delete(id);
          report(id, 'close', { code: event.code, reason: event.reason });
        });
      }, { id: this.id, url, binding: BINDING });
    } catch (error) {
      this.dispatch('error', {});
      this.dispatch('close', { code: 1006, reason: error instanceof Error ? error.message : String(error) });
    }
  }

  dispatch(type: string, payload: SocketEventPayload): void {
    if (type === 'open') this.readyState = 1;
    if (type === 'close') {
      this.readyState = 3;
      this.session?.sockets.delete(this.id);
    }
    for (const listener of [...(this.listeners.get(type) ?? [])]) {
      listener({ data: payload.data, code: payload.code, reason: payload.reason });
    }
  }

  send(data: string): void {
    if (this.readyState !== 1 || !this.page) throw new Error('WebSocket is not open');
    this.page.evaluate(({ id, message }) => {
      (window as unknown as { __msteamsSockets?: Map<string, WebSocket> }).__msteamsSockets?.get(id)?.send(message);
    }, { id: this.id, message: data }).catch(() => this.dispatch('error', {}));
  }

  close(code = 1000, reason = ''): void {
    if (this.readyState >= 2) return;
    this.readyState = 2;
    if (!this.page) {
      this.dispatch('close', { code, reason });
      return;
    }
    this.page.evaluate(({ id, closeCode, closeReason }) => {
      (window as unknown as { __msteamsSockets?: Map<string, WebSocket> }).__msteamsSockets?.get(id)?.close(closeCode, closeReason);
    }, { id: this.id, closeCode: code, closeReason: reason }).catch(() => {});
  }

  addEventListener(type: string, listener: SocketListener): void {
    let set = this.listeners.get(type);
    if (!set) this.listeners.set(type, set = new Set());
    set.add(listener);
  }

  removeEventListener(type: string, listener: SocketListener): void {
    this.listeners.get(type)?.delete(listener);
  }
}

/** Closes the browser-mode Chrome instance. */
export async function closeBrowserTransport(): Promise<void> {
  const pending = sessionPromise;
  sessionPromise = null;
  if (!pending) return;
  try {
    const session = await pending;
    await session.browser.close();
  } catch {
    // Launch failed or Chrome already exited.
  }
}
