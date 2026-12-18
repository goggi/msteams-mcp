/** Native Node WebSocket client for one-shot Copilot requests. */

import { CHROME_USER_AGENT } from '../utils/api-config.js';
import { getRequestTransport } from '../utils/transport.js';
import { buildCopilotRequest, collectCopilotResponse, type CopilotDeltaListener, type CopilotRequestOptions, type CopilotTextCompleteListener, type CopilotSocket } from './protocol.js';
import { readCopilotSession, isCopilotSessionValid, type CopilotSession } from './session.js';

export const COPILOT_REQUEST_TIMEOUT_MS = 120_000;
export const COPILOT_THINK_DEEPER_TIMEOUT_MS = 300_000;

export class CopilotClientError extends Error {
  constructor(public readonly reason: 'missing_session' | 'expired_session' | 'unsupported_runtime' | 'connection' | 'timeout' | 'backend' | 'invalid_response' | 'throttled', message: string) {
    super(message);
    this.name = 'CopilotClientError';
  }
}

type WebSocketConstructor = new (url: string, options?: { headers?: Record<string, string> }) => CopilotSocket;

function getWebSocketConstructor(): WebSocketConstructor | null {
  const candidate = (globalThis as unknown as { WebSocket?: WebSocketConstructor }).WebSocket;
  return typeof candidate === 'function' ? candidate : null;
}

/** Copilot web app origin, used as the page origin when Chrome opens the socket. */
const COPILOT_WEB_ORIGIN = 'https://m365.cloud.microsoft';

async function getBrowserSocketConstructor(): Promise<WebSocketConstructor> {
  const { BrowserSocket } = await import('../browser/request-transport.js');
  return class extends BrowserSocket {
    constructor(url: string) { super(url, COPILOT_WEB_ORIGIN); }
  };
}

function buildConnectionUrl(session: CopilotSession, correlation: { sessionId: string; requestId: string; conversationId: string }): string {
  const url = new URL(session.endpoint);
  url.searchParams.set('access_token', session.token);
  url.searchParams.set('chatsessionid', correlation.sessionId);
  url.searchParams.set('XRoutingParameterSessionKey', correlation.sessionId);
  url.searchParams.set('X-SessionId', correlation.sessionId);
  url.searchParams.set('clientrequestid', correlation.requestId);
  url.searchParams.set('ConversationId', correlation.conversationId);
  return url.toString();
}

async function waitForOpen(socket: CopilotSocket, timeoutMs: number): Promise<void> {
  if (socket.readyState === 1) return;
  await new Promise<void>((resolve, reject) => {
    const timer = setTimeout(() => { cleanup(); reject(new CopilotClientError('timeout', 'Copilot request timed out')); }, timeoutMs);
    const cleanup = () => {
      if (timer) clearTimeout(timer);
      socket.removeEventListener('open', onOpen); socket.removeEventListener('error', onError); socket.removeEventListener('close', onClose);
    };
    const onOpen = () => { cleanup(); resolve(); };
    const onError = () => { cleanup(); reject(new CopilotClientError('connection', 'Copilot connection failed')); };
    const onClose = () => { cleanup(); reject(new CopilotClientError('connection', 'Copilot connection closed')); };
    socket.addEventListener('open', onOpen); socket.addEventListener('error', onError); socket.addEventListener('close', onClose);
  });
}

export interface CopilotChatOptions extends CopilotRequestOptions {
  /** Called with each newly streamed piece of the reply. The returned text stays authoritative. */
  onDelta?: CopilotDeltaListener;
  /** Called once when the reply text is finished, before the turn completes. */
  onTextComplete?: CopilotTextCompleteListener;
}

export async function sendCopilotChat(prompt: string, session: CopilotSession, timeoutMs = COPILOT_REQUEST_TIMEOUT_MS, options: CopilotChatOptions = {}): Promise<{ text: string; correlationId: string; conversationId: string }> {
  if (!isCopilotSessionValid(session)) throw new CopilotClientError('expired_session', 'Copilot session expired');
  const browserMode = getRequestTransport() === 'browser';
  const WebSocket = browserMode ? await getBrowserSocketConstructor() : getWebSocketConstructor();
  if (!WebSocket) throw new CopilotClientError('unsupported_runtime', 'Copilot requires Node 22 or newer with native WebSocket support');
  const request = buildCopilotRequest(prompt, session.identity, options);
  let socket: CopilotSocket;
  try {
    socket = new WebSocket(buildConnectionUrl(session, request.correlation), {
      headers: { 'User-Agent': CHROME_USER_AGENT },
    });
  }
  catch { throw new CopilotClientError('connection', 'Copilot connection failed'); }
  try {
    const deadline = Date.now() + timeoutMs;
    await waitForOpen(socket, Math.max(1, deadline - Date.now()));
    return await collectCopilotResponse(socket, request, Math.max(1, deadline - Date.now()), options.onDelta, options.onTextComplete);
  } catch (error) {
    if (error instanceof CopilotClientError) throw error;
    const message = error instanceof Error ? error.message : '';
    if (message.includes('throttled')) throw new CopilotClientError('throttled', 'Copilot is rate-limiting this user; try again later');
    if (message.includes('timed out')) throw new CopilotClientError('timeout', 'Copilot request timed out');
    if (message.includes('no final') || message.includes('Invalid')) throw new CopilotClientError('invalid_response', 'Copilot returned an incomplete response');
    if (message.includes('backend')) throw new CopilotClientError('backend', 'Copilot backend returned an error');
    throw new CopilotClientError('connection', 'Copilot connection failed');
  } finally {
    try { socket.close(1000, 'complete'); } catch { /* best effort */ }
  }
}

export function loadCopilotSession(): CopilotSession {
  const session = readCopilotSession();
  if (!session) throw new CopilotClientError('missing_session', 'Copilot is not logged in');
  if (!isCopilotSessionValid(session)) throw new CopilotClientError('expired_session', 'Copilot session expired');
  return session;
}
