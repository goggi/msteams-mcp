/**
 * Deletes Copilot conversations from the user's Copilot history.
 *
 * There is no public API for this. The Copilot web app deletes a chat through
 * its own server function (POST https://copilot.cloud.microsoft/_serverFn/<id>)
 * with a seroval-encoded body `{action:'DeleteConversation', conversationId}`.
 * The function ID and the request headers change with deployments, so they are
 * taken from the app's own RefreshNavPane call when the page loads in the
 * shared (headless) browser profile. Requests run inside the page, so the
 * browser's cookies authenticate them and no token leaves the browser.
 */

import { createBrowserContext, closeBrowser, type BrowserManager } from '../browser/context.js';
import { COPILOT_CHAT_URL, isActiveProfileLock } from './auth.js';
import { isCopilotConversationId } from './protocol.js';

const SERVER_FN_HOST = 'copilot.cloud.microsoft';
const SERVER_FN_PATH = /^\/_serverFn\/[0-9a-f]{32,128}$/;
/** Pause between deletes, to keep the request volume low. */
const DELETE_GAP_MS = 1_000;

export interface DeleteOutcome {
  /** Copilot confirmed the deletion. */
  deleted: string[];
  /** Copilot had no such conversation (already gone). */
  missing: string[];
  /** The request failed; try again later. */
  failed: string[];
}

// ─── Seroval (the app's wire format) ─────────────────────────────────────────

type Node = { t: number; i?: number; s?: unknown; a?: Node[]; p?: { k: string[]; v: Node[] }; o?: number };

/** Request body for one delete, in the app's seroval format. */
export function encodeDeleteBody(conversationId: string): string {
  if (!isCopilotConversationId(conversationId)) throw new Error('Invalid Copilot conversation ID');
  const string = (s: string): Node => ({ t: 1, s });
  return JSON.stringify({
    t: { t: 10, i: 0, p: { k: ['data'], v: [{
      t: 10, i: 1, p: {
        k: ['action', 'conversationId', 'state', 'conversationHistoryFilter'],
        v: [string('DeleteConversation'), string(conversationId), { t: 10, i: 2, p: { k: [], v: [] }, o: 0 }, { t: 2, s: 1 }],
      }, o: 0,
    }] }, o: 0 },
    f: 127,
    m: [],
  });
}

const CONSTANTS: Record<number, unknown> = { 0: null, 1: undefined, 2: true, 3: false };

/** Decodes the subset of seroval the server function returns (objects, arrays, strings, numbers, constants, references). */
export function decodeSeroval(node: unknown, refs = new Map<number, unknown>(), depth = 0): unknown {
  if (depth > 64) throw new Error('Copilot response is too deeply nested');
  if (!node || typeof node !== 'object') return undefined;
  const n = node as Node;
  switch (n.t) {
    case 0: case 1: return n.s;
    case 2: return CONSTANTS[n.s as number];
    case 4: return n.i === undefined ? undefined : refs.get(n.i);
    case 9: {
      const list: unknown[] = [];
      if (n.i !== undefined) refs.set(n.i, list);
      for (const item of n.a ?? []) list.push(decodeSeroval(item, refs, depth + 1));
      return list;
    }
    case 10: case 11: {
      const object: Record<string, unknown> = {};
      if (n.i !== undefined) refs.set(n.i, object);
      const keys = n.p?.k ?? []; const values = n.p?.v ?? [];
      keys.forEach((key, index) => { object[key] = decodeSeroval(values[index], refs, depth + 1); });
      return object;
    }
    default: return undefined;
  }
}

/** Whether a delete response confirms that this conversation was deleted; throws when it is not a delete result. */
export function parseDeleteResponse(text: string, conversationId: string): boolean {
  let raw: unknown;
  try { raw = JSON.parse(text); } catch { throw new Error('Copilot delete returned invalid JSON'); }
  type Decoded = { result?: { store?: { lastConversationActionMetrics?: { isZeroConversationDelete?: unknown } }; result?: { conversationIdsDeleted?: unknown } } };
  const decoded = decodeSeroval(raw) as Decoded | undefined;
  const ids = decoded?.result?.result?.conversationIdsDeleted;
  if (!Array.isArray(ids)) throw new Error('Copilot delete returned an unexpected response');
  if (ids.includes(conversationId)) return true;
  // The app reports deletes through its metrics; an empty list with "zero deleted" means no such chat.
  return decoded?.result?.store?.lastConversationActionMetrics?.isZeroConversationDelete === false;
}

// ─── Browser ─────────────────────────────────────────────────────────────────

interface ServerFn { url: string; headers: Record<string, string> }

function captureServerFn(manager: BrowserManager, timeoutMs: number): Promise<ServerFn> {
  const { page } = manager;
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => done(new Error('Copilot history did not load')), timeoutMs);
    const done = (error: Error | null, value?: ServerFn) => {
      clearTimeout(timer); page.off('request', onRequest);
      if (error) reject(error); else resolve(value!);
    };
    const onRequest = (request: { url(): string; method(): string; postData(): string | null; headers(): Record<string, string> }) => {
      if (request.method() !== 'POST' || !(request.postData() ?? '').includes('"RefreshNavPane"')) return;
      let url: URL;
      try { url = new URL(request.url()); } catch { return; }
      if (url.protocol !== 'https:' || url.hostname !== SERVER_FN_HOST || !SERVER_FN_PATH.test(url.pathname)) return;
      const headers = Object.fromEntries(Object.entries(request.headers()).filter(([key]) => !/^(cookie|content-length|host|:)/i.test(key)));
      done(null, { url: url.toString(), headers });
    };
    page.on('request', onRequest);
    page.goto(COPILOT_CHAT_URL, { waitUntil: 'domcontentloaded' }).catch(() => done(new Error('Copilot page navigation failed')));
  });
}

/**
 * Deletes the given conversations from the user's Copilot history in one
 * headless browser session. Throws if the shared browser profile is in use.
 */
export async function deleteCopilotConversations(ids: string[], timeoutMs = 60_000): Promise<DeleteOutcome> {
  const outcome: DeleteOutcome = { deleted: [], missing: [], failed: [] };
  const valid = ids.filter(isCopilotConversationId);
  if (!valid.length) return outcome;
  if (isActiveProfileLock()) throw new Error('Copilot browser is busy');
  let manager: BrowserManager | null = null;
  try {
    manager = await createBrowserContext({ headless: true, recoverProfileLock: false });
    const serverFn = await captureServerFn(manager, timeoutMs);
    for (const [index, id] of valid.entries()) {
      if (index) await manager.page.waitForTimeout(DELETE_GAP_MS);
      try {
        const response = await manager.page.evaluate(async ([url, headers, body]) => {
          const res = await fetch(url, { method: 'POST', headers, body, credentials: 'include' });
          return { status: res.status, text: await res.text() };
        }, [serverFn.url, serverFn.headers, encodeDeleteBody(id)] as [string, Record<string, string>, string]);
        if (response.status !== 200) { outcome.failed.push(id); continue; }
        (parseDeleteResponse(response.text, id) ? outcome.deleted : outcome.missing).push(id);
      } catch {
        outcome.failed.push(id);
      }
    }
    return outcome;
  } finally {
    // Copilot never owns the Teams session state; close without saving it.
    if (manager) await closeBrowser(manager, false).catch(() => undefined);
  }
}
