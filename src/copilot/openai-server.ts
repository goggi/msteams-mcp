/**
 * OpenAI-compatible HTTP bridge to Microsoft Copilot, for agents such as
 * OpenCode (custom provider via @ai-sdk/openai-compatible).
 *
 *   npx tsx src/copilot/openai-server.ts [--port 18765]
 *
 * Serves POST /v1/chat/completions (streaming and not) and GET /v1/models on
 * 127.0.0.1 only. Every request needs `Authorization: Bearer <key>`; the key
 * is created on first run in ~/.teams-mcp-server/copilot-openai-key (0600).
 * Prompt contents are never logged. See openai-shim.ts for the tool protocol.
 */

import { randomBytes, timingSafeEqual } from 'node:crypto';
import * as fs from 'node:fs';
import * as http from 'node:http';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';
import type { CopilotMode } from './protocol.js';
import {
  COPILOT_SHIM_MODELS, ConversationIndex, MessageStreamDecoder, NO_ACCESS_CORRECTION, ShimRequestError, claimsNoToolAccess, contentText, correctionPrompt,
  estimateTokens, newToolCallId, parseReply, renderFollowUp, renderFullPrompt, validateChatRequest,
  type OpenAiChatRequest, type OpenAiMessage, type ParsedReply,
} from './openai-shim.js';

export const DEFAULT_SHIM_PORT = 18765;
const MAX_BODY_BYTES = 32 * 1024 * 1024;
/** After Copilot throttles the user, refuse locally for this long instead of adding to the volume. */
export const THROTTLE_COOLDOWN_MS = 5 * 60 * 1000;
/** Copilot sockets open at once, including turns still finishing after an early answer. */
const MAX_CONCURRENT = 4;

export interface CopilotBackend {
  /**
   * Runs one Copilot turn and resolves when it completes. `onTextComplete`, if
   * the backend supports it, fires earlier, once the reply text is final.
   */
  send(prompt: string, options: {
    mode: CopilotMode; conversationId?: string;
    onDelta?: (delta: string) => void;
    onTextComplete?: (text: string, conversationId: string) => void;
  }): Promise<{ text: string; conversationId: string }>;
}

export interface ShimServerOptions {
  /** Cooldown after Copilot throttles the user; defaults to THROTTLE_COOLDOWN_MS. */
  throttleCooldownMs?: number;
  backend: CopilotBackend;
  apiKey: string;
  log?: (line: string) => void;
  /** Debugging only: writes every prompt and reply (0600) to this directory. They contain the full conversation. */
  dumpDir?: string;
  /** Send the agent's system prompt untrimmed (see trimAgentInstructions). */
  fullPrompt?: boolean;
  /** History-to-conversation map; pass one backed by a file to keep it across restarts. */
  conversations?: ConversationIndex;
}

/** Errors the backend may throw; `reason` follows CopilotClientError. */
function backendFailure(error: unknown): { status: number; message: string } {
  const reason = (error as { reason?: string } | null)?.reason;
  if (reason === 'missing_session' || reason === 'expired_session') return { status: 503, message: 'Copilot session expired and could not be refreshed; run `msteams copilot_login`.' };
  if (reason === 'timeout') return { status: 504, message: 'Copilot request timed out.' };
  if (reason === 'throttled') return { status: 429, message: 'Copilot is rate-limiting this account; wait a few minutes before retrying.' };
  return { status: 502, message: 'Copilot request failed.' };
}

function sameSecret(given: string, expected: string): boolean {
  const a = Buffer.from(given); const b = Buffer.from(expected);
  return a.length === b.length && timingSafeEqual(a, b);
}

function sendJson(res: http.ServerResponse, status: number, body: unknown): void {
  const text = JSON.stringify(body);
  res.writeHead(status, { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(text), 'Cache-Control': 'no-store' });
  res.end(text);
}

function sendError(res: http.ServerResponse, status: number, message: string): void {
  sendJson(res, status, { error: { message, type: status >= 500 ? 'server_error' : 'invalid_request_error', code: status } });
}

async function readBody(req: http.IncomingMessage): Promise<unknown> {
  const chunks: Buffer[] = []; let size = 0;
  for await (const chunk of req) {
    size += (chunk as Buffer).length;
    if (size > MAX_BODY_BYTES) throw new ShimRequestError(413, 'Request body too large');
    chunks.push(chunk as Buffer);
  }
  try { return JSON.parse(Buffer.concat(chunks).toString('utf8')); } catch { throw new ShimRequestError(400, 'Request body must be valid JSON'); }
}

class Semaphore {
  private active = 0; private readonly waiting: Array<() => void> = [];
  constructor(private readonly limit: number) {}
  async run<T>(task: () => Promise<T>): Promise<T> {
    if (this.active >= this.limit) await new Promise<void>(resolve => this.waiting.push(resolve));
    this.active++;
    try { return await task(); } finally { this.active--; this.waiting.shift()?.(); }
  }
}

export function createShimServer({ backend, apiKey, log = () => undefined, dumpDir, conversations = new ConversationIndex(), fullPrompt = false, throttleCooldownMs = THROTTLE_COOLDOWN_MS }: ShimServerOptions): http.Server {
  let throttledUntil = 0;
  let dumped = 0;
  const dump = (label: string, text: string) => {
    if (!dumpDir) return;
    fs.mkdirSync(dumpDir, { recursive: true, mode: 0o700 });
    fs.writeFileSync(path.join(dumpDir, `${String(++dumped).padStart(4, '0')}-${label}.txt`), text, { mode: 0o600 });
  };
  const slots = new Semaphore(MAX_CONCURRENT);
  /** Turns answered early whose Copilot turn is still finishing, by conversation. */
  const finishing = new Map<string, Promise<void>>();

  /**
   * One Copilot turn. Resolves as soon as the reply text is final and
   * `acceptEarly` approves it (about 3 s before Copilot completes the turn),
   * otherwise when the turn completes. The socket always stays open until
   * Copilot completes the turn, and the next turn of the same conversation
   * waits for that: closing early loses the turn, and a turn started while the
   * previous one is finishing can miss the earlier context (both seen live,
   * 2026-12-18). The early answer still saves time whenever the agent's tools
   * take longer than the remaining ~3 s.
   */
  async function ask(prompt: string, mode: CopilotMode, conversationId: string | undefined,
    onDelta: ((delta: string) => void) | undefined, acceptEarly: (text: string) => boolean): Promise<{ text: string; conversationId: string; early: boolean }> {
    if (conversationId) await finishing.get(conversationId);
    return askOnce(prompt, mode, conversationId, onDelta, acceptEarly);
  }

  function askOnce(prompt: string, mode: CopilotMode, conversationId: string | undefined,
    onDelta: ((delta: string) => void) | undefined, acceptEarly: (text: string) => boolean): Promise<{ text: string; conversationId: string; early: boolean }> {
    let settled!: () => void;
    const turnDone = new Promise<void>(resolve => { settled = resolve; });
    return new Promise((resolve, reject) => {
      let earlyText: string | null = null;
      let earlyId: string | null = null;
      const onTextComplete = (text: string, id: string) => {
        if (earlyText !== null || !acceptEarly(text)) return;
        earlyText = text; earlyId = id;
        finishing.set(id, turnDone);
        resolve({ text, conversationId: id, early: true });
      };
      slots.run(() => backend.send(prompt, { mode, conversationId, onDelta, onTextComplete })).then(result => {
        if (earlyText === null) resolve({ ...result, early: false });
        else if (result.text.trim() !== earlyText.trim()) log('chat final text differed from the early text; the early text was used');
      }, error => {
        if (earlyText === null) reject(error);
        else log('chat turn failed after its text was already returned');
      }).finally(() => {
        settled();
        if (earlyId !== null && finishing.get(earlyId) === turnDone) finishing.delete(earlyId);
      });
    });
  }

  async function complete(request: OpenAiChatRequest, res: http.ServerResponse): Promise<void> {
    const started = Date.now();
    const mode = COPILOT_SHIM_MODELS[request.model as keyof typeof COPILOT_SHIM_MODELS];
    const tools = request.tools ?? [];
    const toolNames = new Set(tools.map(tool => tool.function.name));
    const resumed = conversations.resolve(request.messages);
    if (resumed) conversations.touch(resumed.conversationId);
    const prompt = resumed ? renderFollowUp(resumed.newMessages, request.messages, tools.length > 0) : renderFullPrompt(request, { trim: !fullPrompt });
    const id = `chatcmpl-${randomBytes(12).toString('hex')}`;
    const created = Math.floor(Date.now() / 1000);
    const historyChars = request.messages.reduce((sum, message) => sum + contentText(message.content).length + JSON.stringify(message.tool_calls ?? []).length, 0);

    const chunk = (delta: Record<string, unknown>, finish: string | null = null, extra: Record<string, unknown> = {}) =>
      `data: ${JSON.stringify({ id, object: 'chat.completion.chunk', created, model: request.model, choices: [{ index: 0, delta, finish_reason: finish }], ...extra })}\n\n`;
    if (request.stream) {
      res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-store', Connection: 'keep-alive' });
      res.write(chunk({ role: 'assistant', content: '' }));
    }

    const decoder = new MessageStreamDecoder(tools.length === 0);
    dump('prompt', prompt);
    const onDelta = request.stream ? (delta: string) => { const text = decoder.push(delta); if (text) res.write(chunk({ content: text })); } : undefined;

    const interpret = (text: string): ParsedReply => tools.length ? parseReply(text, toolNames) : { kind: 'message', text: text.trim(), toolCalls: [] };
    const correctionFor = (reply: ParsedReply): { reason: string; code: string } | null =>
      reply.kind === 'invalid' ? { reason: reply.reason, code: reply.code }
        : tools.length && reply.kind === 'message' && claimsNoToolAccess(reply.text) ? { reason: NO_ACCESS_CORRECTION, code: 'no_access' } : null;
    const usable = (text: string) => correctionFor(interpret(text)) === null;

    let reply: { text: string; conversationId: string; early: boolean };
    let parsed: ParsedReply;
    let correction: string | null = null;
    let early = 0;
    try {
      reply = await ask(prompt, mode, resumed?.conversationId, onDelta, usable);
      dump('reply', reply.text);
      early += reply.early ? 1 : 0;
      parsed = interpret(reply.text);
      const fix = correctionFor(parsed);
      if (fix) {
        correction = fix.code;
        reply = await ask(correctionPrompt(fix.reason), mode, reply.conversationId, undefined, text => parseReply(text, toolNames).kind !== 'invalid');
        dump('correction-reply', reply.text);
        early += reply.early ? 1 : 0;
        parsed = interpret(reply.text);
      }
    } catch (error) {
      const failure = backendFailure(error);
      if (failure.status === 429) {
        throttledUntil = Date.now() + throttleCooldownMs;
        log(`copilot throttled this account; refusing requests locally for ${Math.round(throttleCooldownMs / 1000)} s`);
        if (!res.headersSent) res.setHeader('Retry-After', String(Math.ceil(throttleCooldownMs / 1000)));
      }
      log(`chat model=${request.model} resumed=${!!resumed} failed status=${failure.status} ms=${Date.now() - started}`);
      if (!request.stream) { sendError(res, failure.status, failure.message); return; }
      res.write(`data: ${JSON.stringify({ error: { message: failure.message, type: 'server_error', code: failure.status } })}\n\n`);
      res.end('data: [DONE]\n\n');
      return;
    }

    const text = parsed.kind === 'invalid' ? reply.text.trim() : parsed.text;
    const toolCalls = parsed.kind === 'tool_calls'
      ? parsed.toolCalls.map(call => ({ id: newToolCallId(), type: 'function' as const, function: { name: call.name, arguments: JSON.stringify(call.arguments) } }))
      : [];
    const assistant: OpenAiMessage = { role: 'assistant', content: text, ...(toolCalls.length ? { tool_calls: toolCalls } : {}) };
    conversations.remember(request.messages, assistant, reply.conversationId);
    const finish = toolCalls.length ? 'tool_calls' : 'stop';
    const usage = { prompt_tokens: estimateTokens(historyChars + prompt.length), completion_tokens: estimateTokens(reply.text.length), total_tokens: 0 };
    usage.total_tokens = usage.prompt_tokens + usage.completion_tokens;
    log(`chat model=${request.model} resumed=${!!resumed} promptChars=${prompt.length} tools=${tools.length} calls=${toolCalls.length} correction=${correction ?? 'none'} early=${early} ms=${Date.now() - started}`);

    if (!request.stream) {
      sendJson(res, 200, {
        id, object: 'chat.completion', created, model: request.model,
        choices: [{ index: 0, message: { role: 'assistant', content: text || null, ...(toolCalls.length ? { tool_calls: toolCalls } : {}) }, finish_reason: finish }],
        usage,
      });
      return;
    }
    const remainder = decoder.remainder(text);
    if (remainder) res.write(chunk({ content: remainder }));
    else if (text && !text.startsWith(decoder.streamedText)) res.write(chunk({ content: `\n\n${text}` }));
    toolCalls.forEach((call, index) => res.write(chunk({ tool_calls: [{ index, ...call }] })));
    res.write(chunk({}, finish));
    res.write(`data: ${JSON.stringify({ id, object: 'chat.completion.chunk', created, model: request.model, choices: [], usage })}\n\n`);
    res.end('data: [DONE]\n\n');
  }

  return http.createServer((req, res) => {
    void (async () => {
      try {
        const port = (req.socket.localPort ?? 0).toString();
        const host = req.headers.host ?? '';
        if (host !== `127.0.0.1:${port}` && host !== `localhost:${port}`) { sendError(res, 403, 'Forbidden host'); return; }
        const url = new URL(req.url ?? '/', `http://${host}`);
        if (req.method === 'GET' && url.pathname === '/health') { sendJson(res, 200, { ok: true }); return; }
        const auth = req.headers.authorization ?? '';
        if (!auth.startsWith('Bearer ') || !sameSecret(auth.slice(7), apiKey)) { sendError(res, 401, 'Missing or invalid API key'); return; }
        if (req.method === 'GET' && url.pathname === '/v1/models') {
          sendJson(res, 200, { object: 'list', data: Object.keys(COPILOT_SHIM_MODELS).map(id => ({ id, object: 'model', created: 0, owned_by: 'copilot-bridge' })) });
          return;
        }
        if (req.method === 'POST' && url.pathname === '/v1/chat/completions' && Date.now() < throttledUntil) {
          req.resume();
          res.setHeader('Retry-After', String(Math.ceil((throttledUntil - Date.now()) / 1000)));
          sendError(res, 429, 'Copilot is rate-limiting this account; the bridge is pausing requests. Try again in a few minutes.');
          return;
        }
        if (req.method === 'POST' && url.pathname === '/v1/chat/completions') {
          await complete(validateChatRequest(await readBody(req)), res);
          return;
        }
        sendError(res, 404, 'Not found');
      } catch (error) {
        if (res.headersSent) { res.end(); return; }
        if (error instanceof ShimRequestError) sendError(res, error.status, error.message);
        else { log('request failed unexpectedly'); sendError(res, 500, 'Internal error'); }
      }
    })();
  });
}

// ─── Idle cleanup ────────────────────────────────────────────────────────────

/** Default: delete bridge chats from the user's Copilot history after a week without use. */
export const DEFAULT_IDLE_DAYS = 7;
/** Deletes per cleanup run, to keep the request volume low. */
export const MAX_DELETES_PER_RUN = 50;

export type ConversationDeleter = (ids: string[]) => Promise<{ deleted: string[]; missing: string[]; failed: string[] }>;

/**
 * Deletes Copilot chats this bridge created and has not used for `idleMs`.
 * Only conversations in the bridge's own map are candidates, so the user's
 * other Copilot chats are never touched. Failed deletes stay for the next run.
 */
export async function runIdleCleanup(
  conversations: ConversationIndex, deleter: ConversationDeleter, idleMs: number,
  log: (line: string) => void = () => undefined, now = Date.now(),
): Promise<void> {
  const ids = conversations.idle(idleMs, now).slice(0, MAX_DELETES_PER_RUN);
  if (!ids.length) return;
  try {
    const outcome = await deleter(ids);
    conversations.forget([...outcome.deleted, ...outcome.missing]);
    log(`cleanup idle=${ids.length} deleted=${outcome.deleted.length} missing=${outcome.missing.length} failed=${outcome.failed.length}`);
  } catch (error) {
    log(`cleanup skipped: ${error instanceof Error ? error.message : 'unknown error'}`);
  }
}

// ─── Entry point ─────────────────────────────────────────────────────────────

/** Reads the shim's API key, creating it (0600) on first use. */
export function loadOrCreateApiKey(file: string): string {
  try {
    const key = fs.readFileSync(file, 'utf8').trim();
    if (key.length >= 32) return key;
  } catch { /* create below */ }
  fs.mkdirSync(path.dirname(file), { recursive: true, mode: 0o700 });
  const key = randomBytes(32).toString('hex');
  fs.writeFileSync(file, `${key}\n`, { mode: 0o600 });
  return key;
}

async function main(): Promise<void> {
  const { CONFIG_DIR } = await import('../auth/session-store.js');
  const { sendCopilotChat } = await import('./client.js');
  const { readCopilotSession } = await import('./session.js');
  const { refreshCopilotHeadless } = await import('./auth.js');

  const portArg = process.argv.indexOf('--port');
  const port = portArg > 0 ? Number(process.argv[portArg + 1]) : DEFAULT_SHIM_PORT;
  if (!Number.isInteger(port) || port <= 0 || port > 65535) throw new Error('Invalid --port');
  const keyFile = path.join(CONFIG_DIR, 'copilot-openai-key');
  const apiKey = loadOrCreateApiKey(keyFile);

  // Session refresh and history cleanup both use the shared browser profile; run one at a time.
  let browser: Promise<unknown> = Promise.resolve();
  const withBrowser = <T>(task: () => Promise<T>): Promise<T> => {
    const run = browser.then(task, task);
    browser = run.catch(() => undefined);
    return run;
  };
  let refreshing: Promise<unknown> | null = null;
  const session = async () => {
    const current = readCopilotSession(0);
    if (current && current.expiresAt > Date.now() + 60_000) return current;
    refreshing ??= withBrowser(() => refreshCopilotHeadless(30_000)).finally(() => { refreshing = null; });
    await refreshing;
    const refreshed = readCopilotSession();
    if (!refreshed) throw Object.assign(new Error('Copilot session unavailable'), { reason: 'expired_session' });
    return refreshed;
  };
  const backend: CopilotBackend = {
    async send(prompt, options) {
      const timeout = options.mode === 'think_deeper' ? 300_000 : 180_000;
      return sendCopilotChat(prompt, await session(), timeout, options);
    },
  };
  const log = (line: string) => process.stderr.write(`${new Date().toISOString()} ${line}\n`);
  const dumpDir = process.env.COPILOT_SHIM_DUMP_DIR || undefined;
  if (dumpDir) log(`debug dump enabled: prompts and replies are written to ${dumpDir}`);
  const fullPrompt = process.env.COPILOT_SHIM_FULL_PROMPT === '1';
  const conversations = new ConversationIndex(undefined, path.join(CONFIG_DIR, 'copilot-openai-conversations.json'));
  const server = createShimServer({ backend, apiKey, log, dumpDir, fullPrompt, conversations });

  const idleDays = Number(process.env.COPILOT_SHIM_IDLE_DAYS ?? DEFAULT_IDLE_DAYS);
  if (Number.isFinite(idleDays) && idleDays > 0) {
    const { deleteCopilotConversations } = await import('./history.js');
    const cleanup = () => void runIdleCleanup(conversations, ids => withBrowser(() => deleteCopilotConversations(ids)), idleDays * 86_400_000, log);
    setTimeout(cleanup, 10 * 60_000).unref();
    setInterval(cleanup, 6 * 3_600_000).unref();
    log(`idle cleanup: bridge chats unused for ${idleDays} days are deleted from Copilot history`);
  }
  server.listen(port, '127.0.0.1', () => log(`copilot openai shim listening on http://127.0.0.1:${port}/v1 (key: ${keyFile})`));
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main().catch(error => { process.stderr.write(`copilot openai shim failed to start: ${error instanceof Error ? error.message : String(error)}\n`); process.exit(1); });
}
