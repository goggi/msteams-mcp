/** Verified JSON-over-WebSocket Copilot protocol. */

import { randomUUID } from 'node:crypto';
import type { CopilotIdentity } from './session.js';

export const RECORD_SEPARATOR = '\u001e';
export const DEFAULT_COPILOT_TIMEOUT_MS = 120_000;
export const COPILOT_MODES = ['auto', 'quick_response', 'think_deeper'] as const;
export type CopilotMode = (typeof COPILOT_MODES)[number];
export const COPILOT_MODE_TONES: Record<CopilotMode, string> = {
  auto: 'Magic', quick_response: 'Chat', think_deeper: 'Reasoning',
};
export interface CopilotRequestOptions {
  mode?: CopilotMode;
  /** Continue an earlier conversation (verified live 2026-12-18); omit to start a new one. */
  conversationId?: string;
}
const CONVERSATION_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export function isCopilotConversationId(value: unknown): value is string {
  return typeof value === 'string' && CONVERSATION_ID.test(value);
}
const MAX_BUFFER_BYTES = 2 * 1024 * 1024;
const MAX_FINAL_TEXT_BYTES = 1024 * 1024;

export interface CopilotCorrelation { sessionId: string; requestId: string; conversationId: string; }
export interface CopilotRequest { payload: string; correlation: CopilotCorrelation; mode: CopilotMode; }
export interface CopilotSocket {
  readyState: number;
  send(data: string): void;
  close(code?: number, reason?: string): void;
  addEventListener(type: string, listener: (event: { data?: unknown; code?: number; reason?: string; error?: unknown }) => void): void;
  removeEventListener(type: string, listener: (event: { data?: unknown; code?: number; reason?: string; error?: unknown }) => void): void;
}

export function createCorrelation(conversationId?: string): CopilotCorrelation {
  return { sessionId: randomUUID(), requestId: randomUUID(), conversationId: conversationId ?? randomUUID() };
}

/** The minimal frame observed from the browser. IDs are fresh per request unless a conversation is continued. */
export function buildCopilotRequest(prompt: string, _identity: CopilotIdentity, options: CopilotRequestOptions = {}): CopilotRequest {
  if (typeof prompt !== 'string' || prompt.trim().length === 0) throw new Error('Prompt cannot be empty');
  const mode = options.mode ?? 'think_deeper';
  const tone = COPILOT_MODE_TONES[mode];
  if (tone === undefined) throw new Error('Unsupported Copilot mode');
  const continuing = options.conversationId !== undefined;
  if (continuing && !isCopilotConversationId(options.conversationId)) throw new Error('Invalid Copilot conversation ID');
  const correlation = createCorrelation(options.conversationId);
  const timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC';
  const timeZoneOffset = new Date().getTimezoneOffset() / 60;
  const body = {
    type: 4, invocationId: '0', target: 'chat', arguments: [{
      source: 'officeweb', sessionId: correlation.sessionId, requestId: correlation.requestId,
      clientCorrelationId: correlation.requestId, traceId: correlation.requestId.replaceAll('-', ''), isStartOfSession: !continuing,
      ...(continuing ? { conversationId: correlation.conversationId } : {}),
      message: { author: 'user', text: prompt, messageType: 'Chat', requestId: correlation.requestId, locale: 'en-US',
        locationInfo: { timeZone, timeZoneOffset }, inputMethod: 'Keyboard', experienceType: 'Default' },
      tone, optionsSets: [], allowedMessageTypes: ['Chat'], streamingMode: 'ConciseWithPadding',
    }],
  };
  return { payload: frame(JSON.stringify(body)), correlation, mode };
}

export function frame(data: string): string { return `${data}${RECORD_SEPARATOR}`; }

function asText(data: unknown): string | null {
  if (typeof data === 'string') return data;
  if (data instanceof ArrayBuffer) return new TextDecoder().decode(new Uint8Array(data));
  if (ArrayBuffer.isView(data)) return new TextDecoder().decode(new Uint8Array(data.buffer, data.byteOffset, data.byteLength));
  return null;
}

/** Split RS-delimited messages while preserving incomplete fragments. */
export class CopilotFrameParser {
  private buffer = '';
  push(data: unknown): unknown[] {
    const text = asText(data); if (text === null) return [];
    this.buffer += text;
    if (Buffer.byteLength(this.buffer, 'utf8') > MAX_BUFFER_BYTES) throw new Error('Copilot response exceeded memory limit');
    const chunks = this.buffer.split(RECORD_SEPARATOR); this.buffer = chunks.pop() ?? '';
    const values: unknown[] = [];
    for (const chunk of chunks) { const trimmed = chunk.trim(); if (!trimmed) continue; try { values.push(JSON.parse(trimmed) as unknown); } catch { throw new Error('Invalid Copilot response'); } }
    return values;
  }
}

function botText(value: unknown): string {
  if (!value || typeof value !== 'object') return '';
  const object = value as Record<string, unknown>; const item = object.item;
  if (!item || typeof item !== 'object') return '';
  const itemObject = item as Record<string, unknown>; const result = itemObject.result;
  if (!result || typeof result !== 'object' || (result as Record<string, unknown>).value !== 'Success') return '';
  const messages = itemObject.messages;
  if (!Array.isArray(messages)) return '';
  return messages.filter(message => message && typeof message === 'object' && (message as Record<string, unknown>).author === 'bot')
    .map(message => typeof (message as Record<string, unknown>).text === 'string' ? (message as Record<string, unknown>).text as string : '').join('');
}

function frameType(value: unknown): number | null {
  if (!value || typeof value !== 'object') return null;
  const type = (value as Record<string, unknown>).type; return typeof type === 'number' ? type : null;
}

export interface CopilotResponse { text: string; correlationId: string; conversationId: string; }
/** Receives each newly streamed piece of bot text, in order. The final response text stays authoritative. */
export type CopilotDeltaListener = (delta: string) => void;
/**
 * Called once when Copilot marks its text as finished (`isLastUpdate`), about
 * 3 s before the turn completes (measured 2026-12-18). The turn itself still
 * runs to completion; wait for it before sending the next turn of the same
 * conversation.
 */
export type CopilotTextCompleteListener = (text: string, conversationId: string) => void;

const CURSOR_MESSAGE_ID = /^\$\['([^']+)'\]\./;

function cursorMessageId(cursor: unknown): string | null {
  if (!cursor || typeof cursor !== 'object') return null;
  const { j, p } = cursor as Record<string, unknown>;
  if (typeof j !== 'string' || (p !== undefined && p !== -1)) return null; // only append-at-end cursors are verified
  return CURSOR_MESSAGE_ID.exec(j)?.[1] ?? null;
}

function streamableMessage(value: unknown): { id: string; text: string } | null {
  if (!value || typeof value !== 'object') return null;
  const message = value as Record<string, unknown>;
  if (message.author !== 'bot' || typeof message.messageId !== 'string' || typeof message.text !== 'string') return null;
  if (message.messageType !== undefined && message.messageType !== 'Chat') return null;
  return { id: message.messageId, text: message.text };
}

/**
 * Rebuilds streamed bot text from Copilot `update` frames (captured 2026-12-18):
 * a `messages` frame opens the reply with a `cursor` into it, `writeAtCursor`
 * frames append to it, and later `messages` snapshots repeat the full text.
 * `push` returns only the text not yet reported. If a snapshot rewrites text
 * already reported (for example after a content filter), streaming stops and
 * the caller must rely on the final response text.
 */
export class CopilotStreamAssembler {
  private readonly order: string[] = [];
  private readonly texts = new Map<string, string>();
  private cursorId: string | null = null;
  private emitted = '';
  private diverged = false;
  private current = '';

  /** The full bot text assembled so far, including after a divergence. */
  get text(): string { return this.current; }

  push(update: unknown): string {
    if (!update || typeof update !== 'object') return '';
    const args = update as Record<string, unknown>;
    if (args.cursor !== undefined) this.cursorId = cursorMessageId(args.cursor);
    if (Array.isArray(args.messages)) {
      for (const value of args.messages) {
        const message = streamableMessage(value); if (!message) continue;
        if (!this.texts.has(message.id)) this.order.push(message.id);
        this.texts.set(message.id, message.text);
      }
    }
    if (typeof args.writeAtCursor === 'string' && this.cursorId !== null) {
      const current = this.texts.get(this.cursorId);
      if (current !== undefined) this.texts.set(this.cursorId, current + args.writeAtCursor);
    }
    const text = this.order.map(id => this.texts.get(id) ?? '').join('');
    if (Buffer.byteLength(text, 'utf8') > MAX_FINAL_TEXT_BYTES) throw new Error('Copilot response exceeded memory limit');
    this.current = text;
    if (this.diverged) return '';
    if (!text.startsWith(this.emitted)) { this.diverged = true; return ''; }
    const delta = text.slice(this.emitted.length); this.emitted = text;
    return delta;
  }

  /** True once a snapshot contradicted text already streamed; no further deltas are reported. */
  get isDiverged(): boolean { return this.diverged; }
}

export function collectCopilotResponse(socket: CopilotSocket, request: CopilotRequest, timeoutMs = DEFAULT_COPILOT_TIMEOUT_MS, onDelta?: CopilotDeltaListener, onTextComplete?: CopilotTextCompleteListener): Promise<CopilotResponse> {
  return new Promise((resolve, reject) => {
    const parser = new CopilotFrameParser(); const fragments: string[] = [];
    const assembler = onDelta || onTextComplete ? new CopilotStreamAssembler() : null;
    let textCompleted = false;
    let handshakeAck = false; let sawSuccessfulItem = false; let finished = false;
    const timer = setTimeout(() => finish(new Error('Copilot request timed out')), timeoutMs);
    const cleanup = () => {
      if (timer) clearTimeout(timer);
      socket.removeEventListener('message', onMessage); socket.removeEventListener('error', onError); socket.removeEventListener('close', onClose);
    };
    const finish = (error?: Error) => {
      if (finished) return; finished = true; cleanup(); try { socket.close(1000, 'complete'); } catch { /* best effort */ }
      if (error) reject(error); else if (!sawSuccessfulItem || !fragments.length) reject(new Error('Copilot returned no final text'));
      else resolve({ text: fragments.join(''), correlationId: request.correlation.requestId, conversationId: request.correlation.conversationId });
    };
    const onMessage = (event: { data?: unknown }) => {
      try {
        for (const value of parser.push(event.data)) {
          const type = frameType(value); if (type === 6) continue;
          if (!handshakeAck) {
            if (type === 7 || (value && typeof value === 'object' && ((value as Record<string, unknown>).error || (value as Record<string, unknown>).errorCode))) {
              finish(new Error('Copilot handshake failed')); continue;
            }
            if (value && typeof value === 'object' && Object.keys(value as object).length === 0) { handshakeAck = true; socket.send(request.payload); }
            continue;
          }
          if (type === 7) { finish(new Error('Copilot backend returned an error')); continue; }
          if (type === 1) {
            const object = value as Record<string, unknown>;
            if (assembler && object.target === 'update' && Array.isArray(object.arguments)) {
              const update = object.arguments[0] as Record<string, unknown> | undefined;
              const delta = assembler.push(update);
              if (delta && onDelta) { try { onDelta(delta); } catch { /* a listener failure must not abort the request */ } }
              if (onTextComplete && !textCompleted && update?.isLastUpdate === true && assembler.text) {
                textCompleted = true;
                try { onTextComplete(assembler.text, request.correlation.conversationId); } catch { /* best effort */ }
              }
            }
            continue;
          }
          if (type === 2 || type === 3) {
            const invocationId = value && typeof value === 'object' ? (value as Record<string, unknown>).invocationId : undefined;
            if (invocationId !== undefined && invocationId !== '0') { finish(new Error('Copilot response correlation failed')); continue; }
          }
          if (type === 2) {
            const result = (value as { item?: { result?: { value?: unknown } } }).item?.result?.value;
            // Seen live 2026-12-18: errorCode PerUserThrottled after ~100+ requests in an hour.
            if (result === 'Throttled') { finish(new Error('Copilot throttled this user')); continue; }
            const text = botText(value);
            if (text) {
              sawSuccessfulItem = true; fragments.push(text);
              if (Buffer.byteLength(fragments.join(''), 'utf8') > MAX_FINAL_TEXT_BYTES) { finish(new Error('Copilot response exceeded memory limit')); }
            }
            continue;
          }
          if (type === 3) { const object = value as Record<string, unknown>; finish(object.error || object.errorCode ? new Error('Copilot backend returned an error') : undefined); }
        }
      } catch (error) { finish(error instanceof Error ? error : new Error('Invalid Copilot response')); }
    };
    const onError = () => finish(new Error('Copilot connection failed'));
    const onClose = () => { if (!finished) finish(new Error('Copilot connection closed before completion')); };
    socket.addEventListener('message', onMessage); socket.addEventListener('error', onError); socket.addEventListener('close', onClose);
    try { socket.send(frame(JSON.stringify({ protocol: 'json', version: 1 }))); } catch { finish(new Error('Copilot request failed')); }
  });
}
