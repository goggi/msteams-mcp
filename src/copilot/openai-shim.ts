/**
 * Pure logic for the OpenAI-compatible Copilot shim (see openai-server.ts).
 *
 * Copilot has no native tool calling, so the shim describes the client's
 * tools in the prompt and asks for one JSON object per reply:
 *   {"tool_calls":[{"name":"read","arguments":{...}}]}   to call tools
 *   {"message":"..."}                                    to answer the user
 * Replies are parsed back into OpenAI tool calls. Copilot conversations are
 * reused: when a request's history extends one the shim already answered,
 * only the new messages are sent as the next turn of that conversation.
 */

import { createHash, randomBytes } from 'node:crypto';
import * as fs from 'node:fs';
import * as path from 'node:path';
import { isCopilotConversationId } from './protocol.js';

export const COPILOT_SHIM_MODELS = {
  'copilot-quick': 'quick_response',
  'copilot-auto': 'auto',
  'copilot-deep': 'think_deeper',
} as const;
export type CopilotShimModel = keyof typeof COPILOT_SHIM_MODELS;

/** Verified live 2026-12-18: Copilot answered correctly about content deep inside a 400k-character prompt. */
export const MAX_PROMPT_CHARS = 380_000;
export const MAX_TOOL_RESULT_CHARS = 100_000;

// ─── OpenAI request shapes (the subset the shim reads) ───────────────────────

export interface OpenAiToolCall { id: string; type?: 'function'; function: { name: string; arguments: string } }
export interface OpenAiMessage {
  role: 'system' | 'developer' | 'user' | 'assistant' | 'tool';
  content?: unknown;
  tool_calls?: OpenAiToolCall[];
  tool_call_id?: string;
  name?: string;
}
export interface OpenAiTool { type: 'function'; function: { name: string; description?: string; parameters?: unknown } }
export interface OpenAiChatRequest { model: string; messages: OpenAiMessage[]; tools?: OpenAiTool[]; stream?: boolean }

export class ShimRequestError extends Error {
  constructor(public readonly status: number, message: string) { super(message); this.name = 'ShimRequestError'; }
}

const ROLES = new Set(['system', 'developer', 'user', 'assistant', 'tool']);

export function validateChatRequest(body: unknown): OpenAiChatRequest {
  if (!body || typeof body !== 'object') throw new ShimRequestError(400, 'Request body must be a JSON object');
  const request = body as Record<string, unknown>;
  if (typeof request.model !== 'string' || !(request.model in COPILOT_SHIM_MODELS)) {
    throw new ShimRequestError(404, `Unknown model; use one of ${Object.keys(COPILOT_SHIM_MODELS).join(', ')}`);
  }
  if (!Array.isArray(request.messages) || request.messages.length === 0) throw new ShimRequestError(400, 'messages must be a non-empty array');
  for (const message of request.messages) {
    if (!message || typeof message !== 'object' || !ROLES.has((message as Record<string, unknown>).role as string)) {
      throw new ShimRequestError(400, 'Each message needs a supported role');
    }
  }
  if (request.tools !== undefined && !Array.isArray(request.tools)) throw new ShimRequestError(400, 'tools must be an array');
  const tools = (request.tools as unknown[] | undefined ?? []).filter((tool): tool is OpenAiTool =>
    !!tool && typeof tool === 'object' && typeof (tool as OpenAiTool).function?.name === 'string');
  return { model: request.model, messages: request.messages as OpenAiMessage[], tools, stream: request.stream === true };
}

/** Text of a message's content: a string, or the text parts of a content array. */
export function contentText(content: unknown): string {
  if (typeof content === 'string') return content;
  if (!Array.isArray(content)) return '';
  return content.map(part => {
    if (!part || typeof part !== 'object') return '';
    const value = part as Record<string, unknown>;
    if (typeof value.text === 'string') return value.text;
    if (value.type === 'image_url' || value.type === 'image') return '[image omitted: this model only reads text]';
    return '';
  }).filter(Boolean).join('\n');
}

// ─── Conversation reuse ──────────────────────────────────────────────────────

function canonical(message: OpenAiMessage): string {
  if (message.role === 'assistant' && message.tool_calls?.length) {
    return JSON.stringify(['assistant', message.tool_calls.map(call => call.id)]);
  }
  return JSON.stringify([message.role, contentText(message.content).trim(), message.tool_call_id ?? null]);
}

/** Chained hashes: hashes[i] identifies messages[0..i]. */
export function prefixHashes(messages: OpenAiMessage[]): string[] {
  const hashes: string[] = [];
  let previous = '';
  for (const message of messages) {
    previous = createHash('sha256').update(previous).update('\u0000').update(canonical(message)).digest('hex');
    hashes.push(previous);
  }
  return hashes;
}

/**
 * Maps "history up to and including an assistant reply we produced" to its Copilot conversation.
 * With a file, the map survives restarts. The file holds only prefix hashes and conversation IDs
 * (with last-used times), never message text, and is written atomically with mode 0600.
 */
export class ConversationIndex {
  private readonly entries = new Map<string, string>();
  /** Last use (ms) per Copilot conversation ID. */
  private readonly lastUsed = new Map<string, number>();

  constructor(private readonly capacity = 5000, private readonly file?: string) {
    if (file) this.load(file);
  }

  /** Copilot conversations the bridge has created, with their last use, oldest first. */
  get known(): Array<{ conversationId: string; lastUsed: number }> {
    return [...this.lastUsed].map(([conversationId, lastUsed]) => ({ conversationId, lastUsed })).sort((a, b) => a.lastUsed - b.lastUsed);
  }

  /** Conversations not used since `now - idleMs`, oldest first. */
  idle(idleMs: number, now = Date.now()): string[] {
    return this.known.filter(entry => entry.lastUsed < now - idleMs).map(entry => entry.conversationId);
  }

  /** Marks a conversation as in use, so idle cleanup leaves it alone. */
  touch(conversationId: string): void {
    if (!this.lastUsed.has(conversationId)) return;
    this.lastUsed.set(conversationId, Date.now());
    this.persist();
  }

  /** Drops deleted conversations from the map. */
  forget(conversationIds: Iterable<string>): void {
    const gone = new Set(conversationIds);
    if (!gone.size) return;
    for (const [hash, id] of this.entries) if (gone.has(id)) this.entries.delete(hash);
    for (const id of gone) this.lastUsed.delete(id);
    this.persist();
  }

  private persist(): void {
    try { this.save(); } catch { /* best effort: the in-memory map still works */ }
  }

  private load(file: string): void {
    let parsed: unknown;
    try { parsed = JSON.parse(fs.readFileSync(file, 'utf8')); } catch { return; }
    const data = parsed as { version?: number; entries?: unknown; lastUsed?: unknown };
    if (data?.version !== 1 || !Array.isArray(data.entries)) return;
    for (const entry of data.entries) {
      if (Array.isArray(entry) && typeof entry[0] === 'string' && /^[0-9a-f]{64}$/.test(entry[0]) && typeof entry[1] === 'string' && isCopilotConversationId(entry[1])) {
        this.entries.set(entry[0], entry[1]);
      }
    }
    if (data.lastUsed && typeof data.lastUsed === 'object') {
      for (const [id, at] of Object.entries(data.lastUsed as Record<string, unknown>)) {
        if (isCopilotConversationId(id) && typeof at === 'number') this.lastUsed.set(id, at);
      }
    }
    const now = Date.now();
    for (const id of this.entries.values()) if (!this.lastUsed.has(id)) this.lastUsed.set(id, now);
    this.trim();
  }

  private save(): void {
    if (!this.file) return;
    const data = { version: 1, entries: [...this.entries], lastUsed: Object.fromEntries(this.lastUsed) };
    fs.mkdirSync(path.dirname(this.file), { recursive: true, mode: 0o700 });
    const tmp = `${this.file}.${process.pid}.tmp`;
    fs.writeFileSync(tmp, JSON.stringify(data), { mode: 0o600 });
    fs.renameSync(tmp, this.file);
  }

  private trim(): void {
    while (this.entries.size > this.capacity) this.entries.delete(this.entries.keys().next().value as string);
    const live = new Set(this.entries.values());
    for (const id of this.lastUsed.keys()) if (!live.has(id)) this.lastUsed.delete(id);
  }

  /** The conversation to continue and the messages it has not seen, or null to start fresh. */
  resolve(messages: OpenAiMessage[]): { conversationId: string; newMessages: OpenAiMessage[] } | null {
    const hashes = prefixHashes(messages);
    for (let i = messages.length - 2; i >= 0; i--) {
      if (messages[i].role !== 'assistant') continue;
      const conversationId = this.entries.get(hashes[i]);
      if (!conversationId) continue;
      const newMessages = messages.slice(i + 1);
      if (newMessages.some(message => message.role === 'system' || message.role === 'developer' || message.role === 'assistant')) return null;
      return { conversationId, newMessages };
    }
    return null;
  }

  remember(messages: OpenAiMessage[], reply: OpenAiMessage, conversationId: string): void {
    const hashes = prefixHashes([...messages, reply]);
    this.entries.delete(hashes[hashes.length - 1]);
    this.entries.set(hashes[hashes.length - 1], conversationId);
    this.lastUsed.set(conversationId, Date.now());
    this.trim();
    this.persist();
  }
}

// ─── Prompt rendering ────────────────────────────────────────────────────────

const FRAMING = `You are the reasoning engine of a coding agent that runs on the user's own computer. You cannot see the user's files or run their commands yourself: your own code sandbox and file tools have no access to their machine, so do not use them. The only way to read files, run commands or change anything is to request the agent's tools below. These tools are connected and working: when you reply with a tool_calls JSON object, the agent runs the calls on the user's machine and sends you the results in the next message. Never tell the user the tools are unavailable or ask them to upload or paste files; call the tools instead.`;

const PROTOCOL = `Reply with exactly one JSON object and nothing else (no code fences, no text around it):
- To use tools: {"tool_calls":[{"name":"<tool name>","arguments":{<arguments matching the tool's parameters>}}]}. You may list several independent calls; their results come back in the next message.
- To reply to the user, when the task is done or you need their input: {"message":"<your reply in Markdown>"}.
Only use the tools listed. Arguments must be valid JSON.`;

function clip(text: string, max: number): string {
  if (text.length <= max) return text;
  return `${text.slice(0, max)}\n[... ${text.length - max} more characters cut by the bridge ...]`;
}

function renderMessage(message: OpenAiMessage, toolNames: Map<string, string>): string {
  const text = contentText(message.content);
  if (message.role === 'user') return `[user]\n${text}`;
  if (message.role === 'tool') {
    const name = message.tool_call_id ? toolNames.get(message.tool_call_id) : undefined;
    return `[result of ${name ?? 'tool'} call ${message.tool_call_id ?? ''}]\n${clip(text, MAX_TOOL_RESULT_CHARS)}`;
  }
  if (message.role === 'assistant') {
    const parts: string[] = [];
    if (text.trim()) parts.push(JSON.stringify({ message: text }));
    if (message.tool_calls?.length) {
      parts.push(JSON.stringify({ tool_calls: message.tool_calls.map(call => ({ name: call.function.name, arguments: safeJson(call.function.arguments) })) }));
    }
    return `[you]\n${parts.join('\n')}`;
  }
  return `[instructions]\n${text}`;
}

function safeJson(text: string): unknown {
  try { return JSON.parse(text); } catch { return text; }
}

function toolNameIndex(messages: OpenAiMessage[]): Map<string, string> {
  const names = new Map<string, string>();
  for (const message of messages) for (const call of message.tool_calls ?? []) names.set(call.id, call.function.name);
  return names;
}

function renderTools(tools: OpenAiTool[]): string {
  return tools.map(tool => {
    const description = tool.function.description?.trim() ?? '';
    return `### ${tool.function.name}\n${description}\nParameters (JSON Schema): ${JSON.stringify(tool.function.parameters ?? { type: 'object' })}`;
  }).join('\n\n');
}

// ─── Trimming agent instructions ─────────────────────────────────────────────

/** Tools that only work with instructions the trim removes (OpenCode's Code Mode runtime). */
export const TRIMMED_TOOLS = new Set(['execute']);

function firstSentence(text: string, max = 160): string {
  const flat = text.replace(/\s+/g, ' ').trim();
  const sentence = /^(.+?[.!?])(\s|$)/.exec(flat)?.[1] ?? flat;
  return sentence.length > max ? `${sentence.slice(0, max - 1)}…` : sentence;
}

/**
 * Shrinks an agent's system prompt for Copilot (OpenCode's is ~45k characters,
 * measured 2026-12-18): drops MCP server instructions and OpenCode's Code Mode
 * catalog (only usable through the `execute` tool, which is hidden too), and
 * lists skills as one line each. MCP instructions also describe the user's
 * local setup, which Copilot does not need to see. Everything else is kept.
 */
export function trimAgentInstructions(text: string): string {
  let out = text.replace(/<mcp_instructions>[\s\S]*?<\/mcp_instructions>\s*/g, '');
  out = out.replace(/(^|\n)# Code Mode\n[\s\S]*?(?=\n# |\nSkills provide|<available_skills>|\nInstructions from:|$)/, '$1');
  out = out.replace(/<available_skills>([\s\S]*?)<\/available_skills>/g, (_match, body: string) => {
    const skills = [...body.matchAll(/<skill>[\s\S]*?<id>([\s\S]*?)<\/id>[\s\S]*?<description>([\s\S]*?)<\/description>[\s\S]*?<\/skill>/g)]
      .map(([, id, description]) => `- ${id.trim()}: ${firstSentence(description)}`);
    return `<available_skills>\n${skills.join('\n')}\n</available_skills>`;
  });
  return out.replace(/\n{3,}/g, '\n\n');
}

/** First turn of a new Copilot conversation: instructions, tools and the whole history. */
export function renderFullPrompt(request: OpenAiChatRequest, options: { trim?: boolean } = {}): string {
  const trim = options.trim ?? true;
  const tools = (request.tools ?? []).filter(tool => !trim || !TRIMMED_TOOLS.has(tool.function.name));
  const joined = request.messages.filter(m => m.role === 'system' || m.role === 'developer').map(m => contentText(m.content)).join('\n\n');
  const instructions = trim ? trimAgentInstructions(joined) : joined;
  const names = toolNameIndex(request.messages);
  const transcript = request.messages.filter(m => m.role !== 'system' && m.role !== 'developer').map(m => renderMessage(m, names));
  const head: string[] = [];
  if (instructions.trim()) head.push(`<agent_instructions>\n${instructions}\n</agent_instructions>`);
  if (tools.length) {
    head.unshift(FRAMING);
    head.push(`<tools>\n${renderTools(tools)}\n</tools>`, PROTOCOL);
  }
  const tail = tools.length ? `${PROTOCOL}\nUse the agent's tools, not your own sandbox. Reply now with your next JSON object.` : 'Reply to the last user message.';
  const fixed = head.join('\n\n').length + tail.length + 200;
  // Keep the most recent history that fits; the earliest turns go first.
  const kept: string[] = [];
  let size = fixed;
  for (let i = transcript.length - 1; i >= 0; i--) {
    if (size + transcript[i].length > MAX_PROMPT_CHARS && kept.length) { kept.unshift('[... earlier conversation omitted by the bridge ...]'); break; }
    kept.unshift(transcript[i]); size += transcript[i].length + 2;
  }
  return [...head, `<conversation>\n${kept.join('\n\n')}\n</conversation>`, tail].join('\n\n');
}

/** A follow-up turn in a conversation Copilot already holds. */
export function renderFollowUp(newMessages: OpenAiMessage[], allMessages: OpenAiMessage[], hasTools: boolean): string {
  const names = toolNameIndex(allMessages);
  const body = newMessages.map(m => renderMessage(m, names)).join('\n\n');
  return clip(`${body}\n\n${hasTools ? 'Reply with your next JSON object.' : 'Reply to the last user message.'}`, MAX_PROMPT_CHARS);
}

// ─── Reply parsing ───────────────────────────────────────────────────────────

export interface ParsedToolCall { name: string; arguments: Record<string, unknown> }
export type ParsedReply =
  | { kind: 'message'; text: string; toolCalls: [] }
  | { kind: 'tool_calls'; text: string; toolCalls: ParsedToolCall[] }
  | { kind: 'invalid'; text: string; reason: string; code: 'plain_text' | 'not_json' | 'empty' | 'bad_call' | 'unknown_tool' };

function stripFence(text: string): string {
  const trimmed = text.trim();
  const fenced = /^```(?:json)?\s*\n?([\s\S]*?)\n?```$/.exec(trimmed);
  return fenced ? fenced[1].trim() : trimmed;
}

function normaliseCall(value: unknown): ParsedToolCall | null {
  if (!value || typeof value !== 'object') return null;
  const call = value as Record<string, unknown>;
  const fn = call.function && typeof call.function === 'object' ? call.function as Record<string, unknown> : null;
  const name = call.name ?? call.tool ?? fn?.name;
  let args = call.arguments ?? call.args ?? call.parameters ?? fn?.arguments ?? {};
  if (typeof args === 'string') { try { args = JSON.parse(args); } catch { return null; } }
  if (typeof name !== 'string' || !args || typeof args !== 'object' || Array.isArray(args)) return null;
  return { name, arguments: args as Record<string, unknown> };
}

export function parseReply(raw: string, toolNames: Set<string>): ParsedReply {
  const text = stripFence(raw);
  if (!text.startsWith('{')) {
    return toolNames.size
      ? { kind: 'invalid', text: raw, code: 'plain_text', reason: 'Your reply was plain text, not the JSON object the agent needs. Remember you can only act through the agent\'s tools, not your own sandbox.' }
      : { kind: 'message', text: raw.trim(), toolCalls: [] };
  }
  let value: unknown;
  try { value = JSON.parse(text); } catch { return { kind: 'invalid', text: raw, code: 'not_json', reason: 'Your reply was not valid JSON.' }; }
  const object = value as Record<string, unknown>;
  const message = typeof object.message === 'string' ? object.message : '';
  const rawCalls = Array.isArray(object.tool_calls) ? object.tool_calls : (object.tool || object.name) ? [object] : [];
  if (!rawCalls.length) {
    return message ? { kind: 'message', text: message, toolCalls: [] } : { kind: 'invalid', text: raw, code: 'empty', reason: 'Your JSON had neither "message" nor "tool_calls".' };
  }
  const calls: ParsedToolCall[] = [];
  for (const rawCall of rawCalls) {
    const call = normaliseCall(rawCall);
    if (!call) return { kind: 'invalid', text: raw, code: 'bad_call', reason: 'A tool call needs a "name" and an "arguments" object.' };
    if (!toolNames.has(call.name)) return { kind: 'invalid', text: raw, code: 'unknown_tool', reason: `There is no tool named "${call.name}". Available tools: ${[...toolNames].join(', ')}.` };
    calls.push(call);
  }
  return { kind: 'tool_calls', text: message, toolCalls: calls };
}

const CLAIMS_NO_ACCESS = /\b(?:can(?:no|')t|could(?:n't| not)|unable to|do(?:n't| not) have(?: any)?)\s+(?:access|reach|run|see|open|read)\b|\bnot (?:connected|available)\b|\/mnt\/data|\bupload\b|\b(?:share|paste) (?:the|your) (?:files?|code|output|source)/i;

/** A reply that gives up because it believes the tools cannot reach the user's files. */
export function claimsNoToolAccess(text: string): boolean {
  return CLAIMS_NO_ACCESS.test(text);
}

export const NO_ACCESS_CORRECTION = 'The agent\'s tools are connected and run on the user\'s machine, in the working directory given above. Do not ask the user for files: call the tools now.';

export function correctionPrompt(reason: string): string {
  return `${reason} Reply again with exactly one JSON object as described: {"tool_calls":[...]} or {"message":"..."}.`;
}

export function newToolCallId(): string { return `call_${randomBytes(12).toString('hex')}`; }

// ─── Streaming the "message" text out of a JSON reply ───────────────────────

const HOLD_CHARS = 240;
const MESSAGE_START = /^\s*(?:```(?:json)?\s*)?\{\s*"message"\s*:\s*"/;

/**
 * Turns Copilot's raw streamed reply into user-visible text as it arrives:
 * plain text passes straight through, and for {"message":"..."} the JSON
 * string is decoded incrementally. Tool-call JSON yields nothing (it is sent
 * once parsed). The final parse stays authoritative; see `remainder`.
 */
export class MessageStreamDecoder {
  private raw = '';
  private mode: 'undecided' | 'plain' | 'json-message' | 'silent' = 'undecided';
  private position = 0;
  private done = false;
  private emitted = '';
  private held = '';
  private released: boolean;

  /**
   * @param passPlainText stream non-JSON replies as they arrive. Off in tool
   *   mode, where plain text triggers a correction; there the first
   *   HOLD_CHARS of a message are also held back and dropped if the reply
   *   only claims it cannot reach the user's files (that triggers a correction too).
   */
  constructor(private readonly passPlainText = true) { this.released = passPlainText; }

  push(delta: string): string {
    this.raw += delta;
    if (this.mode === 'undecided') {
      const trimmed = this.raw.trimStart();
      if (!trimmed) return '';
      if (!trimmed.startsWith('{') && !trimmed.startsWith('`')) this.mode = this.passPlainText ? 'plain' : 'silent';
      else {
        const match = MESSAGE_START.exec(this.raw);
        if (match) { this.mode = 'json-message'; this.position = match[0].length; }
        else if (this.raw.length > 40 || /"(tool_calls|tool|name)"/.test(this.raw)) this.mode = 'silent';
        else return '';
      }
    }
    let out = '';
    if (this.mode === 'plain') out = delta;
    else if (this.mode === 'json-message') out = this.decode();
    if (!this.released && out) {
      this.held += out; out = '';
      if (this.held.length >= HOLD_CHARS || this.done) {
        if (claimsNoToolAccess(this.held)) { this.mode = 'silent'; this.held = ''; return ''; }
        this.released = true; out = this.held; this.held = '';
      }
    }
    this.emitted += out;
    return out;
  }

  private decode(): string {
    let out = '';
    while (!this.done && this.position < this.raw.length) {
      const char = this.raw[this.position];
      if (char === '"') { this.done = true; break; }
      if (char !== '\\') { out += char; this.position++; continue; }
      const next = this.raw[this.position + 1];
      if (next === undefined) break;
      if (next === 'u') {
        const hex = this.raw.slice(this.position + 2, this.position + 6);
        if (hex.length < 4) break;
        out += String.fromCharCode(parseInt(hex, 16)); this.position += 6; continue;
      }
      const map: Record<string, string> = { n: '\n', t: '\t', r: '\r', b: '\b', f: '\f', '"': '"', '\\': '\\', '/': '/' };
      out += map[next] ?? next; this.position += 2;
    }
    return out;
  }

  /** Text still to send once the final reply text is known ('' if the stream already covered it or diverged). */
  remainder(finalText: string): string {
    return finalText.startsWith(this.emitted) ? finalText.slice(this.emitted.length) : '';
  }

  get streamedText(): string { return this.emitted; }
}

export function estimateTokens(chars: number): number { return Math.ceil(chars / 4); }
