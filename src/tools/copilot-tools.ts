/** MCP tools for the experimental Copilot WebSocket bridge. */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolContext, ToolResult } from './index.js';
import { ErrorCode, createError } from '../types/errors.js';
import { loginCopilot, refreshCopilotHeadless } from '../copilot/auth.js';
import { sendCopilotChat, CopilotClientError, COPILOT_THINK_DEEPER_TIMEOUT_MS } from '../copilot/client.js';
import { COPILOT_MODES, isCopilotConversationId } from '../copilot/protocol.js';
import { readCopilotSession } from '../copilot/session.js';

export const CopilotLoginInputSchema = z.object({
  forceNew: z.boolean().optional().default(false),
});
export const CopilotChatInputSchema = z.object({
  prompt: z.string().trim().min(1, 'Prompt cannot be empty').max(20_000),
  mode: z.enum(COPILOT_MODES).optional().default('think_deeper'),
  conversationId: z.string().trim().refine(isCopilotConversationId, 'conversationId must be a conversationId returned by an earlier copilot_chat call').optional(),
});

const COPILOT_SUGGESTION = 'Call copilot_login, then retry the Copilot request.';

function copilotError(code: ErrorCode, message: string, retryable = false): ToolResult {
  return { success: false, error: createError(code, message, { retryable, suggestions: [COPILOT_SUGGESTION] }) };
}

function mapClientError(error: unknown): ToolResult {
  if (error instanceof CopilotClientError) {
    if (error.reason === 'missing_session') return copilotError(ErrorCode.AUTH_REQUIRED, 'Copilot is not logged in.');
    if (error.reason === 'expired_session') return copilotError(ErrorCode.AUTH_EXPIRED, 'Copilot session expired.');
    if (error.reason === 'throttled') return copilotError(ErrorCode.RATE_LIMITED, 'Copilot is rate-limiting this account; wait a few minutes before retrying.', true);
    if (error.reason === 'timeout') return copilotError(ErrorCode.TIMEOUT, 'Copilot request timed out.', true);
    if (error.reason === 'backend') return copilotError(ErrorCode.API_ERROR, 'Copilot backend returned an error.', true);
    if (error.reason === 'unsupported_runtime') return copilotError(ErrorCode.UNKNOWN, 'Copilot requires Node 22 or newer with native WebSocket support.');
    return copilotError(ErrorCode.NETWORK_ERROR, 'Copilot connection failed.', true);
  }
  return copilotError(ErrorCode.UNKNOWN, 'Copilot request failed.');
}

const loginDefinition: Tool = {
  name: 'copilot_login',
  description: 'Sign in to the experimental Microsoft Copilot bridge. This uses a separate Copilot browser capture even when Teams uses the same Microsoft account.',
    inputSchema: { type: 'object', properties: { forceNew: { type: 'boolean' } } },
};
const chatDefinition: Tool = {
  name: 'copilot_chat',
  description: 'Send one prompt to Microsoft Copilot and return final text, with an optional response mode. Each reply returns a conversationId; pass it back to continue that conversation, or omit it to start a new one. Copilot keeps every conversation in the signed-in user\'s history and can recall earlier conversations even in a new one, so do not treat a new conversation as a clean slate. When the request carries a progressToken, the reply also streams as progress notifications whose message is the newly added text (progress counts streamed characters); the final text stays authoritative. Experimental private WebSocket bridge.',
  inputSchema: {
    type: 'object',
    properties: {
      prompt: { type: 'string', minLength: 1 },
      conversationId: {
        type: 'string',
        description: 'conversationId from an earlier copilot_chat reply, to continue that conversation. Omit to start a new conversation.',
      },
      mode: {
        type: 'string',
        enum: [...COPILOT_MODES],
        description: 'Response mode from the Copilot web selector: think_deeper (default; thinks longer for better answers, slower), auto (Copilot decides how long to think), quick_response (answers right away).',
      },
    },
    required: ['prompt'],
  },
};
const statusDefinition: Tool = {
  name: 'copilot_status',
  description: 'Report whether an encrypted Copilot browser session is available, expired, or absent.',
  inputSchema: { type: 'object', properties: {} },
};

async function handleLogin(input: z.infer<typeof CopilotLoginInputSchema>): Promise<ToolResult> {
  try {
    const session = await loginCopilot({ forceNew: input.forceNew });
    return { success: true, data: { message: 'Copilot login completed.', expiresAt: session.expiresAt } };
  } catch { return copilotError(ErrorCode.AUTH_REQUIRED, 'Copilot login was not completed.'); }
}

async function handleChat(input: z.infer<typeof CopilotChatInputSchema>, ctx?: ToolContext): Promise<ToolResult> {
  let session;
  try { session = readCopilotSession(0); } catch { return copilotError(ErrorCode.AUTH_REQUIRED, 'Copilot session is unavailable.'); }
  if (!session || session.expiresAt <= Date.now()) {
    try { session = await refreshCopilotHeadless(30_000); }
    catch { return copilotError(ErrorCode.AUTH_EXPIRED, 'Copilot session expired and automatic refresh failed.'); }
  }
  try {
    const timeoutMs = input.mode === 'think_deeper' ? COPILOT_THINK_DEEPER_TIMEOUT_MS : 120_000;
    const report = ctx?.reportProgress;
    let streamedChars = 0;
    const options = {
      mode: input.mode,
      ...(input.conversationId ? { conversationId: input.conversationId } : {}),
      ...(report ? { onDelta: (delta: string) => { streamedChars += delta.length; report(streamedChars, delta); } } : {}),
    };
    const result = await sendCopilotChat(input.prompt, session, timeoutMs, options);
    return { success: true, data: { text: result.text, conversationId: result.conversationId, correlationId: result.correlationId, mode: input.mode } };
  } catch (error) { return mapClientError(error); }
}

async function handleStatus(): Promise<ToolResult> {
  let session;
  try { session = readCopilotSession(0); } catch { return copilotError(ErrorCode.AUTH_REQUIRED, 'Copilot session is unavailable.'); }
  if (!session) return { success: true, data: { status: 'not_logged_in', available: false } };
  if (session.expiresAt <= Date.now()) return { success: true, data: { status: 'expired', available: false, expiresAt: session.expiresAt } };
  return { success: true, data: { status: 'available', available: true, expiresAt: session.expiresAt } };
}

export const copilotLoginTool: RegisteredTool<typeof CopilotLoginInputSchema> = { definition: loginDefinition, schema: CopilotLoginInputSchema, handler: handleLogin };
export const copilotChatTool: RegisteredTool<typeof CopilotChatInputSchema> = { definition: chatDefinition, schema: CopilotChatInputSchema, handler: handleChat };
export const copilotStatusTool: RegisteredTool<z.ZodObject<Record<string, never>>> = { definition: statusDefinition, schema: z.object({}), handler: handleStatus };
export const copilotTools = [copilotLoginTool, copilotChatTool, copilotStatusTool];
