import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import {
  ConversationIndex, MessageStreamDecoder, claimsNoToolAccess, trimAgentInstructions, MAX_TOOL_RESULT_CHARS, parseReply, renderFollowUp, renderFullPrompt, validateChatRequest,
  type OpenAiMessage,
} from './openai-shim.js';

const tools = new Set(['read', 'edit']);

describe('parseReply', () => {
  it('parses tool calls, single-call shorthand, fenced JSON and messages', () => {
    expect(parseReply('{"tool_calls":[{"name":"read","arguments":{"filePath":"a.js"}}]}', tools))
      .toEqual({ kind: 'tool_calls', text: '', toolCalls: [{ name: 'read', arguments: { filePath: 'a.js' } }] });
    expect(parseReply('```json\n{"tool":"read","arguments":{"filePath":"a.js"}}\n```', tools).kind).toBe('tool_calls');
    expect(parseReply('{"tool_calls":[{"function":{"name":"edit","arguments":"{\\"x\\":1}"}}]}', tools))
      .toMatchObject({ kind: 'tool_calls', toolCalls: [{ name: 'edit', arguments: { x: 1 } }] });
    expect(parseReply('{"message":"All done."}', tools)).toEqual({ kind: 'message', text: 'All done.', toolCalls: [] });
    expect(parseReply('Plain answer.', new Set())).toEqual({ kind: 'message', text: 'Plain answer.', toolCalls: [] });
    expect(parseReply('I ran it in my sandbox.', tools)).toMatchObject({ kind: 'invalid', reason: expect.stringContaining('plain text') });
  });

  it('recognises replies that claim the tools cannot reach the files', () => {
    expect(claimsNoToolAccess("I couldn't access the project's files from the available environment.")).toBe(true);
    expect(claimsNoToolAccess('test.js isn\'t available in the accessible workspace (/mnt/data).')).toBe(true);
    expect(claimsNoToolAccess('Please upload test.js.')).toBe(true);
    expect(claimsNoToolAccess('Fixed the off-by-one in math.js; the test passes now.')).toBe(false);
  });

  it('flags broken JSON, unknown tools and empty objects for a correction turn', () => {
    expect(parseReply('{"tool_calls":[', tools)).toMatchObject({ kind: 'invalid', reason: expect.stringContaining('not valid JSON') });
    expect(parseReply('{"tool_calls":[{"name":"rm","arguments":{}}]}', tools)).toMatchObject({ kind: 'invalid', reason: expect.stringContaining('read, edit') });
    expect(parseReply('{}', tools).kind).toBe('invalid');
  });
});

describe('MessageStreamDecoder', () => {
  it('decodes the message string of a JSON reply incrementally, across escape boundaries', () => {
    const decoder = new MessageStreamDecoder();
    const out = ['{"mess', 'age": "Line one\\', 'nLine \\"two\\" \\u00e9', '"}'].map(delta => decoder.push(delta)).join('|');
    expect(out).toBe('|Line one|\nLine "two" é|');
    expect(decoder.remainder('Line one\nLine "two" é')).toBe('');
  });

  it('passes plain text through and keeps tool-call JSON silent', () => {
    const plain = new MessageStreamDecoder();
    expect(plain.push('Hello')).toBe('Hello');
    expect(plain.push(' there')).toBe(' there');
    const toolMode = new MessageStreamDecoder(false);
    expect(toolMode.push('Plain text in tool mode')).toBe('');
    expect(toolMode.remainder('Final message')).toBe('Final message');
    const refusal = new MessageStreamDecoder(false);
    expect(refusal.push('{"message":"I couldn\'t access your local project, please upload the files."}')).toBe('');
    expect(refusal.streamedText).toBe('');
    const answer = new MessageStreamDecoder(false);
    expect(answer.push('{"message":"Fixed the loop bound."}')).toBe('Fixed the loop bound.');
    const calls = new MessageStreamDecoder();
    expect(calls.push('{"tool_calls":[{"name":"read",')).toBe('');
    expect(calls.push('"arguments":{}}]}')).toBe('');
  });
});

describe('conversation reuse', () => {
  const system: OpenAiMessage = { role: 'system', content: 'You are a coding agent.' };
  const user: OpenAiMessage = { role: 'user', content: [{ type: 'text', text: 'Fix the test.' }] };
  const reply: OpenAiMessage = { role: 'assistant', content: '', tool_calls: [{ id: 'call_1', type: 'function', function: { name: 'read', arguments: '{"filePath":"a.js"}' } }] };
  const result: OpenAiMessage = { role: 'tool', tool_call_id: 'call_1', content: 'x'.repeat(MAX_TOOL_RESULT_CHARS + 10) };

  it('continues the conversation that produced the replayed assistant turn and sends only new messages', () => {
    const index = new ConversationIndex();
    expect(index.resolve([system, user])).toBeNull();
    index.remember([system, user], reply, 'conv-1');
    const replayed: OpenAiMessage = { ...reply, content: null };
    const resumed = index.resolve([system, user, replayed, result]);
    expect(resumed).toEqual({ conversationId: 'conv-1', newMessages: [result] });
    const followUp = renderFollowUp(resumed!.newMessages, [system, user, replayed, result], true);
    expect(followUp).toContain('[result of read call call_1]');
    expect(followUp).toContain('more characters cut by the bridge');
    expect(followUp).not.toContain('You are a coding agent');
  });

  it('starts fresh when earlier history was edited', () => {
    const index = new ConversationIndex();
    index.remember([system, user], reply, 'conv-1');
    expect(index.resolve([system, { role: 'user', content: 'Something else.' }, reply, result])).toBeNull();
  });

  it('keeps the map across restarts in a 0600 file without message text', () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'shim-conv-'));
    try {
      const file = path.join(dir, 'conversations.json');
      const id = '6fb249ac-0000-4000-8000-000000000001';
      new ConversationIndex(undefined, file).remember([system, user], reply, id);
      expect(fs.statSync(file).mode & 0o777).toBe(0o600);
      const stored = fs.readFileSync(file, 'utf8');
      expect(stored).not.toContain('Fix the test');
      expect(stored).not.toContain('coding agent');
      const reloaded = new ConversationIndex(undefined, file);
      expect(reloaded.resolve([system, user, reply, result])?.conversationId).toBe(id);
      expect(reloaded.known.map(entry => entry.conversationId)).toEqual([id]);
    } finally { fs.rmSync(dir, { recursive: true, force: true }); }
  });

  it('ignores a corrupt or foreign map file', () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'shim-conv-'));
    try {
      const file = path.join(dir, 'conversations.json');
      fs.writeFileSync(file, '{not json');
      expect(new ConversationIndex(undefined, file).resolve([system, user, reply, result])).toBeNull();
      fs.writeFileSync(file, JSON.stringify({ version: 1, entries: [['abc', 'not-a-uuid']] }));
      expect(new ConversationIndex(undefined, file).known).toEqual([]);
    } finally { fs.rmSync(dir, { recursive: true, force: true }); }
  });
});

describe('renderFullPrompt and validation', () => {
  it('includes instructions, tools, protocol and transcript', () => {
    const request = validateChatRequest({
      model: 'copilot-quick', stream: true,
      messages: [{ role: 'system', content: 'Be brief.' }, { role: 'user', content: 'Hi' }],
      tools: [{ type: 'function', function: { name: 'read', description: 'Read a file', parameters: { type: 'object' } } }],
    });
    const prompt = renderFullPrompt(request);
    expect(prompt).toContain('<agent_instructions>\nBe brief.');
    expect(prompt).toContain('### read\nRead a file');
    expect(prompt).toContain('{"tool_calls":');
    expect(prompt).toContain('[user]\nHi');
  });

  it('rejects unknown models and malformed messages', () => {
    expect(() => validateChatRequest({ model: 'gpt-4', messages: [{ role: 'user', content: 'x' }] })).toThrow('Unknown model');
    expect(() => validateChatRequest({ model: 'copilot-quick', messages: [{ role: 'robot' }] })).toThrow('supported role');
  });
});

describe('trimAgentInstructions', () => {
  const system = [
    'You are an AI agent running in OpenCode.',
    '# Harness\n- Prefer dedicated tools.',
    '# Code Mode\n\nThe tools below only work inside `execute`.\n- search(query: string)',
    '<mcp_instructions>\n<server name="local-setup">Private local MCP details.</server>\n</mcp_instructions>',
    'Skills provide specialized instructions.\n<available_skills>\n  <skill>\n    <id>pdf</id>\n    <name>pdf</name>\n    <description>Work with PDF files. Use it whenever a PDF is involved.\n    More detail.</description>\n  </skill>\n</available_skills>',
    'Instructions from: ~/AGENTS.md\n# User instructions\n- Be brief.',
    '<env>\n  Working directory: /work/app\n</env>',
  ].join('\n\n');

  it('drops Code Mode and MCP instructions, compacts skills and keeps the rest', () => {
    const out = trimAgentInstructions(system);
    expect(out).not.toContain('Code Mode');
    expect(out).not.toContain('Private local MCP details');
    expect(out).toContain('<available_skills>\n- pdf: Work with PDF files.\n</available_skills>');
    for (const kept of ['# Harness', 'Skills provide', '# User instructions\n- Be brief.', 'Working directory: /work/app']) expect(out).toContain(kept);
  });

  it('hides the execute tool from the full prompt unless trimming is off', () => {
    const request = validateChatRequest({
      model: 'copilot-quick', messages: [{ role: 'system', content: system }, { role: 'user', content: 'Hi' }],
      tools: ['read', 'execute'].map(name => ({ type: 'function', function: { name, description: `${name} tool` } })),
    });
    expect(renderFullPrompt(request)).not.toContain('### execute');
    expect(renderFullPrompt(request)).toContain('### read');
    const full = renderFullPrompt(request, { trim: false });
    expect(full).toContain('### execute');
    expect(full).toContain('Private local MCP details');
  });
});

