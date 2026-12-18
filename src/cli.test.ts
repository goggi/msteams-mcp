import { describe, expect, it } from 'vitest';
import { parseArgs, timeoutForTool } from './cli.js';

describe('Browser mode flag', () => {
  it('accepts a bare flag before a command or shortcut argument', () => {
    const original = process.argv;
    try {
      for (const flags of [
        ['--browser', 'search', 'hello', '--json'],
        ['search', '--browser', 'hello', '--json'],
        ['search', 'hello', '--browser', '--json'],
      ]) {
        process.argv = ['node', 'cli', ...flags];
        const parsed = parseArgs();
        expect(parsed.toolName).toBe('teams_search');
        expect(parsed.args).toEqual({ query: 'hello' });
        expect(parsed.browser).toBe(true);
        expect(parsed.json).toBe(true);
      }
    } finally {
      process.argv = original;
    }
  });

  it('keeps explicit boolean values', () => {
    const original = process.argv;
    try {
      for (const value of ['true', 'false']) {
        process.argv = ['node', 'cli', 'teams_list_chats', '--browser', value, '--limit', '3'];
        const parsed = parseArgs();
        expect(parsed.args).toEqual({ limit: 3 });
        expect(parsed.browser).toBe(value === 'true');
      }
    } finally {
      process.argv = original;
    }
  });
});

describe('Copilot CLI routing', () => {
  it('preserves the copilot_ tool prefix and prompt argument', () => {
    const original = process.argv;
    process.argv = ['node', 'cli', 'copilot_chat', 'hello'];
    try {
      const parsed = parseArgs();
      expect(parsed.toolName).toBe('copilot_chat');
      expect(parsed.args).toEqual({ prompt: 'hello' });
    } finally {
      process.argv = original;
    }
  });

  it('maps the Copilot response mode flag', () => {
    const original = process.argv;
    process.argv = ['node', 'cli', 'copilot_chat', 'hello', '--mode', 'think_deeper'];
    try {
      const parsed = parseArgs();
      expect(parsed.args.mode).toBe('think_deeper');
      expect(parsed.primaryArg).toBe('hello');
    } finally {
      process.argv = original;
    }
  });

  it('treats --stream as a boolean flag in any position', () => {
    const original = process.argv;
    try {
      for (const argv of [
        ['node', 'cli', 'copilot_chat', '--stream', 'hello', '--mode', 'quick_response'],
        ['node', 'cli', 'copilot_chat', 'hello', '--stream', '--mode', 'quick_response'],
        ['node', 'cli', 'copilot_chat', 'hello', '--mode', 'quick_response', '--stream'],
      ]) {
        process.argv = argv;
        const parsed = parseArgs();
        expect(parsed.stream).toBe(true);
        expect(parsed.args).toEqual({ prompt: 'hello', mode: 'quick_response' });
      }
    } finally {
      process.argv = original;
    }
  });

  it('gives silent auth renewal enough time for HTTP and headless fallback', () => {
    expect(timeoutForTool('teams_refresh_auth')).toBe(2 * 60 * 1000);
    expect(timeoutForTool('teams_status')).toBeUndefined();
  });

  it('preserves the outlook_ tool prefix and parses Outlook flags', () => {
    const original = process.argv;
    process.argv = [
      'node',
      'cli',
      'outlook_list_messages',
      '--folder',
      'inbox',
      '--unreadOnly',
      'true',
      '--limit',
      '10',
      '--from',
      'alice@tui.se',
      '--json',
    ];
    try {
      const parsed = parseArgs();
      expect(parsed.toolName).toBe('outlook_list_messages');
      expect(parsed.json).toBe(true);
      expect(parsed.args).toEqual({
        folder: 'inbox',
        unreadOnly: true,
        limit: 10,
        from: 'alice@tui.se',
      });
    } finally {
      process.argv = original;
    }
  });
});
