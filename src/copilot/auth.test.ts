import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import { copilotLoginTimeouts, isActiveProfileLock } from './auth.js';

describe('Copilot browser safety', () => {
  it('treats a live dangling Chromium lock symlink as active', () => {
    const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'copilot-lock-'));
    const lock = path.join(directory, 'SingletonLock');
    try {
      fs.symlinkSync(`host-${process.pid}`, lock);
      expect(isActiveProfileLock(lock)).toBe(true);
    } finally {
      fs.unlinkSync(lock);
      fs.rmdirSync(directory);
    }
  });

  it('allows dead locks and reserves the visible-login remainder', () => {
    const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'copilot-lock-'));
    const lock = path.join(directory, 'SingletonLock');
    try {
      fs.symlinkSync('host-999999', lock);
      expect(isActiveProfileLock(lock)).toBe(false);
      expect(copilotLoginTimeouts(300_000)).toEqual({ headlessMs: 30_000, visibleMs: 270_000 });
    } finally {
      fs.unlinkSync(lock);
      fs.rmdirSync(directory);
    }
  });
});
