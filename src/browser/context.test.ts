import { describe, expect, it, vi } from 'vitest';

const mocks = vi.hoisted(() => ({
  writeSessionState: vi.fn(),
  clearRegionCache: vi.fn(),
}));

vi.mock('../auth/session-store.js', () => ({
  CONFIG_DIR: '/tmp/teams-mcp-context-test',
  ensureUserDataDir: vi.fn(),
  writeSessionState: mocks.writeSessionState,
}));

vi.mock('../utils/auth-guards.js', () => ({
  clearRegionCache: mocks.clearRegionCache,
}));

import { closeBrowser } from './context.js';

function manager(storageState: () => Promise<unknown>, close: () => Promise<void>) {
  return {
    browser: null,
    context: { storageState, close },
    page: {},
    isNewSession: true,
    persistent: true,
  } as never;
}

describe('closeBrowser cleanup', () => {
  it('closes the context when session capture fails and preserves the capture error', async () => {
    const captureError = new Error('encrypted session write failed');
    const close = vi.fn().mockRejectedValue(new Error('context close failed'));
    const storageState = vi.fn().mockRejectedValue(captureError);

    await expect(closeBrowser(manager(storageState, close), true)).rejects.toBe(captureError);
    expect(close).toHaveBeenCalledOnce();
  });

  it('surfaces a close failure when session capture succeeds', async () => {
    const closeError = new Error('context close failed');
    const close = vi.fn().mockRejectedValue(closeError);
    const storageState = vi.fn().mockResolvedValue({ cookies: [], origins: [] });

    await expect(closeBrowser(manager(storageState, close), true)).rejects.toBe(closeError);
    expect(mocks.writeSessionState).toHaveBeenCalled();
    expect(close).toHaveBeenCalledOnce();
  });
});
