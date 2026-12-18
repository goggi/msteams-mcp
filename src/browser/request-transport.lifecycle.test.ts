import { chromium, type Browser } from 'playwright';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { browserFetch, closeBrowserTransport } from './request-transport.js';

vi.mock('playwright', () => ({ chromium: { launch: vi.fn() } }));

function browserFixture() {
  const page = {
    route: vi.fn().mockResolvedValue(undefined),
    goto: vi.fn().mockResolvedValue(undefined),
    unroute: vi.fn().mockResolvedValue(undefined),
    evaluate: vi.fn().mockResolvedValue({ ok: true, status: 200, body: 'ok' }),
  };
  const context = {
    newPage: vi.fn().mockResolvedValue(page),
    exposeBinding: vi.fn().mockResolvedValue(undefined),
  };
  const browser = {
    newContext: vi.fn().mockResolvedValue(context),
    close: vi.fn().mockResolvedValue(undefined),
  };
  return { page, context, browser, instance: browser as unknown as Browser };
}

describe('Browser transport lifecycle', () => {
  afterEach(async () => {
    await closeBrowserTransport();
    vi.resetAllMocks();
  });

  it('cancels a request during Chrome launch without dispatching it', async () => {
    const { instance, page } = browserFixture();
    let finishLaunch!: (browser: Browser) => void;
    vi.mocked(chromium.launch).mockReturnValue(new Promise((resolve) => { finishLaunch = resolve; }));
    const signal = new AbortController();
    const result = browserFetch('https://example.invalid/write', { method: 'POST', signal: signal.signal });

    signal.abort();
    finishLaunch(instance);
    await expect(result).rejects.toMatchObject({ name: 'AbortError' });

    const response = await browserFetch('https://example.invalid/read');
    expect(await response.text()).toBe('ok');
    expect(page.evaluate).toHaveBeenCalledTimes(1);
    expect(page.evaluate.mock.calls[0]?.[1]).toMatchObject({ url: 'https://example.invalid/read' });
  });

  it.each(['context', 'binding'] as const)('closes Chrome and can recover after a %s initialization failure', async (step) => {
    const failed = browserFixture();
    const recovered = browserFixture();
    const operation = step === 'context' ? failed.browser.newContext : failed.context.exposeBinding;
    operation.mockRejectedValueOnce(new Error('initialization failed'));
    vi.mocked(chromium.launch).mockResolvedValueOnce(failed.instance).mockResolvedValueOnce(recovered.instance);

    await expect(browserFetch('https://example.invalid/read')).rejects.toThrow('initialization failed');
    expect(failed.browser.close).toHaveBeenCalledTimes(1);
    expect(failed.page.evaluate).not.toHaveBeenCalled();

    const response = await browserFetch('https://example.invalid/read');
    expect(await response.text()).toBe('ok');
    expect(chromium.launch).toHaveBeenCalledTimes(2);
  });
});
