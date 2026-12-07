// test_scripts/auth/root-nav.test.ts
//
// 2026-12-07 22:15 to 23:58: every scheduled renew on the producer Mac died at
// `page.goto(TEAMS_ROOT)`, which waited for the Teams SPA's `load` event with
// Playwright's 30s default on a busy machine. The throw skipped `await captured`,
// so the 90s capture timer later rejected a promise nobody observed and node
// exited 1 instead of the coded exit, after the renew had already given up.

import { describe, it, expect, vi } from 'vitest';

import { gotoRoot, captureDeadline } from '../../src/auth/root-nav';

function timeoutError(): Error {
  const e = new Error('page.goto: Timeout 30000ms exceeded.');
  e.name = 'TimeoutError';
  return e;
}

describe('gotoRoot', () => {
  it('waits for domcontentloaded, not load, within the given budget', async () => {
    const goto = vi.fn().mockResolvedValue(null);
    await gotoRoot({ goto }, 'https://teams.cloud.microsoft/', 60000, () => {});
    expect(goto).toHaveBeenCalledWith('https://teams.cloud.microsoft/', {
      waitUntil: 'domcontentloaded',
      timeout: 60000,
    });
  });

  it('keeps going when the page is slow to load, because bearers arrive on the wire anyway', async () => {
    const say = vi.fn();
    const goto = vi.fn().mockRejectedValue(timeoutError());
    await expect(gotoRoot({ goto }, 'https://teams.cloud.microsoft/', 10, say)).resolves.toBe(
      false,
    );
    expect(say).toHaveBeenCalledWith(expect.stringContaining('still loading'));
  });

  it('still throws anything that is not a timeout', async () => {
    const goto = vi.fn().mockRejectedValue(new Error('net::ERR_NAME_NOT_RESOLVED'));
    await expect(gotoRoot({ goto }, 'https://x/', 10, () => {})).rejects.toThrow(
      'ERR_NAME_NOT_RESOLVED',
    );
  });
});

describe('captureDeadline', () => {
  it('rejects with the given error when awaited past the deadline', async () => {
    const d = captureDeadline<string>(5, () => new Error('no bearer'));
    await expect(d.promise).rejects.toThrow('no bearer');
  });

  it('never surfaces as an unhandled rejection when nobody awaits it', async () => {
    const seen: unknown[] = [];
    const onUnhandled = (r: unknown) => seen.push(r);
    process.on('unhandledRejection', onUnhandled);
    try {
      captureDeadline<string>(5, () => new Error('no bearer'));
      await new Promise((r) => setTimeout(r, 30));
    } finally {
      process.off('unhandledRejection', onUnhandled);
    }
    expect(seen).toEqual([]);
  });

  it('resolves with the captured value and stops its timer', async () => {
    const make = vi.fn(() => new Error('late'));
    const d = captureDeadline<string>(20, make);
    d.resolve('token');
    await expect(d.promise).resolves.toBe('token');
    await new Promise((r) => setTimeout(r, 40));
    expect(make).not.toHaveBeenCalled();
  });

  it('cancel stops the timer, so a renew that failed early cannot fire it later', async () => {
    const make = vi.fn(() => new Error('late'));
    const d = captureDeadline<string>(10, make);
    d.cancel();
    await new Promise((r) => setTimeout(r, 30));
    expect(make).not.toHaveBeenCalled();
  });
});
