// The first navigation of a capture, and the deadline that bounds the capture.
//
// Both exist because of one failure (2026-12-07, producer Mac under load): the
// root goto waited for the Teams SPA's `load` event with Playwright's 30s
// default and threw, which aborted a renew whose bearers were arriving on the
// wire, and the capture timer then rejected a promise nobody awaited, so node
// exited 1 instead of the coded exit.

interface GotoPage {
  goto(url: string, opts: { waitUntil: 'domcontentloaded'; timeout: number }): Promise<unknown>;
}

/**
 * Open `url` and return once its document is parsed. A timeout is not a
 * failure here: the bearer listener and the surface loop keep working while
 * the SPA finishes, so this reports it and returns false. Anything else throws.
 */
export async function gotoRoot(
  page: GotoPage,
  url: string,
  timeoutMs: number,
  say: (line: string) => void = (line) => process.stderr.write(line),
): Promise<boolean> {
  try {
    await page.goto(url, { waitUntil: 'domcontentloaded', timeout: timeoutMs });
    return true;
  } catch (e) {
    if (!(e instanceof Error) || e.name !== 'TimeoutError') throw e;
    say(`[teams-cli login] ${url} still loading after ${timeoutMs}ms; continuing to listen\n`);
    return false;
  }
}

export interface CaptureDeadline<T> {
  promise: Promise<T>;
  resolve(v: T): void;
  cancel(): void;
}

/**
 * A promise that rejects with `makeError()` after `ms` unless resolved first.
 * It is observed at creation, so a capture that fails before awaiting it can
 * never crash the process with an unhandled rejection; `cancel` stops the timer.
 */
export function captureDeadline<T>(ms: number, makeError: () => Error): CaptureDeadline<T> {
  let resolveFn!: (v: T) => void;
  let timer: ReturnType<typeof setTimeout> | undefined;
  const promise = new Promise<T>((resolve, reject) => {
    resolveFn = resolve;
    timer = setTimeout(() => reject(makeError()), ms);
  });
  promise.catch(() => {});
  const cancel = () => {
    if (timer) clearTimeout(timer);
    timer = undefined;
  };
  return {
    promise,
    resolve: (v: T) => {
      cancel();
      resolveFn(v);
    },
    cancel,
  };
}
