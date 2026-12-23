/**
 * The timers a test file leaves armed, so they can be cancelled before its fake page is taken away.
 *
 * The pane arms an 80 ms timer to redraw its preview. A file whose last test ends inside those 80 ms had it fire after jsdom was
 * gone: "document is not defined", which Vitest counts as an unhandled error and fails the run for, with every test green (CI on
 * main, 2026-12-23: 10,132 passed, 1 error, and the deploy was skipped). Which file it hits is a matter of timing, so it is
 * ended once for all of them, in `test/setup.ts`, and not in the file that was unlucky.
 */
type Handle = ReturnType<typeof setTimeout>;

const armed = new Set<Handle>();

/** Remember every timeout armed from here on, until it runs or `cancelPendingTimers` is called. */
export function trackTimers(target: { setTimeout: typeof setTimeout } = globalThis): void {
  const real = target.setTimeout;
  const tracked = (fn: (...args: unknown[]) => void, ms?: number, ...args: unknown[]): Handle => {
    const handle: Handle = real(() => {
      armed.delete(handle);
      fn(...args);
    }, ms);
    armed.add(handle);
    return handle;
  };
  target.setTimeout = Object.assign(tracked, real) as unknown as typeof setTimeout;
}

/** Cancel what is still armed, and say how many that was. */
export function cancelPendingTimers(): number {
  const n = armed.size;
  for (const handle of armed) clearTimeout(handle);
  armed.clear();
  return n;
}
