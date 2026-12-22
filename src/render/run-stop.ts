/**
 * The stop flag a run polls, and the error that unwinds it.
 */
import { trace } from "../core/trace";

const STOPPED_KEY = "__powerchartStopped";

/**
 * Whether the user has asked the work in flight to stop.
 *
 * Cooperative, and it has to be: Office.js has no abort. A `context.sync()`
 * already handed to PowerPoint runs to completion (or to `BATCH_TIMEOUT_MS`)
 * whatever we want, so the only honest place to stop is BETWEEN batches — and
 * the only honest promise to make the user is "no more after this one".
 *
 * Module state rather than a token threaded through every signature, for the
 * same reason `lastAddsLost` is: one pane, one host, one operation at a time.
 * `guard()` clears it before every action, so a stop can never leak into the
 * next one.
 */
let stopRequested = false;

/** Waits that end the moment a Stop is requested (`untilStopped`). */
const stopWaiters = new Set<() => void>();

/** Ask the render in flight to stop at its next batch boundary. */
export function requestStop(): void {
  stopRequested = true;
  trace("pane", "stop requested", {});
  for (const wake of [...stopWaiters]) wake();
}

/** Clear any pending stop. Called at the start of every guarded pane action. */
export function resetStop(): void {
  stopRequested = false;
}

export function isStopRequested(): boolean {
  return stopRequested;
}

/**
 * The error a stopped render throws.
 *
 * Marked with an own property rather than an `instanceof` check: the same
 * reason `wreckageOf` uses one. `wreck()` may re-carry a stall on a fresh Error
 * of its own, and a marker survives that where a subclass would not.
 */
function stopped(): Error {
  const e = new Error("Stopped.") as Error & Record<string, unknown>;
  e[STOPPED_KEY] = true;
  return e;
}

/**
 * `work`, or `whenStopped` the moment a Stop is requested (at once when one already is). For a wait that has no
 * batch boundary of its own, a host read bounded only by its deadline (45 s on a wedged host): the read keeps running
 * unanswered, which is all a host read can do, but the caller is no longer held by it.
 */
export function untilStopped<T>(work: Promise<T>, whenStopped: T): Promise<T> {
  if (stopRequested) return Promise.resolve(whenStopped);
  let wake: () => void = () => {};
  const stop = new Promise<T>((resolve) => {
    wake = () => resolve(whenStopped);
    stopWaiters.add(wake);
  });
  return Promise.race([work, stop]).finally(() => stopWaiters.delete(wake));
}

/** `err` marked as the user's own stop, whatever else it carries (a wreckage, what a sweep left); a fresh stop when it cannot be marked. */
export function asStopped(err: unknown): Error {
  if (err && typeof err === "object") {
    try {
      (err as Record<string, unknown>)[STOPPED_KEY] = true;
      return err as Error;
    } catch {
      /* frozen error: a plain stop */
    }
  }
  return stopped();
}

/** True when this error is the user's own stop, not a host failure. */
export function isStopped(err: unknown): boolean {
  if (!err || typeof err !== "object") return false;
  return Object.prototype.hasOwnProperty.call(err, STOPPED_KEY);
}

/** Throw if a stop is pending. Call at a point where stopping is SAFE. */
export function throwIfStopped(): void {
  if (stopRequested) throw stopped();
}

/**
 * Be woken by the NEXT Stop, whether or not one is already pending; returns how to stop listening.
 *
 * `untilStopped` answers at once when a Stop is already standing, which is right for a wait that has no business starting. A wait
 * that belongs to the unwind a Stop causes (the view-settle wait before the call that puts the view back) does have business,
 * and must end only when the user presses Stop DURING it.
 */
export function onNextStop(wake: () => void): () => void {
  stopWaiters.add(wake);
  return () => {
    stopWaiters.delete(wake);
  };
}
