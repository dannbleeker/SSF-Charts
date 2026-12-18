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

/** Ask the render in flight to stop at its next batch boundary. */
export function requestStop(): void {
  stopRequested = true;
  trace("pane", "stop requested", {});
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

/** True when this error is the user's own stop, not a host failure. */
export function isStopped(err: unknown): boolean {
  if (!err || typeof err !== "object") return false;
  return Object.prototype.hasOwnProperty.call(err, STOPPED_KEY);
}

/** Throw if a stop is pending. Call at a point where stopping is SAFE. */
export function throwIfStopped(): void {
  if (stopRequested) throw stopped();
}
