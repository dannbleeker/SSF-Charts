/**
 * The stop flag a run polls, and the error that unwinds it.
 */
import { trace } from "../core/trace";

const STOPPED_KEY = "__powerchartStopped";

/**
 * Whether the user has asked the work in flight to stop.
 *
 * Cooperative: Office.js has no abort, so a `context.sync()` already handed to PowerPoint runs to completion (or to its
 * deadline, `host-timing.ts`). A stop takes effect between batches, or, where the wait is wrapped in `withStopGrace`,
 * `STOP_GRACE_MS` after the host says nothing about the batch. Module state: one pane, one operation at a time.
 * `guard()` clears it before every action.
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

/** The error a stopped render throws. Marked with an own property, not `instanceof`: a marker survives re-wrapping. */
function stopped(): Error {
  const e = new Error("Stopped.") as Error & Record<string, unknown>;
  e[STOPPED_KEY] = true;
  return e;
}

/**
 * `work`, or `whenStopped` the moment a Stop is requested (at once when one already is). For a wait with no batch
 * boundary, such as a host read bounded only by its deadline: the read keeps running, but the caller is released.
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

/** `err` marked as the user's own stop, whatever else it carries (what a sweep left); a fresh stop when it cannot be marked. */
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
 * Be woken by the NEXT Stop, whether or not one is already pending; returns how to stop listening. For a wait that
 * belongs to the unwind a Stop causes (the view-settle wait) and must end only on a Stop pressed DURING it.
 */
export function onNextStop(wake: () => void): () => void {
  stopWaiters.add(wake);
  return () => {
    stopWaiters.delete(wake);
  };
}

/**
 * `work`, unless a Stop is requested and it has still not answered `graceMs` later: then the caller is released with the
 * user's own stop. For a write, which is not cut off the moment it is asked: a host that is answering finishes its batch.
 */
export function withStopGrace<T>(work: Promise<T>, graceMs: number): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  let release: () => void = () => {};
  const given = new Promise<never>((_, reject) => {
    release = () => {
      timer ??= setTimeout(() => reject(stopped()), graceMs);
    };
  });
  if (stopRequested) release();
  else stopWaiters.add(release);
  return Promise.race([work, given]).finally(() => {
    stopWaiters.delete(release);
    clearTimeout(timer);
  });
}
