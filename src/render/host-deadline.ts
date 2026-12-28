/**
 * Bounding a host call: `withTimeout`, the record of a late answer, and the stall context.
 */
import { trace } from "../core/trace";
import { say } from "./said";
import { errorText } from "./office-error-text";
import { resetHostFriction, shapesDrawnOnSlide, slideDrawRate } from "./run-state";
import { BATCH_TIMEOUT_MS, READBACK_TIMEOUT_MS } from "./host-timing";
import { ppRun, step, syncsOf, syncsPerContext } from "./host-run";
import { creditedTimer, waitCredit } from "./view-settle";

/**
 * How many `withTimeout` deadlines have fired since the pane loaded. Read by diffing it around a piece of work, never by matching
 * the words of a verdict (a timeout can be reported in words that match no pattern).
 */
export let deadlinesFired = 0;

/** Test-only: forget the deadlines counted so far. */
export function _resetDeadlinesFiredForTest(): void {
  deadlinesFired = 0;
}

/** Reported when a timed-out call finally settles (see `withTimeout`). `null` while nothing has been abandoned. */
export let lastLateSync: string | null = null;

/**
 * Incremented each time a late sync is reported. Callers snapshot it around an item: two identical stalls back to back give an
 * identical `lastLateSync` string, so the string alone would read as "nothing happened".
 */
export let lastLateSyncSeq = 0;

/**
 * The run that ISSUED the call behind the most recent late sync. Captured at issue time, not at settle time, so a call that was
 * made before the run (a stalled edit of the user's) and merely answers during it is not charged to the run.
 */
export let lastLateSyncOwner: string | null = null;

/** The run currently issuing host calls, or null outside a demo run. */
let activeRun: string | null = null;

/**
 * Make `runId` the owner of the host calls issued from now on, and return the function that restores the previous owner (not null:
 * a nested run must not clear an outer owner). A function rather than a wrapper, so entering a run adds no await.
 */
export function enterActiveRun(runId: string): () => void {
  const outerRun = activeRun;
  activeRun = runId;
  return () => {
    activeRun = outerRun;
  };
}

/**
 * The last bounded call the host ANSWERED (a refusal counts), and when it finished. Every recorded draw stall was the FIRST batch
 * of a scenario's draw, so the call before it is the clue. Read at timeout time, when it still holds the previous completed call
 * (a call that never answered never writes here).
 */
export let lastAnsweredCall: string | null = null;
let lastAnsweredAt = 0;

/** How long that last answered call took. */
export let lastAnsweredMs = 0;

/**
 * What the host was doing either side of the most recent stall. `idleMs` runs from the last answer to the moment the stalled call
 * was ISSUED, not to the moment it was abandoned (that would always be the budget).
 */
export interface StallContext {
  /** The call that stalled. */
  what: string;
  /**
   * What kind of call it was, as a machine token. Consumers test this, never the wording of `what`, which changes.
   */
  op?: string;
  /** The last call the host answered before it, or null if it never has. */
  afterAnswering: string | null;
  /** Gap between that answer and this call being issued. */
  idleMs: number;
  /** How long that preceding call itself took. */
  afterAnsweringMs: number;
}

/** The `op` token every rasterise stamps on its traces and its stall; producers and consumers share this one constant. */
export const RASTERISE_OP = "rasterise";

export let lastStall: StallContext | null = null;

/** Test-only: set what the host last stalled on, so a verdict that reads it can be driven. */
export function _setLastStallForTest(v: StallContext | null): void {
  lastStall = v;
}

/**
 * Tells the two stalls apart by the sign of `idleMs` (`issued - lastAnswered`, with `lastAnswered` sampled when the deadline
 * fires). Negative means the host answered something else after this call was issued: one call is stuck while the host is alive,
 * a different fault from a host gone quiet. It happens because the pane's deck-style read is fire-and-forget and runs alongside
 * other calls. Measured: PowerPoint answered a slide listing in 44ms, 89s into a deck-style read's 90s wait.
 */
export function stallShape(idleMs: number): string {
  if (!Number.isFinite(idleMs)) return "the host had answered nothing at all yet this run";
  if (idleMs < 0)
    return `THIS CALL ALONE is stuck — the host answered something else ${Math.round(-idleMs)}ms AFTER this call was issued, while it was still waiting`;
  if (idleMs < 250) return "issued immediately after the previous answer — an ordinary sequential gap, says little";
  return `the host had already been quiet for ${Math.round(idleMs)}ms before this call went out`;
}

/**
 * Milliseconds from the host's last answer to now (Infinity if it has answered nothing). Exported so the first batch of every
 * draw can record the same gap, stalled or not: a stall's gap means nothing without that baseline.
 */
export function idleSinceLastAnswer(now = Date.now()): number {
  return lastAnsweredAt ? now - lastAnsweredAt : Infinity;
}

/** Forget the stall record. Test seam, and reset alongside the deadline count. */
export function _resetStallContextForTest(): void {
  lastAnsweredCall = null;
  lastAnsweredAt = 0;
  lastAnsweredMs = 0;
  lastStall = null;
  shapesDrawnOnSlide.clear();
  slideDrawRate.clear();
  resetHostFriction();
}

let lateSubscriber: ((msg: string) => void) | null = null;

/** Be told when a call we already gave up on finally settles. */
export function onLateSync(cb: (msg: string) => void): void {
  lateSubscriber = cb;
}

/** The most recent abandoned sync's settle promise: resolves when it reports success or a RichApi error. */
let pendingLateSyncSettle: Promise<void> | null = null;

/**
 * Wait up to `maxMs` for the last abandoned sync to report its outcome, so `lastLateSync` is current before the caller reads it.
 * Returns whether the settle landed; false when nothing is outstanding.
 */
export async function waitForLateSync(maxMs = 5_000): Promise<boolean> {
  if (!pendingLateSyncSettle) return false;
  const p = pendingLateSyncSettle;
  let settled = false;
  await Promise.race([
    p.then(() => {
      settled = true;
    }),
    new Promise<void>((r) => setTimeout(r, maxMs)),
  ]);
  return settled;
}

/** The settle of the sync abandoned most recently, taken at the moment of the call. `null` when nothing was abandoned. */
export function abandonedSync(): Promise<void> | null {
  return pendingLateSyncSettle;
}

/** Whether `settle` (an `abandonedSync()`) settled within `maxMs`; false for none. */
export async function settledWithin(settle: Promise<void> | null, maxMs: number): Promise<boolean> {
  if (!settle) return false;
  let settled = false;
  await Promise.race([
    settle.then(() => {
      settled = true;
    }),
    new Promise<void>((r) => setTimeout(r, maxMs)),
  ]);
  return settled;
}

/**
 * Reject if `p` has not settled within `ms`, so a hung host cannot hang the pane. The abandoned promise is still listened to and
 * its late outcome recorded in `lastLateSync`: Office.js reports queued-command failures on the sync and nowhere else, so that
 * error would otherwise be lost. `waitForLateSync` waits for it.
 */
export function withTimeout<T>(
  p: Promise<T>,
  ms: number,
  what: string,
  op?: string,
  quiet = false,
  /** What the call's own context has waited for the view to settle so far: the deadline is `ms` plus that. See `creditedTimer`. */
  creditOf?: () => number,
): Promise<T> {
  const started = Date.now();
  // Read now, at issue: reading it in `describe` would credit the run active when the answer arrives.
  const owner = activeRun;
  const describe = (outcome: string): void => {
    lastLateSync = `${what}: ${outcome} after ${Math.round((Date.now() - started) / 1000)}s`;
    trace("host", "a call we gave up on finally answered", { what, outcome, afterMs: Date.now() - started });
    lastLateSyncOwner = owner;
    lastLateSyncSeq += 1;
    // `quiet` is for a best-effort call whose caller went on without it: the pane shows a late answer in red, which would be a
    // false alarm after an Insert that worked. Still recorded above.
    if (!quiet) lateSubscriber?.(lastLateSync);
  };
  // An answer, not a success: a refusal still shows the host was listening.
  const answered = (): void => {
    lastAnsweredCall = what;
    lastAnsweredAt = Date.now();
    lastAnsweredMs = lastAnsweredAt - started;
  };
  return new Promise<T>((resolve, reject) => {
    let done = false;
    let clearTimer: () => void = () => undefined;
    p.then(
      (v) => {
        if (!done) {
          done = true;
          clearTimer();
          answered();
          resolve(v);
        } else {
          describe("the host eventually SUCCEEDED");
        }
      },
      (err: unknown) => {
        if (!done) {
          done = true;
          clearTimer();
          answered();
          reject(err);
        } else {
          describe(`the host eventually FAILED — ${errorText(err)}`);
        }
      },
    );
    clearTimer = creditedTimer(ms, creditOf, () => {
      if (done) return;
      done = true;
      pendingLateSyncSettle = p.then(
        () => undefined,
        () => undefined,
      );
      deadlinesFired += 1;
      // `lastAnsweredCall` still holds the previous completed call: this one never wrote to it.
      lastStall = {
        what,
        ...(op ? { op } : {}),
        afterAnswering: lastAnsweredCall,
        idleMs: lastAnsweredAt ? started - lastAnsweredAt : Infinity,
        afterAnsweringMs: lastAnsweredMs,
      };
      trace("host", "gave up waiting", {
        what,
        ...(op ? { op } : {}),
        afterMs: ms,
        afterAnswering: lastAnsweredCall ?? "nothing yet this run",
        afterAnsweringMs: lastAnsweredMs,
        idleMs: Math.round(lastStall.idleMs),
        shape: stallShape(lastStall.idleMs),
      });
      reject(new Error(say("PowerPoint did not respond while {what} ({seconds}s)", { what, seconds: ms / 1000 })));
    });
  });
}

/** A labelled sync with a deadline: `step` says where an error came from, the deadline says an answer has to come at all. */
export function boundedSync(
  context: PowerPoint.RequestContext,
  what: string,
  budgetMs = BATCH_TIMEOUT_MS,
): Promise<void> {
  syncsPerContext.set(context, syncsOf(context) + 1);
  return step(what, () => withTimeout(context.sync(), budgetMs, what, undefined, false, () => waitCredit(context)));
}

/** `PowerPoint.run` with a deadline and a name; the name is what the log carries on a timeout and `lastLateSync` credits. */
export function boundedRun<T>(
  what: string,
  fn: (context: PowerPoint.RequestContext) => Promise<T>,
  budgetMs = READBACK_TIMEOUT_MS,
  quiet = false,
): Promise<T> {
  // The deadline is the budget plus what this run's syncs waited for the view to settle; the context is known only once the callback starts.
  let own: PowerPoint.RequestContext | null = null;
  return withTimeout(
    ppRun((context) => {
      own = context;
      return fn(context);
    }),
    budgetMs,
    what,
    undefined,
    quiet,
    () => (own ? waitCredit(own) : 0),
  );
}

/** Whether `err` is `withTimeout`'s rejection: silence from the host, as against a refusal of the request. */
export function isTimeout(err: unknown): boolean {
  return err instanceof Error && /did not respond while/.test(err.message);
}

/** `message` and `sentence` as two sentences: adds the stop `message` lacks (a timeout message ends in "(45s)"), never doubles one. */
export function joinSentences(message: string, sentence: string): string {
  const m = message.trimEnd();
  return `${m}${m === "" || /[.!?:]$/.test(m) ? "" : "."} ${sentence}`.trim();
}

/**
 * What helps once PowerPoint stopped answering, said once at the end of the note of every action that failed on a timeout. The host
 * can lose changes it had already acknowledged and a crashed page does not recover by itself, so the slide has to be checked after a
 * refresh. The pane carries the same words through `t()` (`hostStalledHelp`); a test holds the two equal.
 */
export const HOST_STALLED_HELP =
  "PowerPoint stopped answering. If it shows an error or stays unresponsive, refresh the page, then check the slide.";

/**
 * A bounded MUTATION whose result is decided by re-reading the document, not by the promise. A `context.sync()` that never
 * resolves does not mean the work did not happen (office-js#1650: later syncs never resolve although the slide was added;
 * office-js#5022 reports the same for shape work after an image insert). Throwing on silence would discard work that landed and
 * send the caller to redo it, giving two copies of a chart. So silence is swallowed and the caller's verification decides; a
 * refusal still throws.
 */
export async function withTimeoutOrVerify<T>(p: Promise<T>, ms: number, what: string): Promise<void> {
  try {
    await withTimeout(p, ms, what);
  } catch (err) {
    if (!isTimeout(err)) throw err;
    trace("host", "no answer — asking the document what actually happened", { what, waitedMs: ms });
  }
}

/**
 * A sync with a deadline and nothing else, for a call that only observes: `boundedSync` books a failure as host friction and
 * `withTimeout` books a missed deadline as a stall, and an observation must move neither. It does record an answer (a refusal
 * included) as the last answered call.
 */
export async function bareSync(context: PowerPoint.RequestContext, budgetMs: number, what: string): Promise<void> {
  syncsPerContext.set(context, syncsOf(context) + 1);
  const startedAt = Date.now();
  const sync = context.sync();
  // A late answer or refusal after the deadline must not surface as an unhandled rejection.
  sync.catch(() => undefined);
  let clearTimer: () => void = () => undefined;
  let timedOut = false;
  try {
    await Promise.race([
      sync,
      new Promise<never>((_, reject) => {
        clearTimer = creditedTimer(
          budgetMs,
          () => waitCredit(context),
          () => {
            timedOut = true;
            reject(new Error(`no answer in ${budgetMs}ms`));
          },
        );
      }),
    ]);
  } finally {
    clearTimer();
    // Booked like `withTimeout`, so a stall right after the look is not blamed on the look's round trip. A missed deadline is not an answer.
    if (!timedOut) {
      lastAnsweredCall = what;
      lastAnsweredAt = Date.now();
      lastAnsweredMs = lastAnsweredAt - startedAt;
    }
  }
}
