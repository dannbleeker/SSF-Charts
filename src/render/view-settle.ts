/**
 * The one place that waits after the view has moved, because PowerPoint on the web, in the automated browser it was measured in,
 * did not answer a call made straight after (whether an ordinary browser does the same is OPEN: docs/WHAT-WE-KNOW.md).
 *
 * THE FACT (docs/WHAT-WE-KNOW.md, "a call straight after a view move never answers", measured 2026-12-22). A sync that carries
 * `presentation.setSelectedSlides` or `slide.setSelectedShapes` answers in 0.3-0.6 s, and the NEXT call, whoever makes it, then
 * never answers if it comes within a second or so of that answer (6 of 7 tries; sometimes PowerPoint's own crash dialog). A
 * pause of 750 ms was fine 14 of 14 and a second 6 of 6. Selecting the slide that is already selected does it too.
 *
 * THE RULE, kept here so no caller can forget it. After a sync that carried a view move, the next host call waits until
 * `VIEW_SETTLE_MS` has passed since that sync answered. Only the remainder is waited, and nothing waits when no call follows.
 *
 * HOW. `ppRun` patches `context.sync` to ask `pendingViewWait` before it sends (host-run.ts), so every sync of every run waits,
 * `boundedSync`, `bareSync` and the bare `context.sync()` a callback makes alike. The sites that move the view say so through
 * `syncViewMove`, which records the move when its sync answers. Nothing else in the add-in has to know.
 *
 * DECISIONS, each of which a test pins (test/view-settle.test.ts):
 *
 * - A SYNC LATER IN THE SAME CONTEXT waits too: the patch is on the context, and it does not care which run made the move.
 * - A MOVE WHOSE SYNC TIMED OUT OR THREW STILL COUNTS. `syncViewMove` records in a `finally`; a sync that never settles is
 *   counted from when it was issued plus `VIEW_MOVE_GRACE_MS`, the longest any move is given.
 * - THE WAIT DOES NOT EAT THE NEXT CALL'S DEADLINE. A wait is credited to the context that made it (`waitCredit`), and
 *   `withTimeout` and `bareSync` re-arm their timer by that credit: the deadline is the budget PLUS the wait.
 * - A STOP ENDS THE WAIT AND THE CALL IS NOT SENT. The wait is where the call has not gone yet, so a Stop pressed during it (or
 *   standing when it begins) throws the ordinary "Stopped." and the call is never made: sending it at once, as this used to, put
 *   it into the very window the wait protects, and it may be a draw the Stop was pressed to prevent. ABORTING IS THE DEFAULT.
 *   The calls that UNWIND a Stop (deleting the scratch slide, putting the view back, sweeping a failed draw) must instead finish
 *   the wait and then be sent, because skipping them leaves the deck as the Stop found it; they say so with `unwinding`, and a
 *   path that forgets to fails loudly, as a Stopped error in the cleanup, never as a call sent into the window. A pane read that
 *   belongs to no action (the selection banner) is not the Stop's to abort either: `unrelatedToStop`.
 * - NO LOCK. The wait is a timer inside the one call; the pane's busy counter, the selection watcher and every other call are
 *   unaffected, and each of them computes its own remainder from the same two numbers.
 * - THE PANE'S SELECTION READ WAITS TOO, and for free: the event our own move raises is read through `ppRun`. A move still in
 *   flight when the event arrives is waited for (`inFlight`), because the event can come before the move's sync answers.
 * - THE CLOSING SYNC OF A RUN DOES NOT WAIT. It carries only the value the run returns; the run that moved the view ends with
 *   one at once, which is how the measurement was taken (the move's run answered, closing sync included, in 0.3-0.6 s).
 *
 * `withoutViewSettle` switches the wait off for a probe that is MEASURING a call made straight after a move; see there.
 */
import { trace } from "../core/trace";
import { onNextStop, throwIfStopped } from "./run-stop";
import { VIEW_MOVE_GRACE_MS, VIEW_SETTLE_MS } from "./host-timing";

/** A move whose sync has been sent and has not come back. */
interface MoveInFlight {
  since: number;
}

/**
 * The clock every wait is measured on: monotonic, so a wall clock that is set back (a sync with a time server, a DST fix, a
 * laptop waking) cannot turn a one-second settle into a wait as long as the step. `Date.now` only where there is no
 * `performance`.
 */
const mono = (): number => (typeof performance !== "undefined" ? performance.now() : Date.now());

/** When the last move's sync came back, answered or refused, on `mono`; null before any. */
let answeredAt: number | null = null;
const inFlight = new Set<MoveInFlight>();
/** Depth of `withoutViewSettle` scopes; the wait is off while above zero. */
let exempt = 0;
/** The context whose next sync is the move's own, and must not wait for itself. */
let ownSyncOf: object | null = null;
/** How a wait is polled while a move is in flight and its answer is not known. */
const POLL_MS = 25;

/** What the waits have cost, for tests and for the report of an action. */
export const viewSettleStats = { moves: 0, waits: 0, waitedMs: 0 };

/** Per context: what its waits have totalled, and when the wait now under way began. */
const credit = new WeakMap<object, { done: number; since: number | null }>();

/** Forget everything: a test starts from a view that has never moved. */
export function _resetViewSettleForTest(): void {
  answeredAt = null;
  inFlight.clear();
  exempt = 0;
  ownSyncOf = null;
  viewSettleStats.moves = 0;
  viewSettleStats.waits = 0;
  viewSettleStats.waitedMs = 0;
}

/** Milliseconds the next call has still to wait; 0 when it may go. */
export function viewSettleRemainingMs(now = mono()): number {
  if (VIEW_SETTLE_MS <= 0 || exempt > 0) return 0;
  let due = answeredAt === null ? 0 : answeredAt + VIEW_SETTLE_MS;
  for (const move of inFlight) {
    // Its answer is not known. Inside the grace it is waited for in small steps; past it, it is counted as having happened at
    // the end of the grace, which is the latest it can have.
    due = Math.max(
      due,
      now < move.since + VIEW_MOVE_GRACE_MS ? now + POLL_MS : move.since + VIEW_MOVE_GRACE_MS + VIEW_SETTLE_MS,
    );
  }
  // Never longer than the longest wait there is: the settle, or the grace plus the settle for a move still in flight.
  return Math.max(0, Math.min(due - now, VIEW_SETTLE_MS + (inFlight.size ? VIEW_MOVE_GRACE_MS : 0)));
}

/**
 * How long this context has been made to wait, a wait still under way included. A deadline that wraps one of this context's
 * calls adds it to its budget: see `withTimeout`.
 */
export function waitCredit(context: object): number {
  const c = credit.get(context);
  if (!c) return 0;
  return c.done + (c.since === null ? 0 : mono() - c.since);
}

/** Depth of `unwinding` scopes; a wait does not give way to a Stop while above zero. */
let unwindDepth = 0;

/**
 * Run `fn` as the unwind of a Stop or of a failed action: a wait made inside it is waited out and the call then sent, whatever the
 * Stop says. A scope on module state, like `withoutViewSettle`: one pane, one operation at a time, so nothing else is waiting
 * during an unwind; a call that is would be waited out and sent too, which is the old behaviour and harmless.
 */
export async function unwinding<T>(fn: () => Promise<T>): Promise<T> {
  unwindDepth += 1;
  try {
    return await fn();
  } finally {
    unwindDepth -= 1;
  }
}

/** `unwinding` by another name, for a read the pane makes on its own account (the selection banner): not part of the action a Stop stops. */
export const unrelatedToStop = unwinding;

/**
 * Wait until the view has settled. Every pass recomputes, so a move that lands during the wait is waited for. A Stop standing or
 * pressed during it throws "Stopped." and the call is not sent, unless the call is inside `unwinding`.
 */
async function settle(context: object): Promise<void> {
  const abortable = unwindDepth === 0;
  if (abortable) throwIfStopped();
  const state = credit.get(context) ?? { done: 0, since: null };
  credit.set(context, state);
  const began = mono();
  state.since = began;
  let stopped = false;
  let wake: () => void = () => undefined;
  const off = abortable
    ? onNextStop(() => {
        stopped = true;
        wake();
      })
    : () => undefined;
  try {
    while (!stopped) {
      const remaining = viewSettleRemainingMs();
      if (remaining <= 0) return;
      let timer: ReturnType<typeof setTimeout> | undefined;
      await new Promise<void>((resolve) => {
        wake = resolve;
        timer = setTimeout(resolve, remaining);
      });
      clearTimeout(timer);
    }
    throwIfStopped();
  } finally {
    off();
    const waited = mono() - began;
    state.done += waited;
    state.since = null;
    viewSettleStats.waits += 1;
    viewSettleStats.waitedMs += waited;
    trace("host", "waited for the view move to settle", { waitedMs: waited, settleMs: VIEW_SETTLE_MS });
  }
}

/**
 * What a sync of `context` has to wait for first, or null when it may go now. Called by the patched `context.sync`, which is the
 * one caller, synchronously, so a sync that has nothing to wait for is sent in the same tick as before.
 */
export function pendingViewWait(context: object): Promise<void> | null {
  if (ownSyncOf === context) {
    ownSyncOf = null;
    return null;
  }
  return viewSettleRemainingMs() > 0 ? settle(context) : null;
}

/**
 * The sync that carries a view move (`setSelectedSlides`, `setSelectedShapes`), recorded.
 *
 * Waits first for an EARLIER move (this is a call made after it), then sends, and notes in a `finally` when it came back: an
 * answer, a refusal and a throw all count, because the view moved in each. A sync that never settles stays in flight, and is
 * counted from when it was issued plus the grace (`viewSettleRemainingMs`).
 */
export async function syncViewMove(context: PowerPoint.RequestContext): Promise<void> {
  const earlier = pendingViewWait(context);
  if (earlier) await earlier;
  const move: MoveInFlight = { since: mono() };
  inFlight.add(move);
  viewSettleStats.moves += 1;
  // Already waited above, and a second wait would be for the move being made.
  ownSyncOf = context;
  try {
    await context.sync();
  } finally {
    ownSyncOf = null;
    inFlight.delete(move);
    answeredAt = mono();
  }
}

/**
 * Run `fn` with the wait off, for a probe that is MEASURING a call made straight after a move.
 *
 * The self-test's selection ladder and its two select-then-read/draw scenarios exist to ask what this host does with exactly
 * that call, and the archive's claims about them ("the host stops answering after a programmatic select", "a draw made with a
 * selection standing stalls") are about the call made at once. Waiting there would turn them into a different experiment and
 * quietly retire the claim, so they are asked as they always were. The moves they make are still recorded, so the first call
 * after the scope waits as any other.
 */
export async function withoutViewSettle<T>(fn: () => Promise<T>): Promise<T> {
  exempt += 1;
  try {
    return await fn();
  } finally {
    exempt -= 1;
  }
}

/**
 * A deadline that is `ms` PLUS whatever `creditOf` says has been waited in the meantime, and the way to cancel it.
 *
 * The wait for the view to settle is not the host being slow, so it must not come out of the budget of the call it delays. The
 * timer fires at `ms`, asks how much of the call's own wait it spans, and when that is more than it has already been given
 * re-arms for the difference; a wait still under way counts up to now. With no `creditOf` it is a plain `setTimeout`.
 */
export function creditedTimer(ms: number, creditOf: (() => number) | undefined, fire: () => void): () => void {
  if (!creditOf) {
    const plain = setTimeout(fire, ms);
    return () => clearTimeout(plain);
  }
  const base = creditOf();
  let granted = 0;
  let timer: ReturnType<typeof setTimeout>;
  const arm = (after: number): void => {
    timer = setTimeout(() => {
      const extra = creditOf() - base - granted;
      if (extra > 0) {
        granted += extra;
        arm(extra);
      } else fire();
    }, after);
  };
  arm(ms);
  return () => clearTimeout(timer);
}
