/**
 * The one place that waits after the view has moved. Measured on PowerPoint for the web in an automated browser (whether an ordinary
 * browser does the same is OPEN: docs/WHAT-WE-KNOW.md): a sync that carries `presentation.setSelectedSlides` or
 * `slide.setSelectedShapes` answers in 0.3-0.6 s, and the NEXT call, whoever makes it, then never answered when it came within a
 * second or so of that answer (6 of 7 tries; sometimes PowerPoint's own crash dialog). A pause of 750 ms was fine 14 of 14, and a
 * second 6 of 6. Selecting the slide that is already selected does it too.
 *
 * THE RULE, kept here so no caller can forget it. After a sync that carried a view move, the next host call waits until
 * `VIEW_SETTLE_MS` has passed since that sync answered. Only the remainder is waited, and nothing waits when no call follows.
 *
 * HOW. `ppRun` patches `context.sync` to ask `pendingViewWait` before it sends, so every sync of every run waits. The sites that move
 * the view say so through `syncViewMove`, which records the move when its sync answers.
 *
 * DECISIONS, each of which a test pins (test/view-settle.test.ts):
 *
 * - A SYNC LATER IN THE SAME CONTEXT waits too: the patch is on the context, and it does not care which run made the move.
 * - A MOVE WHOSE SYNC TIMED OUT OR THREW STILL COUNTS. `syncViewMove` records in a `finally`; a sync that never settles is
 *   counted from when it was issued plus `VIEW_MOVE_GRACE_MS`, the longest any move is given.
 * - THE WAIT DOES NOT EAT THE NEXT CALL'S DEADLINE. A wait is credited to the context that made it (`waitCredit`), and
 *   `withTimeout` and `bareSync` re-arm their timer by that credit: the deadline is the budget PLUS the wait.
 * - A STOP ENDS THE WAIT AND THE CALL IS NOT SENT: sent at once it would land in the very window the wait protects, and it may be
 *   a draw the Stop was pressed to prevent. The calls that UNWIND a Stop (deleting the scratch slide, putting the view back,
 *   sweeping a failed draw) must instead finish the wait and then be sent, because skipping them leaves the deck as the Stop found
 *   it; they say so with `unwinding`, and a path that forgets fails loudly, as a Stopped error in the cleanup. A pane read that
 *   belongs to no action (the selection banner) is not the Stop's to abort either: `unrelatedToStop`.
 * - NO LOCK. The wait is a timer inside the one call; every other call computes its own remainder from the same two numbers.
 * - THE PANE'S SELECTION READ WAITS TOO: the event our own move raises is read through `ppRun`, and a move still in flight when
 *   the event arrives is waited for (`inFlight`), because the event can come before the move's sync answers.
 * - THE CLOSING SYNC OF A RUN DOES NOT WAIT. It carries only the value the run returns; the run that moved the view ends with one at
 *   once, which is how the measurement above was taken.
 *
 * `withoutViewSettle` switches the wait off for a probe that is MEASURING a call made straight after a move.
 */
import { trace } from "../core/trace";
import { onNextStop, throwIfStopped } from "./run-stop";
import { VIEW_MOVE_GRACE_MS, VIEW_SETTLE_MS } from "./host-timing";

/** A move whose sync has been sent and has not come back. */
interface MoveInFlight {
  since: number;
}

/**
 * The clock every wait is measured on: monotonic, so a wall clock that is set back cannot stretch a settle. `Date.now` only where
 * there is no `performance`.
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
    // Its answer is not known: inside the grace it is polled; past it, it counts as answered at the end of the grace.
    due = Math.max(
      due,
      now < move.since + VIEW_MOVE_GRACE_MS ? now + POLL_MS : move.since + VIEW_MOVE_GRACE_MS + VIEW_SETTLE_MS,
    );
  }
  // Never longer than the longest wait there is: the settle, or the grace plus the settle for a move still in flight.
  return Math.max(0, Math.min(due - now, VIEW_SETTLE_MS + (inFlight.size ? VIEW_MOVE_GRACE_MS : 0)));
}

/**
 * How long this context has been made to wait, in ms, a wait still under way included. A deadline that wraps one of this
 * context's calls adds it to its budget.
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
 * Stop says. A scope on module state, like `withoutViewSettle`: one operation at a time, so a call elsewhere that waits meanwhile
 * is waited out and sent too, which is harmless.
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
 * What a sync of `context` has to wait for first, or null when it may go now. Called synchronously by the patched `context.sync`, so
 * a sync with nothing to wait for is sent in the same tick.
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
 * The self-test's selection probes ask what the host does with exactly that call, so waiting there would turn them into a different
 * experiment. The moves they make are still recorded, so the first call after the scope waits as any other.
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
 * timer re-arms for whatever wait has been credited since it started; with no `creditOf` it is a plain `setTimeout`.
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
