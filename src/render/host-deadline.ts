/**
 * Bounding a host call: `withTimeout`, the record of a late answer, and the stall context.
 */
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { resetHostFriction, shapesDrawnOnSlide, slideDrawRate, slidesWithALostChart } from "./run-state";
import { BATCH_TIMEOUT_MS, READBACK_TIMEOUT_MS } from "./host-timing";
import { ppRun, step, syncsOf, syncsPerContext } from "./host-run";
import { creditedTimer, waitCredit } from "./view-settle";

/**
 * How many bounded waits have hit their deadline since the pane loaded.
 *
 * A COUNT, deliberately, and read by diffing it around a piece of work: "did a
 * deadline fire while that ran" is a fact, and every previous way of asking it
 * was an inference from prose.
 *
 * The self-test's host-sickness breaker is why this exists. It decided whether
 * the host was in trouble by matching the words a scenario happened to choose
 * for its verdict — `/did not respond|gave up/` — and a real run walked
 * straight through it: two scenarios timed out and said so, a third timed out
 * after 49.8 seconds and reported *"the host stopped answering selection
 * calls"*, which matches neither phrase. The counter reset one short of the
 * limit, the battery ran two more scenarios on a host that had been dead for
 * three, and PowerPoint killed the tab and took the remaining verdicts with it.
 *
 * Adding that third phrase to the pattern would have been the same bug with a
 * longer list. There is exactly one place a deadline fires; count it there.
 */
export let deadlinesFired = 0;

/** Test-only: forget the deadlines counted so far. */
export function _resetDeadlinesFiredForTest(): void {
  deadlinesFired = 0;
}

/**
 * Reported when a timed-out call finally settles — see `withTimeout`.
 * `null` while nothing has been abandoned.
 */
export let lastLateSync: string | null = null;

/**
 * Monotonically incremented each time `describe` fires — an abandoned sync
 * reported success or a RichApi error. Callers snapshot it before an item and
 * compare after, so an identical `lastLateSync` string across two consecutive
 * items (same `what` + same rounded seconds) doesn't read as "no late-sync
 * happened". Two identical stalls back-to-back would silently miss lateFired
 * otherwise — a real ordering bug the pane's test fleet surfaced.
 */
export let lastLateSyncSeq = 0;

/**
 * Which run ISSUED the call that reported the most recent late sync.
 *
 * A demo run degrades to pictures when a call it gave up on answers late — a
 * good signal that the host is drowning. But the counter above is global and
 * carries no owner, so ANY abandoned promise settling during a run bumped it:
 * a chart the user edited before the run started, whose stalled sync happened
 * to answer during item 0, degraded a perfectly healthy 37-item deck to
 * rasters from item 1 and reported "the host answered after we gave up
 * waiting" about an operation the run never made.
 *
 * Captured at ISSUE time, not at settle time — that is what distinguishes a
 * call this run made from one that merely finished during it.
 */
export let lastLateSyncOwner: string | null = null;

/** The run currently issuing host calls, or null outside a demo run. */
let activeRun: string | null = null;

/**
 * Make `runId` the run that owns the host calls issued from now on, and hand
 * back the function that restores the run that owned them before. Restored
 * rather than nulled: a run that stomped an outer owner would recreate the very
 * bug `lastLateSyncOwner` exists to fix. A function, not a wrapper around the
 * run, so entering a run adds no await to it.
 */
export function enterActiveRun(runId: string): () => void {
  const outerRun = activeRun;
  activeRun = runId;
  return () => {
    activeRun = outerRun;
  };
}

/**
 * The last bounded call the host actually ANSWERED, and when it finished.
 *
 * Every draw stall this project has recorded — thirteen of them, across seven
 * real-host rounds — is the FIRST batch of a scenario's draw, never a later
 * one. Which makes the interesting question "what did the host do immediately
 * before the sync it then refused to answer", and no round file can say: the
 * log records nothing at all between a scenario announcing itself and its first
 * `batch issued`, so three to five seconds of probe reads, deck inventories
 * and selection calls happen invisibly.
 *
 * That absence is why the only account of the stalls anyone could give was at
 * SCENARIO level — "it follows the selection ladder" — and scenario order is
 * fixed, so predecessor and position in the battery are the same variable and
 * nothing in seven rounds separates them. A call-level record does separate
 * them, in every round, with no experiment to design: the stall names the call
 * before it.
 *
 * Read at TIMEOUT time, when it still holds the previous COMPLETED call —
 * a call that never answered never writes here.
 */
export let lastAnsweredCall: string | null = null;
let lastAnsweredAt = 0;

/**
 * How long that last answered call TOOK.
 *
 * `afterAnswering` names the call a draw followed and nothing else about it,
 * which left the round of 2026-08-11 unable to split its own control apart: the
 * four arms of `does a rasterise poison the next draw` took 22.7s, 25.6s and
 * 28.9s each, and a rasterise plus a seven-shape draw is a single lump in that
 * number. Which half is growing is the whole question the arm exists to answer.
 *
 * It costs nothing — `withTimeout` already stamps the start of every named call
 * and the moment it answers, so the duration is a subtraction at a seam that is
 * already there. Recorded on the same line as the name, on every first batch and
 * on every stall, so it has the baseline `idleMs` spent two rounds acquiring.
 */
export let lastAnsweredMs = 0;

/**
 * What the host was doing either side of the most recent stall.
 *
 * `idleMs` is measured from the last answer to the moment the stalled call was
 * ISSUED, not to the moment we gave up on it — otherwise every stall would
 * report the 45-second budget back to us and say nothing.
 */
export interface StallContext {
  /** The call that stalled. */
  what: string;
  /**
   * WHAT KIND OF CALL IT WAS, as a machine token rather than prose.
   *
   * `what` is a human label, and labels change. When every rasterise traced the
   * single string `"rasterising a slide"`, two separate consumers identified
   * one by testing `/rasteris/i` against that prose — and both silently stopped
   * working the day each call site was given its own name. Round 113 is the
   * proof: its visibility control render stalled at the full 20s budget, and
   * the scenario that exists to report exactly that printed "no control render,
   * so an unstable rasteriser cannot be ruled out" — the branch for when the
   * cause is UNKNOWN — while the cause sat in the trace one field away.
   *
   * Anchor on structure, not on wording. `op` is set by the call site and is
   * not read by humans, so it has no reason to drift.
   */
  op?: string;
  /** The last call the host answered before it, or null if it never has. */
  afterAnswering: string | null;
  /** Gap between that answer and this call being issued. */
  idleMs: number;
  /** How long that preceding call itself took. */
  afterAnsweringMs: number;
}

/**
 * The `op` token every rasterise stamps on its traces and its stall.
 *
 * ONE CONSTANT, because the drift this repairs was caused by the same knowledge
 * being written twice — once as a label at the call site and once as a regex in
 * a consumer far away. Exported so the consumers assert on the same value the
 * producer writes, and a rename moves both.
 */
export const RASTERISE_OP = "rasterise";

export let lastStall: StallContext | null = null;

/** Test-only: set what the host last stalled on, so a verdict that reads it can be driven. */
export function _setLastStallForTest(v: StallContext | null): void {
  lastStall = v;
}

/**
 * The two stalls this project keeps confusing, told apart by the sign of a number.
 *
 * `idleMs` is `issued - lastAnswered`, and `lastAnswered` is sampled when the
 * DEADLINE fires, not when the call went out. So a NEGATIVE value means the host
 * answered something else AFTER this call was issued — while it was still
 * waiting. The host is alive and one call is stuck, which is a completely
 * different fault from a host that has gone quiet, and it wants a completely
 * different fix.
 *
 * The comment on `lastStall` assumed sequential code, where that cannot happen.
 * The pane's deck-style read is fire-and-forget (`void readDeckStyle()...`), so
 * it runs alongside everything else and breaks the assumption — which is how
 * rounds 089 and 090 came to report `idleMs: -89057` and `-89xxx`, a number
 * nobody could read.
 *
 * That number was the answer. It says PowerPoint answered `listing the deck's
 * slides` in 44ms, 89 SECONDS INTO the deck-style read's 90-second wait, a
 * second before it was abandoned. Not a wedged host. One call that never
 * completes while the host cheerfully serves others.
 */
export function stallShape(idleMs: number): string {
  if (!Number.isFinite(idleMs)) return "the host had answered nothing at all yet this run";
  if (idleMs < 0)
    return `THIS CALL ALONE is stuck — the host answered something else ${Math.round(-idleMs)}ms AFTER this call was issued, while it was still waiting`;
  if (idleMs < 250) return "issued immediately after the previous answer — an ordinary sequential gap, says little";
  return `the host had already been quiet for ${Math.round(idleMs)}ms before this call went out`;
}

/**
 * How long the host has been idle — from its last answer to now.
 *
 * Exported because the stall record alone is not evidence. The first round to
 * carry it reported `afterAnswering: "rasterising a slide", idleMs: 1`, which
 * looks damning and may be meaningless: sequential code issues its next call
 * the instant the previous one answers, so a 1ms gap could be true of every
 * draw in the round. A number with no baseline is not a measurement, and this
 * project has been wrong exactly that way before.
 *
 * So the first batch of every draw records the same gap, stalled or not, and
 * one round says whether it discriminates.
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
  slidesWithALostChart.clear();
  resetHostFriction();
}

let lateSubscriber: ((msg: string) => void) | null = null;

/** Be told when a call we already gave up on finally settles. */
export function onLateSync(cb: (msg: string) => void): void {
  lateSubscriber = cb;
}

/**
 * The most recent abandoned sync's settle promise — resolves when the sync
 * eventually reports success OR a RichApi error. Callers that catch a timeout
 * can `await waitForLateSync()` before deciding what to do, so `lastLateSync`
 * carries the host's actual verdict rather than a stale null.
 */
let pendingLateSyncSettle: Promise<void> | null = null;

/**
 * Wait up to `maxMs` for the last abandoned sync (see `withTimeout`) to report
 * its outcome, so `lastLateSync` reflects reality before the caller reads it.
 * No-op if nothing is outstanding. Returns whether the settle actually landed.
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

/**
 * The settle of the sync abandoned most recently, taken at the moment of the call (so right after a timeout it is THAT sync's), and
 * whether it settled, success or refusal, within `maxMs`. `null` when nothing was abandoned.
 */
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
 * Reject if `p` has not settled within `ms` — a hung host must not hang the
 * pane.
 *
 * Racing alone throws away the answer, and the answer is the whole point: the
 * abandoned promise keeps running, and whatever it does NEXT is the only
 * evidence we get about a host that went quiet. If it resolves at 45s the host
 * is merely slow and the timeout is wrong; if it rejects with a RichApi error,
 * that error names the real bug and would otherwise be lost forever, because
 * Office.js reports queued-command failures HERE and nowhere else. So keep
 * listening after giving up, and record what arrives.
 *
 * On timeout, `pendingLateSyncSettle` tracks the abandoned promise's eventual
 * outcome so a caller can `await waitForLateSync()` before reading
 * `lastLateSync` — the difference between "sync at 60s, chart on the slide"
 * (rendered late) and "sync never returned" (a real host death).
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
  // Whose call this is — read now, while it is being issued. Reading it in
  // `describe` instead would credit the run that happened to be running when
  // the answer arrived, which is exactly the misattribution to avoid.
  const owner = activeRun;
  const describe = (outcome: string): void => {
    lastLateSync = `${what}: ${outcome} after ${Math.round((Date.now() - started) / 1000)}s`;
    trace("host", "a call we gave up on finally answered", { what, outcome, afterMs: Date.now() - started });
    lastLateSyncOwner = owner;
    lastLateSyncSeq += 1;
    // QUIET IS FOR A CALL WHOSE CALLER WENT ON WITHOUT IT. The pane shows a late
    // answer in red, because for a call the action needed the action has
    // failed by then. A best-effort call's action has not: telling the person in
    // red after an Insert that worked is a false alarm. Recorded all the same.
    if (!quiet) lateSubscriber?.(lastLateSync);
  };
  // An ANSWER, not a success: a call the host refused still tells us it was
  // listening, which is the distinction a stall is measured against.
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
      // Track the abandoned promise's eventual settle so waitForLateSync can
      // await it before the caller reads lastLateSync.
      pendingLateSyncSettle = p.then(
        () => undefined,
        () => undefined,
      );
      deadlinesFired += 1;
      // What the host last answered, and how long ago. `lastAnsweredCall` still
      // holds the PREVIOUS completed call here, because this one never wrote to
      // it — which is exactly the fact no round file has ever carried.
      lastStall = {
        what,
        ...(op ? { op } : {}),
        afterAnswering: lastAnsweredCall,
        idleMs: lastAnsweredAt ? started - lastAnsweredAt : Infinity,
        afterAnsweringMs: lastAnsweredMs,
      };
      trace("host", "gave up waiting", {
        what,
        // The machine token beside the prose, so a reader of the ARCHIVE can
        // classify a stall without guessing at wording. See `StallContext.op`.
        ...(op ? { op } : {}),
        afterMs: ms,
        afterAnswering: lastAnsweredCall ?? "nothing yet this run",
        afterAnsweringMs: lastAnsweredMs,
        idleMs: Math.round(lastStall.idleMs),
        // WHICH OF THE TWO STALLS THIS IS, in words, because the sign of a
        // number is not something a reader notices. See `stallShape`.
        shape: stallShape(lastStall.idleMs),
      });
      reject(new Error(`PowerPoint did not respond while ${what} (${ms / 1000}s)`));
    });
  });
}

/**
 * A labelled sync WITH a deadline.
 *
 * `step` says where an error came from; this also says that an answer has to
 * come at all. The two were separate for most of this file's life and the gap
 * between them was the whole post-draw phase — grouping, tagging, the readback
 * — which had a label on every sync and a deadline on none.
 */
export function boundedSync(
  context: PowerPoint.RequestContext,
  what: string,
  budgetMs = BATCH_TIMEOUT_MS,
): Promise<void> {
  syncsPerContext.set(context, syncsOf(context) + 1);
  return step(what, () => withTimeout(context.sync(), budgetMs, what, undefined, false, () => waitCredit(context)));
}

/**
 * `PowerPoint.run`, with a deadline and a name.
 *
 * Same shape as the call it replaces, so a site adopts it by changing the
 * function name and nothing else. The label is what the run log will carry when
 * the deadline fires, and what `lastLateSync` will credit if the host answers
 * afterwards.
 */
export function boundedRun<T>(
  what: string,
  fn: (context: PowerPoint.RequestContext) => Promise<T>,
  budgetMs = READBACK_TIMEOUT_MS,
  quiet = false,
): Promise<T> {
  // The deadline is the budget PLUS what this run's own syncs waited for the view to settle (view-settle.ts), and the run's
  // context is not known until its callback starts.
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

/**
 * The message `withTimeout` rejects with, recognised by callers that need to
 * tell "the host refused" from "the host never answered".
 *
 * A refusal is a fact about the request; silence is a fact about the host, and
 * only the second one is a reason to report a known platform limitation rather
 * than a defect of ours.
 */
export function isTimeout(err: unknown): boolean {
  return err instanceof Error && /did not respond while/.test(err.message);
}

/**
 * `message` and `sentence` as two sentences: the stop the first lacks is added ("... while drawing shapes 1-10 of 23 (45s)" has none, and
 * the note read "(45s) PowerPoint stopped answering."), and nothing is doubled when it has one.
 */
export function joinSentences(message: string, sentence: string): string {
  const m = message.trimEnd();
  return `${m}${m === "" || /[.!?:]$/.test(m) ? "" : "."} ${sentence}`.trim();
}

/**
 * What helps once PowerPoint stopped answering, said once at the end of the note of every action that failed on a timeout. The host
 * can lose changes it had already acknowledged and a crashed page does not come back by itself, so the slide has to be looked at
 * after a refresh.
 *
 * WHO SAYS IT. An Insert adds it to its error (`insert-chart.ts`); an Update, Explode or Same Scale that timed out AFTER it deleted
 * something says it through the wreckage sentences (`UpdateWreckage.hostTimedOut`); and any other action that failed on a timeout, an
 * Update, Explode, Same Scale or Edit that timed out BEFORE it deleted anything included, gets it from `guard`
 * (`addStalledHelpOnce`, which leaves a note that already ends with it alone). The pane says the same words through `t()`
 * (`hostStalledHelp`); `test/failed-redraw-after-a-stall-rereads-the-slide.test.ts` holds the two equal and
 * `test/timeout-before-a-delete-says-what-helps.test.ts` holds the early timeouts.
 */
export const HOST_STALLED_HELP =
  "PowerPoint stopped answering. If it shows an error or stays unresponsive, refresh the page, then check the slide.";

/**
 * A bounded MUTATION whose result is decided by re-reading the document, not by
 * the promise.
 *
 * On this platform a `context.sync()` that never resolves does not mean the
 * work did not happen. office-js#1650 is exactly that, on exactly the call this
 * add-in leans on hardest: *"the first time `context.sync()` is called the
 * promise resolves, but in subsequent calls the promise doesn't resolve,
 * although **the slide still gets added successfully**."* The same shape is
 * reported for shape work after an image insert (office-js#5022).
 *
 * Every timeout this file had treated silence as failure and threw. For a read
 * that is right — an unread page is unread. For a WRITE it is wrong twice over:
 * it discards work that landed, and it sends the caller off to do the work
 * again, which is how one stalled insert becomes two copies of a chart.
 *
 * So a bounded mutation swallows its own silence and lets the caller's
 * verification decide. Every site that uses this already measures what actually
 * happened — `slideCount()` before and after, a fresh-context re-read — it just
 * never used to reach the measurement. A refusal still throws: the host said no
 * and is still talking, and that is a different fact.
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
 * A sync with a deadline and NOTHING ELSE, for a call that only observes.
 *
 * `boundedSync` books a failure as host friction (`errors`, `idRefusals`,
 * `generalExceptions`), and `scenarioBlame` reads those, so a refused look
 * would have moved a scenario's verdict. `withTimeout` also books a missed
 * deadline as a stall. An observation must move none of them, and its own trace
 * line says what happened to it. It DOES record an answer (a refusal included)
 * as the last answered call, because that is a fact about the host and not a
 * verdict.
 */
export async function bareSync(context: PowerPoint.RequestContext, budgetMs: number, what: string): Promise<void> {
  // Counted, because it IS a sync of this context, and `contextSyncs` on any
  // later line in the same context should say so.
  syncsPerContext.set(context, syncsOf(context) + 1);
  const startedAt = Date.now();
  const sync = context.sync();
  // A late answer or a late refusal, after the deadline, must not surface as an
  // unhandled rejection.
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
    // AN ANSWER IS STILL AN ANSWER, a refusal included, as `withTimeout` books
    // it: a call the host refused still says it was listening. So the next stall
    // report names this as the last call answered and counts idle time from
    // here. Left out, a stall right after the look would report the look's round
    // trip as host silence and name the call before it. A missed deadline is
    // not an answer, and is not booked.
    if (!timedOut) {
      lastAnsweredCall = what;
      lastAnsweredAt = Date.now();
      lastAnsweredMs = lastAnsweredAt - startedAt;
    }
  }
}
