/**
 * `PowerPoint.run` with its syncs counted, `step`, and the latch for a host that refuses group reads.
 */
import { errorText, STEP_KEY } from "./office-error-text";
import { trace } from "../core/trace";
import { hostFriction } from "./run-state";
import { pendingViewWait } from "./view-settle";

/**
 * How many `context.sync()` calls this round has made. Counted because office-js#6329 reports that on PowerPoint for the web every
 * sync forces a full presentation save, read-only ones included, so the load on the save channel would follow SYNCS, not shapes; and a
 * smaller batch means more syncs, which pulls against `SHAPES_PER_SYNC`. Reported there, not confirmed on this host.
 */
let SYNCS = 0;

/** The round's sync count so far. Banked with the outcome by `harness-ui.ts`. */
export function syncsSoFar(): number {
  return SYNCS;
}

/** Zero the counter at the top of a run, so a count belongs to one round. */
export function resetSyncCount(): void {
  SYNCS = 0;
}

/**
 * `PowerPoint.run`, with the context's `sync` counted. EVERY run goes through here: a test allows exactly one bare call to Office.js's
 * own runner in this file, matched literally, so do not name it in prose here or the count is two. An instrument that misses a call
 * site reads WRONG, not low.
 *
 * Patched on the context rather than at each call site: they are all `context.sync()` or `retryContext.sync()`, both handed to the
 * callback by this function, and nothing destructures `sync`.
 *
 * The wrapper adds no host call, except that a sync made within `VIEW_SETTLE_MS` of the view having moved first waits out the
 * remainder (view-settle.ts), so a call sooner than the host will answer is never sent.
 */
export function ppRun<T>(fn: (context: PowerPoint.RequestContext) => Promise<T>): Promise<T> {
  /** The callback's own result, once it has one: what the run's CLOSING sync can no longer take away (see the catch below). */
  let answered: { value: T } | undefined;
  return PowerPoint.run(async (context: PowerPoint.RequestContext) => {
    /** Idempotent, because wrapping a wrapper counts twice. Office.js hands out a fresh context per run, but nothing in its contract promises it. */
    type Counted = typeof context.sync & { counted?: true };
    if (!(context.sync as Counted).counted) {
      const sync = context.sync.bind(context);
      /**
       * The argument is FORWARDED, and dropping it makes every `ppRun` return undefined: `sync<T>(passThroughValue?: T)` is how
       * `PowerPoint.run` returns a value at all. Office.js's `_runCommon` ends every batch with
       * `.then(runBodyResult => ctx.sync(runBodyResult))`, and `sync` resolves with exactly what it was handed, so the callback's
       * result rides OUT through one last sync. (A wrapper that took no parameters broke `slideCount()`, `deckSlides`, `slideSize()`
       * and the probe harness at once.)
       *
       * The shared test fake cannot see this, so only "lets the value a batch returns ride out through one last sync" in
       * `test/office-render.test.ts` guards it, with a host of its own.
       */
      const counted = (<T>(passThroughValue?: T) => {
        SYNCS++;
        // The one place every host call passes. PowerPoint on the web does not answer a call made within about a second of the view
        // having moved (view-settle.ts), and the call can be anybody's, so the wait goes HERE. Nothing to wait for: sent in this tick.
        if (takeClosingSync(context)) return sync(passThroughValue);
        const settling = pendingViewWait(context);
        return settling ? settling.then(() => sync(passThroughValue)) : sync(passThroughValue);
      }) as Counted;
      counted.counted = true;
      context.sync = counted;
    }
    // The run's CLOSING sync, which Office.js makes after the callback to carry its return value, is a sync of this context too and
    // must not wait: it carries no command. A callback that throws is not followed by one: the run rejects instead.
    return fn(context).then((value) => {
      answered = { value };
      owedClosingSync(context);
      return value;
    });
  }).catch((err: unknown) => {
    // A rejection of the CLOSING sync is not a failure of the callback. Office.js ends every run with one more sync that carries the
    // result out. On PowerPoint for the web (measured 2026-12-23) it was rejected with `InvalidParam passed to GetItem(id)`, 5010, in
    // runs whose work had all landed: an Explode ended "Failed", and a picture Update was taken for a stall and swapped the whole
    // slide. The callback's result is kept only for that one refusal (a refused lookup by id, so the commands it names did not run, and
    // the callbacks here end on a sync of their own). Any other rejection, or one from a callback with no result, is thrown.
    if (answered && isRefusedLookup(err)) {
      trace("host", "the run's closing sync was refused after its callback had its result — keeping the result", {
        error: errorText(err),
      });
      return answered.value;
    }
    throw err;
  });
}

/** Whether the host's own words are `InvalidParam passed to GetItem(id)` (message, or its debugInfo's), starting there. */
function isRefusedLookup(err: unknown): boolean {
  const words = (v: unknown) => typeof v === "string" && /^\s*InvalidParam passed to GetItem/i.test(v);
  if (typeof err === "string") return words(err);
  const e = err as { message?: unknown; debugInfo?: { message?: unknown } | null } | null;
  return words(e?.message) || words(e?.debugInfo?.message);
}

/**
 * The closing syncs the runs of a context are owed, each stamped with when its callback returned (see `ppRun`). A count and a clock,
 * not a flag: the shared test fake hands out one context for all runs (Office.js gives each its own), so a flag set by a nested run's
 * end would excuse the OUTER run's next sync from waiting. A closing sync follows its callback's return at once, so a debt older than
 * `CLOSING_SYNC_MS` is not one.
 */
const owed = new WeakMap<object, { n: number; at: number }>();
const CLOSING_SYNC_MS = 50;

function owedClosingSync(context: object): void {
  owed.set(context, { n: (owed.get(context)?.n ?? 0) + 1, at: Date.now() });
}

/** Whether this sync is a run's closing one, which is taken as the debt it settles. */
function takeClosingSync(context: object): boolean {
  const debt = owed.get(context);
  if (!debt) return false;
  if (debt.n <= 0 || Date.now() - debt.at > CLOSING_SYNC_MS) {
    owed.delete(context);
    return false;
  }
  debt.n -= 1;
  return true;
}

/** `ppRun` itself, exported only for the pass-through guard in `test/office-render.test.ts`, which needs the REAL wrapper: a reimplementation would pass while the shipped one returned undefined. */
export const _ppRunForTest = ppRun;

/**
 * Run a host operation under a label, so an error escaping it carries WHERE. The INNERMOST label wins: an error is annotated once, by
 * the first `step` it unwinds through. The moment is traced too, so the log carries the phase even when a best-effort catch
 * swallows the error.
 */
export async function step<T>(label: string, fn: () => Promise<T>): Promise<T> {
  try {
    return await fn();
  } catch (err) {
    if (err && typeof err === "object" && !(STEP_KEY in err)) {
      try {
        Object.defineProperty(err, STEP_KEY, { value: label, enumerable: false, configurable: true });
      } catch {
        /* a frozen error still carries its own message */
      }
      const text = errorText(err);
      hostFriction.errors += 1;
      // The two refusals this host is made of, counted apart. Matched on the error, NOT on the echoed source: `text` embeds Office.js
      // `debugInfo`, including `surroundingStatements`, so a loose `/InvalidParam|GetItem/i` counted any batch whose neighbouring
      // statements merely mention `getItemOrNullObject` (measured over 180 archived rounds: 150 of 1,079 counts were false). Every real
      // refusal reads `InvalidParam passed to GetItem` at `ShapeCollection.getItem`.
      if (/InvalidParam passed to GetItem/i.test(text)) hostFriction.idRefusals += 1;
      if (/GeneralException/i.test(text)) hostFriction.generalExceptions += 1;
      // A host that refuses a `Shape.group` read says so once, and is believed within the batch. `queueGroupMembers` queues the read
      // inside a try/catch, but here the property access only QUEUES a proxy read: the GeneralException arrives later at the sync,
      // under a different label and in a batch it can poison. The latch is forgotten again by `forgetGroupReadRefusal`,
      // because the read works on a real slide; probe answers saying it never does were taken on the scratch slide and are suspect.
      if (isGroupReadRefusal(text)) groupReadRefused = true;
      trace("error", label, { error: text });
    }
    throw err;
  }
}

/**
 * How many syncs each context has been through, counted by `boundedSync` ONLY. A direct `context.sync()` increments nothing, so a
 * 0 can mean NOT MEASURED, not no syncs. A WeakMap keyed by the context, so the count dies with it.
 *
 * Left unwidened on purpose: `withTimeout` does not cancel its promise, so a fired deadline leaves an in-flight sync with a second
 * batch queued on top of it; an inner deadline can cut a budget the enclosing `boundedRun` allows (`READBACK_TIMEOUT_MS`, 90 s); and
 * `boundedSync` goes through `step()`, which moves the `hostFriction` counters that are differenced across rounds.
 */
export const syncsPerContext = new WeakMap<PowerPoint.RequestContext, number>();

/** How many syncs this context has completed. See `syncsPerContext`. */
export function syncsOf(context: PowerPoint.RequestContext): number {
  return syncsPerContext.get(context) ?? 0;
}

/**
 * Has this host refused a `Shape.group` read since the last `forgetGroupReadRefusal`? Set from the error classifier in `step`,
 * because the refusal lands at the sync, not at the property access, so the queue site's own try/catch never sees it.
 */
export let groupReadRefused = false;

/**
 * Forget the refusal (called at the start of each update and of `readChartShapes`, so each batch starts clean). A session-wide latch
 * turned off a working feature: the group read works on a real slide (fresh or re-resolved by id), yet after one refusal every
 * remaining chart redrew instead of updating in place (measured over 25 rounds: 0 in-place updates after the latch fired). It is
 * kept WITHIN a batch because the refusal arrives at the sync and poisons that batch, so re-asking spends the same exception again.
 */
export function forgetGroupReadRefusal(): void {
  groupReadRefused = false;
}

/**
 * Is this error the host refusing to read `Shape.group`? Matched on the PARSED `errorLocation`, not on the flattened text, which
 * echoes the failing batch's source: any batch that touches `.group` would match.
 */
export function isGroupReadRefusal(text: string): boolean {
  return /"errorLocation":"Shape\.group"/.test(String(text ?? ""));
}

/** Test seam: LATCH the refusal, so a case can prove it is forgotten (the flag is already false at rest). */
export function _setGroupReadRefusedForTest(): void {
  groupReadRefused = true;
}

/** Whether the group read has been refused this session. Exported for tests. */
export function groupReadHasBeenRefused(): boolean {
  return groupReadRefused;
}
