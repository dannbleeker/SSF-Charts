/**
 * `PowerPoint.run` with its syncs counted, `step`, and the latch for a host that refuses group reads.
 */
import { errorText, STEP_KEY } from "./office-error-text";
import { trace } from "../core/trace";
import { hostFriction } from "./run-state";
import { pendingViewWait } from "./view-settle";

/**
 * How many `context.sync()` calls this round has made.
 *
 * WHY COUNT SYNCS AND NOT SHAPES. office-js#6329 reports that on PowerPoint for
 * the web every `context.sync()` forces a FULL PRESENTATION SAVE, read-only
 * syncs included; its independent duplicate #6740 measured autosave firing once
 * per iteration of a sync loop. Microsoft marked #6329 fixed on 2026-08-10 and
 * the reporter rebutted it with video thirty minutes later; it still carries
 * both "Status: fixed" and "Needs: author feedback".
 *
 * If that is true here, the load this add-in puts on the save channel is
 * proportional to SYNCS, not to shapes — and every crash number this repo owns
 * is indexed by shapes. The archive cannot answer "does crash risk track sync
 * count" for a single round, because nothing has ever counted them.
 *
 * It also points `SHAPES_PER_SYNC` the wrong way if true: that constant is 10
 * because the live canvas stops answering past roughly twenty shapes in one
 * batch, which is a REPAINT limit — but a smaller batch means MORE syncs, and
 * therefore more forced saves. The two failure modes pull in opposite
 * directions and nothing has ever measured the second. This is that instrument.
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
 * `PowerPoint.run`, with the context's `sync` counted.
 *
 * EVERY run goes through here, and a test asserts that by allowing exactly one
 * bare call to Office.js's own runner in this file — the one below, which the
 * test matches literally, so do not name it in prose here or the count is two.
 * That matters more than
 * the usual amount: an instrument that misses a call site does not read low, it
 * reads WRONG, and a sync count that silently omits one path would be used to
 * exonerate the very path it cannot see.
 *
 * PATCHED ON THE CONTEXT rather than counted at each of the 90 call sites,
 * because 90 edits is 90 chances to miss one and this is a single seam. All 90
 * are `context.sync()` or `retryContext.sync()`, both handed to the callback by
 * this function, and nothing destructures `sync` — so wrapping it here before
 * the callback runs is complete by construction.
 *
 * The wrapper adds no host call. It increments a number and returns the original promise, except that a sync made within
 * `VIEW_SETTLE_MS` of the view having moved first waits out the remainder (view-settle.ts), so a call a second sooner than the
 * host will answer is never sent. With no move it is the same tick as before.
 */
export function ppRun<T>(fn: (context: PowerPoint.RequestContext) => Promise<T>): Promise<T> {
  /** The callback's own result, once it has one: what the run's CLOSING sync can no longer take away (see the catch below). */
  let answered: { value: T } | undefined;
  return PowerPoint.run(async (context: PowerPoint.RequestContext) => {
    /**
     * IDEMPOTENT, because wrapping a wrapper counts twice.
     *
     * Real Office.js hands out a fresh context per run, so this never arises
     * there — but nothing in the contract PROMISES that, and the moment a host
     * reuses one, every sync through it is counted once more than the run
     * before. A double-counting instrument is worse than none: it would make
     * sync load look like it climbed through a session that was flat.
     *
     * The flag rides on the function so the check costs a property read.
     */
    type Counted = typeof context.sync & { counted?: true };
    if (!(context.sync as Counted).counted) {
      const sync = context.sync.bind(context);
      /**
       * THE ARGUMENT IS FORWARDED, AND DROPPING IT BROKE THE WHOLE ADD-IN.
       *
       * `sync` is declared `sync<T>(passThroughValue?: T): Promise<T>` and that
       * parameter is not decoration — it is how `PowerPoint.run` returns a
       * value at all. Office.js's `_runCommon` ends every batch with
       * `.then(runBodyResult => ctx.sync(runBodyResult))`, and
       * `ClientRequestContext.sync` resolves with exactly what it was handed.
       * The batch callback's result rides OUT through one last sync.
       *
       * The first version of this wrapper took no parameters and called
       * `sync()`, so that final auto-sync resolved undefined and EVERY
       * `ppRun` in the build returned undefined. Not some — every one.
       *
       * WHAT THAT COST, on 2026-09-02, in one afternoon: `slideCount()` gave
       * undefined, so `deckSlides` read `unreadable` and the self-test's
       * counts became `deck grew by NaN`; `slideSize()`'s top rung threw on an
       * undefined result and fell through to the saved file, so the pane
       * reported the deck's OLD profile and looked like it was disagreeing
       * with the driver; the probe harness got undefined where an answer
       * belonged and aborted a round with `Cannot read properties of undefined
       * (reading 'answer')`. Rounds 360 and 361 measured none of what they
       * claimed to. The crossed-deck experiment they were run for was written
       * up as void, blamed on a damaged document, and the document was fine.
       *
       * The signature is the whole story: `deckSlides` reads 1 in round 359
       * and `unreadable` in 360 and 361, and `ppRun` landed between them.
       *
       * WHY NOTHING CAUGHT IT. A grep of this repo for `.sync(` with an
       * argument finds nothing — all 197 of OUR calls are argless, which is
       * what made the omission look safe. The caller that passes one lives
       * inside Office.js. And the shared test fake's `run` simply returns the
       * callback's value with no final auto-sync at all, so the suite could not
       * see it.
       *
       * THAT IS STILL TRUE — do not read this paragraph as coverage. The fake's
       * `sync` now forwards its argument, but its `run` still has no final
       * auto-sync, so the shared suite remains blind to a wrapper that drops
       * the pass-through. Adopting the faithful version turns this bug into 123
       * failing tests and is worth doing; it also renumbers every fault index
       * and breaks 11 tests pinning wedge behaviour, so it is filed rather than
       * rushed. Until then ONE test guards this, and it brings its own host:
       * "lets the value a batch returns ride out through one last sync" in
       * `test/office-render.test.ts`.
       */
      const counted = (<T>(passThroughValue?: T) => {
        SYNCS++;
        // THE ONE PLACE EVERY HOST CALL PASSES. PowerPoint on the web does not answer a call made within about a second of the
        // view having moved (view-settle.ts), and the call can be anybody's: an action's draw, the pane's read of the
        // selection our own move changed, a callback's bare sync. Waiting HERE covers them all without a caller having to
        // remember. Nothing to wait for (no move, or settled): sent in this very tick, exactly as before.
        if (takeClosingSync(context)) return sync(passThroughValue);
        const settling = pendingViewWait(context);
        return settling ? settling.then(() => sync(passThroughValue)) : sync(passThroughValue);
      }) as Counted;
      counted.counted = true;
      context.sync = counted;
    }
    // The run's CLOSING sync, which Office.js makes after the callback to carry its return value, is a sync of this
    // context too, and must not wait: it carries no command, and it is how the measurement itself ended every run that
    // moved the view (steps2.js: the move's run answered in 0.3-0.6 s with the closing sync in it).
    // A callback that throws is not followed by one: the run rejects instead.
    return fn(context).then((value) => {
      answered = { value };
      owedClosingSync(context);
      return value;
    });
  }).catch((err: unknown) => {
    // A REJECTION OF THE CLOSING SYNC IS NOT A FAILURE OF THE CALLBACK. Office.js ends every run with one more sync that carries the
    // callback's result out (and flushes whatever the callback left queued). On PowerPoint for the web (2026-12-23) that sync was
    // rejected with `InvalidParam passed to GetItem(id)`, code 5010, in the runs whose work had all landed: an Explode ended with
    // "Failed", a picture Update was taken for a stall and swapped the whole slide, with the chart already on it. The callback's
    // result is kept, and only for that one refusal (a refused lookup by id: the commands it names did not run, and the callbacks of this
    // renderer end on a sync of their own, so nothing they were owed rode on this one). Any other rejection, and any rejection of a
    // callback that never produced a result, is thrown as it always was.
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
 * The closing syncs the runs of a context are owed, each stamped with when its callback returned. See `ppRun`.
 *
 * A COUNT AND A CLOCK, not a flag. Office.js hands every run a context of its own, but the shared test fake hands out one
 * for all of them, so a flag set by a nested run's end would also excuse the OUTER run's next sync from waiting. A closing sync
 * follows its callback's return at once, so a debt older than `CLOSING_SYNC_MS` is not one: a host whose runs do not close
 * through the patched sync cannot leave a stale excuse behind that skips a wait it owed.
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

/**
 * `ppRun` itself, for the one test that has to exercise the REAL wrapper.
 *
 * Exported only for `test/office-render.test.ts`'s pass-through guard. That
 * test brings its own minimal host because the shared fake cannot express the
 * defect, and a test that reimplemented this function would have passed
 * happily while the shipped one returned undefined for every host call — which
 * is exactly how the bug it guards reached a real round.
 */
export const _ppRunForTest = ppRun;

/**
 * Run a host operation under a label, so an error escaping it carries WHERE.
 *
 * The run log used to record what the host said and nothing about what the
 * add-in was doing when it said it. Three self-test scenarios failed on a real
 * host with `PropertyNotLoaded` on three different proxies, and placing each
 * one took reasoning from timestamps and call order back to a line — the log
 * could not say. `errorLocation` names the Office.js type; this names the
 * phase, and between them a failure is located rather than reconstructed.
 *
 * The INNERMOST label wins: an error is annotated once, by the first `step`
 * it unwinds through, so nesting narrows the answer instead of widening it.
 * The same moment is traced, so the log carries the phase in timeline order
 * even when the error is later swallowed by a best-effort catch — which is
 * exactly the case that used to leave nothing behind at all.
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
      // The two refusals this host is made of, counted apart from everything
      // else. Both are named in a dozen places in this file as the cause of a
      // lost chart; neither has ever been a NUMBER a reader could compare
      // between one scenario and the next.
      //
      // MATCHED ON THE ERROR, NOT ON THE ECHOED SOURCE. The test was
      // `/InvalidParam|GetItem/i`, and `text` is `errorText(err)`, which embeds
      // Office.js `debugInfo` — including `surroundingStatements`, the echoed
      // source of the failing batch. Any error whose neighbouring statements
      // merely MENTION `getItemOrNullObject` was therefore counted as an id
      // refusal.
      //
      // Measured over 180 archived rounds: 1,079 counted, 929 real, **150
      // false positives** — Shape.group 62, Presentation.bindings 52,
      // ShapeCollection.addGroup 31, Shape.textFrame 5. None of the 150
      // contains `InvalidParam` anywhere; every one matched on a lowercase
      // `getItemOrNullObject` inside the echo.
      //
      // The inflation is time-skewed, which is what made it invisible: rounds
      // 023-069 counted 14.00/round against 13.98 real (0.2%), but rounds
      // 143-204 count 2.34 against 1.15 — **104%**. As the real 5010 storm was
      // fixed the noise floor stayed, so the counter now says this host refuses
      // ids about twice as often as it does.
      //
      // That matters because 88 of the 150 are counted HERE AND NOWHERE ELSE
      // (bindings, addGroup, textFrame — the Shape.group 62 also increment
      // `generalExceptions`). `scenarioBlame` ORs the two, so the 62 cannot
      // change a verdict and the 88 are exactly the ones that can.
      //
      // Every real refusal in the archive reads `InvalidParam passed to
      // GetItem` at errorLocation `ShapeCollection.getItem`, so the narrow test
      // loses nothing: 929 of 929.
      if (/InvalidParam passed to GetItem/i.test(text)) hostFriction.idRefusals += 1;
      if (/GeneralException/i.test(text)) hostFriction.generalExceptions += 1;
      // A HOST THAT WILL NOT READ `Shape.group` SAYS SO ONCE, AND IS BELIEVED.
      //
      // `queueGroupMembers` queues `shape.group.shapes` behind a try/catch and
      // its comment calls the attempt best-effort and silent, because "on a
      // host that has not implemented it the property access itself can throw
      // synchronously". On this host it does not: the access only QUEUES a
      // proxy read, and the GeneralException arrives later at the sync — under
      // a different label, outside that try, in a batch it can poison.
      //
      // Measured across 180 archived rounds: **0 in the 118 rounds before build
      // 408d00b, and exactly 1 in every one of the 62 rounds since** — the
      // build that added the group read (#642). Every one is
      // `errorLocation: Shape.group` on `var group = itemOrNullObject1.group;`.
      // The probe sheet had already settled the same fact from the other side:
      // `group-of-existing-shape-readable = no-group-id` and
      // `group-reports-its-children = threw`.
      //
      // THAT CONCLUSION WAS WRONG, corrected 2026-08-26. "The feature has never
      // once worked here" rested on the two probe answers quoted above, and both
      // are measured on the SCRATCH slide. Asked on a real slide the same day:
      //
      //     group-members-real-slide  — yes: listed 4 child(ren), 4 named
      //     group-members-aged-proxy  — yes: listed 3 child(ren), 3 named
      //
      // It works, fresh or re-resolved by id. The one exception a round costs is
      // real and worth latching WITHIN its batch — the throw arrives at the sync
      // and poisons it — but the session-wide latch was turning off a working
      // feature: in-place updates after the first refusal ran 0 across rounds
      // 254-261. See `forgetGroupReadRefusal`.
      //
      // THIS CORRECTION IS ONE INSTANCE OF A GENERAL ONE, connected 2026-09-10.
      // "Both are measured on the SCRATCH slide" is the whole of the round-254
      // wall: `77f9ca4` changed how the probe acquires that slide, and a group
      // of probe questions change their answer there — our commit, not the
      // host. This comment found it from the product side on 2026-08-26 without
      // knowing that; `docs/BACKLOG.md` §"ROUND 254 IS OUR OWN COMMIT" has the
      // list and says ELEVEN. A 2026-09-10 changepoint pass put it at sixteen;
      // that figure has not been independently re-derived, so take eleven as
      // the number this repo stands behind and sixteen as a lead. Any other
      // comment quoting a probe answer as a fact about PowerPoint is suspect
      // for the same reason.
      if (isGroupReadRefusal(text)) groupReadRefused = true;
      trace("error", label, { error: text });
    }
    throw err;
  }
}

/**
 * A labelled sync WITH a deadline.
 *
 * `step` says where an error came from; this also says that an answer has to
 * come at all. The two were separate for most of this file's life and the gap
 * between them was the whole post-draw phase — grouping, tagging, the readback
 * — which had a label on every sync and a deadline on none.
 */
/**
 * How many syncs each context has been through — the x-axis the decay curve
 * needs, and the one thing the archive cannot supply.
 *
 * `same scale across the deck` degrades chart by chart inside a single context:
 * charts 1-3 re-read all 24 of their shapes and group, chart 4 matches 20 of 24,
 * chart 5 gets nothing back, and 6-8 are never attempted — identical in six
 * rounds. That is the shape of a context wearing out, and `updateChartsInSlides`
 * was deliberately made ONE context flat in N, so this project's own perf work
 * is the suspect.
 *
 * IT CANNOT BE ASKED FROM A PROBE. Three questions have died on one harness
 * limit — `shapes-items-count-honest`, `which-end-a-short-read-drops` and
 * `how-many-collection-reads-a-context-survives` all answer `unreadable`, the
 * last at its FIRST read — because the scratch slide will not enumerate a
 * collection at all on this host, while a real slide's enumerates fine for the
 * first three charts. The harness is strictly worse than production here, so the
 * measurement has to be taken in production.
 *
 * **THAT PREMISE IS DEAD — corrected 2026-09-10, and it did not die where a
 * first draft of this correction said it did.** That draft claimed the premise
 * "died at round 254 and nobody noticed for 200 rounds". Both halves are wrong.
 * The paragraph above entered at `3ee11e6` on 2026-08-15, when **26 archived
 * rounds existed** — 27 files, one of them `predictions.json`, which
 * `loadRounds` does not count — so it was fair on the evidence it had. And all
 * three questions had
 * already begun answering long before 254 — `short-at-1` from round 54, with 21
 * pre-254 readings, `short-0` 19 and `none` 29. It died around round 54. Nobody
 * noticed for roughly four hundred rounds, not two hundred.
 *
 * What happens at 254 is that the DOMINANT answer flips, which is a different
 * and weaker claim. Per round, by side of the boundary:
 *
 *                                                    ≤253                 ≥254
 *     shapes-items-count-honest             unreadable 210 / short-0 19   short-3 139
 *     which-end-a-short-read-drops          unreadable 182 / none 29      all 87 / not-a-short-read 83
 *     how-many-collection-reads-a-context-… unreadable-at-1 184 / short-at-1 21   short-at-1 186
 *
 * The boundary is 77f9ca4, OUR commit — the probe stopped buying a fresh scratch
 * slide per question and started re-acquiring one, and a re-acquired slide
 * enumerates. `short-at-1` is a direct probe reading of the very thing this
 * paragraph says only production can see: the FIRST collection read in a context
 * already comes back short. **186 is a TOTAL, not a streak** — the longest
 * consecutive run is 48, and 9 post-254 rounds answer `survives-12`, which is
 * the opposite reading and is not mentioned by the tally. The denominators also
 * differ per question; none of the three is answered in all 429 files.
 *
 * SO THE STATED REASON FOR DEFERRING THIS TO PRODUCTION IS GONE. The CONCLUSION
 * may still stand — a real slide holding three charts is a different population
 * from a scratch slide holding one, and none of the answers above settles that —
 * but it now has to be re-derived rather than inherited. Do not read the
 * paragraph above as evidence; read it as history.
 *
 * A WeakMap keyed by the context, so the count dies with it and never leaks
 * across calls.
 *
 * **IT DOES NOT COUNT MOST OF THIS FILE'S SYNCS, and the line that used to sit
 * here said the opposite.** It read: "Every sync in this file goes through
 * `boundedSync`, which is what makes one counter enough." Counted on 2026-08-23:
 * **27 `boundedSync` call sites against 74 direct `context.sync()` calls** — so about
 * three quarters of the syncs in this file increment nothing.
 *
 * That matters most where this counter was aimed. The docstring above is about
 * `same scale across the deck` degrading inside one context, and
 * `tryInPlaceUpdate` — the whole of that scenario — syncs through
 * `step(…, () => context.sync())` directly. **The decay hypothesis has never been
 * measurable on the path it was written about.**
 *
 * Found by shipping it: a commit put `syncsOf(context)` on the update's trace line
 * to ask whether the first chart of a run issues more syncs or slower ones, and
 * round 202 answered `syncs: 0, contextSyncs: 0` for eight charts costing 12-37
 * seconds each. Zero there meant NOT MEASURED. That path now counts its own
 * syncs locally, beside the calls it counts, where it cannot go blind.
 *
 * Left as it is rather than widened, and the reasons are stronger than the ones
 * first given here. All 65 bare sites were classified and the SAFE verdicts
 * adversarially attacked; **20 of 30 were overturned.** Three objections, each
 * disqualifying alone:
 *
 * - `withTimeout` does not cancel the promise — deliberately, so it can keep
 *   listening after giving up. A fired deadline leaves an in-flight
 *   `context.sync()` on a context that then gets a second batch queued on top of
 *   it: a new concurrency state, on the very object whose degradation this
 *   counter exists to investigate.
 * - An inner deadline is often a BUDGET CUT. Many sites sit inside
 *   `boundedRun(…, READBACK_TIMEOUT_MS)` at 90s, and the archive holds
 *   `did not respond while reading the deck's style (90s)` four times — so a 45s
 *   inner deadline would throw on work that completes today. Others sit inside a
 *   4s selection run, where 45s is unreachable dead code.
 * - `boundedSync` routes through `step()`, which increments `hostFriction.errors` and
 *   `generalExceptions` on a rejected sync. Those are differenced across rounds and
 *   stamped into every round record, so new counting sites move a baseline that
 *   a live investigation is reading.
 *
 * **AND THE ORIGINAL PREMISE WAS WRONG.** This paragraph used to imply the bare
 * sites are unbounded. They are not: `boundedRun` has 21 call sites and three
 * budgets, and a bare sync inside a bounded run is bounded BY THE RUN. What
 * these sites actually lack is attribution, counting and per-sync granularity —
 * real, and nothing like a hang that never returns.
 *
 * What is fixed here is the CLAIM — a counter that admits its blind spot can be
 * reasoned about; one that denies it cannot.
 */
export const syncsPerContext = new WeakMap<PowerPoint.RequestContext, number>();

/** How many syncs this context has completed. See `syncsPerContext`. */
export function syncsOf(context: PowerPoint.RequestContext): number {
  return syncsPerContext.get(context) ?? 0;
}

/**
 * Redraw a chart by writing only what changed, or say no.
 *
 * The add-in's normal update deletes every shape and adds every shape back. On
 * PowerPoint for the web that costs ~50 seconds for a 24-shape chart, and the
 * measured diffs say almost none of it is needed: a retitle changes one node of
 * twenty-four, a single edited data point changes two.
 *
 * Returns the target to hand back only when the chart is now correct on the
 * slide. Every other answer is false, and false means the caller deletes and
 * redraws exactly as it always has — so this can only ever make an update
 * faster, never wrong. It refuses when:
 *
 * - the chart carries no stored config, so there is no old scene to diff;
 * - the stored config does not parse, or renders to a different node count than
 *   the shapes the chart actually has;
 * - the scene fingerprint is missing or does not match what the stored config
 *   renders to NOW — the engine has changed since this chart was drawn, and the
 *   scene being diffed is not the one on the slide;
 * - `planSceneUpdate` refuses, or the change is too much of the chart to be
 *   worth it;
 * - any shape it would have to write to is one the host will not confirm;
 * - a shape carries another node's name (a child brought to the front), or —
 *   only when geometry has to be written — a rect is not the size the stored
 *   config draws (the user resized the chart). The fingerprint vouches for the
 *   config and the tags, never for the shapes, so these are asked of the shapes:
 *   see `checkShapesAgainstScene`.
 *
 * Whichever way it says no, `seen` carries what the shapes said about a resize,
 * so the redraw that follows can be drawn at the person's size and not at the
 * one the chart was drawn at: see `keepResizedSize`.
 *
 * The tag writes ride in the same sync as the property writes, deliberately. A
 * chart whose picture is new and whose config is old is the worst outcome
 * available here — re-opening it would silently revert the edit — so if the
 * host refuses the batch, nothing has been deleted, this returns false, and the
 * redraw does the whole job.
 */
/**
 * Queue a read of a shape's group members, or nothing if it has no group.
 *
 * WHY THIS EXISTS. A grouped chart carries no CHART_PARTS_TAG — correctly, since
 * its shapes live inside the group and are deleted with it — so the in-place
 * update refused every grouped chart for want of a parts list. On this host
 * grouping nearly always succeeds (18 of 21 charts in round 142), which is why
 * the feature had never run once in 117 archived rounds.
 *
 * office-js#3014 says grouped sub-shapes "cannot be reached". THAT NOTE IS FROM
 * 2022 AND IS OUT OF DATE: `ShapeGroup.shapes` is a `ShapeScopedCollection` in
 * the current type definitions, reachable through `shape.group` at PowerPointApi
 * 1.8 — the set this project already requires for `getImageAsBase64`.
 *
 * BEST-EFFORT AND SILENT. A shape that is not grouped has no `group`, and on a
 * host that has not implemented it the property access itself can throw
 * synchronously. Either way the answer is "no members", and the caller falls
 * back to the redraw it has always done. This can only ADD updates that were
 * previously refused; it can never make one that used to work stop working.
 */
/**
 * Has this host already refused a `Shape.group` read in this session?
 *
 * Set from the error classifier, which is where the refusal actually lands —
 * the queue site's own try/catch never sees it, because the throw arrives at
 * the sync rather than at the property access. See the comment there.
 */
export let groupReadRefused = false;

/**
 * Forget the refusal at the start of each update BATCH.
 *
 * THE LATCH WAS COSTING EVERY IN-PLACE UPDATE AFTER THE FIRST REFUSAL, and the
 * archive is unambiguous. Across the last 25 rounds, 23 latched, and of the
 * redraws blaming "no readable group members":
 *
 *     BEFORE the latch fired:  0
 *     AFTER  the latch fired: 46
 *     in-place updates after the latch: 0
 *
 * Not one redraw of that kind happens before the latch, and not one in-place
 * update happens after it. Since the parts list is never consumed
 * (`parts-list-never-consumed`, 0 of 1091), `queueGroupMembers` is the ONLY
 * route an in-place update has — so the group read demonstrably works, until one
 * refusal turns it off for the rest of the session and every remaining chart in
 * the round redraws.
 *
 * The latch's stated premise was "the feature has never once worked here",
 * citing `group-of-existing-shape-readable = no-group-id` and
 * `group-reports-its-children = threw`. Both are SCRATCH-SLIDE answers, and
 * 2026-08-26 put the same question to a real slide directly:
 *
 *     group-members-real-slide  — yes: listed 4 child(ren), 4 named
 *     group-members-aged-proxy  — yes: listed 3 child(ren), 3 named
 *
 * It works on a real slide, fresh or re-resolved by id. The premise was measured
 * on the one slide this host treats differently.
 *
 * THE SELF-TEST ALREADY KNEW THIS. `selectionWedged` latches the same way when
 * the selection ladder finds a host that hangs, and it is reset PER RUN, with a
 * comment that could have been written for this bug: "a stale \"this host
 * wedges\" from the last round would make the next one skip a scenario on
 * evidence it no longer has — which is exactly the sort of quiet, sticky wrong
 * answer this file is about". The renderer latched for the session instead, and
 * for the same kind of evidence.
 *
 * KEPT WITHIN A BATCH, and that part was right. The refusal arrives at the SYNC
 * rather than at the property access, so it poisons the batch it lands in;
 * re-asking for every chart in the same batch would spend the same exception
 * again with nothing new to learn. Forgetting it between batches costs at most
 * one exception per batch and buys back every update after the first refusal.
 */
export function forgetGroupReadRefusal(): void {
  groupReadRefused = false;
}

/**
 * Is this error the host refusing to read `Shape.group`?
 *
 * Matched on the PARSED error location, not on the flattened text. The
 * `idRefusals` counter beside this one spent 180 rounds matching `/GetItem/i`
 * against a string that embeds Office.js `debugInfo` — including
 * `surroundingStatements`, the echoed source of the failing batch — and so
 * counted 150 errors that merely MENTIONED `getItemOrNullObject`. The same trap
 * is one character away here: a batch that touches `.group` anywhere would echo
 * it. Anchoring on the `errorLocation` field cannot match an echo.
 */
export function isGroupReadRefusal(text: string): boolean {
  return /"errorLocation":"Shape\.group"/.test(String(text ?? ""));
}

/**
 * Test seam: LATCH the refusal, so a case can prove it is forgotten.
 *
 * Without this the test that matters can only assert the flag is false, which
 * it already is at rest — it passes whether or not the batch forgets anything.
 * The first version of that test did exactly that.
 */
export function _setGroupReadRefusedForTest(): void {
  groupReadRefused = true;
}

/** Whether the group read has been refused this session. Exported for tests. */
export function groupReadHasBeenRefused(): boolean {
  return groupReadRefused;
}
