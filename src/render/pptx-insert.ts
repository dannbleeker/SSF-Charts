/**
 * Inserting a slide from a .pptx file and swapping a slide for one.
 */
import type { Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { buildDeckBase64 } from "./pptx-deck";
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { BATCH_TIMEOUT_MS } from "./host-timing";
import { slideSize } from "./slide-size";
import { deleteSlideById, masterCount, settledSlideCount, slideCount } from "./deck-slides";
import { withTimeoutOrVerify } from "./host-deadline";
import { ppRun } from "./host-run";
import { slideHoldsOnlyChart, type SwapTarget } from "./slide-shapes";
import { isStopRequested } from "./run-stop";

/**
 * How long to leave the host alone after a structural change to the deck.
 *
 * THE CITATION THAT STOOD HERE HAS BEEN CORRECTED THREE WAYS, 2026-09-07, and
 * what it justifies is now weaker than it read.
 *
 * It said: the only workaround anyone has for office-js#5022 — `context.sync()`
 * running forever after add → delete → re-read — is a pause, quoting the
 * reporter's *"I had better result by adding a timer of 1-2 seconds between the
 * `shape.delete()` and the next `await context.sync()`"*, and adding that
 * Microsoft "has it under investigation and has offered nothing else".
 *
 * 1. **The quote stops one sentence early.** The reporter's next words are *"But
 *    sometimes it still struggling and never finish."* A workaround its own
 *    author says still hangs is not the cheapest known answer.
 * 2. **#5022 is closed, and not by a fix.** Closed as completed 2024-11-18,
 *    five hours after the reporter self-diagnosed: *"I forgot an effect that
 *    occur everytime an element is selected and that use PowerPoint.run &&
 *    context.sync. So everytime my code created a Shape, Powerpoint select it
 *    and a parallel sync occured. By removing this effect everything work
 *    well."* The bug was a second `PowerPoint.run` racing the first. So the
 *    issue is not evidence of a host defect at all — and `issue-status.mjs`
 *    reporting it as FIXED UPSTREAM is its own kind of wrong: nothing was
 *    fixed, the report was withdrawn.
 * 3. **This add-in already prevents that cause.** `onSelectionChanged` returns
 *    early while `hostBusy()` and replays the last event afterwards, which is
 *    exactly the guard the reporter was missing.
 *
 * AND THE PROBE BUILT TO WATCH FOR THE SYMPTOM HAS NEVER SEEN IT.
 * `picture-then-shape-read` drives add-picture-then-re-read every round and
 * answers `silent` on a hang. Across 401 rounds:
 *
 *     327  unreadable      the load did not land — office-js#6363's signature
 *      47  yes             the re-read answered
 *      23  threw
 *       4  no-scratch-slide
 *       0  silent          the hang this constant is paid against
 *
 * So the second is spent on a failure this host has not once produced, while the
 * failure it does produce is a different one that a pause is not the remedy for.
 *
 * LEFT AT ONE SECOND ANYWAY, deliberately. It is spent only where two
 * structural changes meet back to back, nothing here measures what removing it
 * would do, and a cost removed on the strength of a corrected citation is
 * exactly as unevidenced as a cost kept on one. This wants a pair of rounds at
 * `SETTLE_MS = 0`, not an edit made while reading a GitHub thread.
 */
const SETTLE_MS = 1_000;

/** Leave the host alone for a moment. See `SETTLE_MS`. */
function settle(): Promise<void> {
  return SETTLE_MS > 0 ? new Promise((r) => setTimeout(r, SETTLE_MS)) : Promise.resolve();
}

/**
 * How long one deck insert may take before the host counts as stalled. Scales
 * with the deck, because unlike a shape batch this call's size is not capped —
 * handing over 40 slides is legitimately more work than handing over one.
 */
/** Allowance per slide in a one-call deck insert. See `DECK_INSERT_TIMEOUT_MS`. */
let DECK_INSERT_PER_SLIDE_MS = 5_000;

/** Test-only: a suite cannot spend five seconds per slide finding out. */
export function _setDeckInsertPerSlideForTest(ms: number): void {
  DECK_INSERT_PER_SLIDE_MS = ms;
}

const DECK_INSERT_TIMEOUT_MS = (slides: number): number =>
  Math.max(BATCH_TIMEOUT_MS, slides * DECK_INSERT_PER_SLIDE_MS);

/**
 * Put one chart on a slide of its own by handing PowerPoint a generated file.
 *
 * Returns how many slides the deck actually GAINED — from a before-and-after
 * count inside `insertSlidesFromPptx`, not from the call failing to throw,
 * because a host that drops the call reports no error. Anything other than
 * exactly 1 means the chart is not where it was meant to be and the caller
 * must fall back.
 *
 * WHY THIS IS A FUNCTION RATHER THAN THE BODY OF AN `if`. It is the only
 * user-facing insert path in this pane that no round can reach: it lives
 * behind a button in `offerNativeInsteadOfPicture`, and the self-test cannot
 * press buttons. Extracted so a scenario can drive THE SHIPPED CODE instead of
 * a copy of it — this project has been caught four times by a double that
 * could not fail the way the real thing fails, and a re-implementation in the
 * self-test would have been the fifth.
 *
 * Swallows its own errors on purpose: every failure here is a fallback, and
 * the caller's floor is the picture. The reason still reaches the console.
 */
export async function chartOnItsOwnSlideAsFile(scene: Scene, cfg: ChartConfig): Promise<number> {
  try {
    const built = await buildDeckBase64(
      [{ scene, title: cfg.title ?? "Chart", configJson: JSON.stringify(cfg) }],
      await slideSize(),
    );
    return await insertSlidesFromPptx(built.base64, 1);
  } catch (err) {
    console.warn("SSF Charts: the generated slide failed — falling back to a picture", err);
    return 0;
  }
}
/**
 * Insert a whole .pptx and return how many slides the deck actually gained.
 *
 * The count is measured, not assumed: a settled `getCount()` before and after,
 * in their own contexts, for the same reason `addSlides` does it — a host that
 * silently drops the call reports no error, and the delta is the only evidence
 * either way. `expectedSlides` only sizes the timeout.
 *
 * `formatting` defaults to keeping the source's own formatting: SSF Charts
 * writes explicit colours and fonts on every shape, so adopting the
 * destination theme would override deliberate choices rather than harmonise
 * them.
 */
export async function insertSlidesFromPptx(
  base64: string,
  expectedSlides: number,
  formatting: "KeepSourceFormatting" | "UseDestinationTheme" = "KeepSourceFormatting",
): Promise<number> {
  const before = await slideCount();
  await withTimeoutOrVerify(
    ppRun(async (context) => {
      const presentation = context.presentation as unknown as {
        insertSlidesFromBase64(b64: string, opts?: { formatting?: string; targetSlideId?: string }): void;
      };
      if (typeof presentation.insertSlidesFromBase64 !== "function") {
        throw new Error("this host has no insertSlidesFromBase64");
      }
      // APPEND. Without a target the host inserts at the FRONT of the deck,
      // which is not where a demo deck belongs and quietly breaks anything
      // that reasons about "the slides this run added" by position — the first
      // real run put 37 generated slides ahead of the user's own title slide.
      let targetSlideId: string | undefined;
      try {
        const last = context.presentation.slides.getItemAt(before - 1);
        last.load("id");
        await context.sync();
        targetSlideId = last.id;
      } catch {
        /* empty deck, or a host that will not name the slide — front it is */
      }
      presentation.insertSlidesFromBase64(base64, targetSlideId ? { formatting, targetSlideId } : { formatting });
      await context.sync();
    }),
    DECK_INSERT_TIMEOUT_MS(expectedSlides),
    `inserting ${expectedSlides} slide(s) from a generated deck`,
  );
  // SETTLED, because a raw count here reports slides that landed as slides that
  // did not. `settledSlideCount` was written for this host behaviour and its
  // docstring cites round 297 — an insert on this very path reporting
  // `landed: 0` for two slides that were on the deck — and then this call was
  // left reading `slideCount()` anyway.
  //
  // The archive shows what that costs, and it is not a cosmetic number. Four
  // rounds — 148, 315, 375 and 422 — trace `landed: 0` here, the scenario
  // `insert on top of an earlier run` failing with a GeneralException, and then
  // the NEXT scenario's insert of two slides measuring `landed: 4`. Those two
  // extra slides are the ones this call had just said did not arrive. Four of
  // 1,641 traced inserts, and 4 of the 4 GeneralException failures that
  // scenario has ever had.
  //
  // It also settles the question the other way. A retry on this path was staged
  // on those same four rounds, read as "the insert failed and the next attempt
  // passed". It did not fail: a retry would have handed the host a second copy
  // of a deck already on the slide, and the `landed: 4` reading is what a
  // duplicate looks like. The change was dropped.
  //
  // Costs nothing when the count is honest — the re-read is conditional on it
  // being short. `before` unread stays unread: NaN is not >= anything, so this
  // re-reads once and still returns a number the caller can see is not one,
  // which is what `slideCount` refuses a default for in the first place.
  const after = await settledSlideCount(before + expectedSlides);
  trace("insert", "handed the host a generated deck", {
    expectedSlides,
    landed: after - before,
    base64Bytes: base64.length,
    formatting,
    // DID THE FILE BRING ITS OWN MASTER IN WITH IT?
    //
    // A generated .pptx carries `ppt/slideMasters/slideMaster1.xml` and a
    // `theme1.xml` of its own — measured, not assumed — and this call defaults
    // to `KeepSourceFormatting`. If PowerPoint imported that master, every
    // insert would push a deck one master further from the template its owner
    // chose, and a two-master deck is the state that crashed 90-100% of this
    // archive's rounds until 2026-09-04.
    //
    // Read here rather than hoped for. The archive answers this only by
    // accident, when a later slide add happens to log a master count: on the
    // two-master deck it stayed at 2 across rounds 377 and 378 (n=3 after the
    // last insert, against 35-37 before), and on the ONE-master deck no such
    // reading has ever landed after an insert at all. 1 becoming 2 is exactly
    // the case a customer with a clean template would meet, and it is the one
    // the archive cannot currently see.
    mastersAfter: await masterCount(),
  });
  return after - before;
}

/**
 * Replace one slide with the single slide of a generated deck.
 *
 * Insert after the target, then delete the target — the order matters, since
 * deleting first would leave nothing to insert after and drop the new slide at
 * the front of the deck. Verified by slide count: the deck must end the same
 * size it started, or the swap half-happened and the caller is told so.
 *
 * Three outcomes, not two. "Nothing landed" and "the new slide landed but the
 * old one would not go" both used to answer `false`, and the caller treated
 * them identically — falling through to its picture fallback, which drew a
 * picture over the ORIGINAL chart while the new slide sat there holding the
 * same chart in native shapes. One stall, two charts, and a success message.
 * `duplicated` is that case named, so a caller can stop instead of making it
 * worse. `stopped` is the same two slides when the user's Stop is what kept the
 * original (nothing is deleted after a Stop): the cause is the user's, and the
 * caller must not blame PowerPoint or a co-author for it.
 */
export type SwapOutcome = "swapped" | "failed" | "duplicated" | "stopped";

export async function replaceSlideWithDeck(slideId: string, base64: string, target: SwapTarget): Promise<SwapOutcome> {
  const before = await slideCount();
  try {
    // Silence is not failure here — office-js#1650 is this exact call not
    // answering while the slide lands anyway. The count check below is what
    // decides, and it used to be unreachable on the runs that needed it most.
    await withTimeoutOrVerify(
      ppRun(async (context) => {
        const presentation = context.presentation as unknown as {
          insertSlidesFromBase64(b64: string, opts?: { formatting?: string; targetSlideId?: string }): void;
        };
        presentation.insertSlidesFromBase64(base64, {
          formatting: "KeepSourceFormatting",
          targetSlideId: slideId,
        });
        await context.sync();
      }),
      DECK_INSERT_TIMEOUT_MS(1),
      "replacing a slide from a generated deck",
    );
  } catch {
    return "failed";
  }
  // SETTLED, for the same reason `insertSlidesFromPptx` is: this host reports
  // slides late, and the raw read there returned `landed: 0` for slides that
  // were on the deck in rounds 148, 315, 375 and 422 — the same
  // `insertSlidesFromBase64` call, on the same host. Here the consequence is
  // worse than a wrong number: the swap returns "failed" BEFORE the delete, so
  // the user is told nothing happened and left with the new slide and the
  // original both sitting there.
  //
  // Said plainly, because the evidence is borrowed rather than direct: THIS
  // PATH HAS NEVER RUN IN THE ARCHIVE — 0 trace events across 401 rounds — so
  // no round has measured it and none will judge this. What carries the change
  // is that the defect is proven on the same API call on the same host, and
  // that the repair is an existing helper with the same semantics: it costs one
  // settle when the count is short and nothing at all when it is not.
  if ((await settledSlideCount(before + 1)) !== before + 1) return "failed";
  // Let the host settle before deleting. office-js#5022's only known workaround
  // is "a timer of 1-2 seconds between the shape.delete() and the next
  // context.sync()", and this is the same shape of thing one step up: a
  // structural change to the deck immediately after another one. A second is
  // cheap against a swap that already costs several, and against the failure it
  // avoids — a sync that never comes back and a duplicate slide left on screen.
  await settle();
  // LOOK AGAIN BEFORE THE ONE THING HERE THAT CANNOT BE UNDONE. The gate that offered this swap was asked before the deck
  // was built, inserted and settled (seconds), in which a co-author may have put content on the slide, and deleting it
  // would lose theirs. The same gate is asked now: only nothing, or the target chart, may be deleted. A recheck the host
  // would not answer is not a yes, but a single refused read is not the slide having changed either, so a no is asked
  // once more before it is believed. Both slides stay and the caller says so ("duplicated"). The recheck costs the
  // gate's syncs again, on this path only; what lands between it and the delete is the window that remains
  // (docs/WHAT-WE-KNOW.md).
  // A Stop pressed since the gate (or during it) is a no as well: nothing is deleted after a Stop, and both slides stay.
  // `stopped` is that same no said truthfully: the original is kept because the user pressed Stop, not because the
  // slide changed or the host failed, and the caller words it as the Stop it was.
  if (isStopRequested()) {
    trace("insert", "slide swap kept the original: Stop was pressed before the delete", { slideId });
    return "stopped";
  }
  const holdsOnlyChart = (await slideHoldsOnlyChart(slideId, target)) || (await slideHoldsOnlyChart(slideId, target));
  // A Stop pressed during the recheck ends its wait (and so reads as a no), or lands just after it said yes: either
  // way the user's Stop is what is known, not a change to the slide.
  if (isStopRequested()) {
    trace("insert", "slide swap kept the original: Stop was pressed while the slide was rechecked", { slideId });
    return "stopped";
  }
  if (!holdsOnlyChart) {
    trace("insert", "slide swap kept the original: the slide no longer holds only the chart being replaced", {
      slideId,
    });
    return "duplicated";
  }
  // Through `deleteSlideById`, which knows that a refused lookup is not a
  // verdict.
  //
  // This used to open its own context, call `getItemOrNullObject(slideId)`, and
  // throw "original slide is gone" the moment the flag was not `false` — on the
  // very id `insertSlidesFromBase64` had just accepted as `targetSlideId`, with
  // the count check above already proving the deck had grown by one. So the
  // original was demonstrably still there, and the user was told to sort out two
  // identical slides by hand. This host does exactly that: it resolved a slide's
  // id once and refused it ever after, while still listing it among the deck's
  // slides. `deleteSlideById` answers from that list and falls back to deleting
  // by position, which is the whole reason it was written.
  // TRACED, because the cost of this failing is a slide the USER has to deal
  // with. It read `.catch(() => {})`: the replacement deck lands, the original
  // stays, and the user is looking at two slides where they asked for one —
  // which is the exact outcome the paragraph above says this function exists to
  // avoid, reported nowhere.
  //
  // Swallowed rather than rethrown is still right. The replacement is already in
  // the deck and the chart is already on it, so failing the whole insert over a
  // leftover would trade a tidy deck for no chart at all. What was missing was
  // the record, not a rethrow — an untraced leftover is one nobody can attribute
  // later, which is how "the deck grew by two" becomes a mystery in the archive
  // instead of a known cost of a known path.
  await withTimeoutOrVerify(
    deleteSlideById(slideId),
    DECK_INSERT_TIMEOUT_MS(1),
    "removing the slide a generated deck replaced",
  ).catch((err: unknown) => {
    trace("repair", "could not remove the slide a generated deck replaced", {
      slideId,
      error: errorText(err),
    });
  });
  // NOT SETTLED, and the asymmetry is the reason rather than an oversight.
  // `settledSlideCount` re-reads when the count is BELOW a floor, which is the
  // shape of a late ADD. A late DELETE leaves the count too HIGH, so the helper
  // would never fire on it, and the mirror of it does not exist. Building one
  // for a path that has never run in 401 rounds would be a guess with no way to
  // be judged; what this line can be wrong about is calling a swap that worked
  // "duplicated", which is a wrong label on a deck the user can see, not a
  // wrong action. Left as it is, said out loud.
  //
  // The deck's own answer, and now the only one — for the refusal case as much
  // as for the success case. A delete whose sync went unanswered still lands
  // often enough that reading the count is strictly better information than
  // reading the promise, and the old code returned "duplicated" out of its catch
  // WITHOUT re-counting, so a delete that did land was still reported as a
  // duplicate.
  if ((await slideCount()) === before) return "swapped";
  trace("insert", "slide swap left the original behind", { slideId });
  return "duplicated";
}
