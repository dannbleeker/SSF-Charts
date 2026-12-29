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
import { deleteSlideById, idsOf, masterCount, settledSlideCount, slideCount, slideIds } from "./deck-slides";
import { withTimeoutOrVerify } from "./host-deadline";
import { ppRun } from "./host-run";
import { slideHoldsOnlyChart, type SwapTarget } from "./slide-shapes";
import { isStopped, isStopRequested, throwIfStopped } from "./run-stop";

/**
 * How long to leave the host alone after a structural change to the deck.
 *
 * The evidence for it is weak: its source, office-js#5022 (`context.sync()` never returning after add, delete, re-read), was closed
 * as a second `PowerPoint.run` racing the first, not a host defect, and the probe that watches for that hang has never seen it
 * (measured over the round archive).
 *
 * LEFT AT ONE SECOND ANYWAY, deliberately: it is spent only where two structural changes meet back to back, and nothing measures
 * what removing it would do. That wants a pair of rounds at `SETTLE_MS = 0`.
 */
const SETTLE_MS = 1_000;

/** Leave the host alone for a moment. See `SETTLE_MS`. */
function settle(): Promise<void> {
  return SETTLE_MS > 0 ? new Promise((r) => setTimeout(r, SETTLE_MS)) : Promise.resolve();
}

/** Allowance per slide in a one-call deck insert. See `DECK_INSERT_TIMEOUT_MS`. */
let DECK_INSERT_PER_SLIDE_MS = 5_000;

/** Test-only: a suite cannot spend five seconds per slide finding out. */
export function _setDeckInsertPerSlideForTest(ms: number): void {
  DECK_INSERT_PER_SLIDE_MS = ms;
}

/**
 * How long one deck insert may take before the host counts as stalled. Scales with the deck, as this call's size is not capped.
 */
const DECK_INSERT_TIMEOUT_MS = (slides: number): number =>
  Math.max(BATCH_TIMEOUT_MS, slides * DECK_INSERT_PER_SLIDE_MS);

/**
 * Put one chart on a slide of its own by handing PowerPoint a generated file.
 *
 * Returns how many slides the deck actually GAINED (counted before and after, as a host that drops the call reports no error).
 * NaN is "the host would not say": the slide may be there. One or more is there, with whatever someone else added meanwhile; none means
 * the caller must fall back.
 *
 * A function of its own so the self-test can drive THE SHIPPED CODE: the button that calls it cannot be pressed there.
 *
 * Swallows its own errors on purpose: every failure here is a fallback, and the caller's floor is the picture. The reason still
 * reaches the console. A Stop is no failure and is thrown on: nothing may be drawn in the slide's place.
 */
export async function chartOnItsOwnSlideAsFile(scene: Scene, cfg: ChartConfig): Promise<number> {
  try {
    const built = await buildDeckBase64(
      [{ scene, title: cfg.title ?? "Chart", configJson: JSON.stringify(cfg) }],
      await slideSize(),
    );
    return await insertSlidesFromPptx(built.base64, 1);
  } catch (err) {
    if (isStopped(err)) throw err;
    console.warn("SSF Charts: the generated slide failed — falling back to a picture", err);
    return 0;
  }
}

/**
 * How many slides the deck gained by an insert of `expected`, or NaN where it cannot be told: the deck would not be counted, or it
 * counts no more slides while it lists one that `known`, the ids before, does not hold. Others work in the same deck: a slide they add
 * meanwhile makes this larger, and one they delete hides ours from a count.
 */
async function slidesGained(before: number, expected: number, known: string[] | undefined): Promise<number> {
  // SETTLED, because a raw count here reports slides that landed as slides that did not (measured: an insert reported
  // `landed: 0` for slides that were on the deck, and the next insert then measured the extra ones). No retry for that: it would
  // hand the host a second copy of a deck already on the slide. The re-read is conditional on the count being short. `before`
  // unread stays unread: NaN is not >= anything, so this re-reads once and still returns a number the caller can see is not one.
  // A count that does not answer is not an insert that failed: the slides may be there, so it must not send a caller to its fallback.
  const gained = (await settledSlideCount(before + expected).catch(() => NaN)) - before;
  if (!(gained < 1) || !known) return gained;
  const held = new Set(known);
  const now = await slideIds().catch(() => undefined);
  return now?.some((id) => !held.has(id)) ? NaN : gained;
}

/**
 * Queue the slides of a file for the deck. The host takes them in one call, so this is the last place a Stop can keep them out:
 * every file goes through here.
 */
function queueSlidesFromFile(
  context: PowerPoint.RequestContext,
  base64: string,
  opts: { formatting: string; targetSlideId?: string },
): void {
  const presentation = context.presentation as unknown as {
    insertSlidesFromBase64?(b64: string, o: { formatting?: string; targetSlideId?: string }): void;
  };
  if (typeof presentation.insertSlidesFromBase64 !== "function") {
    throw new Error("this host has no insertSlidesFromBase64");
  }
  throwIfStopped();
  presentation.insertSlidesFromBase64(base64, opts);
}

/**
 * Insert a whole .pptx and return how many slides the deck actually gained, or NaN when that cannot be told (`slidesGained`).
 *
 * The count is measured, not assumed: a settled `getCount()` before and after, in their own contexts, as a host that silently
 * drops the call reports no error. `expectedSlides` only sizes the timeout.
 *
 * `formatting` defaults to keeping the source's own formatting: SSF Charts writes explicit colours and fonts on every shape, so
 * adopting the destination theme would override deliberate choices.
 */
export async function insertSlidesFromPptx(
  base64: string,
  expectedSlides: number,
  formatting: "KeepSourceFormatting" | "UseDestinationTheme" = "KeepSourceFormatting",
): Promise<number> {
  const before = await slideCount();
  let known: string[] | undefined;
  await withTimeoutOrVerify(
    ppRun(async (context) => {
      // APPEND. Measured: without a target the host inserts at the FRONT of the deck, which breaks anything that reasons about
      // "the slides this run added" by position.
      let targetSlideId: string | undefined;
      try {
        const last = context.presentation.slides.getItemAt(before - 1);
        last.load("id");
        const { slides } = context.presentation;
        slides.load("items/id");
        await context.sync();
        targetSlideId = last.id;
        known = idsOf(slides);
      } catch {
        /* empty deck, or a host that will not name the slide — front it is */
      }
      queueSlidesFromFile(context, base64, targetSlideId ? { formatting, targetSlideId } : { formatting });
      await context.sync();
    }),
    DECK_INSERT_TIMEOUT_MS(expectedSlides),
    `inserting ${expectedSlides} slide(s) from a generated deck`,
  );
  const landed = await slidesGained(before, expectedSlides, known);
  trace("insert", "handed the host a generated deck", {
    expectedSlides,
    landed,
    base64Bytes: base64.length,
    formatting,
    // Did the file bring its own master in with it? A generated .pptx carries a slide master and theme of its own, and the default
    // is `KeepSourceFormatting`; a deck with two masters is a state that crashed most rounds of the archive.
    mastersAfter: await masterCount(),
  });
  return landed;
}

/**
 * Replace one slide with the single slide of a generated deck.
 *
 * Insert after the target, then delete the target: the order matters, as deleting first would leave nothing to insert after and
 * drop the new slide at the front of the deck. Verified by slide count: the delete must take one slide off the deck the insert left,
 * or the swap half-happened and the caller is told so.
 *
 * Five outcomes. `failed`: nothing landed, so the caller may fall back to a picture. `duplicated`: the new slide landed but the
 * old one stays, so a picture fallback would draw over the ORIGINAL chart while the new slide holds the same chart, and the caller
 * must stop instead. `stopped` is the same two slides when the user's Stop is what kept the original (nothing is deleted after a
 * Stop): the caller must not blame PowerPoint or a co-author for it. `unread`: the deck would not be counted after
 * the insert, or lists a new slide and counts none, so the new slide may be there and nothing was deleted.
 */
export type SwapOutcome = "swapped" | "failed" | "duplicated" | "stopped" | "unread";

export async function replaceSlideWithDeck(slideId: string, base64: string, target: SwapTarget): Promise<SwapOutcome> {
  const before = await slideCount();
  let known: string[] | undefined;
  try {
    // Silence is not failure here: office-js#1650 is this exact call not answering while the slide lands anyway. The count
    // check below decides.
    await withTimeoutOrVerify(
      ppRun(async (context) => {
        // Queued before the insert, so it answers with the deck as it was.
        const { slides } = context.presentation;
        slides.load("items/id");
        queueSlidesFromFile(context, base64, { formatting: "KeepSourceFormatting", targetSlideId: slideId });
        await context.sync();
        known = idsOf(slides);
      }),
      DECK_INSERT_TIMEOUT_MS(1),
      "replacing a slide from a generated deck",
    );
  } catch {
    // A Stop too: nothing was handed over, and the caller asks about it before it tries anything else.
    return "failed";
  }
  // SETTLED, for the same reason `insertSlidesFromPptx` is: this host reports slides late. A wrong "failed" here comes BEFORE the
  // delete, so the user would be told nothing happened and left with the new slide and the original both sitting there. This path
  // has never run in a measured round; the evidence is borrowed from the same call in `insertSlidesFromPptx`.
  const gained = await slidesGained(before, 1, known);
  if (Number.isNaN(gained)) return "unread";
  if (gained < 1) return "failed";
  // Let the host settle before deleting: a structural change to the deck immediately after another one. A second is cheap against
  // a sync that never comes back and a duplicate slide left on screen.
  await settle();
  // LOOK AGAIN BEFORE THE ONE THING HERE THAT CANNOT BE UNDONE. The gate that offered this swap was asked before the deck was
  // built, inserted and settled (seconds), in which a co-author may have put content on the slide, and deleting it would lose
  // theirs. The same gate is asked now: only nothing, or the target chart, may be deleted. A recheck the host would not answer is
  // not a yes, but a single refused read is not the slide having changed either, so a no is asked once more before it is believed.
  // Both slides stay and the caller says so ("duplicated"). What lands between the recheck and the delete is the window that
  // remains (docs/WHAT-WE-KNOW.md).
  // A Stop pressed since the gate (or during it) is a no as well, said truthfully as `stopped`: the original is kept because the
  // user pressed Stop, not because the slide changed or the host failed.
  if (isStopRequested()) {
    trace("insert", "slide swap kept the original: Stop was pressed before the delete", { slideId });
    return "stopped";
  }
  const holdsOnlyChart = (await slideHoldsOnlyChart(slideId, target)) || (await slideHoldsOnlyChart(slideId, target));
  // A Stop pressed during the recheck ends its wait (so reads as a no) or lands just after a yes: either way it is the Stop.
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
  // Through `deleteSlideById`, which knows that a refused lookup is not a verdict: measured, this host resolves a slide's id once
  // and refuses it ever after while still listing the slide, so the delete answers from that list and falls back to position.
  // The error is traced and swallowed: the replacement is already in the deck with the chart on it, so failing over a leftover
  // would trade a tidy deck for no chart at all.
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
  // NOT SETTLED, deliberately: `settledSlideCount` re-reads when the count is BELOW a floor (a late ADD), and a late DELETE leaves
  // it too HIGH. The worst this line can do is label a swap that worked "duplicated", a wrong label on a deck the user can see.
  // The count is the answer even when the delete's sync went unanswered, as such a delete often lands anyway.
  if ((await slideCount().catch(() => undefined)) === before + gained - 1) return "swapped";
  trace("insert", "slide swap left the original behind", { slideId });
  return "duplicated";
}
