/**
 * DRAW FIRST, DELETE AFTER: what a redraw needs to know about the slide at each step.
 *
 * The new chart is drawn beside the old one, proven whole by COUNT in a fresh context, grouped and tagged, and only then is the old
 * one taken away and checked gone in a context of its own. Anything failing before that leaves the old chart untouched. (Measured on
 * PowerPoint for the web: deleting first and drawing in the same context lost charts.)
 */
import { trace } from "../core/trace";
import { boundedSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { loadedValue } from "./office-proxy-read";
import { queueSlideShapeCount, queueSlideShapeIds, readSlideShapeIds, shapeCountOf } from "./draw-debris";
import type { SlideThunk } from "./render-types";
import { throwIfStopped, untilStopped } from "./run-stop";

/**
 * HOW LONG THE HOST GETS TO SHOW A DRAW. Measured on PowerPoint for the web: it answered a picture and, 0.1 s later, listed AND counted
 * the slide as it was before it, so a fresh read agreeing with itself on the OLD state is late, not missing. "Short" is only believed
 * after every one of `pauses` (about 10 s in all) has said it; the first read that shows the draw whole ends the wait. `late` is the
 * watch for a copy that appears AFTER a repair redrew (the first attempt landing late: two copies). Mutable only so the tests can
 * shrink the waits.
 */
// Held on `globalThis` so a test that reloads the modules still shrinks the waits of the copy it then loads.
export const settleTiming: { pauses: number[]; late: number[]; none: number[] } = ((
  globalThis as Record<string, unknown>
).__ssfSettleTiming ??= {
  pauses: [0, 500, 1000, 2000, 3000, 4000],
  late: [1000, 2000, 3000],
  // Not one drawn shape listed: measured, a whole draw can show only after `pauses` have given up (about 40 s in all). A partial
  // landing keeps `pauses` alone.
  none: [4000, 4000, 4000, 4000, 4000, 4000, 4000, 4000],
}) as { pauses: number[]; late: number[]; none: number[] };

export const pauseMs = (ms: number): Promise<void> =>
  ms > 0 ? new Promise((r) => setTimeout(r, ms)) : Promise.resolve();

/** What a read of a slide answered: its shape ids (when the listing came back whole) and its shape count. */
export interface SlideFacts {
  ids?: Set<string>;
  count?: number;
  /** The listing and the count agree: the ids are the whole slide. */
  whole: boolean;
}

function factsOf(listing: PowerPoint.ShapeCollection | undefined, count: { value: number } | undefined): SlideFacts {
  const ids = readSlideShapeIds(listing);
  const n = shapeCountOf(count);
  return { ids, count: n, whole: !!ids && n !== undefined && ids.size === n };
}

/** The slide's ids and count, read in the CALLER's context, in a sync of its own. Never throws: a read that fails answers nothing. */
export async function slideFactsHere(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
  what: string,
): Promise<SlideFacts | undefined> {
  try {
    const listing = queueSlideShapeIds(getSlide);
    const count = queueSlideShapeCount(getSlide);
    await boundedSync(context, what);
    return factsOf(listing, count);
  } catch (err) {
    trace("draw", "could not read the slide beside a redraw", { what, error: String((err as Error)?.message ?? err) });
    return undefined;
  }
}

/** The slide's ids and count, read in a FRESH context. Never throws. */
export async function freshSlideFacts(slideId: string): Promise<SlideFacts | undefined> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      const getSlide: SlideThunk = () => slide;
      slide.load("isNullObject");
      const listing = queueSlideShapeIds(getSlide);
      const count = queueSlideShapeCount(getSlide);
      await boundedSync(context, "reading the slide after a draw");
      if (loadedValue(() => slide.isNullObject) === true) return undefined;
      return factsOf(listing, count);
    });
  } catch (err) {
    trace("draw", "the fresh read of the slide beside a redraw failed", {
      error: String((err as Error)?.message ?? err),
    });
    return undefined;
  }
}

/**
 * THE SLIDE AFTER A DELETE, READ PATIENTLY. Measured on PowerPoint for the web: a listing 0.3 s after a delete of 40 shapes still named
 * all 40, and a read minutes later did not. So "still there" is only believed after fresh reads on the draw's schedule
 * (`settleTiming.pauses`) have all said it; the first read that no longer names them ends the wait. What is still listed at the end
 * is asked for once more (`again`) and read once more. A Stop ends the wait at once (`stopped`), and what was still listed then is
 * not known to be there: the callers say it "may" remain.
 *
 * `left` is the ids of `ids` the last read still named, or undefined when no read answered with a listing.
 */
export async function readUntilGone(
  slideId: string,
  ids: readonly string[],
  again?: (left: string[]) => Promise<unknown>,
): Promise<{ facts: SlideFacts | undefined; left: string[] | undefined; stopped: boolean; reads: number }> {
  let facts: SlideFacts | undefined;
  let left: string[] | undefined;
  let reads = 0;
  const read = async () => {
    facts = await freshSlideFacts(slideId);
    reads++;
    left = facts?.ids ? ids.filter((id) => facts!.ids!.has(id)) : undefined;
  };
  // Whether the listing is the WHOLE slide is the caller's to weigh (`facts.whole`): a short listing names none of them too.
  const gone = () => !!left && !left.length;
  for (const ms of settleTiming.pauses) {
    if (
      ms &&
      (await untilStopped(
        pauseMs(ms).then(() => false),
        true,
      ))
    )
      return { facts, left, stopped: true, reads };
    await read();
    if (gone()) return { facts, left, stopped: false, reads };
  }
  if (left?.length && again) {
    trace("draw", "the shapes are still listed after the patient reads — deleting them once more", {
      n: left.length,
      reads,
    });
    await again(left);
    await read();
  }
  return { facts, left, stopped: false, reads };
}

/**
 * `judgeDrawnWhole` over fresh reads, patient: the first read that does not say "missing" is the answer; "missing" is only the answer
 * when every read, seconds apart, said it. Returns the last read with the verdict.
 */
export async function readUntilNotMissing(
  slideId: string,
  before: SlideFacts | undefined,
  drawnIds: (string | undefined)[],
  oldAnchorId?: string,
): Promise<{ after: SlideFacts | undefined; judged: DrawnWhole }> {
  let after: SlideFacts | undefined;
  let judged: DrawnWhole = { verdict: "unknown", missing: 0, landedIds: [] };
  for (const [n, ms] of settleTiming.pauses.entries()) {
    if (ms) throwIfStopped();
    await pauseMs(ms);
    after = await freshSlideFacts(slideId);
    judged = judgeDrawnWhole(before, after, drawnIds, oldAnchorId);
    if (judged.verdict !== "missing") {
      if (n) trace("draw", "the draw showed up late", { reads: n + 1, verdict: judged.verdict });
      break;
    }
    trace("draw", "the slide still looks short of the draw", { read: n + 1, missing: judged.missing });
  }
  // NONE of the draw is listed: keep reading. Any shape listed ends the extra wait (a partial landing is judged on `pauses`).
  if (judged.verdict === "missing" && !judged.landedIds.length) {
    for (const ms of settleTiming.none) {
      throwIfStopped();
      if (
        await untilStopped(
          pauseMs(ms).then(() => false),
          true,
        )
      )
        throwIfStopped();
      after = await freshSlideFacts(slideId);
      judged = judgeDrawnWhole(before, after, drawnIds, oldAnchorId);
      if (judged.verdict !== "missing") {
        trace("draw", "the whole draw showed up late", { afterMs: ms });
        break;
      }
      if (judged.landedIds.length) break;
    }
  }
  return { after, judged };
}

export interface DrawnWhole {
  verdict: "whole" | "missing" | "unknown";
  /** For "missing": how many of the drawn shapes are not on the slide. */
  missing: number;
  /** The drawn shapes the slide does list (by id): what a repair has to remove before it draws again. */
  landedIds: string[];
}

/**
 * Whether everything a draw added is on the slide, judged by COUNT: it must now be `before + drawn.length`. The ids decide only what
 * the count cannot: a short count with a whole listing that holds every drawn id is somebody else's delete (a co-author), not "missing";
 * one that is short and does not hold a drawn id (or holds none to compare) is missing for certain. More shapes than expected is
 * somebody else's add and says nothing. A read that did not answer is "unknown", never "missing".
 */
export function judgeDrawnWhole(
  before: SlideFacts | undefined,
  after: SlideFacts | undefined,
  drawnIds: (string | undefined)[],
  /** The chart being replaced is still on the slide, so a read that does not list it is not the slide (a hollow or empty answer). */
  oldAnchorId?: string,
): DrawnWhole {
  const unknown: DrawnWhole = { verdict: "unknown", missing: 0, landedIds: [] };
  if (!after || after.count === undefined || before?.count === undefined) return unknown;
  if (oldAnchorId && ((before.ids && !before.ids.has(oldAnchorId)) || (after.ids && !after.ids.has(oldAnchorId))))
    return unknown;
  const expected = before.count + drawnIds.length;
  const landedIds = after.ids ? drawnIds.filter((id): id is string => !!id && after.ids!.has(id)) : [];
  if (after.count >= expected) return { verdict: "whole", missing: 0, landedIds };
  if (!after.whole) return { ...unknown, landedIds };
  const everyIdListed = drawnIds.length > 0 && drawnIds.every((id) => !!id && after.ids!.has(id));
  if (everyIdListed) return { ...unknown, landedIds };
  return { verdict: "missing", missing: expected - after.count, landedIds };
}
