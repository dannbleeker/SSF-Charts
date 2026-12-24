/**
 * Rasterising a slide to a picture.
 */
import { trace } from "../core/trace";
import { isLive, loadedValue, queueNullCheck } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { supports } from "./host-support";
import { ppRun, step } from "./host-run";
import { RASTERISE_OP, withTimeout } from "./host-deadline";
import { rasteriseTimeoutMs } from "./host-timing";
import { isStopRequested } from "./run-stop";

/**
 * The gap before rasterising a slide that was JUST rasterised.
 *
 * THE ONE FAULT BEHIND EVERY BLIND VISIBILITY GATE. Across 104 archived rounds
 * the correlation is exact — 40 blind rounds carry a rasterise stall, 64 sighted
 * rounds carry none — and the stall trace says the same thing all 40 times:
 *
 *     WHICH CALL STALLED           WHAT THE HOST LAST ANSWERED
 *      34x rasterising a slide      34x rasterising a slide
 *       6x the visibility CONTROL    6x the visibility BEFORE render
 *
 * (Two rows, one event: the labels only became specific recently.) The stall
 * shape adds `issued immediately after the previous answer`. So the host answers
 * the first rasterise of a slide and then hangs — for the full 20s budget, never
 * returning — on a second rasterise of the SAME slide issued straight after it.
 *
 * A successful render takes 941ms at the median and 1466ms at its worst, so a
 * call still outstanding at 20s is hung, not slow. Three seconds is twice the
 * slowest render that has ever come back.
 *
 * NOT A CURE, A CANDIDATE. Nothing upstream describes this shape — the nearest
 * are office-js#5022 (sync hangs after add-then-read) and #6266 (a Mac/Windows
 * rendering difference) — and the only guidance that exists for the family is
 * to space the calls out. The rounds after this shipped are the test, and the
 * baseline to beat is a 38% blind rate.
 *
 * Costs one wait per round, on the one call this gate cannot do without.
 */
let RASTER_GAP_MS = 3_000;

/** Test-only: a suite cannot spend three real seconds proving a gap exists. */
export function _setRasterGapForTest(ms: number): void {
  RASTER_GAP_MS = ms;
}

/** Leave the rasteriser alone before asking it for the same slide again. */
export function rasterGap(): Promise<void> {
  return RASTER_GAP_MS > 0 ? new Promise((r) => setTimeout(r, RASTER_GAP_MS)) : Promise.resolve();
}

/**
 * A PNG of one slide, as the host itself draws it.
 *
 * `Slide.getImageAsBase64` is PowerPointApi **1.8**. This is the only way an
 * add-in can see its own output: every other check in this file counts shapes
 * and reads tags, which says a chart was CONSTRUCTED and says nothing about
 * whether anything is visible. A chart drawn entirely in white, or off the
 * slide, or with every shape at zero size, passes every structural assertion
 * this project has.
 *
 * Undefined rather than throwing on any host that will not do it — the caller
 * reports that as skipped, which is a different answer from a failure.
 */
export async function slideImageBase64(
  slideId: string,
  width?: number,
  /**
   * WHICH RASTERISE THIS IS, because every stall in the archive used to say the
   * same thing and it was not enough.
   *
   * AND NAMING THEM HAD A COST NOBODY PRICED — read this before adding another
   * label. Two consumers identified a rasterise by testing `/rasteris/i`
   * against this very string, so giving each call site its own name broke both,
   * silently: `chartIsVisible` stopped being able to say WHY it had gone blind,
   * and `poolEveryDraw` began filing draws that followed a visibility render
   * under "anything else" — in the pooled answer to "does a rasterise poison
   * the next draw". Round 113 is the first archived proof of the first one.
   * That is why `RASTERISE_OP` now travels beside the label: prose for people,
   * a token for code. A new label is free; a new consumer matching on prose is
   * not.
   *
   * All 34 rasterise stalls across the first 86 rounds traced `what: "rasterising a slide"`
   * — one generic label for five different call sites. The strong claim that
   * every stall lands on the visibility control (the same slide rendered twice,
   * back to back) is an INFERENCE from ordering, and the trace cannot confirm
   * or refute it. That is the whole diagnosis resting on something no round file
   * can be asked about.
   *
   * A caller that names itself makes the next stall say where it happened.
   */
  label = "rasterising a slide",
): Promise<string | undefined> {
  if (!supports("1.8")) {
    trace("host", "no rasteriser on this host", { slideId, need: "PowerPointApi 1.8" });
    return undefined;
  }
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await context.sync();
      if (!isLive(slide)) {
        trace("host", "cannot rasterise: the host would not resolve the slide", { slideId });
        return undefined;
      }
      // Rasterise through a FRESH handle, never the one just resolved.
      //
      // Resolving a `getItemOrNullObject` proxy is what makes Office.js rewrite
      // its object path to `getItem(id)`, and a freshly-added slide's id does
      // not round-trip through `getItem` on the web — the same trap `SlideThunk`
      // exists for. It cost the last scenario of a real self-test run: the
      // visibility check adds a scratch slide, rasterises it, and PowerPoint on
      // the web answered "GeneralException | errorLocation: SlideCollection.-
      // getItem | statement: var slide = slides.getItem(...); slide.getImageAs-
      // Base64(...)" — the liveness check above having passed a moment earlier
      // on the very same id, through the very same proxy.
      const img = (
        context.presentation.slides.getItemOrNullObject(slideId) as unknown as {
          getImageAsBase64(options?: { width?: number }): { value: string };
        }
      ).getImageAsBase64(width ? { width } : undefined);
      // Bounded, and this is the one that most needed it: rasterising a whole
      // slide is the heaviest single call the add-in makes, it is brand new, and
      // it had no deadline and no stop check. A self-test that wedges here
      // cannot be cancelled and cannot be timed out — which is exactly what a
      // real host did at 1819 seconds.
      // HOW LONG A SUCCESSFUL ONE TAKES, which this archive has never recorded.
      //
      // 35 rasterise STALLS are on record across 86 rounds, every one burning the
      // full 20s budget, and not a single successful duration — so the budget
      // cannot be sized from evidence, only from harm. That is the same position
      // the deck-style timeout was in, and the answer there was to measure first
      // and tune second.
      //
      // It matters because the visibility gate is blind in more than half of all
      // rounds waiting on a call that never answers. Knowing whether a good
      // rasterise costs 200ms or 8s is the difference between "cut the budget"
      // and "leave it alone".
      const rasterFrom = Date.now();
      // `RASTERISE_OP` is what makes a stall here identifiable WITHOUT reading
      // `label`. Every caller names itself now, so the labels are all different
      // and no regex over them is stable. See `StallContext.op`.
      await step(label, () => withTimeout(context.sync(), rasteriseTimeoutMs(), label, RASTERISE_OP));
      const v = loadedValue(() => img.value);
      if (typeof v === "string" && v.length) {
        trace("host", "rasterised a slide", {
          slideId,
          label,
          op: RASTERISE_OP,
          ms: Date.now() - rasterFrom,
          bytes: v.length,
          width,
        });
        return v;
      }
      // Took the call, raised nothing, produced nothing.
      //
      // The quietest of the four ways this returns undefined, and the one that
      // had no line at all. A real run's visibility scenario went straight from
      // "rasterising the empty slide" to "removing the scratch slide" with
      // nothing in between — a skipped verdict whose reason existed nowhere.
      // The round before, the same call at least said `GeneralException`; the
      // fresh handle stopped it throwing without making it work, and traded a
      // loud wrong answer for a silent one. Both are failures; only one can be
      // diagnosed.
      trace("host", "the host took the rasterise and returned nothing", {
        slideId,
        width,
        read: typeof v,
      });
      return undefined;
    });
  } catch (err) {
    trace("host", "rasterising a slide threw", { slideId, error: errorText(err) });
    return undefined;
  }
}

/**
 * One slide's picture, or the reason there isn't one — for every id asked about.
 *
 * Never a shorter array than it was given. A run that comes back with four
 * pictures for six slides leaves the reader guessing which two are missing and
 * why, and "the host has no rasteriser" and "that slide would not resolve" are
 * different findings that a gap in an array cannot tell apart.
 */
export interface SlideShot {
  slideId: string;
  /** Base64 PNG, absent when the host would not produce one. */
  png?: string;
}

/**
 * Ask the host to draw the slides a diagnostic round touched.
 *
 * The point is to stop asking a person to take screenshots. Several real bugs
 * this project has fixed were visible only in a picture — a chart drawn where
 * nothing else could see it, a slide that ended up blank, 41 shapes that became
 * 79 — and every one of them cost a round trip because the run log carried
 * counts and the screenshot lived in a different message.
 *
 * Bounded three ways, because it is the heaviest call the add-in makes and this
 * is a diagnostic, not a feature: a cap on how many slides, a width, and
 * `slideImageBase64`'s own deadline per slide. Over the cap, the EXTRA IDS ARE
 * STILL RETURNED, without pictures and marked — a capped run that silently
 * showed the first twelve of twenty would read as a deck of twelve.
 */
export async function slideShots(
  slideIds: string[],
  opts: { max?: number; width?: number } = {},
): Promise<SlideShot[]> {
  const max = opts.max ?? 12;
  const out: SlideShot[] = [];
  // Three different reasons a slide comes back without a picture, counted
  // apart. They used to share one line — `slides the host would not draw
  // {asked: 22, drew: 12, max: 12}` — which reads as a host refusing ten
  // slides, and every real round said exactly that while the host had refused
  // nothing at all: ten slides were over OUR cap and never asked about. That is
  // the same "never asked looks like answered no" mistake the contract gate
  // used to make, in the message a reader reaches for first.
  let overCap = 0;
  let stopped = 0;
  for (const slideId of slideIds) {
    if (out.length >= max) {
      overCap++;
      out.push({ slideId });
      continue;
    }
    if (isStopRequested()) {
      stopped++;
      out.push({ slideId });
      continue;
    }
    const png = await slideImageBase64(slideId, opts.width ?? 480, "an end-of-round slide shot");
    if (!png) out.push({ slideId });
    else out.push({ slideId, png });
  }
  const drew = out.filter((s) => s.png).length;
  const refused = out.length - drew - overCap - stopped;
  if (refused > 0) trace("host", "slides the host would not draw", { asked: out.length, drew, refused });
  if (overCap > 0 || stopped > 0)
    trace("host", "slides never asked about", { asked: out.length, drew, overCap, stopped, max });
  return out;
}
