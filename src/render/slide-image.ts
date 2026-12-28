/**
 * Rasterising a slide to a picture.
 */
import { trace } from "../core/trace";
import { isLive, loadedValue, queueNullCheck } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { supports } from "./host-support";
import { ppRun, step } from "./host-run";
import { RASTERISE_OP, withTimeout, boundedSync } from "./host-deadline";
import { rasteriseTimeoutMs, READBACK_TIMEOUT_MS } from "./host-timing";
import { isStopRequested } from "./run-stop";

/**
 * The gap before rasterising a slide that was JUST rasterised.
 *
 * Measured: the host answers the first rasterise of a slide and then hangs for the full budget on a second rasterise of
 * the SAME slide issued straight after it. A successful render takes 941ms at the median and 1466ms at worst, so three
 * seconds is twice the slowest that ever came back. A candidate remedy, not a proven cure. Costs one wait per round.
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
 * `Slide.getImageAsBase64` is PowerPointApi **1.8**, and the only way an add-in can see its own output: counting shapes
 * and reading tags says a chart was CONSTRUCTED, not that anything is visible.
 *
 * Undefined rather than throwing on a host that will not do it: the caller reports that as skipped, not failed.
 */
export async function slideImageBase64(
  slideId: string,
  width?: number,
  /**
   * Which rasterise this is, so a stall says where it happened. It is prose for people: code identifies a rasterise by
   * `RASTERISE_OP`, never by matching this string.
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
      await boundedSync(context, "looking the slide up", READBACK_TIMEOUT_MS);
      if (!isLive(slide)) {
        trace("host", "cannot rasterise: the host would not resolve the slide", { slideId });
        return undefined;
      }
      // Rasterise through a FRESH handle, never the one just resolved: resolving a `getItemOrNullObject` proxy makes
      // Office.js rewrite its path to `getItem(id)`, and on the web a freshly-added slide's id does not round-trip
      // through `getItem` (GeneralException at SlideCollection.getItem; measured), the trap `SlideThunk` exists for.
      const img = (
        context.presentation.slides.getItemOrNullObject(slideId) as unknown as {
          getImageAsBase64(options?: { width?: number }): { value: string };
        }
      ).getImageAsBase64(width ? { width } : undefined);
      // Bounded: rasterising a whole slide is the heaviest single call the add-in makes, and an unbounded wait cannot be
      // cancelled. `RASTERISE_OP` identifies a stall without reading `label` (see `StallContext.op`).
      const rasterFrom = Date.now();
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
      // The host took the call, raised nothing and produced nothing: traced, so a skipped verdict has a reason.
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
 * Never a shorter array than it was given: a gap cannot say which slide is missing or why.
 */
export interface SlideShot {
  slideId: string;
  /** Base64 PNG, absent when the host would not produce one. */
  png?: string;
}

/**
 * Ask the host to draw the slides a diagnostic round touched.
 *
 * Bounded three ways, because rasterising is the heaviest call the add-in makes: a cap on how many slides, a width, and
 * `slideImageBase64`'s own deadline per slide. Over the cap, the EXTRA IDS ARE STILL RETURNED, without pictures: a
 * capped run that silently showed twelve of twenty would read as a deck of twelve.
 */
export async function slideShots(
  slideIds: string[],
  opts: { max?: number; width?: number } = {},
): Promise<SlideShot[]> {
  const max = opts.max ?? 12;
  const out: SlideShot[] = [];
  // Three reasons a slide comes back without a picture, counted apart: over our cap and stopped slides were never asked
  // about, and must not read as a host refusal.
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
