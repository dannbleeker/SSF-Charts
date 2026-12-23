import { isStopped, untouchedOf, wreckageOf, type EditTarget, type UpdateWreckage } from "../render/powerpoint";
import { t } from "./i18n";

/**
 * What Same scale learns about the charts whose redraw failed, collected by the renderer's `onFailed` callback.
 *
 * A redraw that fails BEFORE the old chart is touched (the new chart is drawn beside it first, `render/draw-first.ts`) leaves the chart
 * as it was: it is named as unchanged and never counted as empty. A redraw that failed after the old chart's delete carries wreckage,
 * as it always did.
 */
export interface RedrawFailures {
  /** Charts the host would not redraw, by title. */
  stalled: string[];
  /** The wreckage of each stalled redraw that destroyed something, in step with its chart. */
  stalledWreck: (UpdateWreckage | undefined)[];
  /** The wreckage of the redraws the USER stopped: a Stopped chart whose delete had landed is as empty as a stalled one. */
  stoppedWreck: UpdateWreckage[];
  /** The wreckage that names shapes to sweep (or says some could not be named). */
  wreckage: UpdateWreckage[];
  /** Charts whose redraw failed with their old chart untouched, by title. */
  unchanged: string[];
  /** The most shapes the failed draws of those charts may have left on their slides. */
  remaining: number;
  /** Charts whose old shapes were deleted and whose redraw then failed. */
  destroyed: EditTarget[];
  /** The Stop that cut a redraw short, if one did: `guard` says what it cost. */
  stoppedRedraw: unknown;
  onFailed: (item: { scene: { title?: string }; target: EditTarget }, err: unknown) => void;
}

export function collectRedrawFailures(): RedrawFailures {
  const f: RedrawFailures = {
    stalled: [],
    stalledWreck: [],
    stoppedWreck: [],
    wreckage: [],
    unchanged: [],
    remaining: 0,
    destroyed: [],
    stoppedRedraw: undefined,
    onFailed: (item, err) => {
      const w = wreckageOf(err);
      const untouched = untouchedOf(err);
      if (w) f.destroyed.push(item.target);
      if (w?.strayIds.length || w?.unidentified) f.wreckage.push(w);
      // A chart the USER stopped is not a chart the host refused. Its debris is still swept, but naming it in "PowerPoint would not
      // redraw…" would blame the host for the user's own decision.
      if (isStopped(err)) {
        if (w || untouched) {
          f.stoppedRedraw ??= err;
          if (w) f.stoppedWreck.push(w);
        }
        return;
      }
      const title = item.scene.title || "an untitled chart";
      f.stalled.push(title);
      if (untouched) {
        f.unchanged.push(title);
        f.remaining += untouched.mayRemain;
      } else f.stalledWreck.push(w);
    },
  };
  return f;
}

/** The sentences for the charts that were left as they were, and for what their failed draws may have left on the slides. */
export function unchangedSentences(f: RedrawFailures): string[] {
  const out: string[] = [];
  if (f.unchanged.length)
    out.push(
      t("{n} chart(s) were not rescaled and are unchanged: {which}.", {
        n: f.unchanged.length,
        which: f.unchanged.join(", "),
      }),
    );
  if (f.remaining === 1)
    out.push(
      t("Up to 1 shape from the failed draw may remain on the slide (PowerPoint did not confirm it was removed)."),
    );
  else if (f.remaining > 1)
    out.push(
      t(
        "Up to {n} shapes from the failed draw may remain on the slide (PowerPoint did not confirm they were removed).",
        { n: f.remaining },
      ),
    );
  return out;
}
