import { deleteShapesById, isStopped, type UpdateWreckage } from "../render/powerpoint";
import { t } from "./i18n";

/**
 * What the pane says about a redraw that failed AFTER it had deleted the chart.
 *
 * The pane prints a failure as "Failed: {error}", so these sentences are added to the error's own
 * message, the way the render layer's `sweepFailedDraw` adds "The partly drawn chart remains on the slide"
 * to a failed Insert. Update and Explode used to sweep quietly (a `console.warn`) and print only the host's
 * words, over a slide that still held the debris, or no chart at all.
 */
export function addToError(err: unknown, sentence: string): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    e.message = `${String(e.message ?? "")} ${sentence}`.trim();
  } catch {
    /* a frozen error: the console line is all that says so */
  }
}

/** Take the shapes a failed redraw left off the slide, and say so on `err` when some stay. */
export async function sweepWreckage(err: unknown, w: UpdateWreckage): Promise<void> {
  const swept = w.strayIds.length ? await deleteShapesById(w.slideId, w.strayIds) : 0;
  if (w.strayIds.length)
    console.warn(`SSF Charts: swept ${swept} of ${w.strayIds.length} shapes left by the stalled redraw`);
  if (swept < w.strayIds.length)
    addToError(
      err,
      t("The partly drawn chart remains on the slide ({n} of its shapes could not be removed).", {
        n: w.strayIds.length - swept,
      }),
    );
  // Shapes the host committed and would not name: not swept, and said so rather than left silent.
  if (w.unidentified)
    addToError(
      err,
      t(
        "Up to {n} shapes from the failed draw remain on the slide (they could not be identified, so they were not removed).",
        { n: w.unidentified },
      ),
    );
}

/** The chart is gone from the slide and was not drawn again: `err` says so, and that Undo brings it back. A Stop words its own. */
export function sayChartRemoved(err: unknown): void {
  if (isStopped(err)) return;
  addToError(err, t("The chart was removed and not redrawn. Undo (Ctrl+Z) restores it."));
}
