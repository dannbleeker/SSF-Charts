/**
 * Whether a slide still holds loose shapes of a chart that itself could not be found.
 *
 * A person who ungroups a chart in PowerPoint removes the group, and the group is where the settings live (`POWERCHART_CONFIG`), so an
 * Update finds nothing by the remembered id. The shapes the group held stay where they were, and "insert it again" then draws a second
 * chart beside them. This is asked only after an update answered "gone", in a context of its own, and never throws: a read the host
 * does not answer is false, which leaves the plain sentence.
 *
 * WHAT COUNTS. A shape with a name only the engine gives (`drawnByEngine`), no settings of its own (that is a whole chart) and no other
 * chart's owner. The members of a group never held an owner tag, so nothing proves WHICH chart they were: not their place, for the
 * chart may have been moved or resized since the pane last read it. The note therefore says "if you ungrouped it", and gives no number.
 */
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync } from "./host-deadline";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { CHART_OWNER_TAG, CHART_TAG } from "./chart-tags";
import { drawnByEngine } from "./part-evidence";
import { ownerValue } from "./owner-tags";

/** The fewest shapes said to be a chart's: one engine-named shape could be anything. */
const LEAST_PIECES = 2;
/** The most shapes whose tags are read. */
const MOST_ASKED = 2000;

export async function chartPiecesLeft(chart: { slideId: string; shapeId: string; nonce?: string }): Promise<boolean> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(chart.slideId);
      slide.load("id");
      slide.shapes.load("items/id,items/name,items/type");
      await boundedSync(context, "looking for the pieces of a chart that is gone");
      const items = loadedValue(() => slide.shapes.items);
      if (loadedValue(() => slide.isNullObject) !== false || !Array.isArray(items)) return false;
      const asked = items.filter(drawnByEngine).slice(0, MOST_ASKED);
      if (asked.length < LEAST_PIECES) return false;
      const tags = asked.map((s) => {
        const owner = s.tags.getItemOrNullObject(CHART_OWNER_TAG);
        owner.load("value");
        const settings = s.tags.getItemOrNullObject(CHART_TAG);
        settings.load("key");
        return { owner, settings };
      });
      await boundedSync(context, "reading whose pieces they are");
      const ours = chart.nonce ? ownerValue(chart.shapeId, chart.nonce) : undefined;
      const pieces = tags.filter(
        ({ owner, settings }) =>
          loadedValue(() => settings.isNullObject) === true &&
          (loadedValue(() => owner.isNullObject) === true ||
            (ours !== undefined && loadedValue(() => owner.value) === ours)),
      );
      return pieces.length >= LEAST_PIECES;
    });
  } catch (err) {
    trace("update", "looking for the pieces of a chart that is gone failed", { error: errorText(err) });
    return false;
  }
}
