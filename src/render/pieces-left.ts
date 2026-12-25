/**
 * Whether a slide still holds loose shapes of a chart that itself could not be found.
 *
 * A person who ungroups a chart in PowerPoint removes the group, and the group is where the settings live (`POWERCHART_CONFIG`), so an
 * Update finds nothing by the remembered id. The shapes the group held stay where they were, and "insert it again" then draws a second
 * chart beside them. This is asked only after an update answered "gone", in a context of its own, and never throws: a read the host
 * does not answer is false, which leaves the plain sentence.
 *
 * WHAT COUNTS. A shape with a name only the engine gives (`drawnByEngine`), no settings of its own (that is a whole chart) and no other
 * chart's owner, that no other chart's parts list names and that is not part of an agenda slide. The members of a group never held an owner tag, so nothing proves WHICH chart they were: not their place, for the
 * chart may have been moved or resized since the pane last read it. The note therefore says "if you ungrouped it", and gives no number.
 */
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync } from "./host-deadline";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { CHART_OWNER_TAG, CHART_PARTS_TAG, CHART_TAG, partIdsOf } from "./chart-tags";
import { drawnByEngine } from "./part-evidence";
import { ownerValue } from "./owner-tags";

/** The fewest shapes said to be a chart's: one engine-named shape could be anything. */
const LEAST_PIECES = 2;
/** The agenda slides this add-in builds hold untagged shapes the engine-name test accepts; they are never a chart's. */
const AGENDA_NAME = /^agenda-(?:title|rule|(?:item|num|hl)-\d+)$/;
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
      const all = items.slice(0, MOST_ASKED).map((shape) => {
        const settings = shape.tags.getItemOrNullObject(CHART_TAG);
        settings.load("key");
        const engine = drawnByEngine(shape) && !AGENDA_NAME.test(loadedValue(() => shape.name) ?? "");
        const owner = engine ? shape.tags.getItemOrNullObject(CHART_OWNER_TAG) : undefined;
        owner?.load("value");
        return { shape, settings, owner };
      });
      if (all.filter((a) => a.owner).length < LEAST_PIECES) return false;
      await boundedSync(context, "reading whose pieces they are");
      // Any chart's parts list names its own shapes (key first, then the lists of the anchors only: they may be large).
      const lists = all
        .filter(({ settings }) => loadedValue(() => settings.isNullObject) === false)
        .map(({ shape }) => {
          const parts = shape.tags.getItemOrNullObject(CHART_PARTS_TAG);
          parts.load("value");
          return parts;
        });
      if (lists.length) await boundedSync(context, "reading which shapes other charts list");
      const listed = new Set(lists.flatMap((parts) => partIdsOf(parts) ?? []));
      const ours = chart.nonce ? ownerValue(chart.shapeId, chart.nonce) : undefined;
      const pieces = all.filter(
        ({ shape, settings, owner }) =>
          owner &&
          !listed.has(loadedValue(() => shape.id) ?? "") &&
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
