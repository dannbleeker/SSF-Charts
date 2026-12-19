/**
 * An ungrouped chart whose list of parts never reached the slide, and what to say about it.
 *
 * An ungrouped chart is its anchor, which carries the config, plus the other shapes it drew, which
 * only the anchor's `POWERCHART_PARTS` tag names. Update deletes what that tag lists, and nothing
 * else: a shape nobody listed could be the user's, so it is never taken. When the tag write is
 * refused the draw's single tag sync takes the parts list with the config (`strictTags`,
 * `refuseTagWrites`), the settle writes the config alone by id, and the chart comes back
 * re-editable and without a list. Its next Update then deleted the anchor, drew a new chart, and
 * left every other old shape beside it: 134 shapes where one chart is 67, and "Done." over it.
 *
 * Two halves, because the list can be recovered at the draw and only reported afterwards:
 *
 *   `keepPartsListed`      at Insert, once the settle has written the config, writes the list by
 *                          id in a context of its own, once more; a host that refuses that too is
 *                          said so (`partsUnlisted`), so the insert's status tells the user that
 *                          an Update will leave the old shapes.
 *   `unlistedOldShapes`    at Update, how many other shapes an ungrouped chart with no list had,
 *                          which the redraw could not name and so left, to be said by the pane.
 */
import { estimateOfficeShapes } from "../core/scene";
import { trace } from "../core/trace";
import { CHART_PARTS_TAG } from "./chart-tags";
import { boundedSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { supports } from "./host-support";
import { loadedValue } from "./office-proxy-read";
import type { EditTarget } from "./render-types";
import { buildStoredScene } from "./scene-limit";
import type { ChartConfig } from "../core/types";

/** Write a chart's parts list by shape id, in a context of its own. True only once the sync committed. */
async function writePartsTag(slideId: string, shapeId: string, partIds: string[]): Promise<boolean> {
  if (!supports("1.3")) return false;
  try {
    return await ppRun(async (context) => {
      context.presentation.slides
        .getItemOrNullObject(slideId)
        .shapes.getItemOrNullObject(shapeId)
        .tags.add(CHART_PARTS_TAG, JSON.stringify(partIds));
      await boundedSync(context, "writing the chart's parts list by shape id");
      return true;
    });
  } catch {
    return false;
  }
}

/**
 * The target of a chart whose config the settle has just written, with its parts list written too.
 *
 * Only for an UNGROUPED chart (`partIds` is only ever present on one): a grouped chart is one
 * shape and has no list to lose. The list is the one the draw built (the target carries it), and
 * a chart whose retry is refused comes back flagged `partsUnlisted`.
 */
export async function keepPartsListed(target: EditTarget): Promise<EditTarget> {
  if (!target.partIds?.length) return target;
  if (await writePartsTag(target.slideId, target.shapeId, target.partIds)) {
    trace("group", "wrote the parts list the drawing context could not", { parts: target.partIds.length });
    return target;
  }
  trace("group", "the parts list could not be written either: an Update of this chart will leave its old shapes", {
    parts: target.partIds.length,
  });
  return { ...target, partsUnlisted: true };
}

/** ShapeType values that are not the anchor of an ungrouped chart: a group is one shape, a picture is a degraded chart. */
const NOT_AN_UNGROUPED_ANCHOR = new Set(["", "group", "image", "picture"]);

/**
 * How many OTHER shapes the chart a redraw just replaced had, when it was ungrouped and carried no
 * parts list, so that only its anchor could be deleted. `undefined` when nothing was left behind
 * or the count cannot be known.
 *
 * Counted from the chart's own stored config (the same scene the engine drew it from), which is an
 * estimate of what is there and not a read of it: nothing on the slide names those shapes.
 */
export function unlistedOldShapes(chart: {
  target: EditTarget;
  old: PowerPoint.Shape;
  config: PowerPoint.Tag | undefined;
}): number | undefined {
  if (chart.target.partIds?.length) return undefined;
  const kind = String(loadedValue(() => (chart.old as unknown as { type?: string }).type) ?? "").toLowerCase();
  if (NOT_AN_UNGROUPED_ANCHOR.has(kind)) return undefined;
  const stored = loadedValue(() => chart.config?.value);
  if (typeof stored !== "string") return undefined;
  try {
    const others = estimateOfficeShapes(buildStoredScene(JSON.parse(stored) as ChartConfig)) - 1;
    return others > 0 ? others : undefined;
  } catch {
    return undefined;
  }
}

/**
 * `keepPartsListed` for every target the settle just made re-editable: the ones that were `no-config`
 * before it and carry no `lost` after. `before` and `after` are in the same order.
 */
export async function keepSettledPartsListed(before: EditTarget[], after: EditTarget[]): Promise<EditTarget[]> {
  const out: EditTarget[] = [];
  for (const [i, t] of after.entries()) {
    out.push(before[i]?.lost === "no-config" && !t.lost ? await keepPartsListed(t) : t);
  }
  return out;
}
