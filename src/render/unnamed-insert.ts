/**
 * What to say about a chart an Insert drew and could not name.
 *
 * `insertSceneIntoSlide` answers `null` when no id came back for the new shape. The chart is on the
 * slide all the same, and the pane printed "Done." in green over it whether or not it carried its
 * config: a host that refuses the position read AND the tag write leaves a chart that is not an SSF
 * chart, and with no id there is nothing for the settle to write the tag onto. `tagged` cannot say
 * which, because the config can land on a later sync than the one it was queued in.
 *
 * So the slide is asked: the shapes it holds now that it did not hold before the draw (the listing
 * `draw-debris.ts` takes), and whether any of them carries the config tag. Only a clear "none does"
 * is recorded as untagged; a listing or a tag read the host would not answer is recorded as unknown,
 * which the pane words as "could not confirm", not as "Done." and not as "cannot re-open".
 */
import { trace } from "../core/trace";
import { CHART_TAG } from "./chart-tags";
import { boundedSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { slideShapeIds } from "./draw-debris";
import { loadedValue } from "./office-proxy-read";
import type { InsertOptions } from "./render-types";
import { noteUnnamedInsert } from "./run-state";

/** The most new shapes whose tags are read: a chart is its anchor or its group, found among the first few hundred. */
const MOST_SHAPES_READ = 500;

/** Whether any shape the slide gained since `before` carries the config tag; undefined when it could not be read. */
async function newShapesCarryConfig(slideId: string, before: Set<string>): Promise<boolean | undefined> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      const now = await slideShapeIds(context, () => slide);
      if (!now) return undefined;
      const fresh = [...now].filter((id) => !before.has(id)).slice(0, MOST_SHAPES_READ);
      const tags = fresh.map((id) => {
        const tag = slide.shapes.getItemOrNullObject(id).tags.getItemOrNullObject(CHART_TAG);
        tag.load("value");
        return tag;
      });
      await boundedSync(context, "looking for the new chart's config");
      return tags.some((tag) => loadedValue(() => tag.isNullObject) === false);
    });
  } catch {
    return undefined;
  }
}

/**
 * Trace why an Insert has no target, and record whether the chart it drew is one the pane can never
 * re-open (see `takeUnnamedUntaggedInsert`).
 */
export async function explainUnnamedInsert(o: {
  /** What the draw named, when it named anything. */
  target: { id: string } | undefined;
  /** The slide's own id as the host read it back, or whatever that was when it was not a string. */
  slideId: unknown;
  tagged: boolean | undefined;
  opts: InsertOptions;
  before: Set<string> | undefined;
}): Promise<void> {
  const { before, opts } = o;
  const slideId = typeof o.slideId === "string" ? o.slideId : opts.slideId;
  const wouldHaveNeededSettle = !o.tagged && !!opts.tagData;
  trace("insert", "not queueing a settle: the chart cannot be named and placed", {
    haveTarget: !!o.target,
    haveSlideId: typeof o.slideId === "string",
    shapeId: o.target?.id,
    wouldHaveNeededSettle,
  });
  const carries = wouldHaveNeededSettle && slideId && before ? await newShapesCarryConfig(slideId, before) : undefined;
  noteUnnamedInsert(!wouldHaveNeededSettle || carries ? "tagged" : carries === undefined ? "unknown" : "untagged");
}
