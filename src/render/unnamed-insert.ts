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
 * is recorded as untagged (and only when the listing holds at least as many new shapes as the draw created: a
 * short listing can leave out the one shape that carries the config); a listing or a tag read the host would
 * not answer is recorded as unknown,
 * which the pane words as "could not confirm", not as "Done." and not as "cannot re-open".
 */
import { trace } from "../core/trace";
import { CHART_TAG } from "./chart-tags";
import { boundedSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { slideShapeIds } from "./draw-debris";
import { listingWasWhole } from "./listing-whole";
import { loadedValue } from "./office-proxy-read";
import type { InsertOptions } from "./render-types";
import { noteUnnamedInsert } from "./run-state";

/** The most new shapes whose tags are read: a chart is its anchor or its group, found among the first few hundred. */
const MOST_SHAPES_READ = 500;

/** Whether any shape the slide gained since `before` carries the config tag; undefined when it could not be
 * read (the listing, a tag, or the tail of a truncated list); false only when the listing plausibly shows the
 * whole draw (at least `drawn` new shapes) and every one was read as untagged. A listing with no new shape at
 * all, or fewer than the draw made, is undefined: a short listing may simply have left out the shape that
 * carries the config, so the listing is the thing that fell short, not the chart. */
async function newShapesCarryConfig(slideId: string, before: Set<string>, drawn: number): Promise<boolean | undefined> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      const now = await slideShapeIds(context, () => slide);
      if (!now) return undefined;
      // Only shapes PROVEN to be this draw's say anything about its config. A listing taken before the draw that was short hides
      // old shapes, which then look gained: an old user shape has no config ("untagged" over a chart that has it) and an old CHART
      // has one ("carries it" for a chart the host never tagged). Its count rode its own sync; short or unproven is unknown.
      const wholeBefore = listingWasWhole(before);
      if (wholeBefore !== true) return undefined;
      const gained = [...now].filter((id) => !before.has(id));
      // The draw reached its end, so it created shapes. A listing that shows none gained did not list
      // them (an empty or short answer), which says nothing about their tags: unknown, never untagged.
      if (!gained.length || gained.length < drawn) return undefined;
      const fresh = gained.slice(0, MOST_SHAPES_READ);
      const tags = fresh.map((id) => {
        const tag = slide.shapes.getItemOrNullObject(id).tags.getItemOrNullObject(CHART_TAG);
        // Whether the config is THERE, never its text: a tag may hold 32 MiB and up to MOST_SHAPES_READ shapes are asked,
        // so the key alone says what is wanted.
        tag.load("key");
        return tag;
      });
      await boundedSync(context, "looking for the new chart's config");
      // Per tag: false = carries the config, true = carries none, undefined = the host never answered.
      const absent = tags.map((tag) => loadedValue(() => tag.isNullObject));
      if (absent.some((a) => a === false)) return true;
      // "None carries it" needs every new shape read and every tag answered: an unanswered tag or a
      // truncated list leaves the chart's own shape possibly unexamined, which is unknown, not untagged.
      if (absent.some((a) => a === undefined) || gained.length > fresh.length) return undefined;
      // And every shape the slide holds was listed: one the listing left out may be the chart itself. "None carries it" is concluded
      // only from a listing that answered and is PROVEN whole: a count that never answered proves nothing, so it blocks as well.
      if (listingWasWhole(now) !== true) return undefined;
      return false;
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
  /** How many shapes the draw created: what a complete listing of the new shapes holds when they are not grouped. */
  drawn: number;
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
  const carries =
    wouldHaveNeededSettle && slideId && before ? await newShapesCarryConfig(slideId, before, o.drawn) : undefined;
  noteUnnamedInsert(!wouldHaveNeededSettle || carries ? "tagged" : carries === undefined ? "unknown" : "untagged");
}
