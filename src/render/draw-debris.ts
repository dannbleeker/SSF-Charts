/**
 * Which shapes a failed draw left on the slide, found by what the slide held before it began.
 *
 * A draw reads each batch's ids back on that batch's own sync, and the sweep that takes a failed
 * draw back used those ids alone. A host that commits the shapes and then will not say their ids
 * (`InvalidParam passed to GetItem(id)`, code 5010, on `load("id")`) left the sweep with nothing to
 * name: the first committed batch stayed on the slide and nothing said so, and an Update, which had
 * already deleted the old chart, reported no strays for a slide that held ten.
 *
 * The slide's own listing is the answer the host does give (a collection read is the one thing it
 * honours), so the draw takes one listing of the slide's ids before it starts, and after a failure
 * the shapes the draw added are the ids that are now there and were not then. Only ever ids that
 * were absent before the first shape was queued: a shape that was on the slide already is never in
 * the answer, so a sweep by it cannot take something the user owned.
 */
import { trace } from "../core/trace";
import { boundedSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { loadedItems, loadedValue } from "./office-proxy-read";
import type { SlideThunk } from "./render-types";

/** What a failed draw left behind: the ids to sweep, and the shapes that cannot be named. */
export interface DrawDebris {
  /** Shapes the draw added and that can be taken off by id. */
  ids: string[];
  /**
   * An UPPER BOUND on the shapes the draw may have committed that could be neither named nor ruled
   * out: the draw's own shapes that came back without an id, when the slide's listing is no help.
   */
  unidentified: number;
}

/**
 * Ask for the slide's shape ids on the NEXT sync, without syncing. Returns the collection to read
 * them off once that sync has run, or `undefined` when the load could not even be queued.
 *
 * For a caller that already has a sync to ride (an Update's delete): a redraw's round-trips do not
 * scale with anything, and a listing of its own per chart would make them.
 */
export function queueSlideShapeIds(getSlide: SlideThunk): PowerPoint.ShapeCollection | undefined {
  try {
    const shapes = getSlide().shapes;
    shapes.load("items/id");
    return shapes;
  } catch {
    return undefined;
  }
}

/** The ids a collection queued by `queueSlideShapeIds` holds, or `undefined` when the host did not answer for all. */
export function readSlideShapeIds(shapes: PowerPoint.ShapeCollection | undefined): Set<string> | undefined {
  const items = shapes ? loadedItems(shapes) : undefined;
  const ids = items?.map((s) => loadedValue(() => s.id));
  if (!ids || ids.some((id) => typeof id !== "string" || !id)) return undefined;
  return new Set(ids as string[]);
}

/** The ids on a slide right now, in a sync of their own, or `undefined` when the host would not list them all. */
export async function slideShapeIds(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
): Promise<Set<string> | undefined> {
  const shapes = queueSlideShapeIds(getSlide);
  if (!shapes) return undefined;
  try {
    // BOUNDED, like every sync of a draw: this one precedes the first batch, and a host that never
    // answers must not hang the pane here with nothing to say. A silence is not an answer about the
    // slide, so it too leaves the listing unread and the draw to meet the same host and name its own phase.
    await boundedSync(context, "listing the slide's shapes before drawing");
  } catch {
    // The listing is a convenience taken before the draw: a host that refuses it is a host whose
    // debris will be reported as unidentified, which is the honest answer.
    return undefined;
  }
  return readSlideShapeIds(shapes);
}

/**
 * The ids on the slide now that are not in `before`, read in a context of its own; undefined when unreadable.
 *
 * ONE sync, and no null check first: a slide the host cannot resolve rejects the listing, which is
 * the same answer (nothing could be read) and costs a round-trip less on a path that is already a failure.
 */
async function shapeIdsAddedSince(slideId: string, before: Set<string>): Promise<string[] | undefined> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      const now = await slideShapeIds(context, () => slide);
      return now ? [...now].filter((id) => !before.has(id)) : undefined;
    });
  } catch {
    return undefined;
  }
}

/**
 * What a draw that threw left on its slide.
 *
 * The ids the draw read back are always in the answer. When the slide's listing before the draw is
 * in hand and it can be read again, the shapes it added are too — unless there are more of them
 * than the draw queued, which means somebody else was drawing on the slide and the difference is
 * not this draw's to delete; then only the ids the draw read back are named.
 *
 * `unidentified` is what that leaves unaccounted for: the shapes the draw queued whose ids never
 * came back, when the listing could not tell which of them landed.
 */
export async function identifyDrawDebris(
  slideId: string | undefined,
  before: Set<string> | undefined,
  drawn: PowerPoint.Shape[],
): Promise<DrawDebris> {
  const readable = drawn
    .map((s) => loadedValue(() => s.id))
    .filter((id): id is string => typeof id === "string" && !!id);
  const added = slideId && before ? await shapeIdsAddedSince(slideId, before) : undefined;
  if (added && added.length <= drawn.length) {
    trace("insert", "found the shapes a failed draw added by the slide's own listing", {
      queued: drawn.length,
      readBack: readable.length,
      added: added.length,
    });
    return { ids: [...new Set([...readable, ...added])], unidentified: 0 };
  }
  trace("insert", "could not tell from the slide which shapes a failed draw added", {
    queued: drawn.length,
    readBack: readable.length,
    listed: added?.length ?? "unreadable",
  });
  return { ids: readable, unidentified: Math.max(0, drawn.length - readable.length) };
}
