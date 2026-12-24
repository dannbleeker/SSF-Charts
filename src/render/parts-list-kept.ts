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
 *   `shapesKeptOnTheSlide` at Update, how many of the shapes a chart's list DID name were left after the
 *                          redraw all the same: the update deletes a listed part only on proof that it is the
 *                          chart's own (owner tag, engine name), and a read that came back short or hollow
 *                          (`hollowNameReads`, `readsMissingFirst`) withholds that proof, so the part stays,
 *                          which is safe and was said by nothing: "Done." over 133 shapes for a 67-shape chart.
 *                          Counted from the slide's own listing taken with the delete, on the ids the list
 *                          named when the chart was asked about, less what was deleted and what provably
 *                          belongs to another chart. Returned as `leftKept`; the pane's `leftBehind` sentence says it.
 *
 * THE COUNT IS BUILT FROM A TAG, so it is bounded. The anchor's config is deck content: a hostile one
 * asked for 145,676 shapes (past `MAX_PART_IDS`) and cost 1.1 s of CPU for a number nothing on the slide
 * backed. A config whose grid estimates past `LEFT_BEHIND_ESTIMATE_LIMIT` nodes is not built, and one that
 * builds past `MAX_PART_IDS` is not believed: either way the answer is "unknown", which the pane says as
 * "the old chart's other shapes could not be counted, and some may still be on the slide — check the slide" with no number.
 */
import { priorConfigOf } from "./prior-config";
import { estimateNodeCount, paddedGridCells } from "../core/node-estimate";
import { estimateOfficeShapes } from "../core/scene";
import { trace } from "../core/trace";
import { CHART_DRAW_TAG, CHART_PARTS_TAG, drawNonceOf, MAX_PART_IDS } from "./chart-tags";
import { boundedSync, isTimeout } from "./host-deadline";
import { ppRun } from "./host-run";
import { supports } from "./host-support";
import { loadedValue } from "./office-proxy-read";
import type { EditTarget } from "./render-types";
import { buildStoredScene, SceneTooLargeError } from "./scene-limit";
import type { ChartConfig } from "../core/types";

/**
 * Write a chart's parts list by shape id, in a context of its own. True only once the sync committed; "unanswered" when the sync
 * timed out (the host never answered, and a timed-out write may have landed); false when the host refused it or took no write.
 */
async function writePartsTag(
  slideId: string,
  shapeId: string,
  partIds: string[] | undefined,
  also: [string, string][] = [],
): Promise<boolean | "unanswered"> {
  if (!supports("1.3")) return false;
  try {
    return await ppRun(async (context) => {
      const tags = context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId).tags;
      if (partIds) tags.add(CHART_PARTS_TAG, JSON.stringify(partIds));
      for (const [key, value] of also) tags.add(key, value);
      await boundedSync(context, "writing the chart's parts list by shape id");
      return true;
    });
  } catch (err) {
    return isTimeout(err) ? "unanswered" : false;
  }
}

/**
 * The target of a chart whose config the settle has just written, with its parts list written too.
 *
 * Only for an UNGROUPED chart (`partIds` is only ever present on one): a grouped chart is one
 * shape and has no list to lose. The list is the one the draw built (the target carries it), and
 * a chart whose retry is refused comes back flagged `partsUnlisted`. `also` rides the same sync: the other tags the refused sync
 * carried (an update's origin and scene), whose loss is not said (it costs a drag's tracking and a diff, never a delete).
 */
export async function keepPartsListed(target: EditTarget, also: [string, string][] = []): Promise<EditTarget> {
  if (!target.partIds?.length) {
    if (also.length) await writePartsTag(target.slideId, target.shapeId, undefined, also);
    return target;
  }
  return partsListOutcome(target, await writePartsTag(target.slideId, target.shapeId, target.partIds, also));
}

/** `keepPartsListed`'s answer for a list whose write ended as `wrote`. */
function partsListOutcome(target: EditTarget, wrote: boolean | "unanswered"): EditTarget {
  if (wrote === true) {
    trace("group", "wrote the parts list the drawing context could not", { parts: target.partIds?.length });
    return target;
  }
  // The host never answered: the list may be there, so neither "listed" nor "would not save" is known. Said as a "may".
  if (wrote === "unanswered") {
    trace(
      "group",
      "the parts list write was not answered: it may have landed, and an Update may leave the old shapes",
      {
        parts: target.partIds?.length,
      },
    );
    return { ...target, partsUnlistedUnknown: true };
  }
  trace("group", "the parts list could not be written either: an Update of this chart will leave its old shapes", {
    parts: target.partIds?.length,
  });
  return { ...target, partsUnlisted: true };
}

/**
 * `keepPartsListed` for several charts, written in ONE sync: a host that went silent costs one deadline however many charts there are
 * (6 charts, one after another, waited out 13). A sync the host REFUSES is judged per chart, each alone, as before; once one of those
 * is not answered either, the rest are not asked (the host is silent), and are said "unanswered".
 */
export async function keepPartsListedAll(
  writes: { target: EditTarget; also: [string, string][] }[],
): Promise<EditTarget[]> {
  const items = writes.map(({ target, also }) => ({
    slideId: target.slideId,
    shapeId: target.shapeId,
    partIds: target.partIds?.length ? target.partIds : undefined,
    also,
  }));
  const wrote: (boolean | "unanswered")[] = items.map(() => true);
  const live = items.map((_, i) => i).filter((i) => items[i].partIds || items[i].also.length);
  if (live.length && !supports("1.3")) live.forEach((i) => (wrote[i] = false));
  else if (live.length) {
    try {
      await ppRun(async (context) => {
        for (const i of live) {
          const { slideId, shapeId, partIds, also } = items[i];
          const tags = context.presentation.slides
            .getItemOrNullObject(slideId)
            .shapes.getItemOrNullObject(shapeId).tags;
          if (partIds) tags.add(CHART_PARTS_TAG, JSON.stringify(partIds));
          for (const [key, value] of also) tags.add(key, value);
        }
        await boundedSync(context, "writing the charts' parts lists by shape id");
      });
    } catch (err) {
      const silent = isTimeout(err);
      for (const i of live) {
        const { slideId, shapeId, partIds, also } = items[i];
        wrote[i] =
          silent || wrote.includes("unanswered") ? "unanswered" : await writePartsTag(slideId, shapeId, partIds, also);
      }
    }
  }
  return writes.map(({ target }, i) => (target.partIds?.length ? partsListOutcome(target, wrote[i]) : target));
}

/**
 * The draw nonce each anchor holds now, by index, read in one sync: a string, `null` when the host answered that there is none, and
 * `undefined` when it did not answer (so also for every chart when the sync did not).
 */
export async function readDrawNonces(
  anchors: { slideId: string; shapeId: string }[],
): Promise<(string | null | undefined)[]> {
  if (!anchors.length || !supports("1.3")) return anchors.map(() => undefined);
  try {
    return await ppRun(async (context) => {
      const tags = anchors.map(({ slideId, shapeId }) => {
        const tag = context.presentation.slides
          .getItemOrNullObject(slideId)
          .shapes.getItemOrNullObject(shapeId)
          .tags.getItemOrNullObject(CHART_DRAW_TAG);
        tag.load("value");
        return tag;
      });
      await boundedSync(context, "reading the charts' draw nonces by shape id");
      return tags.map((tag) => drawNonceOf(tag));
    });
  } catch {
    return anchors.map(() => undefined);
  }
}

/**
 * The most nodes the config of an unlisted chart may be estimated at (core's `estimateNodeCount`, an upper
 * bound 2 to 12 times the drawn count) before the count of what was left is not built from it.
 */
export const LEFT_BEHIND_ESTIMATE_LIMIT = 40_000;

/** What `unlistedOldShapes` says when it cannot give a number it would stand behind. */
export const LEFT_BEHIND_UNKNOWN = "unknown";

/**
 * ShapeType values that are not the anchor of an ungrouped chart: a group is one shape, a picture is a degraded chart.
 * A picture-MODE chart is not in this set: it is a rectangle with an image fill, so its type says "geometricShape".
 * It is told by the shape's own fill type (`PICTURE_FILL`) and by nothing else: when that
 * read was not answered the answer is "unknown".
 */
const NOT_AN_UNGROUPED_ANCHOR = new Set(["", "group", "image", "picture"]);

/** `Shape.fill.type` (lower-cased) of a shape that took `fill.setImage`: the chart is one raster rectangle. */
const PICTURE_FILL = "pictureandtexture";

/**
 * Whether the shape a chart is anchored on is its picture: a rectangle that took `fill.setImage` (or a host's image
 * shape), told by the same fill type `unlistedOldShapes` asks. A shape whose TYPE says it is one (an image) or a group (native
 * shapes) is told by that alone, whatever its fill read says. `undefined` when the host did not answer, which is not
 * "native" and not "picture": the caller says what it could not tell (Explode refuses and asks for a retry). A shape that
 * is gone answers `undefined` too.
 */
export async function anchorIsPicture(slideId: string, shapeId: string): Promise<boolean | undefined> {
  if (!supports("1.3")) return undefined;
  try {
    return await ppRun(async (context) => {
      const shape = context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId);
      shape.load("type");
      shape.fill.load("type");
      await boundedSync(context, "reading whether a chart's anchor is a picture");
      const kind = String(loadedValue(() => shape.type) ?? "").toLowerCase();
      if (kind === "image" || kind === "picture") return true;
      if (kind === "group") return false;
      const fill = loadedValue(() => String(shape.fill.type));
      return fill === undefined ? undefined : fill.toLowerCase() === PICTURE_FILL;
    });
  } catch {
    return undefined;
  }
}

/**
 * The shapes of the OLD chart no delete took and no list names: the loose shapes a subset group left beside it.
 * Zero for a chart that was never grouped (`looseUngrouped`): its shapes are on its parts list, and the list is
 * what the delete worked from, so counting them again said "23 shapes were left" over a slide that held none.
 */
export function unlistedLoose(target: EditTarget): number {
  return target.looseUngrouped ? 0 : (target.looseShapes ?? 0);
}

/**
 * How many OTHER shapes the chart a redraw just replaced had, when it was ungrouped and carried no
 * parts list, so that only its anchor could be deleted. `undefined` when nothing was left behind
 * or there is nothing to say. `"unknown"` when shapes were left and the count would cost too much to
 * build from the tag or cannot be believed (see the header).
 *
 * Counted from the chart's own stored config (the same scene the engine drew it from), which is an
 * estimate of what is there and not a read of it: nothing on the slide names those shapes.
 *
 * Whether the chart is ONE shape is asked of the shape, not the config: the web host's density guard inserts a
 * picture and leaves `render` unset, and a `render: "image"` chart whose rasterising failed is native shapes. The
 * anchor's `fill.type` (loaded in the sync that resolved it) says; when that was not answered the stored flag cannot
 * stand in (wrong both ways) and a chart that would have other shapes is `"unknown"`. A config tag the host never
 * answered (an anchor recovered from the slide's collection, which lists no tags) is `"unknown"` too, never
 * `undefined`: only a config the host ANSWERED as absent is "nothing to say".
 *
 * The recovered anchor's config and fill are not re-read to get a number: `reReadRefusedShapes` hands back the
 * collection's shape with the ORIGINAL tag proxies on purpose (see `withTrueAnchor`), and a second sync there is a
 * change to the most sensitive path in the update.
 */
export function unlistedOldShapes(chart: {
  target: EditTarget;
  old: PowerPoint.Shape;
  config: PowerPoint.Tag | undefined;
}): number | typeof LEFT_BEHIND_UNKNOWN | undefined {
  if (chart.target.partIds?.length) return undefined;
  const kind = String(loadedValue(() => (chart.old as unknown as { type?: string }).type) ?? "").toLowerCase();
  if (NOT_AN_UNGROUPED_ANCHOR.has(kind)) return undefined;
  // A picture is ONE shape: whatever the config says or was never asked, there is nothing else of it to have been left.
  const anchorFill = loadedValue(() => String((chart.old as unknown as { fill: { type: unknown } }).fill.type));
  if (anchorFill?.toLowerCase() === PICTURE_FILL) return undefined;
  const read = loadedValue(() => chart.config?.value);
  // The config the scan or selection read when it made this target stands in for a tag the re-resolve never loaded.
  const stored = typeof read === "string" ? read : priorConfigOf(chart.target);
  if (typeof stored !== "string") {
    // A config tag the host ANSWERED as absent is a chart with nothing to count. One it never answered (a by-id
    // resolve that was refused and re-read from the slide's collection, which lists a shape without its tags) is not:
    // the chart is a known non-group anchor with no list, and whether other shapes stay cannot be told. "Nothing to
    // say" would claim that none do, over 23 shapes on the slide.
    return loadedValue(() => chart.config?.isNullObject) === true ? undefined : LEFT_BEHIND_UNKNOWN;
  }
  try {
    const config = JSON.parse(stored) as ChartConfig;
    // A picture chart is ONE shape: there is nothing else of it to have been left.
    const fill = loadedValue(() => String((chart.old as unknown as { fill: { type: unknown } }).fill.type));
    if (fill?.toLowerCase() === PICTURE_FILL) return undefined;
    // Tighter than the build's own bound: this number is a courtesy, and a tag can ask it for a million nodes.
    if (!(estimateNodeCount(config) <= LEFT_BEHIND_ESTIMATE_LIMIT)) return LEFT_BEHIND_UNKNOWN;
    // The estimate prices a sparse grid by its filled cells, but the build pads every series to the category count:
    // 2,000 blank categories x 256 series with one value is ~28,000 nodes and half a million cells of work.
    if (paddedGridCells(config) > LEFT_BEHIND_ESTIMATE_LIMIT) return LEFT_BEHIND_UNKNOWN;
    const others = estimateOfficeShapes(buildStoredScene(config)) - 1;
    if (others > MAX_PART_IDS) return LEFT_BEHIND_UNKNOWN;
    if (!(others > 0)) return undefined;
    // The stored `render` flag cannot decide what the fill did not say: the web density guard inserts a picture and
    // leaves it unset (23 shapes claimed over a slide holding one), and `render: "image"` is also what a chart whose
    // rasterising failed says over native shapes (nothing claimed over 23 that stay). Nor can a size: a native
    // chart's node 0 can span the scene. So the honest answer is that the count cannot be given.
    return fill === undefined ? LEFT_BEHIND_UNKNOWN : others;
  } catch (err) {
    return err instanceof SceneTooLargeError ? LEFT_BEHIND_UNKNOWN : undefined;
  }
}

/**
 * How many of the shapes a chart's parts list named an update LEFT on the slide, though it redrew the chart.
 *
 * `listedAfter` is which of `listedIds` the slide's own listing (queued with the delete) shows; when that listing
 * was not answered, `fallback` (the listed ids that were on the slide when the chart was resolved) stands in, which is
 * an upper bound. Never counted: what the update deleted (`deletedIds`; a delete the host ignored is
 * `oldNotRemoved`'s) and what provably belongs to another chart (`another`). Nothing is deleted on account of it.
 */
export function shapesKeptOnTheSlide(
  listedAfter: string[] | undefined,
  o: { fallback: string[]; deletedIds: string[]; another: ReadonlySet<string> },
): number {
  const gone = new Set(o.deletedIds);
  return new Set((listedAfter ?? o.fallback).filter((id) => !gone.has(id) && !o.another.has(id))).size;
}

/**
 * Whether the parts list a chart carries is not its own: it names shapes, and every one of them provably belongs to another
 * chart (`another`, from `partsNamedByAnotherChart`). That is a Ctrl+D copy of an ungrouped chart, whose list is the
 * original's verbatim and names the original's shapes. The copy's OWN other shapes are on no list, so no delete takes them and
 * nothing counts them: `shapesKeptOnTheSlide` drops what is another chart's, and an estimate would claim a number nothing on
 * the slide backs. What can be said is that some may still be there ("unknown"). Nothing is deleted on account of it: they
 * could be the user's.
 */
export function listIsAnothers(partIds: readonly string[] | undefined, another: ReadonlySet<string>): boolean {
  return !!partIds?.length && partIds.every((id) => another.has(id));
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
