/**
 * An ungrouped chart whose list of parts never reached the slide, and what to say about it.
 *
 * An ungrouped chart is its anchor (which carries the config) plus the other shapes it drew, which only the anchor's
 * `POWERCHART_PARTS` tag names. Update deletes what that tag lists and nothing else: a shape nobody listed could be the
 * user's. When the tag write is refused the settle writes the config alone, so the chart comes back re-editable without a
 * list, and its next Update would delete the anchor and leave every other old shape beside the new chart.
 *
 *   `keepPartsListed`      at Insert, once the settle has written the config, writes the list by id in a context of its
 *                          own; a host that refuses that too is said so (`partsUnlisted`).
 *   `unlistedOldShapes`    at Update, how many other shapes an ungrouped chart with no list had, which the redraw could
 *                          not name and so left.
 *   `shapesKeptOnTheSlide` at Update, how many of the shapes the list did name were left all the same: a listed part is
 *                          deleted only on proof that it is the chart's own (owner tag, engine name), and a short or
 *                          hollow read (`hollowNameReads`, `readsMissingFirst`) withholds that proof. Returned as `leftKept`.
 *
 * The count is built from a tag, so it is bounded: the anchor's config is deck content (a hostile one asked for 145,676
 * shapes). A config whose grid estimates past `LEFT_BEHIND_ESTIMATE_LIMIT` nodes is not built, and one that builds past
 * `MAX_PART_IDS` is not believed: either way the answer is "unknown", said by the pane with no number.
 */
import { priorConfigOf } from "./prior-config";
import { plainParts } from "../core/config-parts";
import { sceneFingerprint } from "../core/scene-diff";
import { estimateNodeCount, paddedGridCells } from "../core/node-estimate";
import { estimateOfficeShapes } from "../core/scene";
import { trace } from "../core/trace";
import { CHART_DRAW_TAG, CHART_PARTS_TAG, configTagValue, drawNonceOf, MAX_PART_IDS } from "./chart-tags";
import { boundedSync, isTimeout } from "./host-deadline";
import { ppRun } from "./host-run";
import { supports } from "./host-support";
import { loadedValue, tagValue } from "./office-proxy-read";
import type { EditTarget } from "./render-types";
import { buildStoredScene, SceneTooLargeError } from "./scene-limit";
import type { ChartConfig } from "../core/types";
import type { Scene } from "../core/scene";

/**
 * Write a chart's parts list by shape id, in a context of its own. True only once the sync committed; "unanswered" when the sync
 * timed out (a timed-out write may have landed); false when the host refused it or took no write.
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
 * The target of a chart whose config the settle has just written, with its parts list written too. Only for an ungrouped chart
 * (`partIds` is only ever present on one). A chart whose retry is refused comes back flagged `partsUnlisted`. `also` rides the
 * same sync: the other tags the refused sync carried (an update's origin and scene), whose loss is not said (it costs a drag's
 * tracking and a diff, never a delete).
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
  // The host never answered: the list may be there, so this is said as a "may".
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
 * `keepPartsListed` for several charts, written in one sync: a host that went silent costs one deadline however many charts there
 * are. A sync the host refuses is judged per chart, each alone; once one of
 * those is not answered either, the rest are not asked and are said "unanswered".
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
 * `undefined` when it did not answer (every chart, when the sync did not).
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
 * ShapeType values that are not the anchor of an ungrouped chart: a group is one shape, a picture is a degraded chart. A
 * picture-mode chart is not in this set: it is a rectangle with an image fill, so its type says "geometricShape", and it is
 * told by its fill type (`PICTURE_FILL`) alone; when that read was not answered the answer is "unknown".
 */
const NOT_AN_UNGROUPED_ANCHOR = new Set(["", "group", "image", "picture"]);

/** `Shape.fill.type` (lower-cased) of a shape that took `fill.setImage`: the chart is one raster rectangle. */
const PICTURE_FILL = "pictureandtexture";

/**
 * Whether the shape a chart is anchored on is its picture: a rectangle that took `fill.setImage`, told by the same fill type
 * `unlistedOldShapes` asks, or a shape whose type is an image (or a group, which is native), whatever its fill read says.
 * `undefined` when the host did not answer or the shape is gone: not "native" and not "picture".
 */
export async function anchorIsPicture(slideId: string, shapeId: string): Promise<boolean | undefined> {
  if (!supports("1.3")) return undefined;
  try {
    return await ppRun(async (context) => {
      const shape = context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId);
      shape.load("type");
      shape.fill.load("type");
      await boundedSync(context, "reading whether a chart's anchor is a picture");
      return shapeIsPicture(shape);
    });
  } catch {
    return undefined;
  }
}

/**
 * The size of a chart that is one picture, or null when its anchor is no picture or PowerPoint would not say. Never through
 * `.group`: the real host refuses the whole read for a shape that is no group.
 */
export async function pictureSizeOf(
  slideId: string,
  shapeId: string,
): Promise<{ width: number; height: number } | null> {
  if (!supports("1.3")) return null;
  try {
    return await ppRun(async (context) => {
      const shape = context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId);
      shape.load("type,width,height");
      shape.fill.load("type");
      await boundedSync(context, "reading the size of a chart's picture");
      if (shapeIsPicture(shape) !== true) return null;
      const width = loadedValue(() => shape.width);
      const height = loadedValue(() => shape.height);
      return width && height ? { width, height } : null;
    });
  } catch {
    return null;
  }
}

/** `anchorIsPicture` of a shape whose `type` and fill type were asked for in a sync that has run. */
export function shapeIsPicture(shape: PowerPoint.Shape): boolean | undefined {
  const kind = String(loadedValue(() => shape.type) ?? "").toLowerCase();
  if (kind === "image" || kind === "picture") return true;
  if (kind === "group") return false;
  const fill = loadedValue(() => String(shape.fill.type));
  return fill === undefined ? undefined : fill.toLowerCase() === PICTURE_FILL;
}

/**
 * The shapes of the old chart no delete took and no list names: the loose shapes a subset group left beside it. Zero for a chart
 * that was never grouped (`looseUngrouped`): its shapes are on its parts list, which the delete worked from.
 */
export function unlistedLoose(target: EditTarget): number {
  return target.looseUngrouped ? 0 : (target.looseShapes ?? 0);
}

/** Whether a drawing has shapes that one from before the fingerprint did not: a pie's underlays, a sideways line or area's zero line. */
function gainedSince(config: ChartConfig, scene: Scene): boolean {
  const line = config.horizontal && (config.kind === "line" || config.kind === "area");
  return scene.nodes.some((n) => n.kind === "wedge" || (!!line && /(?:^|-)baseline$/.test(n.name ?? "")));
}

/**
 * How many other shapes the chart a redraw just replaced had, when it was ungrouped and carried no parts list, so that only its
 * anchor could be deleted. `undefined` when nothing was left behind or there is nothing to say; `"unknown"` when shapes were left
 * and the count would cost too much to build or cannot be believed (see the header). It is an estimate from the chart's stored
 * config, not a read: nothing on the slide names those shapes. Where the engine no longer draws that config as the
 * chart on the slide was drawn, the count is not believed.
 *
 * Whether the chart is one shape is asked of the shape, not the config: the web host's density guard inserts a picture and leaves
 * `render` unset, and a `render: "image"` chart whose rasterising failed is native shapes. The anchor's `fill.type` says; when it
 * was not answered, a chart that would have other shapes is `"unknown"`. A config tag the host never answered (an anchor recovered
 * from the slide's collection whose tags it would not give either) is `"unknown"` too: only a config the host answered as absent is
 * "nothing to say".
 */
export function unlistedOldShapes(chart: {
  target: EditTarget;
  old: PowerPoint.Shape;
  config: PowerPoint.Tag | undefined;
  /** The chart's scene tag: what the drawing on the slide was made from, where the host gave it. */
  drawn?: PowerPoint.Tag;
}): number | typeof LEFT_BEHIND_UNKNOWN | undefined {
  if (chart.target.partIds?.length) return undefined;
  const kind = String(loadedValue(() => (chart.old as unknown as { type?: string }).type) ?? "").toLowerCase();
  if (NOT_AN_UNGROUPED_ANCHOR.has(kind)) return undefined;
  // A picture is one shape: nothing else of it can have been left.
  const anchorFill = loadedValue(() => String((chart.old as unknown as { fill: { type: unknown } }).fill.type));
  if (anchorFill?.toLowerCase() === PICTURE_FILL) return undefined;
  const read = loadedValue(() => chart.config && configTagValue({ isNullObject: false, value: chart.config.value }));
  // The config the scan or selection read stands in for a tag the re-resolve never loaded.
  const stored = typeof read === "string" ? read : priorConfigOf(chart.target);
  if (typeof stored !== "string") {
    // Answered as absent: nothing to count. Never answered (a refused by-id resolve re-read from the slide's collection): whether
    // other shapes stay cannot be told, and "nothing to say" would claim that none do.
    return loadedValue(() => chart.config?.isNullObject) === true ? undefined : LEFT_BEHIND_UNKNOWN;
  }
  try {
    const config = plainParts(JSON.parse(stored) as ChartConfig);
    // Tighter than the build's own bound: this number is a courtesy, and a tag can ask it for a million nodes.
    if (!(estimateNodeCount(config) <= LEFT_BEHIND_ESTIMATE_LIMIT)) return LEFT_BEHIND_UNKNOWN;
    // The estimate prices a sparse grid by its filled cells, but the build pads every series to the category count.
    if (paddedGridCells(config) > LEFT_BEHIND_ESTIMATE_LIMIT) return LEFT_BEHIND_UNKNOWN;
    const scene = buildStoredScene(config);
    // A count made from today's drawing says nothing of an older build's: its pie had no underlays, its chart no zero line.
    const drawn = chart.drawn && tagValue(chart.drawn);
    const older = drawn ? drawn !== sceneFingerprint(scene) : gainedSince(config, scene);
    if (older) return LEFT_BEHIND_UNKNOWN;
    const others = estimateOfficeShapes(scene) - 1;
    if (others > MAX_PART_IDS) return LEFT_BEHIND_UNKNOWN;
    if (!(others > 0)) return undefined;
    // Neither the stored `render` flag (see above) nor a size can decide what the fill did not say, so the count cannot be given.
    return anchorFill === undefined ? LEFT_BEHIND_UNKNOWN : others;
  } catch (err) {
    return err instanceof SceneTooLargeError ? LEFT_BEHIND_UNKNOWN : undefined;
  }
}

/**
 * How many of the shapes a chart's parts list named an update left on the slide, though it redrew the chart. `listedAfter` is
 * which of `listedIds` the slide's listing (queued with the delete) shows; when that listing was not answered, `fallback` (the
 * listed ids on the slide when the chart was resolved) stands in as an upper bound. Not counted: what the update deleted
 * (`deletedIds`; a delete the host ignored is `oldNotRemoved`'s) and what provably belongs to another chart (`another`).
 */
export function shapesKeptOnTheSlide(
  listedAfter: string[] | undefined,
  o: { fallback: string[]; deletedIds: string[]; another: ReadonlySet<string> },
): number {
  const gone = new Set(o.deletedIds);
  return new Set((listedAfter ?? o.fallback).filter((id) => !gone.has(id) && !o.another.has(id))).size;
}

/**
 * Whether the parts list a chart carries is not its own: every shape it names provably belongs to another chart (`another`).
 * That is a Ctrl+D copy of an ungrouped chart, whose list is the original's verbatim. The copy's own other shapes are on no list,
 * so no delete takes them and nothing counts them; all that can be said is that some may still be there ("unknown").
 */
export function listIsAnothers(partIds: readonly string[] | undefined, another: ReadonlySet<string>): boolean {
  return !!partIds?.length && partIds.every((id) => another.has(id));
}

/** `keepPartsListed` for every target the settle just made re-editable (`no-config` before, no `lost` after); `before` and `after` are in the same order. */
export async function keepSettledPartsListed(before: EditTarget[], after: EditTarget[]): Promise<EditTarget[]> {
  const out: EditTarget[] = [];
  for (const [i, t] of after.entries()) {
    out.push(before[i]?.lost === "no-config" && !t.lost ? await keepPartsListed(t) : t);
  }
  return out;
}
