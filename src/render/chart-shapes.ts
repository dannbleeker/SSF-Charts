/**
 * Reading a drawn chart's shapes back, and nudging or resizing them.
 */
import { isLive, loadedValue } from "./office-proxy-read";
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { supports } from "./host-support";
import { forgetGroupReadRefusal, ppRun } from "./host-run";
import { boundedSync } from "./host-deadline";
import { liveBox, rawShape, type RawShape } from "./shape-evidence";
import { queueGroupMembers } from "./group-members";
import { isGroupShape } from "./chart-tags";

/**
 * ~~settleByBinding~~ — REMOVED. It rescued 0 config tags in 180 rounds.
 *
 * `docs/BACKLOG.md` asked for this decision in as many words: "the
 * settle-by-binding route is dead weight riding along with a one-line side
 * effect. Worth deciding deliberately rather than leaving both." The archive
 * decides it.
 *
 *     succeeded                                    0   in 180 rounds
 *     refused (`the binding could not name the chart`)  16   all in rounds 077-078
 *     config tags written, by route                group 225, created 25, binding 0
 *
 * The route census is an independent second source: 250 tags written across the
 * archive and not one of them came through a binding.
 *
 * WHAT IS DELIBERATELY KEPT: `bindings.add` itself. The backlog established that
 * its value was never the settle handle but an upstream side effect, and
 * `cfg5010` went from 8 per round to 0 when it arrived. Removing the write would
 * risk giving that back.
 *
 * WHERE IT RUNS, corrected 2026-12-15. This said the binding is taken in the
 * DRAWING BATCH and so steadies the pre-grouping re-read. It is not. The one call,
 * in `groupAndTagAll`, opens the TAG batch, after the re-read has already run.
 * So whatever it does, it does for the tag batch it opens. That is now a live
 * question: on stuck charts the tag batch reaches the anchor by id a fraction of
 * a second after the re-read could not list it. See `REREAD_ATTEMPTS`.
 *
 * That is also why the obvious follow-up — isolating `bindings.add` in its own
 * sync so a refused binding cannot cost the chart's config tag — is NOT done
 * here. Since round 070 the bindings API is the only remaining cause of a lost
 * chart (63 of 63), so the motive is real; but the benefit above was measured
 * with the binding in the same batch as the tag write, and moving it out is
 * exactly what that measurement does not cover. That needs a round, not a
 * drive-by.
 */

/**
 * Move a shape by a delta — the self-test's stand-in for a user's drag.
 *
 * WHY THIS EXISTS. `CHART_ORIGIN_TAG` records where a chart was first drawn so a
 * later update can shift the redraw by how far the user has since dragged it.
 * `docs/PUBLISHING.md` says that round trip "needs a real drag and so cannot be
 * scripted at all", and it has therefore never been checked by anything — which
 * became the problem worth solving when rounds 070-072 moved every remaining
 * failure onto exactly that tag: `writing the chart's origin tag` 5010s three to
 * seven times a round while the config tag stopped failing entirely.
 *
 * **A drag is only a shape whose `left`/`top` changed.** Setting them here
 * produces the same document state a mouse would, so the update path cannot tell
 * the difference — which is the whole point. It does NOT prove a mouse drag, and
 * the manual test that does is still owed; it proves the ARITHMETIC, which is
 * what is failing.
 *
 * Deliberately no selection call. A selection or view move makes PowerPoint for
 * the web ignore the NEXT host call for a while (`docs/WHAT-WE-KNOW.md`, "A call
 * straight after a view or selection move": measured 2026-12-22, it answers once
 * about a second has passed; before that it can hang). It was once read as
 * `setSelectedShapes` wedging the whole selection subsystem. A check that risked
 * that to simulate a drag would cost more than it measures.
 */
export async function moveShapeBy(slideId: string, shapeId: string, dx: number, dy: number): Promise<boolean> {
  if (!supports("1.3")) return false;
  try {
    return await ppRun(async (context) => {
      const shape = context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId);
      shape.load("left,top");
      await boundedSync(context, "reading a shape's position before moving it");
      const left = loadedValue(() => shape.left);
      const top = loadedValue(() => shape.top);
      if (typeof left !== "number" || typeof top !== "number") return false;
      shape.left = left + dx;
      shape.top = top + dy;
      await boundedSync(context, "moving a shape, the way a drag would");
      return true;
    });
  } catch (err) {
    trace("selftest", "the shape could not be moved, so the drag round trip cannot be checked", {
      slideId,
      shapeId,
      error: errorText(err),
    });
    return false;
  }
}

/**
 * Resize a shape about its own corner — the self-test's stand-in for a person
 * dragging a group's handle.
 *
 * WHY THIS EXISTS. Nothing in 500 rounds has resized a chart, so the whole of
 * `liveScaleOfScene`, `groupScaleOfScene` and `keepResizedSize` rests on a
 * premise about the host that nobody has put to it: that resizing a group
 * scales its members, and that the members then SAY so. The fake host's
 * `userResizes` is written from the same premise, so it cannot test it.
 * `an edit after the person resizes a chart` calls this and then reads what the
 * host reports.
 *
 * **A resize is only a width and a height that changed.** Setting them on the
 * group is what PowerPoint's handles do, and the update path cannot tell the
 * difference — the same argument `moveShapeBy` makes for a drag. Left and top
 * are not touched, so the chart grows down and to the right. No selection call,
 * for `moveShapeBy`'s reason.
 *
 * Returns whether the writes were accepted. It does NOT say they took effect:
 * `office-js#6183` reports a host that accepts one axis of a move and drops the
 * other, and the caller reads the size back for that reason.
 */
export async function resizeShapeBy(slideId: string, shapeId: string, fx: number, fy: number): Promise<boolean> {
  if (!supports("1.3")) return false;
  try {
    return await ppRun(async (context) => {
      const shape = context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId);
      shape.load("width,height");
      await boundedSync(context, "reading a shape's size before resizing it");
      const width = loadedValue(() => shape.width);
      const height = loadedValue(() => shape.height);
      if (typeof width !== "number" || typeof height !== "number") return false;
      shape.width = width * fx;
      shape.height = height * fy;
      await boundedSync(context, "resizing a shape, the way a handle would");
      return true;
    });
  } catch (err) {
    trace("selftest", "the shape could not be resized, so the edit after a resize cannot be checked", {
      slideId,
      shapeId,
      error: errorText(err),
    });
    return false;
  }
}

/**
 * A chart's group and its members, read the way `tryInPlaceUpdate` reads them, and
 * handed back with the raw readings beside the numbers.
 *
 * ONE READ, THE UPDATE'S OWN: the group resolved by id, `left,top,type,name,
 * width,height` loaded off it, and `items/id,items/name,items/width,items/height`
 * off its members in the same sync (`queueGroupMembers`). A scenario that asked
 * for something else — `shapeGeometryByName` descends into groups with a
 * different property list and has reported "this host will not report a group's
 * children" for 30 rounds while the update read them every time — would measure
 * the scenario's read and not the product's.
 *
 * `members` is absent when the collection never populated, which is a different
 * fact from a collection whose members answered no size; `first` and `group.raw`
 * are `rawRead`'s words, so `threw PropertyNotLoaded` and `undefined` stay
 * apart.
 */
export interface ChartReading {
  /** Whether the host calls the shape a group; absent when it did not say. */
  isGroup?: boolean;
  group: { width?: number; height?: number; raw: RawShape };
  members?: { id?: string; name?: string; width?: number; height?: number }[];
  first?: RawShape;
}

export async function readChartShapes(slideId: string, shapeId: string): Promise<ChartReading | null> {
  if (!supports("1.8")) return null;
  // A refusal in an earlier batch says nothing about this one: the same rule the
  // update batch applies at its top, for the same reason.
  forgetGroupReadRefusal();
  try {
    return await ppRun(async (context) => {
      const group = context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId);
      group.load("left,top,type,name,width,height");
      const collection = queueGroupMembers(group);
      await boundedSync(context, "reading a chart's group and its members, as an update does");
      if (!isLive(group)) return null;
      const items = collection ? loadedValue(() => collection.items) : undefined;
      const members = Array.isArray(items)
        ? items.map((m) => ({
            id: loadedValue(() => m.id),
            name: loadedValue(() => (m as unknown as { name?: string }).name),
            ...liveBox(m),
          }))
        : undefined;
      return {
        isGroup: loadedValue(() => group.type) === undefined ? undefined : isGroupShape(group),
        group: { ...liveBox(group), raw: rawShape(group) },
        ...(members ? { members } : {}),
        ...(Array.isArray(items) && items.length ? { first: rawShape(items[0]) } : {}),
      };
    });
  } catch (err) {
    trace("selftest", "a chart's group could not be read the way an update reads it", {
      slideId,
      shapeId,
      error: errorText(err),
    });
    return null;
  }
}
