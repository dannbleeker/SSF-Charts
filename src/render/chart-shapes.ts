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
 * `settleByBinding` was REMOVED: measured over the round archive, it rescued 0 config tags in 180 rounds.
 *
 * `bindings.add` itself is deliberately KEPT. Its value was never the settle handle but an upstream side effect: `cfg5010` went from
 * 8 per round to 0 when it arrived. It runs in the same batch as the tag write, and that is how the benefit was measured; moving it
 * into a sync of its own (so a refused binding cannot cost the config tag) needs a measured round first.
 */

/**
 * Move a shape by a delta — the self-test's stand-in for a user's drag.
 *
 * `CHART_ORIGIN_TAG` records where a chart was first drawn so a later update can shift the redraw by how far the user has since
 * dragged it; a real drag cannot be scripted, so this checks the ARITHMETIC of that round trip.
 *
 * A drag is only a shape whose `left`/`top` changed: setting them produces the same document state a mouse would, so the update
 * path cannot tell the difference. It does NOT prove a mouse drag.
 *
 * Deliberately no selection call: measured, a selection or view move makes PowerPoint for the web ignore the NEXT host call for
 * about a second (`docs/WHAT-WE-KNOW.md`), and a check that risked that to simulate a drag would cost more than it measures.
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
 * The fake host's `userResizes` is written from the premise that resizing a group scales its members and that the members then SAY
 * so, so only the real host can test it; the self-test calls this and reads back what the host reports.
 *
 * A resize is only a width and a height that changed, which is what PowerPoint's handles do. Left and top are not touched, so the
 * chart grows down and to the right. No selection call, for `moveShapeBy`'s reason.
 *
 * Returns whether the writes were accepted, not that they took effect: `office-js#6183` reports a host that accepts one axis of a
 * move and drops the other, so the caller reads the size back.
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
 * ONE READ, THE UPDATE'S OWN: the group resolved by id, `left,top,type,name,width,height` loaded off it, and
 * `items/id,items/name,items/width,items/height` off its members in the same sync (`queueGroupMembers`). A read with another
 * property list would measure the scenario's read, not the product's.
 *
 * `members` is absent when the collection never populated, which is a different fact from a collection whose members answered no
 * size; `first` and `group.raw` are `rawRead`'s words, so `threw PropertyNotLoaded` and `undefined` stay apart.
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
  // A refusal in an earlier batch says nothing about this one.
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
