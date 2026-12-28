/**
 * Where the frame of a chart sits when the write that was changing it never finished.
 *
 * The next update reads a drag as "the corner now, less the corner on record" (`frameOriginAt`), which holds only while nothing but a
 * person moves the corner. A write that stopped part-way has moved it too (a group's box follows its tallest bar) and has not recorded
 * where it left it, so the chart walked by the difference.
 *
 * Nothing on the slide tells afterwards which shapes a write had reached, and it can move most of them by one distance, as a drag does.
 * So the mark it leaves (`begunTag`) says where ONE shape stands in the frame: a shape written in the very sync that writes the mark.
 * The next update reads the frame off that shape. Where the shape is not the size the mark says, the chart was resized since, and the
 * frame is the one on record.
 */
import type { Scene } from "../core/scene";
import type { SceneUpdatePlan } from "../core/scene-diff";
import { trace } from "../core/trace";
import type { Frame } from "./frame-origin";
import { groupMembersInOrder } from "./group-members";
import { writtenAttrs } from "./half-write-attrs";
import { loadedValue, tagValue } from "./office-proxy-read";
import { isBegun, spotIn, type Spot } from "./scene-tags";
import type { EditTarget } from "./render-types";

/** How far a side may be from the drawn one and still be the drawn one, in points: the host rounds what it stores. */
const SAME_SIDE = 0.3;

/** Where the scene puts node `k`, as a mark says it; undefined for a node that has no box. */
export function spotOf(scene: Scene, k: number): Spot | undefined {
  const { left, top, width, height } = writtenAttrs(scene.nodes[k], ["box"], { dx: 0, dy: 0 });
  const box = [left, top, width, height];
  if (!box.every((v): v is number => typeof v === "number" && Number.isFinite(v))) return undefined;
  const [x, y, w, h] = box;
  return { k, x, y, w, h };
}

/**
 * The plan with the shape its mark will name in front, so that both go in one sync: a rect where one is moved (the host keeps its size
 * to the point), else a text, else whatever is moved. As it came when no box is written: the corner then stays.
 */
export function withSpotFirst(plan: SceneUpdatePlan, scene: Scene): SceneUpdatePlan {
  const boxed = plan.changed.flatMap((n, i) => (plan.parts[i].includes("box") && spotOf(scene, n) ? [i] : []));
  const of = (kind: string) => boxed.find((i) => scene.nodes[plan.changed[i]].kind === kind);
  const at = of("rect") ?? of("text") ?? boxed[0];
  if (!at) return plan;
  const front = <T>(list: readonly T[]): T[] => [list[at], ...list.slice(0, at), ...list.slice(at + 1)];
  return { ...plan, changed: front(plan.changed), parts: front(plan.parts) };
}

/**
 * The target of a chart left part-way, its origin read off the shape its mark names, with `at` as the corner it goes with. Every other
 * chart comes back as it came. Not written back: the write that finishes the chart records its corner (`cornerAfterEdit`).
 */
export function withStandingFrame<I extends { target: EditTarget }>(
  it: I,
  chart: {
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
    groupMembers: PowerPoint.ShapeScopedCollection | undefined;
    wasScene: PowerPoint.Tag | undefined;
  },
  at: Frame,
): I {
  const o = it.target.origin;
  const mark = chart.wasScene && tagValue(chart.wasScene);
  const spot = mark && isBegun(mark) ? spotIn(mark) : undefined;
  if (!o || !spot) return it;
  const shapes = chart.parts.length ? [chart.old, ...chart.parts] : groupMembersInOrder(chart.groupMembers);
  const shape: PowerPoint.Shape | undefined = shapes[spot.k];
  const read = (key: "left" | "top" | "width" | "height") => (shape ? loadedValue(() => shape[key]) : undefined);
  const [left, top, width, height] = [read("left"), read("top"), read("width"), read("height")];
  const stands =
    left !== undefined &&
    top !== undefined &&
    Math.abs((width ?? NaN) - spot.w) <= SAME_SIDE &&
    Math.abs((height ?? NaN) - spot.h) <= SAME_SIDE;
  const frame = stands ? { left: left - spot.x, top: top - spot.y } : { left: o.left, top: o.top };
  trace("update", "the frame of a chart a write left part-way, read off the shape its mark names", {
    recorded: [o.left, o.top],
    frame: [frame.left, frame.top],
    stands,
    slideId: it.target.slideId,
  });
  return { ...it, target: { ...it.target, origin: { ...frame, anchorLeft: at.left, anchorTop: at.top } } };
}
