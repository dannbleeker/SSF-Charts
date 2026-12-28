/**
 * Where the frame of a chart sits when the write that was changing it never finished.
 *
 * The next update reads a drag as "the corner now, less the corner on record" (`frameOriginAt`), which holds only while nothing but a
 * person moves the corner. A write that stopped part-way has moved it too (a group's box follows its tallest bar) and has not recorded
 * where it left it, so the chart walked by the difference.
 *
 * Nothing on the slide tells afterwards which shapes a write had reached, and it can move most of them by one distance, as a drag does.
 * So the mark it leaves (`begunTag`) says where ONE shape stands in the frame: a shape written in the very sync that writes the mark.
 * The next update reads the frame off that shape. A group resized since has every shape at one factor further from its corner. Where
 * the shape cannot be found (a copy whose parts are the original's), nothing is known but the drag, which is then read as ever.
 */
import type { Scene } from "../core/scene";
import type { SceneUpdatePlan } from "../core/scene-diff";
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import { configTagValue } from "./chart-tags";
import type { Frame } from "./frame-origin";
import { groupMembersInOrder } from "./group-members";
import { writtenAttrs } from "./half-write-attrs";
import { loadedValue, tagValue } from "./office-proxy-read";
import { isBegun, spotIn, type Spot } from "./scene-tags";
import type { EditTarget } from "./render-types";
import { buildStoredScene } from "./scene-limit";

/** How far a side may be from the drawn one and still be the drawn one, in points: the host rounds what it stores. */
const SAME_SIDE = 0.3;
/** The least side a rect is drawn with. */
const MIN_SIDE = 0.2;

/** The scene the stored config draws, or undefined when it does not say. */
function storedScene(stored: PowerPoint.Tag | undefined): Scene | undefined {
  const config = stored && configTagValue(stored);
  try {
    return config ? buildStoredScene(JSON.parse(config) as ChartConfig) : undefined;
  } catch {
    return undefined;
  }
}

/**
 * The shape of a node: the one in its place when it has the node's name, or the only one of that name (a shape was deleted, or brought to
 * the front).
 */
function shapesOfNodes(shapes: PowerPoint.Shape[], scene: Scene): (k: number) => PowerPoint.Shape | undefined {
  const nameOf = (s: PowerPoint.Shape) => loadedValue(() => s.name);
  const placed = shapes.length === scene.nodes.length;
  const only = new Map<string | undefined, PowerPoint.Shape | undefined>();
  for (const s of shapes) only.set(nameOf(s), only.has(nameOf(s)) ? undefined : s);
  return (k) => {
    const name = scene.nodes[k]?.name;
    if (placed && (!name || nameOf(shapes[k]) === name)) return shapes[k];
    return name ? only.get(name) : undefined;
  };
}

/**
 * Whether some rect of the group besides node `k` is off the size the scene gives it by these factors too: the group was resized, and not
 * that one shape by hand.
 */
function groupHasFactor(
  shapeOf: (k: number) => PowerPoint.Shape | undefined,
  scene: Scene,
  k: number,
  by: { sx: number; sy: number },
): boolean {
  return scene.nodes.some((n, i) => {
    const shape = i !== k && n.kind === "rect" && shapeOf(i);
    if (!shape) return false;
    const near = (key: "width" | "height", size: number) =>
      Math.abs((loadedValue(() => shape[key]) ?? NaN) - size) <= Math.max(SAME_SIDE, size * 0.005);
    return near("width", Math.max(MIN_SIDE, n.w) * by.sx) && near("height", Math.max(MIN_SIDE, n.h) * by.sy);
  });
}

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
    wasConfig?: PowerPoint.Tag;
    wasScene: PowerPoint.Tag | undefined;
  },
  at: Frame,
): I {
  const o = it.target.origin;
  const mark = chart.wasScene && tagValue(chart.wasScene);
  const spot = mark && isBegun(mark) ? spotIn(mark) : undefined;
  const scene = o && spot && storedScene(chart.wasConfig);
  if (!scene) return it;
  const members = groupMembersInOrder(chart.groupMembers);
  const shapes = members.length ? members : [chart.old, ...chart.parts];
  const shapeOf = shapesOfNodes(shapes, scene);
  const shape = shapeOf(spot.k);
  if (!shape) return it;
  const read = (key: "left" | "top" | "width" | "height") => loadedValue(() => shape[key]);
  const [left, top, width, height] = [read("left"), read("top"), read("width"), read("height")];
  if (left === undefined || top === undefined || width === undefined || height === undefined) return it;
  const stands = Math.abs(width - spot.w) <= SAME_SIDE && Math.abs(height - spot.h) <= SAME_SIDE;
  const factor = (live: number, drawn: number) => (Math.abs(live - drawn) <= SAME_SIDE || !drawn ? 1 : live / drawn);
  // Only a rect says how much the group was resized: the host makes a text's box fit its text.
  const sized = members.length > 0 && scene.nodes[spot.k].kind === "rect";
  const [sx, sy] = [factor(width, spot.w), factor(height, spot.h)];
  const frame =
    stands || (sized && sx > 0 && sy > 0 && groupHasFactor(shapeOf, scene, spot.k, { sx, sy }))
      ? { left: at.left + (left - at.left) / sx - spot.x, top: at.top + (top - at.top) / sy - spot.y }
      : { left: o.left, top: o.top };
  trace("update", "the frame of a chart a write left part-way, read off the shape its mark names", {
    recorded: [o.left, o.top],
    frame: [frame.left, frame.top],
    stands,
    slideId: it.target.slideId,
  });
  return { ...it, target: { ...it.target, origin: { ...frame, anchorLeft: at.left, anchorTop: at.top } } };
}
