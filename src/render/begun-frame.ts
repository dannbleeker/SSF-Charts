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
type Box = Record<"left" | "top" | "width" | "height", number>;
type Corner = { left: number; top: number };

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
    // In its place under a name no shape of the chart has: renamed by hand.
    return name && only.has(name) ? only.get(name) : placed ? shapes[k] : undefined;
  };
}

/** A shape's box, or undefined while the host has not said all of it. */
function boxOf(shape: PowerPoint.Shape): Box | undefined {
  const read = (key: keyof Box) => loadedValue(() => shape[key]);
  const [left, top, width, height] = [read("left"), read("top"), read("width"), read("height")];
  if (left === undefined || top === undefined || width === undefined || height === undefined) return undefined;
  return { left, top, width, height };
}

/** The box is a spot's by these factors. */
function hasSize(box: Box, spot: Spot, by: { sx: number; sy: number }): boolean {
  const near = (live: number, size: number) => Math.abs(live - size) <= Math.max(SAME_SIDE, size * 0.005);
  return near(box.width, spot.w * by.sx) && near(box.height, spot.h * by.sy);
}

/**
 * The marked shape is not of the size it was given. What the others say of it, each held against the stored scene and the one now being
 * written, since the stopped write may have reached it: that they were resized with it; or the frame that rects of their own size stand
 * in, which leaves the one shape changed by hand. Such a rect may stand where the stopped write put it, which no scene here says, so its
 * word is taken where the marked shape bears it out (`keepsAnEdge`). Undefined when they say neither: the write may have given them sizes that
 * no scene known here has, and that is no word for either. A text's box is the host's, and a side too short to show the factor says
 * nothing.
 */
function frameOfTheOthers(
  shapeOf: (k: number) => PowerPoint.Shape | undefined,
  scenes: Scene[],
  k: number,
  by: { sx: number; sy: number },
  keepsAnEdge: (frame: Corner) => boolean,
): Corner | "resized" | undefined {
  let found: Corner | undefined;
  for (let i = 0; i < scenes[0].nodes.length; i++) {
    const { kind } = scenes[0].nodes[i];
    const shape = i !== k && kind !== "text" && shapeOf(i);
    const box = shape && boxOf(shape);
    if (!box) continue;
    const spots = scenes.flatMap((s) => (s.nodes[i]?.kind === kind ? (spotOf(s, i) ?? []) : []));
    const own = spots.filter((p) => hasSize(box, p, { sx: 1, sy: 1 }));
    if (!own.length && spots.some((p) => hasSize(box, p, by))) return "resized";
    if (!own.length || kind !== "rect") continue;
    // One that moved and kept its size says nothing of which of the two places it has.
    const same = own.every((p) => Math.abs(p.x - own[0].x) + Math.abs(p.y - own[0].y) <= SAME_SIDE);
    const frame = { left: box.left - own[0].x, top: box.top - own[0].y };
    if (same && keepsAnEdge(frame)) found ??= frame;
  }
  return found;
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
 * The frame of a chart whose marked shape has not the size it was given: the group was resized, or that one shape was changed by hand.
 * A text says neither, for the host makes its box fit the text; it is the mark only where the write moved no rect, so any rect will do.
 */
function resizedFrame(
  shapeOf: (k: number) => PowerPoint.Shape | undefined,
  scenes: Scene[],
  mark: Spot,
  at: Frame,
  recorded: Corner,
  grouped: boolean,
): Corner | undefined {
  const [stored] = scenes;
  const isRect = (k: number) => stored.nodes[k].kind === "rect";
  const k = isRect(mark.k) ? mark.k : stored.nodes.findIndex((_, i) => isRect(i) && !!shapeOf(i));
  const spot = k === mark.k ? mark : k >= 0 ? spotOf(stored, k) : undefined;
  const shape = spot && shapeOf(k);
  const box = shape && boxOf(shape);
  if (!box) return undefined;
  const factor = (live: number, drawn: number) => (Math.abs(live - drawn) <= SAME_SIDE || !drawn ? 1 : live / drawn);
  const by = { sx: factor(box.width, spot.w), sy: factor(box.height, spot.h) };
  if (by.sx !== 1 || by.sy !== 1) {
    // Changed by one side or corner, a shape keeps the edges across from it.
    const near = (a: number, b: number) => Math.abs(a - b) <= SAME_SIDE;
    const keepsAnEdge = ({ left, top }: Corner) =>
      (near(left + spot.x, box.left) || near(left + spot.x + spot.w, box.left + box.width)) &&
      (near(top + spot.y, box.top) || near(top + spot.y + spot.h, box.top + box.height));
    const others = frameOfTheOthers(shapeOf, scenes, k, by, keepsAnEdge);
    if (typeof others === "object") return others;
    // Not a group resized for certain: a shape made larger by its far edge or corner keeps the corner it was given.
    // Made larger by its near edge or corner it keeps the far one, which then still stands where the corner on record
    // puts it.
    const side = (near: number, far: number, on: number) => (Math.abs(far - on) <= SAME_SIDE ? far : near);
    if (!grouped || !others)
      return {
        left: side(box.left - spot.x, box.left + box.width - spot.x - spot.w, recorded.left),
        top: side(box.top - spot.y, box.top + box.height - spot.y - spot.h, recorded.top),
      };
  }
  return { left: at.left + (box.left - at.left) / by.sx - spot.x, top: at.top + (box.top - at.top) / by.sy - spot.y };
}

/**
 * The target of a chart left part-way, its origin read off the shape its mark names, with `at` as the corner it goes with. Every other
 * chart comes back as it came. Not written back: the write that finishes the chart records its corner (`cornerAfterEdit`).
 */
export function withStandingFrame<I extends { target: EditTarget; scene: Scene }>(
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
  const marked = shapeOf(spot.k);
  const box = marked && boxOf(marked);
  if (!box) return it;
  const stands = Math.abs(box.width - spot.w) <= SAME_SIDE && Math.abs(box.height - spot.h) <= SAME_SIDE;
  const frame = stands
    ? { left: box.left - spot.x, top: box.top - spot.y }
    : (resizedFrame(shapeOf, [scene, it.scene], spot, at, o, members.length > 0) ?? { left: o.left, top: o.top });
  trace("update", "the frame of a chart a write left part-way, read off the shape its mark names", {
    recorded: [o.left, o.top],
    frame: [frame.left, frame.top],
    stands,
    slideId: it.target.slideId,
  });
  return { ...it, target: { ...it.target, origin: { ...frame, anchorLeft: at.left, anchorTop: at.top } } };
}
