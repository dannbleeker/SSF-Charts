/**
 * Where the frame of a chart sits when the write that was changing it never finished.
 *
 * The next update reads a drag as "the corner now, less the corner on record" (`frameOriginAt`), which holds only while nothing but a
 * person moves the corner. A write that stopped part-way has moved it too (a group's box follows its tallest bar) and has not recorded
 * where it left it, so the chart walked by the difference. Such a chart says so itself (`isBegun`), and its shapes say where the frame
 * is: every one the write did not reach, or did not have to move, still stands where the stored scene puts it.
 */
import type { Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { trace } from "../core/trace";
import { configTagValue } from "./chart-tags";
import type { Frame } from "./frame-origin";
import { groupMembersInOrder } from "./group-members";
import { writtenAttrs } from "./half-write-attrs";
import { loadedValue, tagValue } from "./office-proxy-read";
import { buildStoredScene } from "./scene-limit";
import { isBegun } from "./scene-tags";
import type { EditTarget } from "./render-types";

/** How many shapes have to agree on a frame before it is believed: one that a write moved agrees with nobody. */
const MIN_AGREEING = 2;
/** How far apart two shapes may put the frame and still agree on it, in points: the host rounds what it stores. */
const AGREES = 0.3;

/** The frame most of the shapes stand in, the one on record if any two do; undefined when no two agree. */
export function standingFrame(scene: Scene, shapes: readonly PowerPoint.Shape[], recorded: Frame): Frame | undefined {
  if (shapes.length !== scene.nodes.length) return undefined;
  const says: Frame[] = [];
  scene.nodes.forEach((n, k) => {
    const drawn = writtenAttrs(n, ["box"], { dx: 0, dy: 0 });
    const left = loadedValue(() => shapes[k].left);
    const top = loadedValue(() => shapes[k].top);
    if (typeof left !== "number" || typeof top !== "number") return;
    if (typeof drawn.left === "number" && typeof drawn.top === "number")
      says.push({ left: left - drawn.left, top: top - drawn.top });
  });
  const agreeing = (at: Frame) =>
    says.filter((f) => Math.abs(f.left - at.left) <= AGREES && Math.abs(f.top - at.top) <= AGREES).length;
  if (agreeing(recorded) >= MIN_AGREEING) return recorded;
  // Shapes that say the same are asked once, so a chart nobody dragged costs one pass and a dragged one a handful.
  const asked = new Set<string>();
  let best: Frame | undefined;
  let most = MIN_AGREEING - 1;
  for (const f of says) {
    const key = `${f.left.toFixed(1)},${f.top.toFixed(1)}`;
    if (asked.has(key)) continue;
    asked.add(key);
    const n = agreeing(f);
    if (n > most) [best, most] = [f, n];
  }
  return best;
}

/**
 * The target of a chart left part-way, its origin read off the shapes that still stand, with `at` as the corner it goes with. Every
 * other chart, and one whose shapes agree on nothing, comes back as it came. Not written back: the write that finishes the chart
 * records its corner (`cornerAfterEdit`).
 */
export function withStandingFrame<I extends { target: EditTarget }>(
  it: I,
  chart: {
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
    groupMembers: PowerPoint.ShapeScopedCollection | undefined;
    wasConfig: PowerPoint.Tag | undefined;
    wasScene: PowerPoint.Tag | undefined;
  },
  at: Frame,
): I {
  const o = it.target.origin;
  const config = chart.wasConfig && configTagValue(chart.wasConfig);
  if (!o || !config || !isBegun(chart.wasScene && tagValue(chart.wasScene))) return it;
  const shapes = chart.parts.length ? [chart.old, ...chart.parts] : groupMembersInOrder(chart.groupMembers);
  let frame: Frame | undefined;
  try {
    frame = standingFrame(buildStoredScene(JSON.parse(config) as ChartConfig), shapes, { left: o.left, top: o.top });
  } catch {
    return it;
  }
  trace("update", "the frame of a chart a write left part-way, read off its shapes", {
    recorded: [o.left, o.top],
    frame: frame ? [frame.left, frame.top] : null,
    slideId: it.target.slideId,
  });
  if (!frame) return it;
  return { ...it, target: { ...it.target, origin: { ...frame, anchorLeft: at.left, anchorTop: at.top } } };
}
