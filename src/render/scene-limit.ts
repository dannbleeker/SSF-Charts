/**
 * The most a scene may draw, and the one place that says so.
 *
 * The engine will BUILD up to ~3.1 million nodes (a 4096 x 256 line chart),
 * and a config tag read out of a deck we did not write can ask for that. No
 * slide holds it: `MAX_PART_IDS` (131,072) is the bound the parts list assumes
 * and thirteen times what a 100 x 100 heatmap already strains PowerPoint with.
 * A hostile 1024 x 64 tag drew 196,216 shapes. So a scene whose native shape
 * count passes the bound is refused BEFORE any host call: an insert draws
 * nothing and an update neither deletes nor draws, leaving the chart that is
 * there as it was.
 *
 * Every draw path ends in `insertSceneIntoSlide` or `updateChartsInSlides` (the
 * in-place update, Same Scale and the frame-origin repair go through the
 * second), and both call this first; `renderShapesChunked` calls it again as
 * the backstop for a caller that did not.
 *
 * That is a count of a scene that EXISTS. A config read out of a deck is built
 * first, at five sites (`buildStoredScene`), so `assertBuildable` asks an
 * estimator about the config before any of them builds anything.
 */
import { buildChart } from "../core/chart";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { MAX_PART_IDS } from "./chart-tags";

/**
 * What the person reads. English here because this layer knows nothing of the
 * pane; the pane's catalogue holds the same text under this key (`errorLine`).
 */
export const SCENE_TOO_LARGE =
  "This chart is too large to draw: it would need more than 131,072 shapes, more than a slide can hold. Use fewer categories or series.";

/** Thrown for a scene past the bound; its message is `SCENE_TOO_LARGE`. */
export class SceneTooLargeError extends Error {
  constructor() {
    super(SCENE_TOO_LARGE);
    this.name = "SceneTooLargeError";
  }
}

/** Refuse a scene whose native shapes pass `MAX_PART_IDS`. Cheap: it counts nodes, never builds anything. */
export function assertDrawable(scene: Scene): void {
  // Nodes first: every node is at least one shape, so a count past the bound needs no walk.
  if (scene.nodes.length > MAX_PART_IDS || estimateOfficeShapes(scene) > MAX_PART_IDS) throw new SceneTooLargeError();
}

/** How many scene nodes a config would build, without building them: core's answer to "is this too big to try". */
export type NodeEstimator = (config: ChartConfig) => number;

/**
 * The estimator every build site uses until core's is passed in: it answers 0, which refuses nothing.
 *
 * The function to pass in its place is core's `estimateNodeCount(config)`. Swapping it in is the whole
 * change: `useNodeEstimator(estimateNodeCount)` once, or `PLACEHOLDER_ESTIMATE` replaced by it where
 * `buildStoredScene` defaults its argument. Every site goes through that one function (`in-place.ts`
 * three times, `frame-origin.ts` and `parts-named.ts`). Until then a hostile config tag is still built
 * before `assertDrawable` sees the scene, which is the cost this hook exists to end.
 */
export const PLACEHOLDER_ESTIMATE: NodeEstimator = () => 0;

let estimator: NodeEstimator = PLACEHOLDER_ESTIMATE;

/** Install the estimator the build sites ask; no argument restores the placeholder (what a test does after). */
export function useNodeEstimator(estimate: NodeEstimator = PLACEHOLDER_ESTIMATE): void {
  estimator = estimate;
}

/**
 * Refuse a config whose scene would pass the bound, BEFORE `buildChart` spends the time and memory.
 *
 * `assertDrawable` counts a scene that already exists; a 4096 x 256 line chart is ~3.1 million nodes by
 * then. The estimate is an upper bound from the config alone. An estimate that is not a number
 * (NaN, a throwing core function's absent answer) is a refusal too: what cannot be sized is not built.
 */
export function assertBuildable(config: ChartConfig, estimate: NodeEstimator): void {
  if (!(estimate(config) <= MAX_PART_IDS)) throw new SceneTooLargeError();
}

/**
 * `buildChart` for a config read out of a deck, behind `assertBuildable`.
 *
 * Every site in the render layer that builds a scene from a STORED config goes through here, so the
 * estimator is asked once per site and nowhere is a stored config built unasked.
 */
export function buildStoredScene(config: ChartConfig, estimate: NodeEstimator = estimator): Scene {
  assertBuildable(config, estimate);
  return buildChart(config);
}
