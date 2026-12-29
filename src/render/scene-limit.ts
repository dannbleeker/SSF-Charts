/**
 * The most a scene may draw, and the one place that says so.
 *
 * The engine will BUILD millions of nodes, and a config tag read out of a deck we did not write can ask for that. No slide
 * holds it: `MAX_PART_IDS` is the bound the parts list assumes. A scene whose native shape count passes the bound is
 * refused BEFORE any host call: an insert draws nothing and an update neither deletes nor draws.
 *
 * Every draw path ends in `insertSceneIntoSlide` or `updateChartsInSlides` and both call this first; `renderShapesChunked`
 * calls it again as the backstop.
 *
 * That counts a scene that EXISTS. A config read out of a deck is built first (`buildStoredScene`), so `assertBuildable`
 * asks an estimator about the config before anything is built: core's `estimateNodeCount` scaled by `PREBUILD_SLACK`.
 *
 * The estimate is deliberately loose, so an admitted grid can still pass the bound once built, and building it whole
 * before refusing was costly. The build therefore runs under a node budget of `MAX_PART_IDS` (core's `withNodeBudget`),
 * which counts what the scene will still hold after `buildChart` (core's `end-pass.ts`), across the panels of small
 * multiples, so it stops a build only where `assertDrawable` would refuse the result. `assertDrawable` still counts the
 * scene that comes back.
 */
import { buildChart } from "../core/chart";
import { sceneFingerprint } from "../core/scene-diff";
import { say } from "./said";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { plainParts } from "../core/config-parts";
import { estimateNodeCount } from "../core/node-estimate";
import { NodeBudgetExceeded, withNodeBudget } from "../core/node-budget";
import type { ChartConfig, ChartKind } from "../core/types";
import { MAX_PART_IDS } from "./chart-tags";

/** What the person reads. English here because this layer knows nothing of the pane; the pane's catalogue holds the same text. */
export const SCENE_TOO_LARGE =
  "This chart is too large to draw: it would need more than 131,072 shapes, more than a slide can hold. Use fewer categories or series.";

/** Thrown for a scene past the bound; its message is `SCENE_TOO_LARGE`. */
export class SceneTooLargeError extends Error {
  constructor() {
    super(say(SCENE_TOO_LARGE));
    this.name = "SceneTooLargeError";
  }
}

/** Can a slide hold this scene's native shapes? Cheap: it counts nodes, never builds anything. */
export function isDrawable(scene: Scene): boolean {
  // Nodes first: every node is at least one shape, so a count past the bound needs no walk of the scene.
  return scene.nodes.length <= MAX_PART_IDS && estimateOfficeShapes(scene) <= MAX_PART_IDS;
}

/** Refuse a scene whose native shapes pass `MAX_PART_IDS`. */
export function assertDrawable(scene: Scene): void {
  if (!isDrawable(scene)) throw new SceneTooLargeError();
}

/** How many scene nodes a config would build, without building them. */
export type NodeEstimator = (config: ChartConfig) => number;

/**
 * How many times over the real count core's `estimateNodeCount` can run, per kind: the worst measured ratio, rounded up
 * (`test/prebuild-refusal.test.ts` sweeps it).
 *
 * The estimate is a loose upper bound, so refusing on it raw would turn away charts the exact check accepts (a 1000 x 20
 * clustered chart, a 300-category pie). The pre-build check divides the estimate by this number first, so it refuses only
 * what the exact check refuses too. `Infinity` means the kind draws a few nodes per CATEGORY and cannot pass the bound
 * under the grid caps, so it is never refused before the build. The boxplot is the exception among per-category kinds:
 * with `jitter` it draws a dot per observation, hence a slack of 1.5.
 */
export const PREBUILD_SLACK: Record<ChartKind, number> = {
  stacked: 12,
  clustered: 12,
  stacked100: 12,
  mekko: 12,
  waterfall: 13,
  combo: 11,
  line: 6,
  area: 6,
  radar: 7,
  heatmap: 10,
  butterfly: Infinity,
  scatter: Infinity,
  bubble: Infinity,
  gantt: Infinity,
  pie: Infinity,
  doughnut: Infinity,
  boxplot: 1.5,
  tilemap: Infinity,
  cascade: Infinity,
  funnel: Infinity,
  waffle: Infinity,
  treemap: Infinity,
  sunburst: Infinity,
  violin: Infinity,
  candlestick: Infinity,
};

/**
 * The estimator every build site uses unless a test installs another: core's `estimateNodeCount`, divided by the kind's
 * `PREBUILD_SLACK`. A module-level default, so there is no start-up step to forget.
 */
export const PREBUILD_ESTIMATE: NodeEstimator = (config) =>
  estimateNodeCount(plainParts(config)) /
  (Object.prototype.hasOwnProperty.call(PREBUILD_SLACK, config?.kind) ? PREBUILD_SLACK[config.kind] : 1);

/** An estimator that answers 0 and so refuses nothing; for tests. */
export const PLACEHOLDER_ESTIMATE: NodeEstimator = () => 0;

let estimator: NodeEstimator = PREBUILD_ESTIMATE;

/** Install the estimator the build sites ask; no argument restores `PREBUILD_ESTIMATE`. */
export function useNodeEstimator(estimate: NodeEstimator = PREBUILD_ESTIMATE): void {
  estimator = estimate;
}

/**
 * Refuse a config whose scene would pass the bound, BEFORE `buildChart` spends the time and memory.
 *
 * `assertDrawable` counts a scene that already exists. An estimate that is not a number (NaN) is a refusal too: what
 * cannot be sized is not built.
 */
export function assertBuildable(config: ChartConfig, estimate: NodeEstimator): void {
  if (!isBuildable(config, estimate)) throw new SceneTooLargeError();
}

/**
 * The test `assertBuildable` refuses by, as a question: could `buildStoredScene` ever build this config?
 *
 * One predicate, so a caller that must know in advance (Same Scale) cannot drift from the refusal. An estimate that is
 * not a number is not buildable.
 */
export function isBuildable(config: ChartConfig, estimate: NodeEstimator = estimator): boolean {
  return estimate(config) <= MAX_PART_IDS;
}

/**
 * The fingerprint of what a stored config draws (`CHART_SCENE_TAG`), or undefined when it does not say. Whoever writes a config on a chart
 * after the fact writes this with it: a chart that has it says itself where its frame is (`withTrueAnchor`).
 */
export function fingerprintOfConfig(tagData: string): string | undefined {
  try {
    return sceneFingerprint(buildStoredScene(JSON.parse(tagData) as ChartConfig));
  } catch {
    return undefined;
  }
}

/**
 * `buildChart` for a config read out of a deck, behind `assertBuildable`.
 *
 * Every site that builds a scene from a STORED config goes through here, so none is built unasked. A build that passes
 * `MAX_PART_IDS` nodes on the way is stopped there and refused likewise.
 */
export function buildStoredScene(config: ChartConfig, estimate: NodeEstimator = estimator): Scene {
  assertBuildable(config, estimate);
  try {
    return withNodeBudget(MAX_PART_IDS, () => buildChart(config));
  } catch (e) {
    // A build stopped at the bound is the refusal `assertDrawable` would have made of its result.
    if (e instanceof NodeBudgetExceeded) throw new SceneTooLargeError();
    throw e;
  }
}
