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
 * first, at six sites (`buildStoredScene`), so `assertBuildable` asks an
 * estimator about the config before any of them builds anything. The estimator
 * is core's `estimateNodeCount` scaled by `PREBUILD_SLACK`, the module default.
 *
 * The estimate is deliberately loose, so a grid it admits can still be past the bound once it is built,
 * and building it whole (up to 22 s with +-1e300 values) before refusing it was the cost. The build
 * itself therefore runs under a node budget of `MAX_PART_IDS` (core's `withNodeBudget`): a layout
 * that has grown past it stops and the refusal is the same `SceneTooLargeError`, at about the bound's
 * worth of work. The budget counts what the scene will still hold once `buildChart` has finished with it (core's
 * `end-pass.ts`), and across the panels of small multiples, so it stops a build only where `assertDrawable`
 * would refuse the scene that build returns. `assertDrawable` still counts the scene that does come back.
 */
import { buildChart } from "../core/chart";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { estimateNodeCount } from "../core/node-estimate";
import { NodeBudgetExceeded, withNodeBudget } from "../core/node-budget";
import type { ChartConfig, ChartKind } from "../core/types";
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
 * How many times over the real count core's `estimateNodeCount` can run, per kind, at the scale where it matters.
 *
 * The estimate is an upper bound, and a loose one: it prices every kind per cell (categories x series) with
 * room to spare. Compared with the exact count of the chart it sizes (grids 100 x 100, 500 x 50, 1000 x 20,
 * 2000 x 10 and 4096 x 4; `test/prebuild-refusal.test.ts` sweeps it again), it ran
 *
 *   - 4 to 12 times over for the kinds whose nodes grow with categories x series (bars, lines, areas,
 *     combos, waterfalls, radars, heat maps): largest on a narrow grid, where the per-category text weighs
 *     most, and falling towards PER_CELL / nodes-per-cell as the grid fills.
 *   - hundreds to tens of thousands of times over for the kinds that draw a few nodes per CATEGORY and no
 *     more, however many series they are given (pies, funnels, treemaps, scatter ...). Those cannot reach
 *     the bound under the grid caps: 4096 categories draw at most ~25,000 nodes (violin 16,385, pie 12,289).
 *   - the BOXPLOT is the exception among the per-category kinds: with `jitter` it draws a dot per observation
 *     (262,001 nodes at 1000 x 256), which core's estimate now prices (boxes and dots). That estimate ran at most
 *     1.44 times over the drawn count, so its slack is 1.5 and a hostile jittered grid is refused before the build.
 *
 * So refusing on the raw estimate would turn away a 1000 x 20 clustered chart (172,840 estimated, 20,022
 * drawn) and a 300-category pie (301,896 estimated, 901 drawn), charts the exact check accepts. The
 * pre-build check divides the estimate by this number first, so what it refuses is a chart the exact check
 * refuses too. `Infinity` means the kind cannot pass the bound, so it is never refused before the build.
 * Each number is the worst measured ratio, rounded up.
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
 * The estimator every build site uses unless a test installs another: core's `estimateNodeCount`, divided
 * by the kind's `PREBUILD_SLACK`. It is the module-level default, so there is no start-up step to forget:
 * the render imports core already and no build site runs before this module has loaded.
 */
export const PREBUILD_ESTIMATE: NodeEstimator = (config) =>
  estimateNodeCount(config) /
  (Object.prototype.hasOwnProperty.call(PREBUILD_SLACK, config?.kind) ? PREBUILD_SLACK[config.kind] : 1);

/** An estimator that answers 0 and so refuses nothing: what a test passes to see the build run unasked. */
export const PLACEHOLDER_ESTIMATE: NodeEstimator = () => 0;

let estimator: NodeEstimator = PREBUILD_ESTIMATE;

/** Install the estimator the build sites ask; no argument restores `PREBUILD_ESTIMATE` (what a test does after). */
export function useNodeEstimator(estimate: NodeEstimator = PREBUILD_ESTIMATE): void {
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
  if (!isBuildable(config, estimate)) throw new SceneTooLargeError();
}

/**
 * The test `assertBuildable` refuses by, as a question: could `buildStoredScene` ever build this config?
 *
 * One predicate, so a caller that must know in advance (Same Scale budgets only the charts it will build) cannot
 * drift from the refusal. An estimate that is not a number is not buildable.
 */
export function isBuildable(config: ChartConfig, estimate: NodeEstimator = estimator): boolean {
  return estimate(config) <= MAX_PART_IDS;
}

/**
 * `buildChart` for a config read out of a deck, behind `assertBuildable`.
 *
 * Every site in the render layer that builds a scene from a STORED config goes through here, so the
 * estimator is asked once per site and nowhere is a stored config built unasked. A build that passes
 * `MAX_PART_IDS` nodes on the way is stopped there (see the top of this file) and refused likewise.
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
