import { buildChart } from "../../src/core/chart";
import { NodeBudgetExceeded, withNodeBudget } from "../../src/core/node-budget";
import { sampleConfig } from "../../src/core/samples";
import { estimateOfficeShapes } from "../../src/core/scene";
import type { ChartConfig, ChartKind } from "../../src/core/types";
import { MAX_PART_IDS } from "../../src/render/chart-tags";
import { SceneTooLargeError, assertDrawable } from "../../src/render/scene-limit";

/** Shared by the tests that check the node budget against the scene `buildChart` returns. */
export type Make = (n: number) => ChartConfig;

export function grid(kind: ChartKind, C: number, S: number, deco: Record<string, unknown> = {}): ChartConfig {
  const base = sampleConfig(kind);
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, k) => ({
    name: "s" + k,
    values: categories.map((_, i) => ((i * 7 + k * 13) % 100) + 0.5),
  }));
  return {
    ...base,
    decorations: { ...base.decorations, ...deco },
    data: { ...base.data, categories, series },
  } as ChartConfig;
}

export function combo(C: number): ChartConfig {
  const cfg = grid("combo", C, 30, { segmentLabels: true, totals: true });
  cfg.data.series.forEach((s, k) => {
    if (k >= 4) (s as { type?: string }).type = "line";
  });
  return cfg;
}

export const stopped = (cfg: ChartConfig): boolean => {
  try {
    withNodeBudget(MAX_PART_IDS, () => buildChart(cfg));
    return false;
  } catch (e) {
    if (e instanceof NodeBudgetExceeded) return true;
    throw e;
  }
};

/** Does the scene the build returns pass the render layer's own test? */
export function fits(cfg: ChartConfig): boolean {
  const scene = buildChart(cfg);
  try {
    assertDrawable(scene);
    return true;
  } catch (e) {
    if (e instanceof SceneTooLargeError) return false;
    throw e;
  }
}

/**
 * A size whose unbudgeted scene holds between `lo` and `hi` times the bound, found by scaling the knob until it
 * does: nodes per unit are not constant (a dense chart thins its labels), so one probe is not enough.
 */
export function seek(make: Make, from: number, lo: number, hi: number, built: Map<number, number>): number {
  const nodesAt = (n: number): number => {
    if (!built.has(n)) {
      // The bound is on nodes AND on shapes (a radar draws more shapes than it has nodes); only the count is kept.
      const scene = buildChart(make(n));
      built.set(n, Math.max(scene.nodes.length, estimateOfficeShapes(scene)));
    }
    return built.get(n)!;
  };
  // Start from a small build and scale up: a thinning chart has fewer nodes a unit as it grows, so the
  // estimate lands at or under the target and no build is far past the bound (those are slow and large).
  let n = Math.max(1, Math.round(from / 8));
  for (let i = 0; i < 8; i++) {
    const ratio = nodesAt(n) / MAX_PART_IDS;
    if (ratio >= lo && ratio <= hi) return n;
    // The grids are capped at 4,096 categories, so a knob past that only builds data the engine cuts off.
    const next = Math.min(4096, Math.max(1, Math.round((n * (lo + hi)) / 2 / ratio)));
    if (next === n && n === 4096) break;
    n = next === n ? n + (ratio < lo ? 1 : -1) : next;
  }
  throw new Error(`no size of this case holds ${lo} to ${hi} of the bound`);
}

/** Sizes just under and just over the bound, then well under it. */
export function around(make: Make, n0: number): number[] {
  const built = new Map<number, number>();
  // As close under the bound as the case's steps allow: the layouts' own counts run a few percent over what is
  // returned, so a scene a percent or two under the bound is where a stop on those counts shows.
  let just: number;
  try {
    just = seek(make, n0, 0.985, 1, built);
  } catch {
    just = seek(make, n0, 0.92, 1, built);
  }
  const over = seek(make, Math.round(just * 4), 1.003, 1.1, built);
  return [just, over];
}

/**
 * A size whose scene is well past the bound (1.2 to 1.6 times), or undefined where the kind's grid cannot get
 * there. Such a scene must be stopped whatever the end passes take out of it: it is what tells a layout that
 * never asks the budget from one that does.
 */
export function wellOver(make: Make, over: number): number | undefined {
  try {
    return seek(make, Math.round(over * 1.3), 1.2, 1.6, new Map());
  } catch {
    return undefined;
  }
}

/** The same chart with an Error row and a Target row, which the end of `buildChart` draws as whiskers and ticks. */
export function withErrorAndTarget(cfg: ChartConfig): ChartConfig {
  const categories = cfg.data.categories;
  return {
    ...cfg,
    data: {
      ...cfg.data,
      series: [
        ...cfg.data.series,
        { name: "Error", values: categories.map((_, i) => 1 + (i % 4)) },
        { name: "Target", values: categories.map((_, i) => 10 + (i % 9)) },
      ],
    },
  } as ChartConfig;
}
