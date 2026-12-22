import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { NodeBudgetExceeded, checkNodeBudget, withNodeBudget } from "../src/core/node-budget";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { MAX_PART_IDS } from "../src/render/chart-tags";

/**
 * The work a refused build costs, counted in nodes: the number a build holds when the budget stops it.
 * A build that was refused only after it finished held every node of the scene (a 4096 x 256 clustered
 * chart is 1.0 million); a budgeted one holds the bound plus what one category (or row, or box) adds.
 */
function grid(kind: ChartKind, C: number, S: number, extra: object = {}): ChartConfig {
  const base = sampleConfig(kind);
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, k) => ({
    name: "s" + k,
    values: categories.map((_, i) => ((i * 7 + k * 13) % 100) + 0.5),
  }));
  return { ...base, ...extra, data: { ...base.data, categories, series } } as ChartConfig;
}

function stoppedAt(cfg: ChartConfig): number {
  try {
    withNodeBudget(MAX_PART_IDS, () => buildChart(cfg));
  } catch (e) {
    if (e instanceof NodeBudgetExceeded) return e.count;
    throw e;
  }
  return -1;
}

describe("the node budget", () => {
  it("is off unless a caller installs one", () => {
    expect(() => checkNodeBudget(Number.MAX_SAFE_INTEGER)).not.toThrow();
  });

  it("throws past the bound, not at it, and restores what was installed", () => {
    withNodeBudget(10, () => {
      expect(() => checkNodeBudget(10)).not.toThrow();
      expect(() => checkNodeBudget(11)).toThrow(NodeBudgetExceeded);
      // An enclosing, tighter bound is not widened by an inner one.
      withNodeBudget(1000, () => expect(() => checkNodeBudget(11)).toThrow(NodeBudgetExceeded));
    });
    expect(() => checkNodeBudget(11)).not.toThrow();
  });

  it("is restored when the build throws", () => {
    expect(() =>
      withNodeBudget(5, () => {
        throw new Error("boom");
      }),
    ).toThrow("boom");
    expect(() => checkNodeBudget(6)).not.toThrow();
  });
});

describe("a build stops within one category of the bound", () => {
  // [kind, categories, series, what one step of the loop may add]. 4096 x 256 would be 1.0 to 3.1 million.
  const CASES: [ChartKind, number, number, number][] = [
    ["clustered", 4096, 256, 1200],
    ["stacked", 4096, 256, 1200],
    ["stacked100", 4096, 256, 1200],
    ["waterfall", 4096, 256, 1200],
    ["mekko", 4096, 256, 1200],
    ["combo", 4096, 256, 1200],
    ["line", 1500, 64, 1200],
    ["area", 1500, 64, 1200],
    ["heatmap", 3400, 64, 1200],
  ];
  for (const [kind, C, S, step] of CASES) {
    it(`${kind} ${C} x ${S} held at most ${MAX_PART_IDS + step} nodes when it was stopped`, () => {
      const count = stoppedAt(grid(kind, C, S));
      expect(count).toBeGreaterThan(MAX_PART_IDS);
      expect(count).toBeLessThanOrEqual(MAX_PART_IDS + step);
    });
  }

  it("a jittered boxplot stops within one box of dots", () => {
    const count = stoppedAt(grid("boxplot", 1000, 256, { boxplot: { jitter: true } }));
    expect(count).toBeGreaterThan(MAX_PART_IDS);
    expect(count).toBeLessThanOrEqual(MAX_PART_IDS + 2000);
  });

  it("a scene inside the bound is not stopped", () => {
    expect(stoppedAt(grid("clustered", 1000, 20))).toBe(-1);
  });
});
