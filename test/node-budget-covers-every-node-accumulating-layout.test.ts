import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { buildChart } from "../src/core/chart";
import { NodeBudgetExceeded, withNodeBudget } from "../src/core/node-budget";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { MAX_PART_IDS } from "../src/render/chart-tags";

/**
 * The node budget's stated overshoot (docs/WHAT-WE-KNOW.md, "A stored config is sized before it is
 * built"): a build stopped by it held at most MAX_PART_IDS + 1,200 nodes. One step of any instrumented
 * loop (a category of 256 series, a box of 256 observations) adds a few hundred at most; the line, area,
 * heat map, radar and combo overlay were once checked per series or row, or not at all, and one step of
 * those was 8,200 to 16,000 nodes (or the whole 1.0 million of a radar).
 */
const OVERSHOOT = 1200;

function grid(kind: ChartKind, C: number, S: number, extra: Record<string, unknown> = {}): ChartConfig {
  const base = sampleConfig(kind);
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, k) => ({
    name: "s" + k,
    values: categories.map((_, i) => ((i * 7 + k * 13) % 100) + 0.5),
  }));
  const decorations = {
    ...base.decorations,
    segmentLabels: true,
    totals: true,
    seriesLabels: true,
    ...(extra.decorations as object),
  };
  return { ...base, ...extra, decorations, data: { ...base.data, categories, series } } as ChartConfig;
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

describe("every layout that can pass MAX_PART_IDS stops within the stated overshoot", () => {
  const CASES: [string, ChartKind, number, number, Record<string, unknown>][] = [
    ["line", "line", 4096, 40, {}],
    ["smooth line", "line", 4096, 40, { decorations: { smooth: true } }],
    ["stepped line with a forecast", "line", 4096, 40, { decorations: { stepped: "center", forecastFrom: 3 } }],
    ["one wide stepped line series", "line", 4096, 40, { decorations: { stepped: "after" } }],
    ["stacked area", "area", 4096, 40, {}],
    ["heat map", "heatmap", 4096, 256, {}],
    ["radar", "radar", 4096, 40, {}],
    ["radar (largest grid)", "radar", 4096, 256, {}],
    ["combo overlay lines", "combo", 4096, 40, {}],
    ["horizontal combo overlay lines", "combo", 4096, 40, { horizontal: true }],
    ["line slope chart", "line", 4096, 40, { decorations: { slope: true } }],
    ["line bump chart", "line", 4096, 40, { decorations: { bump: true } }],
    ["line sparkline", "line", 4096, 40, { decorations: { sparkline: true } }],
    ["area sparkline", "area", 4096, 40, { decorations: { sparkline: true } }],
    ["horizontal line", "line", 4096, 40, { horizontal: true }],
    ["horizontal area", "area", 4096, 40, { horizontal: true }],
    ["radial bars", "radar", 4096, 40, { radar: { bars: true } }],
    ["jittered boxplot", "boxplot", 1000, 256, { boxplot: { jitter: true } }],
  ];
  for (const [name, kind, C, S, extra] of CASES)
    it(`${name} (${kind} ${C} x ${S}) held at most ${MAX_PART_IDS + OVERSHOOT} nodes when it was stopped`, () => {
      const count = stoppedAt(grid(kind, C, S, extra));
      expect(count, "the budget never stopped the build").toBeGreaterThan(MAX_PART_IDS);
      expect(count).toBeLessThanOrEqual(MAX_PART_IDS + OVERSHOOT);
    });

  it("the docs state the same overshoot", () => {
    const docs = readFileSync("docs/WHAT-WE-KNOW.md", "utf8");
    expect(docs).toContain("at most 1,200 over it");
  });
});
