import { afterEach, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { withNodeBudget } from "../src/core/node-budget";
import type { ChartConfig } from "../src/core/types";

afterEach(() => vi.restoreAllMocks());

it("stops listing spots for a bubble once the chart's search budget is gone", () => {
  const categories = Array.from({ length: 800 }, (_, c) => `c${c}`);
  const cfg: ChartConfig = {
    kind: "stacked",
    width: 4000,
    height: 2000,
    data: {
      categories,
      series: [
        { name: "A", values: categories.map((_, c) => 10 + (c % 7)) },
        { name: "Error", values: categories.map(() => 2) },
        { name: "Target", values: categories.map(() => 12) },
      ],
    },
    decorations: {
      totals: true,
      segmentLabels: true,
      callouts: Array.from({ length: 256 }, (_, i) => ({ text: "wide words here ".repeat(8), category: i * 3 })),
    },
  };
  // Counted, not timed: every spot listed is then sorted.
  let spots = 0;
  const real = Array.prototype.sort;
  vi.spyOn(Array.prototype, "sort").mockImplementation(function (this: unknown[], compare) {
    if (typeof (this[0] as { dx?: number } | undefined)?.dx === "number") spots += this.length;
    return real.call(this, compare);
  });
  withNodeBudget(131072, () => buildChart(cfg));
  expect(spots).toBeGreaterThan(0);
  expect(spots).toBeLessThan(4_000_000);
});
