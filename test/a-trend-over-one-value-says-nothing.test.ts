import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

/**
 * The mean of seven times 12.95 is not quite 12.95, so the column counted as varying: a line sloped across the plot and "R² = 0.00, p = 1.00"
 * stood beside it. The same column of 33 drew nothing.
 */
const spread = [10, 14, 9, 20, 16, 12, 18];
const trend = (x: number[], y: number[], trendDegree?: number) =>
  buildChart({
    kind: "scatter",
    width: 480,
    height: 300,
    ...(trendDegree ? { scatter: { trendDegree } } : {}),
    data: {
      categories: spread.map((_, i) => `P${i}`),
      series: [
        { name: "X", values: x },
        { name: "Y", values: y },
        { name: "Trend", values: spread.map(() => 1) },
      ],
    },
  }).nodes.filter((n) => /^trend/.test(n.name ?? ""));
const all = (v: number) => spread.map(() => v);

it.each([33, 12.95, 0.1, 1.1, 33.3])("every X is %d: no line and no figures", (v) => {
  expect(trend(all(v), spread)).toEqual([]);
  expect(trend(all(v), spread, 2)).toEqual([]);
});

it.each([33, 4.7, 12.95, 0.1, 1.1, 33.3])("every Y is %d: a line and no figures", (v) => {
  for (const degree of [undefined, 2]) {
    const nodes = trend(spread, all(v), degree);
    expect(nodes.length).toBeGreaterThan(0);
    expect(nodes.filter((n) => n.kind === "text")).toEqual([]);
  }
});

it("figures stand where both vary", () => {
  for (const degree of [undefined, 2])
    expect(trend(spread, [3, 5, 2, 9, 8, 4, 7], degree).filter((n) => n.kind === "text")).toHaveLength(1);
});
