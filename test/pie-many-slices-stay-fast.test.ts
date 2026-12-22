import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * Between about 60 and 130 slices a pie has many labels that were moved to make room and few clear ways for their
 * leader lines. Every label dropped had the whole ring routed again, asking each line against every wedge every half
 * point: 110 slices on a slide-sized frame took 10 to 12 seconds, from a share link as well as from a sheet.
 */
const pie = (kind: "pie" | "doughnut", n: number, width: number, height: number, varRadius = false): ChartConfig => ({
  kind,
  width,
  height,
  data: {
    categories: Array.from({ length: n }, (_, i) => "Country " + i),
    series: [
      { name: "S", values: Array.from({ length: n }, (_, i) => 1 + ((i * 7) % 13)) },
      // The radius metric swings between 1 and 9 from one slice to the next, the hardest case for the labels.
      ...(varRadius ? [{ name: "Radius", values: Array.from({ length: n }, (_, i) => 1 + ((i * 5 + 3) % 9)) }] : []),
    ],
  },
  ...(varRadius ? { pie: { variableRadius: true } } : {}),
});

describe("a pie with many slices is laid out in a bounded time", () => {
  // The bound is five to ten times what it takes now (0.3 to 0.6 s), and half of what it took.
  it.each([
    ["pie", 110, 960, 540],
    ["doughnut", 110, 960, 540],
    ["pie", 100, 480, 300],
  ] as const)("%s of %i at %ix%i", (kind, n, w, h) => {
    const t0 = performance.now();
    const { nodes } = buildChart(pie(kind, n, w, h));
    const ms = performance.now() - t0;
    expect(nodes.filter((x) => x.kind === "wedge")).toHaveLength(n);
    expect(ms).toBeLessThan(5000);
  });

  // A variable radius draws each wedge at its own size, so the leaders are routed against wedges of every length.
  it.each([
    [110, 960, 540],
    [100, 480, 300],
  ] as const)("a variable-radius pie of %i at %ix%i", (n, w, h) => {
    const t0 = performance.now();
    const { nodes } = buildChart(pie("pie", n, w, h, true));
    const ms = performance.now() - t0;
    expect(nodes.filter((x) => x.kind === "wedge")).toHaveLength(n);
    expect(ms).toBeLessThan(5000);
  });
});
