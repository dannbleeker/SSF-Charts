/**
 * A band over a category was the MARK's width times 0.75 each way, which is the category's own width only for a bar two thirds of its
 * slot: on a mekko it ran half over both neighbours, and its name stood on the wrong one.
 */
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";

const cfgOf = (kind: ChartKind, band: [number, number], over: Partial<ChartConfig> = {}): ChartConfig => {
  const base = { ...sampleConfig(kind), width: 480, height: 300, ...over };
  return {
    ...base,
    decorations: { ...base.decorations, bands: [{ axis: "x", from: band[0], to: band[1], label: "Key" }] },
  } as ChartConfig;
};
const span = (cfg: ChartConfig): [number, number] => {
  const r = buildChart(cfg).nodes.find((n) => n.name === "band-0");
  if (r?.kind !== "rect") throw new Error("no band drawn");
  return cfg.horizontal ? [r.y, r.y + r.h] : [r.x, r.x + r.w];
};

const CASES: [string, ChartKind, Partial<ChartConfig>][] = [
  ["stacked", "stacked", {}],
  ["sideways", "stacked", { horizontal: true }],
  ["touching bars", "clustered", { gapWidth: 0 }],
  ["thin bars", "clustered", { gapWidth: 500 }],
  ["line", "line", {}],
  ["area", "area", {}],
  ["violin", "violin", {}],
  ["boxplot", "boxplot", {}],
  ["candlestick", "candlestick", {}],
  ["mekko", "mekko", {}],
  ["sideways mekko", "mekko", { horizontal: true }],
  ["waterfall", "waterfall", {}],
];
for (const [what, kind, over] of CASES)
  it(`${what}: bands over neighbouring categories meet and do not overlap`, () => {
    const n = sampleConfig(kind).data.categories.length;
    for (let c = 1; c < n; c++) {
      const [a, b] = [span(cfgOf(kind, [c - 1, c - 1], over)), span(cfgOf(kind, [c, c], over))].sort(
        (p, q) => p[0] - q[0],
      );
      expect(b[0] - a[1], `${c - 1} and ${c}`).toBeCloseTo(0, 6);
      expect(a[1] - a[0]).toBeGreaterThan(1);
    }
  });

it("a mekko's band covers its column and no more than the gaps beside it", () => {
  const cfg = cfgOf("mekko", [1, 1], {
    data: {
      categories: ["EU", "US", "APAC", "LatAm"],
      series: [
        { name: "Us", values: [30, 50, 10, 3] },
        { name: "Them", values: [50, 60, 30, 5] },
      ],
    },
  });
  const [lo, hi] = span(cfg);
  const column = buildChart(cfg).nodes.flatMap((n) =>
    n.kind === "rect" && /^seg-\d+-1$/.test(n.name ?? "") ? [n] : [],
  );
  expect(column.length).toBeGreaterThan(0);
  expect(lo).toBeLessThanOrEqual(column[0].x);
  expect(column[0].x - lo).toBeLessThan(4);
  expect(hi - column[0].x - column[0].w).toBeLessThan(4);
});
