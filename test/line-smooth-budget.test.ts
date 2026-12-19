import { describe, expect, it } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const line = (C: number, S: number, decorations: object): ChartConfig =>
  ({
    kind: "line",
    ...DEFAULT_SIZE,
    decorations,
    data: {
      categories: Array.from({ length: C }, (_, i) => `C${i}`),
      series: Array.from({ length: S }, (_, s) => ({
        name: `S${s}`,
        values: Array.from({ length: C }, (_, i) => (i * 7 + s) % 50),
      })),
    },
  }) as unknown as ChartConfig;

/** The most a smoothed line may weigh against the same line straight. Measured 1.00 at 4096 x 32 (dense points need one sample per segment); a regression to 16 samples is 16. */
const SMOOTH_FACTOR = 2;

const curveNodes = (C: number, S: number) =>
  buildChart(line(C, S, { smooth: true })).nodes.filter((n) => /^line-\d+-\d+-s\d+$/.test(n.name ?? "")).length;

describe("smooth lines do not multiply nodes when points are dense", () => {
  it("a small chart keeps its 16 samples per segment", () => {
    expect(curveNodes(12, 3)).toBe(11 * 16 * 3);
  });
  it("4096 x 32 stays under a million nodes, within a small multiple of the same chart unsmoothed", () => {
    const t = performance.now();
    const smooth = buildChart(line(4096, 32, { smooth: true }));
    const ms = performance.now() - t;
    const plain = buildChart(line(4096, 32, {}));
    // The structure is the claim: a regression to 16 samples per segment is ~2.1 million nodes here.
    expect(smooth.nodes.length).toBeLessThan(1_000_000);
    expect(smooth.nodes.length).toBeLessThanOrEqual(SMOOTH_FACTOR * plain.nodes.length);
    // Only a guard against millions of nodes' worth of time; a loaded box is far under it.
    expect(ms).toBeLessThan(20_000);
  });
  it("the sample count never grows with the number of points", () => {
    expect(curveNodes(400, 10) / (399 * 10)).toBeLessThanOrEqual(16);
    expect(curveNodes(2000, 10) / (1999 * 10)).toBeLessThanOrEqual(curveNodes(400, 10) / (399 * 10));
  });
});
