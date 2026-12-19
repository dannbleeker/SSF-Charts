import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { estimateNodeCount } from "../src/core/node-estimate";
import { estimateOfficeShapes } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const mk = (C: number, S: number, boxplot: object, heavy: boolean, groups = 1, horizontal = false): ChartConfig =>
  ({
    kind: "boxplot",
    width: 960,
    height: 540,
    horizontal,
    boxplot,
    decorations: { segmentLabels: true, totals: true, valueAxis: true, categoryAxis: true },
    data: {
      categories: Array.from({ length: C }, (_, i) => `G${i}`),
      series: Array.from({ length: S }, (_, k) => ({
        name: groups > 1 ? `s${k}|g${k % groups}` : `s${k}`,
        values: Array.from({ length: C }, (_, i) =>
          heavy ? (k % 7 === 0 ? 1000 + k : 1) : ((i * 7 + k * 13) % 97) + 1,
        ),
      })),
    },
  }) as unknown as ChartConfig;

const drawnOf = (cfg: ChartConfig) => {
  const sc = buildChart(cfg);
  return Math.max(sc.nodes.length, estimateOfficeShapes(sc));
};

describe("a boxplot's estimate prices its observation dots", () => {
  it("is an upper bound across jitter, outliers, groups and orientation", () => {
    for (const [C, S] of [
      [1, 1],
      [3, 5],
      [12, 3],
      [20, 40],
      [100, 10],
      [300, 30],
    ])
      for (const o of [
        {},
        { jitter: true },
        { jitter: true, showMean: true },
        { meanSd: true, jitter: true },
        { whiskers: "minmax" },
      ])
        for (const heavy of [false, true])
          for (const groups of [1, 3])
            for (const horizontal of [false, true]) {
              const cfg = mk(C, S, o, heavy, groups, horizontal);
              expect(
                estimateNodeCount(cfg),
                `${C}x${S} ${JSON.stringify(o)} heavy=${heavy} g=${groups} h=${horizontal}`,
              ).toBeGreaterThanOrEqual(drawnOf(cfg));
            }
  });
  it("sizes a jittered sample by its observations: 1000 x 256 is over the 131,072 shape limit", () => {
    const cfg = mk(1000, 256, { jitter: true }, false);
    expect(estimateNodeCount(cfg)).toBeGreaterThan(131072);
    expect(estimateNodeCount(cfg)).toBeGreaterThanOrEqual(drawnOf(cfg));
  });
  it("past the cheap bound the estimate is close to the drawn count, so a finite slack is enough", () => {
    for (const [o, heavy] of [
      [{}, false],
      [{ jitter: true }, false],
      [{}, true],
    ] as const) {
      const cfg = mk(500, 200, o, heavy);
      const ratio = estimateNodeCount(cfg) / drawnOf(cfg);
      expect(ratio, JSON.stringify(o)).toBeGreaterThanOrEqual(1);
      expect(ratio, JSON.stringify(o)).toBeLessThan(1.6);
    }
  });
  it("an ordinary big boxplot (few outliers) is not priced as if every cell were a dot", () => {
    const cfg = mk(1000, 256, {}, false);
    expect(estimateNodeCount(cfg)).toBeLessThan(131072);
  });
});
