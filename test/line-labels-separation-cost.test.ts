import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * `separatePointLabels` placed every label against every one already placed, so
 * its cost grew with the SQUARE of the series count: 256 coincident series x 76
 * categories took 1.8-2.6 s against 0.8 s for the same cells with the lines apart,
 * and 256 x 400 took 7.8-13 s against 5.3 s. A category with more than
 * MAX_SEPARATED labels is now left as laid out (no spot could make that many
 * legible). The cost is measured as the EXTRA time coincident lines take over the
 * same cells with the lines apart, because the apart baseline itself is already
 * over a second at that size and is not this pass's cost.
 */
const cats = (n: number) => Array.from({ length: n }, (_, i) => "C" + (i + 1));
const lineCfg = (nCat: number, nSer: number, spread: number): ChartConfig =>
  ({
    kind: "line",
    width: 960,
    height: 540,
    data: {
      categories: cats(nCat),
      series: Array.from({ length: nSer }, (_, s) => ({
        name: "S" + s,
        values: cats(nCat).map((_, i) => 100 + spread * s + (i % 3)),
      })),
    },
    decorations: {},
  }) as ChartConfig;
const ms = (cfg: ChartConfig) => {
  const t = performance.now();
  buildChart(cfg);
  return performance.now() - t;
};
/** Best of three, so one scheduling stall under load cannot decide it. */
const best = (cfg: ChartConfig) => Math.min(ms(cfg), ms(cfg), ms(cfg));

describe("separating coincident line labels", () => {
  it("still separates a handful of coincident lines", () => {
    const cfg = lineCfg(4, 4, 0);
    (cfg as unknown as { decorations: object }).decorations = { seriesLabels: false };
    expect(overlappingPairs(buildChart(cfg), (a, b) => /^label-/.test(a) && /^label-/.test(b))).toEqual([]);
  });

  it("F4: 256 coincident series x 76 categories costs little over the same cells apart", () => {
    const coincident = best(lineCfg(76, 256, 0));
    const apart = best(lineCfg(76, 256, 40));
    expect(coincident, `coincident ${coincident.toFixed(0)} ms vs apart ${apart.toFixed(0)} ms`).toBeLessThan(
      apart * 1.3 + 300,
    );
  }, 120000);

  it("holds as the series count doubles (sweep)", () => {
    const rows = [64, 128, 256].map((n) => ({ n, c: best(lineCfg(40, n, 0)), a: best(lineCfg(40, n, 40)) }));
    for (const r of rows)
      expect(r.c, `n=${r.n} coincident ${r.c.toFixed(0)} vs apart ${r.a.toFixed(0)}`).toBeLessThan(r.a * 1.3 + 300);
  }, 120000);
});

describe("the engine ceiling (256 series x 400 categories, no pane clip)", () => {
  // The absolute time here is the layout's, not this pass's: the same cells with the lines
  // apart already take about two seconds (5.3 s on the machine the finding was made on). Only
  // what coincidence adds is asserted.
  it("F4b: coincident lines add under half again to the apart baseline", () => {
    const apart = ms(lineCfg(400, 256, 40));
    const coincident = ms(lineCfg(400, 256, 0));
    expect(coincident, `coincident ${coincident.toFixed(0)} ms vs apart ${apart.toFixed(0)} ms`).toBeLessThan(
      apart * 1.5 + 500,
    );
  }, 120000);
});
